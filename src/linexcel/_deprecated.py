"""Names of the Python API that linexcel 2.0 removes, kept until then.

``analyze`` had a reader and an engine of its own. Their settings are accepted,
with a ``DeprecationWarning`` that names what to use instead. Those that still
bound something do: ``max_cells_per_sheet`` and ``memory_retries``. Nothing is
left for ``max_chain_depth`` and ``max_dense_cells`` to bound.
"""

from __future__ import annotations

import tempfile
from pathlib import Path
from typing import TYPE_CHECKING, Any

from linexcel.limits import validate_limits, warn_caller

if TYPE_CHECKING:
    from linexcel.contract import QueryError

#: How much of the errors of a worker is kept.
_DIAGNOSTIC_BYTES = 16_384
#: The old defaults, that ``inspect_workbook`` reports.
_CELLS_PER_SHEET, _DENSE_CELLS, _CHAIN_DEPTH = 64_000_000, 20_000_000, 24
_LIMITS = {
    "max_cells_per_sheet": "use max_nodes_per_sheet to draw fewer formulas",
    "max_chain_depth": "it no longer does anything, for a formula is followed however "
    "far its sources go, within ExecutionPolicy(seconds=...)",
    "max_dense_cells": "it no longer does anything, for one reader takes workbooks of "
    "any size, within ExecutionPolicy(memory_mb=...)",
}


def warn(name: str, instead: str) -> None:
    warn_caller(
        f"{name} is deprecated and will be removed in linexcel 2.0: {instead}.",
        DeprecationWarning,
    )


def warn_limits(**limits: int | None) -> None:
    for name, value in limits.items():
        if value is not None:
            warn(name, _LIMITS[name])


def add_old_fields(
    meta: dict[str, Any], error: QueryError | None, attempts: list[dict[str, Any]]
) -> None:
    """The fields of ``meta`` that linexcel 1.23 wrote, from those that replace them.

    They are copies: nothing in linexcel reads them. ``docs/guide/execution.md``
    names the replacement of each.
    """
    execution = meta["execution"]
    execution["engineAvailable"] = not execution["isolated"]
    limits = meta.get("analysisLimits")
    if limits is not None:
        for name in ("cellsPerSheet", "denseCells", "recoveryDepth"):
            limits.setdefault(name, None)
    if not execution["isolated"]:
        return
    worker = (error.worker if error else None) or {}
    phases = {k: v for k, v in execution["phaseSeconds"].items() if k != "report"}
    diagnostic = worker.get("diagnostic", "")
    execution |= {
        "memoryLimitMiB": execution["memoryBudgetMiB"],
        "phase": error.phase if error else next(reversed(phases), None),
        "completedPhases": list(phases),
        "phaseMetrics": {k: {"elapsedSeconds": v} for k, v in phases.items()},
        "exitCode": worker.get("exitCode") if error else 0,
        "diagnostic": diagnostic,
        "diagnosticTruncated": len(diagnostic.encode()) >= _DIAGNOSTIC_BYTES,
        "operation": None,
        "failure": error
        and {
            "kind": worker.get("kind", execution["status"]),
            "summary": worker.get("message", error.message),
        },
    }
    if error is not None:
        meta["sourceEvidence"] = {}
    if len(attempts) > 1:
        execution["attempts"] = attempts
        execution["recovery"] = {
            "status": attempts[-1]["status"],
            "mode": "source_only",
            "recalculated": False,
        }


def inspect_workbook(
    data: bytes,
    *,
    max_cells_per_sheet: int | None = None,
    max_nodes_per_sheet: int | None = None,
    max_chain_depth: int | None = None,
    max_dense_cells: int | None = None,
) -> dict[str, Any]:
    """What a workbook declares, read from its headers.

    Deprecated, removed in linexcel 2.0: run ``linexcel inspect`` instead, or
    ``linexcel analyze --dry-run``.
    """
    import io
    import zipfile

    from openpyxl import load_workbook

    from linexcel.external import read_external_links
    from linexcel.refs import parse_ref
    from linexcel.report_graph import MAX_NODES_PER_SHEET
    from linexcel.structure import declared_workbook

    given = {
        "max_cells_per_sheet": max_cells_per_sheet,
        "max_nodes_per_sheet": max_nodes_per_sheet,
        "max_chain_depth": max_chain_depth,
        "max_dense_cells": max_dense_cells,
    }
    validate_limits(**given)
    warn("inspect_workbook", "use the command linexcel inspect")
    cell_limit, node_limit, chain_limit, dense_limit = (
        default if value is None else value
        for value, default in zip(
            given.values(),
            (_CELLS_PER_SHEET, MAX_NODES_PER_SHEET, _CHAIN_DEPTH, _DENSE_CELLS),
            strict=True,
        )
    )
    with tempfile.TemporaryDirectory(prefix="linexcel-inspect-") as folder:
        path = Path(folder) / "workbook.xlsx"
        path.write_bytes(data)
        declared = declared_workbook(path)["sheets"]
    sheets, largest = [], 0
    for sheet in declared:
        rows = columns = 1
        if sheet["declared"]:
            rect = parse_ref(sheet["declared"]["range"])
            assert rect is not None
            rows, columns = rect.r2, rect.c2
            largest = max(largest, rows * columns)
        else:
            # It claims nothing: only its cells can tell.
            book = load_workbook(io.BytesIO(data), read_only=True)
            try:
                if sheet["name"] in book.sheetnames:
                    found = book[sheet["name"]]
                    if hasattr(found, "calculate_dimension"):
                        found.reset_dimensions()
                        rect = parse_ref(found.calculate_dimension(force=True))
                        if rect is not None:
                            rows, columns = rect.r2, rect.c2
            finally:
                book.close()
        sheets.append(
            {
                "name": sheet["name"],
                "rows": rows,
                "cols": columns,
                "cells": rows * columns,
                "state": sheet["state"],
                "truncated": rows * columns > cell_limit,
            }
        )
    with zipfile.ZipFile(io.BytesIO(data)) as archive:
        weight = sum(
            entry.file_size
            for entry in archive.infolist()
            if entry.filename.startswith("xl/worksheets/")
            and entry.filename.count("/") == 2
        )
    return {
        "bytes": len(data),
        "sheetBytes": weight,
        "estimatedSeconds": None,
        "estimateStatus": "deprecated_unavailable",
        "sheets": sheets,
        "declaredCells": sum(sheet["cells"] for sheet in sheets),
        "externalWorkbooks": [book.name for book in read_external_links(data).values()],
        "densePathRefused": largest > dense_limit,
        "recoveryDepth": chain_limit,
        "ceilings": {
            "cellsPerSheet": cell_limit,
            "nodesPerSheet": node_limit,
            "denseCells": dense_limit,
        },
    }


def live_engine(data: bytes, filename: str, refs_dir: str | Path | None) -> Any:
    """A formualizer workbook with the formulas and the inputs of a file.

    What ``linexcel calc`` refuses to calculate is ``#N/A`` there, so that
    nothing that reads it passes for a result.
    """
    from linexcel import lazy
    from linexcel.lazy_batch import Results
    from linexcel.lazy_store import WorkbookIndex, build_index

    with tempfile.TemporaryDirectory(
        prefix="linexcel-engine-", ignore_cleanup_errors=True
    ) as folder:
        path = Path(folder) / Path(filename).name
        path.write_bytes(data)
        built = Path(folder) / "index.sqlite"
        build_index(path, built, Path(refs_dir) if refs_dir is not None else None)
        with WorkbookIndex(built) as store:
            nodes = {node["id"]: node for node in store.values()}
            formulas = [n for n in nodes.values() if n["kind"] == "cell"]
            results = Results(store, lambda: False)
            results.settle(node["id"] for node in formulas)
            settings = store.meta.get("calculationSettings", {})
            iterates = settings.get("valid") and settings.get("enabled")
            engine, _ = lazy._open_engine(
                store, results.context, settings if iterates else None
            )
            engine.set_temporal_egress("native")
            lazy._add_tables(engine, store, nodes)
            aliases = lazy._add_external_sheets(engine, store, nodes)
            missing = lazy._MissingFunctions(engine)
            store.prepare_input_selection()
            for sheet in store.meta["sheets"]:
                last = store.last_row(sheet), store.last_column(sheet)
                if all(last):
                    store.select_range_inputs(sheet, (1, 1, *last))
            for node in nodes.values():
                if node["kind"] == "input":
                    store.select_input(node["id"])
            lazy._load_inputs(engine, store.selected_input_cells(), aliases)
            lazy._load_kept(engine, store, store, sorted(nodes), aliases)
            for node in formulas:
                sheet = aliases.get(node["sheet"], node["sheet"])
                place = sheet, node["row"], node["column"]
                reading = results.readings.get(node["id"])
                if reading is None:
                    engine.set_value(*place, {"type": "Error", "kind": "Na"})
                    continue
                formula, tokens = lazy._native_formula(node, store, aliases, missing)
                if lazy._reads_visibility(tokens):
                    # Only ``calc`` knows which rows are hidden.
                    engine.set_value(*place, reading.raw)
                else:
                    engine.set_formula(*place, formula)
            engine.evaluate_all()
            return engine
