"""``analyze``: the report of a workbook, from the index every command reads.

``report_graph`` builds the graph in the isolated worker that ``index`` and
``calc`` use, within the same limits (``linexcel.file_index``). A limit that
stops the work leaves a graph that says so in ``meta.execution``, with the
error of those commands and what to run next.
"""

from __future__ import annotations

import datetime
import sys
import tempfile
import time
import uuid
from collections.abc import Sequence
from dataclasses import dataclass, fields, replace
from pathlib import Path
from typing import TYPE_CHECKING, Any

from linexcel._deprecated import (
    add_old_fields,
    inspect_workbook,  # noqa: F401  (deprecated, removed in 2.0)
    warn_limits,
)
from linexcel.contract import Code, QueryError, Request
from linexcel.execution import (
    DEFAULT_ANALYSIS_SECONDS,
    ExecutionPolicy,
    add_coverage,
    runtime_versions,
)
from linexcel.file_index import FileIndexes, Index
from linexcel.limits import validate_limits, warn_caller
from linexcel.refs import Rect, parse_ref
from linexcel.report_graph import DEFAULT_NODES

DEFAULT_STEP_SECONDS = 300.0

#: What ``meta.execution.status`` calls the limit that stopped an analysis.
_STOPPED = {
    "--seconds": "timed_out",
    "--memory-mb": "memory_limit",
    "--storage-mb": "storage_limit",
}
#: The request must change before it can work: an exception, not a report.
_REFUSED = {Code.USAGE, Code.UNREADABLE, Code.UNKNOWN_SHEET}


@dataclass(frozen=True)
class ReportOptions:
    """What the graph holds, whatever the limits it is built within."""

    targets: tuple[Rect, ...] = ()
    nodes: int | None = None
    nodes_per_sheet: int | None = None
    step_seconds: float | None = None
    #: Two deprecated options of the Python API.
    cells_per_sheet: int | None = None
    memory_retries: int = 0


def parse_targets(targets: Sequence[str]) -> tuple[Rect, ...]:
    """Sheet-qualified single cells, in the order given, duplicates removed.

    Entries may carry several comma-separated cells, so the CLI can pass its
    repeated ``--target`` flags straight through. A target without a sheet is
    ambiguous in a multi-sheet workbook, and a range is not a target but a
    set of them. Spell those as several targets rather than one span.
    """
    cells: dict[Rect, None] = {}
    for chunk in targets:
        # Commas inside an Excel-quoted sheet name belong to the name.
        # Quotes can be escaped by doubling them.
        parts: list[str] = []
        start = 0
        quoted = False
        index = 0
        while index < len(chunk):
            char = chunk[index]
            if char == "'" and (quoted or not chunk[start:index].strip()):
                if quoted and chunk[index : index + 2] == "''":
                    index += 2
                    continue
                quoted = not quoted
            elif char == "," and not quoted:
                parts.append(chunk[start:index])
                start = index + 1
            index += 1
        parts.append(chunk[start:])
        if quoted:
            raise ValueError(f"Invalid target {chunk!r}: unclosed sheet quote.")
        for raw in (t.strip() for t in parts):
            if not raw:
                raise ValueError("Invalid target: expected a sheet-qualified cell.")
            rect = parse_ref(raw)
            if (rect is None or rect.sheet is None) and "!" in raw:
                # A sheet name with a space is legal unquoted on the command
                # line, since 'My Sheet'!B1 is the formula spelling, not the
                # user's. Split on the last '!': the sheet's existence is
                # checked against the workbook later either way.
                sheet, _, body = raw.rpartition("!")
                if "'" in sheet[:1] or "'" in sheet[-1:]:
                    raise ValueError(f"Invalid target {raw!r}: malformed sheet quote.")
                rect = parse_ref(body, default_sheet=sheet)
            if rect is None or rect.sheet is None or rect.ncells != 1:
                raise ValueError(
                    f"Invalid target {raw!r}: expected a sheet-qualified cell, "
                    f"like 'Sheet1!A1'."
                )
            cells[rect] = None
    return tuple(cells)


def analyze_workbook(
    data: bytes,
    filename: str = "workbook.xlsx",
    *,
    refs_dir: str | Path | None = None,
    step_seconds: float | None = DEFAULT_STEP_SECONDS,
    targets: Sequence[str] | None = None,
    max_nodes: int | None = None,
    max_nodes_per_sheet: int | None = None,
    execution: ExecutionPolicy | None = None,
    verbose: bool = False,
    max_cells_per_sheet: int | None = None,
    max_chain_depth: int | None = None,
    max_dense_cells: int | None = None,
) -> dict[str, Any]:
    """The graph of a workbook held in memory: see :func:`linexcel.analyze`."""
    old = {
        "max_cells_per_sheet": max_cells_per_sheet,
        "max_chain_depth": max_chain_depth,
        "max_dense_cells": max_dense_cells,
    }
    validate_limits(max_nodes=max_nodes, max_nodes_per_sheet=max_nodes_per_sheet, **old)
    warn_limits(**old)
    policy = execution if execution is not None else ExecutionPolicy()
    options = ReportOptions(
        parse_targets(targets or ()),
        max_nodes,
        max_nodes_per_sheet,
        step_seconds,
        max_cells_per_sheet,
        policy.memory_retries or 0,
    )
    with tempfile.TemporaryDirectory(
        prefix="linexcel-analyze-", ignore_cleanup_errors=True
    ) as folder:
        # Under its own name: the index tells an add-in by it.
        path = Path(folder) / Path(filename).name
        path.write_bytes(data)
        request = Request(
            "analyze",
            str(path),
            refs_dir=None if refs_dir is None else str(refs_dir),
            data_dir=str(Path(folder) / "data"),
            seconds=DEFAULT_ANALYSIS_SECONDS
            if policy.seconds is None
            else policy.seconds,
            memory_mb=policy.memory_mb,
        )
        if policy.isolated:
            graph, error = analyze_file(request, options, verbose=verbose)
            if targets and error is not None and "max_cells_per_sheet=" in str(error):
                raise ValueError(str(error))
            if error is not None and error.retry is not None:
                # The copy read here is gone when someone runs it.
                again = replace(error.retry, workbook=filename, data_dir=None)
                graph["meta"]["execution"]["error"]["retry"] = list(again.argv())
            if error is not None and not graph["nodes"]:
                said = _nothing_left(filename, error, policy)
                warn_caller(said, RuntimeWarning)
        else:
            graph = _in_process(request, options)
    return {"graph": graph, "analysisId": uuid.uuid4().hex[:16]}


def analyze_file(
    request: Request, options: ReportOptions, *, verbose: bool = False
) -> tuple[dict[str, Any], QueryError | None]:
    """The graph of the workbook of a request, and what stopped it, if anything.

    Raises a ``QueryError`` when the request itself must change. Any other is
    in ``meta.execution`` of the graph too, which then holds what is known.
    """
    from linexcel.queries import check_limits

    started = time.monotonic()
    request = check_limits(request)
    files = FileIndexes(request)
    graph: dict[str, Any] | None = None
    error: QueryError | None = None
    index: Index | None = None
    attempts: list[dict[str, Any]] = []

    def say(text: str) -> None:
        if verbose:
            print(
                f"[linexcel] {time.monotonic() - started:.1f}s {text}", file=sys.stderr
            )

    try:
        say("index")
        with files.open_for_report() as index:
            say("report" if index.reused else "report (indexed)")
            question = _question(options, index, request)
            retries = options.memory_retries
            graph, error = _report(files, index, question, retries, attempts)
            if error is not None:
                pass  # It tells why the graph has no results.
            elif index.stopped:
                error = files.incomplete(index)
            elif _unfinished(graph):
                error = files.out_of_time("calculation", index.snapshot)
    except QueryError as stopped:
        if stopped.code in _REFUSED:
            raise
        error = stopped
    except KeyboardInterrupt:
        error = QueryError("analyze", Code.CANCELLED, "Interrupted.", "command")
    if graph is not None:
        spent = graph["meta"].get("phaseSeconds", {})
        say("done: " + ", ".join(f"{name} {spent[name]}s" for name in spent))
    if graph is None:
        graph = _empty(Path(request.workbook).name)
    if error is not None:
        graph["meta"]["warnings"].insert(0, str(error))
    graph["meta"]["execution"] = {
        "status": _status(error),
        "isolated": True,
        "budgetSeconds": files.seconds,
        "elapsedSeconds": round(time.monotonic() - started, 3),
        "memoryBudgetMiB": files.memory_mb,
        **files.evidence,
        "phaseSeconds": graph["meta"].pop("phaseSeconds", {}),
        "index": {"snapshot": index.snapshot, "reused": index.reused}
        if index
        else None,
        "error": error.to_dict()["error"] if error else None,
        "versions": runtime_versions(),
    }
    add_old_fields(graph["meta"], error, attempts)
    add_coverage(graph)
    return graph, error


def _question(options: ReportOptions, index: Index, request: Request) -> dict[str, Any]:
    """The options, with each target spelt as the workbook spells its sheet."""
    names = {s["name"].casefold(): s["name"] for s in index.store.meta["sheetDetails"]}
    targets = []
    if options.targets and index.store.meta.get("macroOnly"):
        raise QueryError(
            "analyze", Code.USAGE, "An add-in has no cells to target.", "request"
        )
    for rect in options.targets:
        sheet = names.get((rect.sheet or "").casefold())
        if sheet is None:
            raise QueryError(
                "analyze",
                Code.UNKNOWN_SHEET,
                f"No sheet is named {rect.sheet!r}.",
                "request",
                retry=request.instead("sheets"),
                snapshot=index.snapshot,
            )
        targets.append(Rect(sheet, rect.r1, rect.c1, rect.r2, rect.c2).to_a1())
    return {
        "targets": targets,
        "nodes": options.nodes,
        "nodesPerSheet": options.nodes_per_sheet,
        "stepSeconds": options.step_seconds,
        "cellsPerSheet": options.cells_per_sheet,
    }


def _report(
    files: FileIndexes,
    index: Index,
    question: dict[str, Any],
    retries: int,
    attempts: list[dict[str, Any]],
) -> tuple[dict[str, Any], QueryError | None]:
    """The graph; or a smaller one without results, and what was short of memory.

    Without the deprecated ``memory_retries``, the error is raised. With it,
    ``attempts`` gets how each graph ended.
    """
    try:
        return files.report(index, question), None
    except QueryError as error:
        if error.limit != "--memory-mb":
            raise
        nodes = DEFAULT_NODES if question["nodes"] is None else question["nodes"]
        attempts.append({"status": _status(error), "mode": "analysis"})
        for attempt in range(retries):
            smaller = {**question, "nodes": nodes // 4**attempt, "savedOnly": True}
            tried = {"mode": "source_only", "nodes": smaller["nodes"]}
            try:
                graph = files.report(index, smaller)
            except QueryError as again:
                attempts.append({"status": _status(again), **tried})
                if again.limit != "--memory-mb":
                    raise
            else:
                attempts.append({"status": "completed", **tried})
                return graph, error
        raise


def _in_process(request: Request, options: ReportOptions) -> dict[str, Any]:
    from linexcel.lazy_store import WorkbookIndex, build_index
    from linexcel.macros import valid_excel_header
    from linexcel.report_graph import run

    started = time.monotonic()
    path = Path(request.workbook)
    with path.open("rb") as source:
        if not valid_excel_header(source.read(8), path.name):
            raise ValueError(f"{path.name} is not an Excel workbook.")
    built = path.with_name("index.sqlite")
    build_index(path, built, Path(request.refs_dir) if request.refs_dir else None)
    with WorkbookIndex(built) as store:
        index = Index("", store, False, None)
        graph = run(store, _question(options, index, request))
    graph["meta"]["execution"] = {
        "status": "completed",
        "isolated": False,
        "budgetSeconds": None,
        "elapsedSeconds": round(time.monotonic() - started, 3),
        "phaseSeconds": graph["meta"].pop("phaseSeconds", {}),
        "error": None,
        "versions": runtime_versions(),
    }
    add_old_fields(graph["meta"], None, [])
    add_coverage(graph)
    return graph


def _unfinished(graph: dict[str, Any]) -> bool:
    omissions = graph["meta"]["analysisCoverage"]["omissions"]
    return any(
        found["phase"] == "results" and found["reason"] == "time_limit"
        for found in omissions
    )


def _nothing_left(filename: str, error: QueryError, policy: ExecutionPolicy) -> str:
    """Why a result has no nodes, and what to ask for, in the terms of Python.

    The policy advised keeps all that the caller had set: it is pasted as it is.
    """
    said = f"The analysis of {filename} stopped before it had anything to show, "
    said += "and its result has no nodes. "
    name = {"--seconds": "seconds", "--memory-mb": "memory_mb"}.get(error.limit or "")
    if name is None or error.value is None:
        return said + str(error)
    said += "Its time ran out" if name == "seconds" else "It needed more memory"
    said += f": ExecutionPolicy({name}={error.value:g}) allowed {error.value:g} "
    said += f"{error.unit}."
    if error.retry is None:
        return f"{said} This is the most it can have."
    more = getattr(error.retry, name)
    given = {field.name: getattr(policy, field.name) for field in fields(policy)}
    given[name] = more
    kept = ", ".join(
        f"{field.name}={given[field.name]!r}"
        for field in fields(policy)
        if given[field.name] != field.default
    )
    if more is None:
        said += f" To try again, leave {name} out of ExecutionPolicy"
        return said + (f": execution=ExecutionPolicy({kept})." if kept else ".")
    return f"{said} To try again, pass execution=ExecutionPolicy({kept})."


def _status(error: QueryError | None) -> str:
    if error is None:
        return "completed"
    if error.code is Code.CANCELLED:
        return "cancelled"
    if error.code is Code.BUSY:
        return "busy"
    return _STOPPED.get(error.limit or "", "crashed")


def _empty(filename: str) -> dict[str, Any]:
    """The graph of an analysis that was stopped before it had one."""
    return {
        "meta": {
            "filename": filename,
            "analyzedAt": datetime.datetime.now(datetime.UTC).isoformat(),
            "engine": "formualizer (Rust)",
            "warnings": [],
            "analysisCoverage": {
                "requested": "workbook",
                "extractedFormulaCells": None,
                "omissions": [{"phase": "workbook", "reason": "stopped"}],
                "dependencyCompleteness": "incomplete",
            },
            "stats": {
                "sheets": [],
                "totalFormulas": None,
                "totalNodes": 0,
                "totalEdges": 0,
                "groupedPatterns": 0,
                "vbaModules": 0,
                "vbaProcs": 0,
                "definedNames": 0,
                "tables": 0,
                "externalWorkbooks": 0,
                "externalWorkbooksRead": 0,
                "queries": 0,
                "queriesLoaded": 0,
            },
        },
        "sheets": [],
        "nodes": [],
        "edges": [],
    }


if not TYPE_CHECKING:  # A type checker still refuses the names that are gone.

    def __getattr__(name):
        from linexcel._removed import find

        return find(__name__, name)
