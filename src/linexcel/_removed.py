"""Public names of linexcel 1.23 that the analysis no longer uses, kept until 2.0.

A removed module still imports, and a removed name is still found, each with a
``DeprecationWarning`` that says what to use instead. The name then does what it
did, or the closest thing. Where nothing can stand in for it, it can be imported
but raises ``NotImplementedError``, with the same advice, when it is called.

Nothing in linexcel uses this file: deleting it, the modules of ``_MODULES`` and
the ``__getattr__`` of those of ``_INSTEAD`` is all that 2.0 has to do.
"""

from __future__ import annotations

import datetime
import io
import re
import tempfile
import zipfile
from collections.abc import Callable
from functools import cache
from importlib import import_module
from pathlib import Path
from typing import Any

# Nothing of linexcel is imported up here: ``from module import name`` asks
# ``__getattr__`` for ``__path__``, while linexcel itself is being imported.
_CELLS = "read the values of result.nodes, or run linexcel cell"
_CALC = "run linexcel calc, or read the values of result.nodes"
_GRAPH = "use linexcel.analyze() and read result.graph"
_LIMITS = "use max_nodes_per_sheet, or ExecutionPolicy for the time and the memory"

#: The modules that are gone, and what replaces them.
_MODULES = {
    "excel_compat": _CALC,
    "graph": _GRAPH,
    "loader": _CELLS,
    "progress": "use linexcel.analyze(verbose=True), or linexcel analyze -v",
    "recovery": _CELLS,
    "resolver": _CALC,
    "sweep": _GRAPH,
    "tables": _GRAPH,
}

#: What replaces the names that each module lost, unless ``_PRECISELY`` says.
_INSTEAD = {
    **_MODULES,
    "analyzer": _LIMITS,
    "cell_labels": "read cellLabels in result.nodes",
    "decompose": "read steps in result.nodes",
    "engine": _CALC,
    "execution": "use linexcel.analyze(execution=ExecutionPolicy(...))",
    "external": "use linexcel.analyze(refs_dir=...), or linexcel links",
    "formula_source": "read formulaProvenance in result.nodes",
    "limits": "use linexcel.limits.validate_limits",
    "macros": "use linexcel.analyze(), or linexcel.read_macros()",
    "refs": "run linexcel trace, which follows each cell of a copied formula",
    "report_table": "write it in your own code",
    "rewrite": "use linexcel.rewrite.canonical_r1c1 to compare formulas",
    "structure": "run linexcel inspect",
    "structured_refs": "run linexcel trace",
    "visibility": _CALC,
}
_PRECISELY = {
    "loader.MAX_CELLS_PER_SHEET": _LIMITS,
    "loader.MAX_DENSE_CELLS": _LIMITS,
    "loader.STRAY_CORNER_ADVICE": "run linexcel inspect",
    "loader.declared_cells": "run linexcel inspect",
    "resolver.DEFAULT_STEP_SECONDS": "use linexcel.analyzer.DEFAULT_STEP_SECONDS",
    "resolver.MAX_CHAIN_DEPTH": _LIMITS,
    "resolver.VOLATILE_FUNCTIONS": "use linexcel.lazy.VOLATILE_FUNCTIONS",
    "structure.MAX_NODES_PER_SHEET": "use linexcel.report_graph.MAX_NODES_PER_SHEET",
    "structure.Structure": _GRAPH,
    "structure.count_formulas": "read totalFormulas in result.stats",
    "structure.estimate_seconds": "nothing does, for the duration is unknown",
    "structure.read_structure": _GRAPH,
}

#: Names that are still defined elsewhere.
_ELSEWHERE = {
    "resolver.DEFAULT_STEP_SECONDS": "linexcel.analyzer",
    "resolver.VOLATILE_FUNCTIONS": "linexcel.lazy",
    "structure.MAX_NODES_PER_SHEET": "linexcel.report_graph",
    "analyzer.MAX_NODES_PER_SHEET": "linexcel.report_graph",
}

#: Limits and constants, as they were.
_CONSTANTS: dict[str, dict[str, Any]] = {
    "analyzer": {
        "CHAIN_LAYERS_WARNING": 25,
        "MAX_CELLS_PER_SHEET": 64_000_000,
        "MAX_CHAIN_DEPTH": 24,
        "MAX_DENSE_CELLS": 20_000_000,
        "MAX_SCRATCH_EVALS": 4_000,
    },
    "decompose": {
        "GUARD_FUNCTIONS": {"IFERROR", "IFNA"},
        "SCRATCH_SENTINEL": "__linexcel_no_value__",
        "SCRATCH_SHEET": "__lineage_scratch__",
    },
    "engine": {
        "CHAIN_LAYERS_WARNING": 25,
        "PARALLEL_EVALUATION": True,
        "SCAN_CHUNK_CELLS": 1_000_000,
        "SCAN_CHUNK_ROWS": 20_000,
        "TRACE_MAX_DEPTH": 100_000,
        "TRACE_MAX_LINKS": 4_000_000,
        "TRACE_MAX_NODES": 2_000_000,
        "TRACE_MAX_WORK": 20_000_000,
        "TRACE_RANGE_MEMBERS": 100_000,
    },
    "execution": {"DIAGNOSTIC_BYTES": 16_384},
    "external": {"MAX_EXTERNAL_CELLS": 200_000},
    "graph": {
        "MAX_QUERY_CODE_CHARS": 6_000,
        "MAX_VALUE_SAMPLE": 5,
        "MAX_VBA_CODE_CHARS": 6_000,
        "SMALL_RANGE_CELLS": 20_000,
    },
    "loader": {
        "MAX_CELLS_PER_SHEET": 64_000_000,
        "MAX_DENSE_CELLS": 20_000_000,
        "STRAY_CORNER_ADVICE": "Select the rows below and the columns to the right "
        "of your data, delete them, then save — the used range shrinks back and the "
        "analysis takes the fast path again.",
    },
    "recovery": {
        "MAX_TEXT": 32_767,
        "NS": "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}",
    },
    "report_table": {"Translate": Callable[[str, str], str]},
    "resolver": {
        "MAX_CHAIN_DEPTH": 24,
        "MAX_CHAIN_RANGE_CELLS": 4_096,
        "MAX_SCRATCH_EVALS": 4_000,
        "MAX_UNCOMPUTED_LISTED": 10,
        "MAX_VALUE_WARNINGS": 25,
    },
    "structured_refs": {"MAX_ROW_RUNS": 8},
}

#: Names that work, defined below.
_WORKING = {
    "execution": ("run_isolated",),
    "external": ("read_workbook_values", "resolve_books"),
    "limits": ("limit_or_default",),
    "loader": ("CachedValues", "declared_cells", "load_cached_values"),
    "macros": ("analyze_macro_addin",),
    "refs": ("stretch_ref",),
    "report_table": ("count",),
    "rewrite": ("qualify_sheet",),
    "structure": ("count_formulas", "estimate_seconds", "sheet_bytes"),
}

#: Parts of the old engine and of its graph: nothing can stand in for them.
_GONE = {
    "cell_labels": ("enrich_graph_labels",),
    "engine": ("EngineSession", "boot_engine"),
    "excel_compat": (
        "CompatibleWorkbook",
        "NameBindings",
        "qualify_sheet_scoped_names",
        "read_name_bindings",
        "register_excel_functions",
    ),
    "formula_source": ("enrich_graph_sources",),
    "graph": ("GraphBuilder",),
    "progress": ("Phase", "Reporter"),
    "recovery": ("source_inventory",),
    "resolver": ("prepare_external_formulas",),
    "structure": ("Structure", "read_structure"),
    "structured_refs": ("batch_table_resolver", "member_rectangles"),
    "sweep": ("FormulaGroup", "SweepResult", "sweep_sheets"),
    "visibility": ("batch_visibility_resolver",),
}


def removed_names(module: str) -> list[str]:
    """The public names a module lost, given without ``linexcel.``."""
    elsewhere = [key.split(".")[1] for key in _ELSEWHERE if key.split(".")[0] == module]
    return sorted(
        {
            *_CONSTANTS.get(module, ()),
            *_WORKING.get(module, ()),
            *_GONE.get(module, ()),
            *elsewhere,
        }
    )


def find(module: str, name: str) -> Any:
    """``__getattr__`` of a module: a name it lost, or an ``AttributeError``."""
    short = module.removeprefix("linexcel.")
    if name not in removed_names(short):
        raise AttributeError(f"module {module!r} has no attribute {name!r}")
    from linexcel._deprecated import warn

    key = f"{short}.{name}"
    instead = _PRECISELY.get(key, _INSTEAD[short])
    if name in _GONE.get(short, ()):
        warn(f"{module}.{name}", f"it no longer works, {instead}")
        return _gone(f"{module}.{name}", instead)
    warn(f"{module}.{name}", instead)
    if key in _ELSEWHERE:
        return getattr(import_module(_ELSEWHERE[key]), name)
    if name in _CONSTANTS.get(short, ()):
        return _CONSTANTS[short][name]
    return globals()[name]


def open_module(module: str) -> tuple[list[str], Callable[[str], Any]]:
    """``__all__`` and ``__getattr__`` of a module that is gone."""
    from linexcel._deprecated import warn

    short = module.removeprefix("linexcel.")
    warn(f"The module {module}", _MODULES[short])
    return removed_names(short), lambda name: find(module, name)


@cache
def _gone(name: str, instead: str) -> type:
    """What a name gives once nothing does its work: calling it says so.

    It is a class, so that an annotation or an ``isinstance`` still reads it.
    """

    def refuse(cls, *args: Any, **kwargs: Any) -> Any:
        raise NotImplementedError(
            f"{name} no longer works since linexcel 1.24: {instead}."
        )

    return type(name.rpartition(".")[2], (), {"__new__": refuse, "__doc__": instead})


# loader ---------------------------------------------------------------------

_Cell = tuple[str, int, int]


class CachedValues:
    """The values a workbook keeps of its cells, by ``(sheet, row, column)``."""

    def __init__(
        self,
        values: dict[_Cell, Any],
        date_cells: set[_Cell],
        epoch_1904: bool,
        truncated_sheets: set[str] | None = None,
        error_cells: set[_Cell] | None = None,
        duration_cells: set[_Cell] | None = None,
    ):
        self._values = values
        self._date_cells = date_cells
        self._duration_cells = duration_cells or set()
        self.epoch_1904 = epoch_1904
        self.truncated_sheets = truncated_sheets or set()
        self.error_cells = error_cells

    def get(self, sheet: str, row: int, col: int) -> Any:
        return self._values.get((sheet, row, col))

    def is_date(self, sheet: str, row: int, col: int) -> bool:
        return (sheet, row, col) in self._date_cells

    def is_temporal(self, sheet: str, row: int, col: int) -> bool:
        """A date or a duration."""
        key = (sheet, row, col)
        return key in self._date_cells or key in self._duration_cells

    def is_error(self, sheet: str | None, row: int, col: int) -> bool | None:
        """An Excel error, not a text such as ``#N/A``; ``None`` when unknown."""
        if self.error_cells is None or sheet is None:
            return None
        return (sheet, row, col) in self.error_cells

    def __len__(self) -> int:
        return len(self._values)


def declared_cells(data: bytes) -> int:
    """The largest rectangle that a sheet declares, in cells; 0 if none does."""
    from linexcel.structure import declared_workbook

    with tempfile.TemporaryDirectory(prefix="linexcel-inspect-") as folder:
        path = Path(folder) / "workbook.xlsx"
        path.write_bytes(data)
        try:
            sheets = declared_workbook(path)["sheets"]
        except ValueError:
            return 0
    # From A1 to the last cell, as it was.
    from linexcel.refs import parse_ref

    ends = [parse_ref(s["declared"]["range"]) for s in sheets if s["declared"]]
    return max((rect.r2 * rect.c2 for rect in ends if rect), default=0)


def load_cached_values(
    data: bytes,
    warnings: list[str] | None = None,
    reporter: Any = None,
    *,
    max_cells_per_sheet: int | None = None,
    max_dense_cells: int | None = None,
) -> CachedValues:
    """The saved values of a workbook, read with openpyxl.

    ``reporter`` and ``max_dense_cells`` no longer do anything: one reader takes
    workbooks of any size. ``max_cells_per_sheet`` keeps the first cells of each
    sheet, row by row.
    """
    from openpyxl import load_workbook
    from openpyxl.styles.numbers import is_date_format, is_timedelta_format

    from linexcel.limits import validate_limits

    validate_limits(
        max_cells_per_sheet=max_cells_per_sheet, max_dense_cells=max_dense_cells
    )
    most = _CONSTANTS["loader"]["MAX_CELLS_PER_SHEET"]
    if max_cells_per_sheet is not None:
        most = max_cells_per_sheet

    @cache
    def kind(number_format: str) -> str | None:
        if is_timedelta_format(re.sub(r'"[^"]*"|\\.', "", number_format)):
            return "duration"
        return "date" if is_date_format(number_format) else None

    values: dict[_Cell, Any] = {}
    found: dict[str | None, set[_Cell]] = {"date": set(), "duration": set()}
    errors: set[_Cell] = set()
    truncated: set[str] = set()
    book = load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    try:
        epoch_1904 = getattr(book.epoch, "year", 1899) == 1904
        for sheet in book.worksheets:
            left = most
            for row in sheet.iter_rows():
                if len(row) > left:
                    truncated.add(sheet.title)
                for cell in row[:left]:
                    # A gap in a row has no coordinates.
                    if getattr(cell, "row", None) is None:
                        continue
                    key = (sheet.title, cell.row, cell.column)
                    number_format = cell.number_format
                    if number_format and kind(number_format):
                        found[kind(number_format)].add(key)
                    if cell.value is not None:
                        # A whole number was a float, as Excel has no other.
                        whole = type(cell.value) is int
                        values[key] = float(cell.value) if whole else cell.value
                        if cell.data_type == "e":
                            errors.add(key)
                left -= len(row)
                if left < 0:
                    break
    finally:
        book.close()
    if warnings is not None:
        warnings += [
            f"Cached values on sheet '{sheet}' were limited to the first {most:,} "
            "cells in row-major order; omitted values are unavailable"
            for sheet in sorted(truncated)
        ]
    return CachedValues(
        values, found["date"], epoch_1904, truncated, errors, found["duration"]
    )


# external -------------------------------------------------------------------


def read_workbook_values(
    path: Path, *, max_dense_cells: int | None = None
) -> dict[_Cell, Any]:
    """Every saved value of a workbook, by ``(sheet, row, column)``.

    A sheet of more than ``MAX_EXTERNAL_CELLS`` cells is refused, as is one
    that declares more than ``max_dense_cells``.
    """
    from linexcel.values import SpreadsheetError

    most = _CONSTANTS["external"]["MAX_EXTERNAL_CELLS"]
    path = Path(path)
    data = path.read_bytes()
    dense = limit_or_default("max_dense_cells", max_dense_cells, 20_000_000)
    if (declared := declared_cells(data)) > dense:
        raise ValueError(
            f"it declares a used range of {declared:,} cells, more than can be read; "
            "open it, delete the empty rows below and columns right of the data, "
            "and save"
        )
    if path.suffix.lower() == ".xlsb":
        return _binary_values(path, most)
    cached = load_cached_values(data, max_cells_per_sheet=most)
    if cached.truncated_sheets:
        raise ValueError(_too_large(min(cached.truncated_sheets), most))
    return {
        key: SpreadsheetError(value) if cached.is_error(*key) else value
        for key, value in cached._values.items()
    }


def _too_large(sheet: str, most: int) -> str:
    return (
        f"sheet {sheet!r} exceeds the external read ceiling of {most:,} cells; "
        "partial external values were not used"
    )


def _binary_values(path: Path, most: int) -> dict[_Cell, Any]:
    """The values of an ``.xlsb``, which openpyxl does not read."""
    from python_calamine import CalamineWorkbook

    values: dict[_Cell, Any] = {}
    book = CalamineWorkbook.from_path(str(path))
    for name in book.sheet_names:
        rows = book.get_sheet_by_name(name).to_python(skip_empty_area=False)
        if sum(map(len, rows)) > most:
            raise ValueError(_too_large(name, most))
        for r, row in enumerate(rows, 1):
            for c, value in enumerate(row, 1):
                if value is None or value == "":
                    continue
                if type(value) is datetime.date:
                    value = datetime.datetime(value.year, value.month, value.day)
                values[name, r, c] = value
    return values


def resolve_books(
    books: dict[str, Any],
    folder: Path,
    warnings: list[str],
    *,
    max_dense_cells: int | None = None,
) -> None:
    """Read each declared workbook that the folder holds."""
    from linexcel.external import find_workbooks

    available = find_workbooks(folder)
    for entry in books.values():
        path = available.get(entry.name.lower())
        if path is None:
            warnings.append(
                f"External workbook '{entry.name}' is not in the reference "
                "folder; its cells keep the value cached in the file, if any"
            )
            continue
        try:
            entry.values = read_workbook_values(path, max_dense_cells=max_dense_cells)
            entry.path = path
        except Exception as exc:
            warnings.append(
                f"External workbook '{entry.name}' could not be read: {exc}"
            )


# The other modules ----------------------------------------------------------


def run_isolated(data: bytes, kwargs: dict[str, Any], policy: Any) -> dict[str, Any]:
    from linexcel.analyzer import analyze_workbook

    return {"engine": None, **analyze_workbook(data, execution=policy, **kwargs)}


def analyze_macro_addin(
    data: bytes, filename: str, *, refs_dir: Any = None, targets: Any = None
) -> dict[str, Any]:
    from linexcel.analyzer import analyze_workbook

    if targets:
        raise ValueError("Cell targets are unavailable for a macro-only add-in report")
    return {"engine": None, **analyze_workbook(data, filename, refs_dir=refs_dir)}


def limit_or_default(name: str, value: int | None, default: int) -> int:
    from linexcel.limits import validate_limits

    validate_limits(**{name: value})
    return default if value is None else value


def count(number: int, one: str, many: str) -> str:
    return f"{number} {one if number == 1 else many}"


def stretch_ref(
    detail: Any,
    rep_row: int,
    rep_col: int,
    rows_span: tuple[int, int],
    cols_span: tuple[int, int],
) -> Any:
    """What a whole group of copied formulas reads through one reference.

    ``detail`` is the reference of the cell at ``rep_row``, ``rep_col``, and the
    spans are the first and last rows and columns of the group. A bound with a
    ``$`` stays where it is.
    """
    from linexcel.refs import MAX_COL, MAX_ROW, Rect

    rect = detail.rect

    def ends(
        first: int, last: int, fixed: tuple[bool, bool], moves: list[int], most: int
    ) -> tuple[int, int]:
        reached = [first + (0 if fixed[0] else move) for move in moves]
        reached += [last + (0 if fixed[1] else move) for move in moves]
        return max(1, min(reached)), min(most, max(reached))

    r1, r2 = ends(
        rect.r1,
        rect.r2,
        (detail.row1_abs, detail.row2_abs),
        [row - rep_row for row in rows_span],
        MAX_ROW,
    )
    c1, c2 = ends(
        rect.c1,
        rect.c2,
        (detail.col1_abs, detail.col2_abs),
        [col - rep_col for col in cols_span],
        MAX_COL,
    )
    return Rect(rect.sheet, r1, c1, r2, c2)


def qualify_sheet(formula: str, sheet: str) -> str:
    """The formula with ``sheet`` before each reference that names none."""
    from linexcel.refs import parse_ref, quote_sheet, split_sheet_prefix
    from linexcel.rewrite import _is_range_operand, _tokens

    try:
        tokens = _tokens(formula)
    except Exception:
        return formula
    out: list[str] = []
    for token in tokens:
        text = token.value
        if _is_range_operand(token) and split_sheet_prefix(text)[0] is None:
            if parse_ref(text) is not None:
                text = f"{quote_sheet(sheet)}!{text}"
        out.append(text)
    return "=" + "".join(out)


def _sheet_parts(archive: zipfile.ZipFile) -> list[zipfile.ZipInfo]:
    return [
        entry
        for entry in archive.infolist()
        if re.fullmatch(r"xl/worksheets/sheet\d+\.xml", entry.filename)
    ]


def sheet_bytes(data: bytes) -> int:
    """What the sheets weigh once unpacked; 0 when the package cannot be read."""
    try:
        with zipfile.ZipFile(io.BytesIO(data)) as archive:
            return sum(entry.file_size for entry in _sheet_parts(archive))
    except Exception:
        return 0


def count_formulas(data: bytes) -> int:
    """How many cells hold a formula; 0 when the package cannot be read."""
    try:
        with zipfile.ZipFile(io.BytesIO(data)) as archive:
            return sum(
                archive.read(entry).count(b"<f") for entry in _sheet_parts(archive)
            )
    except Exception:
        return 0


def estimate_seconds(data: bytes) -> None:
    """Always ``None``: the size of a workbook does not tell the duration."""
