"""Thin compatibility facade around formualizer >=0.17.0.

Formualizer 0.17.0 implements Excel's typed operators (&, =, <>, <, >, <=, >=),
SUMPRODUCT, DATE/DAY/MONTH/YEAR (1900/1904 + phantom day 60), formula-defined
names and sheet-qualified names natively in Rust. This module keeps only:

- ``set_temporal_egress("serial")`` so date arithmetic yields Excel serials;
- sheet-scoped defined-name qualification when evaluating sub-expressions in
  the separate ``__lineage_scratch__`` sheet;
- ``CompatibleWorkbook``, preserving original formulas whenever a source-level
  adapter (tables, 3D spans, visibility, externals) rewrites a formula for
  evaluation.
"""

from __future__ import annotations

import io
import zipfile
from collections.abc import Callable
from xml.etree import ElementTree as ET

import formualizer as fz

from linexcel.refs import Rect, quote_sheet, split_sheet_prefix


class NameBindings(dict):
    """Defined names from ``xl/workbook.xml`` with ordered source sheet names."""

    def __init__(self, sheet_names=()):
        super().__init__()
        self.sheet_names = {name.casefold(): name for name in sheet_names}
        self.sheet_scoped: dict[str, set[str]] = {}


def register_excel_functions(workbook) -> None:
    """Configure workbook-local Excel egress before any formula evaluation."""
    # Excel formulas produce serial numbers, even when a native intermediate
    # retains a temporal tag (DATE(...)-serial can otherwise look like a date).
    workbook.set_temporal_egress("serial")


def read_name_bindings(data: bytes) -> NameBindings:
    """Read workbook sheet names and defined-name expressions from OOXML."""
    with zipfile.ZipFile(io.BytesIO(data)) as archive:
        root = ET.fromstring(archive.read("xl/workbook.xml"))
    sheets = [sheet.attrib["name"] for sheet in root.findall("{*}sheets/{*}sheet")]
    result = NameBindings(sheets)
    for name in root.findall("{*}definedNames/{*}definedName"):
        label, expression = name.get("name"), name.text
        if not label or not expression:
            continue
        scope = None
        if name.get("localSheetId") is not None:
            try:
                scope = sheets[int(name.attrib["localSheetId"])]
            except (ValueError, IndexError):
                continue
            result.sheet_scoped.setdefault(scope.casefold(), set()).add(label.upper())
        result[(scope, label.upper())] = expression
    return result


def qualify_sheet_scoped_names(
    formula: str, sheet: str, names: NameBindings | None
) -> str:
    """Qualify bare sheet-scoped defined names for evaluation on scratch sheet.

    When evaluating a sub-expression of ``sheet`` inside ``__lineage_scratch__``,
    a bare name resolves against workbook scope unless qualified with
    ``sheet!name``. Lexical ``LET``/``LAMBDA`` bindings stay unqualified.
    """
    if names is None or not names.sheet_scoped:
        return formula
    scoped = names.sheet_scoped.get(sheet.casefold())
    if not scoped:
        return formula
    from linexcel.engine import is_too_deep

    expression = formula if formula.startswith("=") else "=" + formula
    upper_expr = expression.upper()
    if not any(label in upper_expr for label in scoped):
        return formula
    if is_too_deep(expression):
        return formula
    try:
        root = fz.parse(expression)
    except Exception:
        return formula
    canonical_sheet = names.sheet_names.get(sheet.casefold(), sheet)
    prefix = f"{quote_sheet(canonical_sheet)}!"
    changed = False

    def render(node, bound=frozenset()):
        nonlocal changed
        kind = node.node_type()
        children = node.children()
        if kind == "Reference":
            reference = node.get_reference_string()
            qualified, bare = split_sheet_prefix(reference)
            if (
                qualified is None
                and bare.upper() in scoped
                and bare.upper() not in bound
            ):
                changed = True
                return f"{prefix}{bare}"
            return node.to_formula().removeprefix("=")
        if kind == "BinaryOp":
            left, right = (render(c, bound) for c in children)
            return f"({left}{node.get_operator()}{right})"
        if kind == "Function":
            name = node.get_function_name()
            local = name.upper().removeprefix("_XLFN.")
            if local in {"LET", "LAMBDA"}:
                parts = []
                current = set(bound)
                for i, child in enumerate(children):
                    declaration = i < len(children) - 1 and (
                        local == "LAMBDA" or i % 2 == 0
                    )
                    if declaration:
                        parts.append(child.to_formula().removeprefix("="))
                        if local == "LAMBDA":
                            current.add(parts[-1].upper())
                    else:
                        parts.append(render(child, frozenset(current)))
                        if local == "LET" and i < len(children) - 1:
                            current.add(parts[-2].upper())
                return f"{name}({','.join(parts)})"
            qualified, bare = split_sheet_prefix(name)
            if (
                qualified is None
                and bare.upper() in scoped
                and bare.upper() not in bound
            ):
                changed = True
                name = f"{prefix}{bare}"
            args = ",".join(render(c, bound) for c in children)
            return f"{name}({args})"
        if kind == "Call":
            callee = render(children[0], bound)
            args = ",".join(render(c, bound) for c in children[1:])
            return f"{callee}({args})"
        if kind == "UnaryOp":
            body = render(children[0], bound)
            operator = node.get_operator()
            return (
                f"({body}){operator}"
                if operator in {"%", "#"}
                else f"{operator}({body})"
            )
        return node.to_formula().removeprefix("=")

    try:
        rendered = render(root)
    except (ValueError, RuntimeError, RecursionError):
        return formula
    return "=" + rendered if changed else formula


class CompatibleWorkbook:
    """Native evaluation with original formulas retained for lineage readers."""

    array_regions: dict[tuple[str, int, int], Rect]
    declared_arrays: dict[str, list[Rect]]
    source_limitations: dict[tuple[str, int, int], str]
    visibility_nonresults: set[str]
    visibility_cells: dict[tuple[str, int, int], set[str]]
    source_formula_adapter: Callable[[str, str], str] | None

    def __init__(self, native, names: NameBindings | None = None):
        self.native = native
        self.names = names if names is not None else NameBindings()
        self.originals: dict[tuple[str, int, int], str] = {}

    def __getattr__(self, name):
        return getattr(self.native, name)

    def sheet(self, name):
        return _CompatibleSheet(self, name)

    def qualify_formula(self, formula, source_sheet):
        rewritten = qualify_sheet_scoped_names(formula, source_sheet, self.names)
        adapter = self.__dict__.get("source_formula_adapter")
        return adapter(rewritten, source_sheet) if adapter is not None else rewritten

    def set_formula(self, sheet, row, col, formula):
        adapter = self.__dict__.get("source_formula_adapter")
        rewritten = adapter(formula, sheet) if adapter is not None else formula
        self.native.set_formula(sheet, row, col, rewritten)
        if rewritten != formula:
            self.originals[(sheet, row, col)] = formula
        else:
            self.originals.pop((sheet, row, col), None)

    def get_formula(self, sheet, row, col):
        return self.originals.get((sheet, row, col)) or self.native.get_formula(
            sheet, row, col
        )

    def set_value(self, sheet, row, col, value):
        self.native.set_value(sheet, row, col, value)
        self.originals.pop((sheet, row, col), None)


class _CompatibleSheet:
    def __init__(self, workbook, name):
        self.workbook = workbook
        self.name = name
        self.native = workbook.native.sheet(name)

    def __getattr__(self, name):
        return getattr(self.native, name)

    def set_formula(self, row, col, formula):
        return self.workbook.set_formula(self.name, row, col, formula)

    def set_value(self, row, col, value):
        return self.workbook.set_value(self.name, row, col, value)

    def get_formulas(self, rectangle):
        rows = self.native.get_formulas(rectangle)
        for r, row in enumerate(rows, rectangle.start_row):
            for c, formula in enumerate(row, rectangle.start_col):
                row[c - rectangle.start_col] = self.workbook.originals.get(
                    (self.name, r, c), formula
                )
        return rows
