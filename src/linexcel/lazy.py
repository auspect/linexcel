"""Deterministic lazy workbook graph and exact, sparse target closure.

These entry points must be called in a resource-limited child process. Import
never initializes or evaluates the native formula engine. Unsupported dependencies fail
closed before any evaluation; no clipped ranges or cached formula substitutions.
"""

from __future__ import annotations

import datetime as dt
import hashlib
import math
import re
from collections import defaultdict, deque
from collections.abc import Callable, Iterable
from dataclasses import replace
from pathlib import Path
from typing import Any

from openpyxl.styles.numbers import is_date_format
from openpyxl.utils.datetime import to_excel

from linexcel.formula_scope import local_tokens
from linexcel.refs import (
    a1,
    parse_ref,
    parse_ref_detailed,
    quote_sheet,
    ref_to_r1c1,
    split_sheet_prefix,
)
from linexcel.structured_refs import formula_tokens, native_error
from linexcel.values import (
    ERROR_KIND_TEXT,
    EXCEL_ERRORS,
    _excel_error_text,
    _is_uncomputed,
    readings_agree,
    temporal_serials_agree,
)

_INPUT_ERROR_KINDS = {value: kind for kind, value in ERROR_KIND_TEXT.items()}

#: Cells per ``set_cells`` batch when streaming selected literal inputs into
#: formualizer 0.16+. ``set_cells`` scales linearly (0.11 µs/cell at 250k cells)
#: and accepts sparse ``(row, col, value)`` triples without covering gaps or
#: formula cells; bounding each batch keeps peak Python list memory small.
INPUT_BATCH_CELLS = 50_000

#: Functions that answer with the clock or with chance: another result each
#: time, which no saved value can agree with. ``OFFSET`` and ``INDIRECT``, which
#: Excel also calls volatile, always give the same one for the same workbook.
VOLATILE_FUNCTIONS = frozenset({"NOW", "TODAY", "RAND", "RANDBETWEEN", "RANDARRAY"})
_PATTERN_CELL = r"\$?[A-Za-z]{1,3}\$?[1-9][0-9]*"
_PATTERN_REFERENCE = re.compile(
    rf"(?:{_PATTERN_CELL}(?::{_PATTERN_CELL})?|"
    r"\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|\$?[1-9][0-9]*:\$?[1-9][0-9]*)"
)

_DYNAMIC = {
    "CELL",
    "INFO",
    "SHEET",
    "SHEETS",
    "FORMULATEXT",
    "RTD",
    "WEBSERVICE",
    "STOCKHISTORY",
}


_MAX_EXACT_F64_INT = 1 << 53


def _input_engine_value(node: dict) -> Any:
    """The engine value of a literal input: its saved value, serials for dates."""
    value = node.get("cached_comparison_value", node.get("value"))
    if node.get("sourceDataType") == "e":
        value = {"type": "Error", "kind": _INPUT_ERROR_KINDS[value]}
    elif (
        isinstance(value, int)
        and not isinstance(value, bool)
        and abs(value) > _MAX_EXACT_F64_INT
    ):
        # Excel stores every numeric cell as IEEE-754 double; formualizer 0.16+
        # rejects Python ints outside +-2^53 with ValueError.
        try:
            value = float(value)
        except OverflowError:
            value = {"type": "Error", "kind": "Num"}
    return value


def _load_inputs(
    engine, inputs, sheet_alias: dict, batch_cells: int = INPUT_BATCH_CELLS
):
    """Write selected literal inputs into the engine in sparse ``set_cells`` batches.

    ``inputs`` are ordered by sheet, row and column; each has at least its
    position, saved value and storage type (``selected_input_cells``). Blanks
    are skipped and only selected input coordinates are sent, so a batch never
    overwrites a formula cell or a cell outside the closure.
    """
    current: str | None = None
    batch: list[tuple[int, int, Any]] = []

    def flush() -> None:
        nonlocal batch
        if current is not None and batch:
            engine.set_cells(current, batch)
            batch = []

    for node in inputs:
        value = _input_engine_value(node)
        if value is None:
            continue
        sheet = sheet_alias.get(node["sheet"], node["sheet"])
        if sheet != current:
            flush()
            current = sheet
        batch.append((node["row"], node["column"], value))
        if len(batch) >= batch_cells:
            flush()
    flush()


def _refusals(node: dict) -> list[str]:
    """Why a node cannot be calculated from.

    A place in a workbook that was not supplied stays unresolved for a trace,
    but a calculation has the values that Excel kept of it.
    """
    return [] if node.get("linkCache") else node["diagnostics"]


def _load_kept(engine, nodes, store, node_ids, sheet_alias: dict) -> None:
    """Write what Excel kept of workbooks not supplied, each cell once."""
    places: dict[tuple[str, str], list[list[int]]] = {}
    for nid in node_ids:
        node = nodes[nid]
        if place := node.get("linkCache"):
            places.setdefault((node["sheet"], place), []).append(node["bounds"])
    for (sheet, place), areas in places.items():
        # The largest first: a running total lies within the one after it.
        areas.sort(key=lambda b: (b[0] - b[2] - 1) * (b[3] - b[1] + 1))
        loaded: list[list[int]] = []
        singles: set[tuple[int, int]] = set()
        for bounds in areas:
            r1, c1, r2, c2 = bounds
            if (r1, c1) in singles and (r1, c1) == (r2, c2):
                continue
            if any(
                a <= r1 and b <= c1 and r2 <= c and c2 <= d for a, b, c, d in loaded
            ):
                continue
            if (r1, c1) == (r2, c2):
                singles.add((r1, c1))
            else:
                loaded.append(bounds)
            cells = store.kept_cells(place, bounds)
            _load_inputs(engine, ({"sheet": sheet, **c} for c in cells), sheet_alias)


def _json(value: Any) -> Any:
    if isinstance(value, (dt.datetime, dt.date, dt.time)):
        return value.isoformat()
    if isinstance(value, float) and not math.isfinite(value):
        return str(value)
    if isinstance(value, (str, int, float, bool)) or value is None:
        return value
    return str(value)


def _engine_value(value: Any) -> Any:
    """Normalize real Excel results; never stringify a native limitation."""
    if _is_uncomputed(value):
        raise ValueError(f"Engine could not calculate this value: {value.get('kind')}")
    error = _excel_error_text(value)
    if error is not None:
        return error
    if isinstance(value, (list, tuple)):
        return [_engine_value(item) for item in value]
    if value is None or isinstance(value, (str, int, float, bool, dt.date, dt.time)):
        return _json(value)
    raise ValueError(f"Unsupported engine value representation: {type(value).__name__}")


def _id(sheet: str, coordinate: str) -> str:
    return f"{quote_sheet(sheet)}!{coordinate}"


def _may_read_ranges(node: dict) -> bool:
    """Cheap filter: only multi-cell, named or table dependencies can matter."""
    for dep in node.get("dependencies", []):
        if dep.startswith(("name:", "sheet-span:", "unresolved:")):
            return True
        if ":" in dep.rsplit("!", 1)[-1] or "#" in dep:
            return True
    return "[" in str(node.get("formula") or "")


def _refuse_implicit_intersection(result, concerned, observed, make_step):
    """Refuse instead of presenting a value Excel would not compute (F05).

    Ordinary formulas that read a multi-cell reference where Excel applies
    implicit intersection are evaluated by the engine with array semantics.
    Their engine value is kept only when it equals the saved cache; any other
    outcome (different, no cache, engine limitation) refuses the whole
    result, so neither the target nor a step shows an unverified value or a
    "different" verdict. Correcting the semantics awaits Excel confirmation.
    """
    uncertain = {
        nid: reference
        for nid, reference in concerned.items()
        if observed.get(nid) != "equal"
    }
    if not uncertain:
        return False
    for nid, reference in list(uncertain.items())[:20]:
        result["diagnostics"].append(
            f"{nid}: Ordinary formula reads {reference} where Excel applies "
            "implicit intersection; the engine evaluates it as an array. "
            "Calculation refused until this is confirmed against Excel."
        )
        result.setdefault("capabilityDiagnostics", []).append(
            {
                "nodeId": nid,
                "feature": "arrays_and_spills",
                "code": "implicit_intersection_unsupported",
                "reference": reference,
                "message": result["diagnostics"][-1],
            }
        )
    if len(uncertain) > 20:
        result["omittedDiagnostics"] = (
            result.get("omittedDiagnostics", 0) + len(uncertain) - 20
        )
    # No engine value or verdict survives the refusal, in any step.
    steps = [make_step(step["nodeId"]) for step in result["steps"]]
    for step in steps:
        if step["nodeId"] in uncertain:
            step["diagnostics"].append(
                f"Implicit intersection on {uncertain[step['nodeId']]}: not calculated."
            )
    result["steps"] = steps
    coverage = result["coverage"]
    coverage.update(
        status="not_evaluated",
        calculatedFormulaCells=0,
        calculatedArrayResultCells=0,
        unavailableFormulaCells=0,
        unsupportedFormulaCells=0,
        notEvaluatedFormulaCells=coverage["formulaCells"],
        implicitIntersectionCells=len(uncertain),
    )
    return True


#: What starts the id of a source that is not a cell or a range read here.
_BOUND_ELSEWHERE = ("name:", "external", "unresolved:", "sheet-span:")


def _pattern_signature(
    node: dict, nodes: dict[str, dict], tokens: list, local: set
) -> tuple[str, list, str | None]:
    """Engine-free R1C1 key; preserve names, literals and operator token types.

    ``tokens`` are those of the node's formula, and ``local`` the ones that LET
    or LAMBDA bind; neither is read when the node has diagnostics.
    """
    formula = node["formula"]
    if node.get("diagnostics"):
        return (
            formula,
            [],
            "Formula has unsupported or ambiguous structural diagnostics.",
        )
    try:
        identity = []
        readable = []
        for token in tokens:
            value = token.value
            tag = (token.type, token.subtype)
            if (
                token.type == "OPERAND"
                and token.subtype == "RANGE"
                and token not in local
            ):
                source = node.get("reference_bindings", {}).get(value)
                # The id of a cell or a range of this workbook says what it is.
                binding = (
                    nodes.get(source, {})
                    if source is None or source.startswith(_BOUND_ELSEWHERE)
                    else {}
                )
                if binding.get("kind") == "name":
                    # A name such as TVA or RC is not a column/cell reference.
                    # Include its resolved scope in the identity; never rewrite it.
                    tag = ("DEFINED_NAME", binding["id"])
                    value = binding["name"]
                else:
                    detail = parse_ref_detailed(value)
                    _, body = split_sheet_prefix(value)
                    if (
                        "[" in value
                        or detail is None
                        or not _PATTERN_REFERENCE.fullmatch(body)
                        or binding.get("kind") == "unresolved"
                    ):
                        return (
                            formula,
                            [],
                            f"Reference cannot be canonicalized safely: {value}",
                        )
                    converted = ref_to_r1c1(value, node["row"], node["column"])
                    if converted is None:
                        return (
                            formula,
                            [],
                            f"Reference cannot be canonicalized safely: {value}",
                        )
                    value = converted
                    tag = ("REFERENCE", "R1C1")
            # Do not fold string literals or remove whitespace: a space may be
            # Excel's intersection operator. This prefers false negatives to
            # grouping formulas whose syntax has different meaning.
            identity.append([*tag, value])
            readable.append(value)
        return "=" + "".join(readable), identity, None
    except (ValueError, IndexError) as exc:
        return formula, [], f"Formula cannot be canonicalized safely: {exc}"


def _member_ranges(members: list[dict]) -> list[str]:
    return [
        a1(r1, c1) if (r1, c1) == (r2, c2) else f"{a1(r1, c1)}:{a1(r2, c2)}"
        for r1, c1, r2, c2 in tiles((n["row"], n["column"]) for n in members)
    ]


def tiles(cells: Iterable[tuple[int, int]]) -> list[tuple[int, int, int, int]]:
    """Tile actual members with exact rectangles; never fill gaps in a group."""
    rows: dict[int, list[int]] = defaultdict(list)
    for row, column in cells:
        rows[row].append(column)
    rectangles = []
    active: dict[tuple[int, int], tuple[int, int]] = {}
    for row, columns in sorted(rows.items()):
        columns.sort()
        spans = []
        start = end = columns[0]
        for column in columns[1:]:
            if column == end + 1:
                end = column
            else:
                spans.append((start, end))
                start = end = column
        spans.append((start, end))
        next_active = {}
        for span in spans:
            previous = active.pop(span, None)
            if previous and previous[1] == row - 1:
                next_active[span] = (previous[0], row)
            else:
                if previous:
                    rectangles.append((previous[0], span[0], previous[1], span[1]))
                next_active[span] = (row, row)
        for span, (r1, r2) in active.items():
            rectangles.append((r1, span[0], r2, span[1]))
        active = next_active
    for span, (r1, r2) in active.items():
        rectangles.append((r1, span[0], r2, span[1]))
    return sorted(rectangles)


def build_structure(path: Path, refs_dir: Path | None = None) -> dict:
    """Explicit complete export for library callers, built from the disk index.

    The interactive server uses ``build_index`` and bounded pages instead.
    """
    from tempfile import TemporaryDirectory

    from linexcel.lazy_store import build_index, export_structure

    with TemporaryDirectory(prefix="linexcel-export-") as directory:
        index_path = Path(directory) / "index.sqlite"
        build_index(path, index_path, refs_dir)
        return export_structure(index_path)


def _absolute_name(node: dict) -> str | None:
    reference = node["formula"][1:]
    if "[" in reference or "#REF!" in reference:
        return None
    rect = parse_ref(reference, default_sheet=node.get("sheet"))
    if rect is None or rect.sheet is None:
        return None
    body = reference.rsplit("!", 1)[-1]
    absolute = r"(?:\$[A-Za-z]{1,3}\$[0-9]+|\$[A-Za-z]{1,3}|\$[0-9]+)"
    if not re.fullmatch(absolute + r"(?::" + absolute + r")?", body):
        return None
    return rect.to_a1()


def _name_literal(node: dict) -> tuple[str, Any, str] | None:
    """A defined scalar literal, never a formula or relative reference.

    Parentheses keep a signed number or error a single operand when substituted
    into a consuming formula. The source name/formula remains in the graph.
    """
    body = node["formula"][1:].strip()
    if re.fullmatch(r'"(?:[^"]|"")*"', body):
        return f"({body})", body[1:-1].replace('""', '"'), "scalar"
    if body.upper() in {"TRUE", "FALSE"}:
        return f"({body.upper()})", body.upper() == "TRUE", "scalar"
    if body in EXCEL_ERRORS:
        return f"({body})", body, "error"
    if re.fullmatch(r"[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?", body):
        value = float(body)
        if math.isfinite(value):
            return f"({body})", value, "scalar"
    return None


def _binding_expression(node: dict, aliases=None) -> str | None:
    sheet = (aliases or {}).get(node.get("sheet"), node.get("sheet"))
    if not sheet:
        return None
    if node.get("kind") == "range" or node.get("linkCache"):
        from linexcel.refs import Rect

        return Rect(sheet, *node["bounds"]).to_a1()
    if node.get("cell"):
        return _id(sheet, node["cell"])
    return None


def _name_expression(node: dict, nodes=None, active=(), aliases=None) -> str | None:
    reference = _absolute_name(node)
    if reference is not None:
        if nodes is not None:
            binding = node.get("reference_bindings", {}).get(node["formula"][1:])
            canonical = _binding_expression(nodes.get(binding, {}), aliases)
            if canonical is not None:
                return canonical
        return reference
    literal = _name_literal(node)
    if literal is not None:
        return literal[0]
    if nodes is None or node["id"] in active or len(active) >= 32:
        return None
    tokens = formula_tokens(node["formula"])
    local = local_tokens(tokens)
    size = 0
    for token in tokens:
        if token.type == "OPERAND" and token.subtype == "RANGE" and token not in local:
            dependency = nodes.get(
                node.get("reference_bindings", {}).get(token.value), {}
            )
            if dependency.get("kind") == "name":
                expression = _name_expression(
                    dependency, nodes, (*active, node["id"]), aliases
                )
            elif token.value in node.get("resolvedReferences", {}):
                expression = node["resolvedReferences"][token.value]
            else:
                linked = dependency.get("external") and not node.get("external")
                # ``[1]Data!$B$1`` is absolute when the place it ends with is.
                written = token.value.rpartition("!")[2] if linked else token.value
                expression = _absolute_name(
                    {
                        "formula": "=" + written,
                        "sheet": dependency["sheet"] if linked else node.get("sheet"),
                    }
                )
                if linked and expression is not None:
                    expression = _binding_expression(dependency, aliases)
                elif expression is not None or token.value in node.get(
                    "externalTableReferences", []
                ):
                    expression = _binding_expression(dependency, aliases) or expression
            if expression is None:
                return None
            token.value = expression
        size += len(token.value)
        if size > 8192:
            return None
    return "(" + "".join(map(native_error, tokens)) + ")"


def _cache_comparison(
    node: dict, raw: Any, normalized: Any, epoch: dt.datetime
) -> dict:
    comparison_value = (
        to_excel(raw, epoch)
        if isinstance(raw, (dt.datetime, dt.date, dt.time))
        else raw
        if isinstance(raw, float) and not math.isfinite(raw)
        else normalized
    )
    comparison = "unknown"
    if node.get("cache_status") == "saved":
        saved = node.get("cached_comparison_value", node.get("cached_value"))
        same_boolean_type = isinstance(saved, bool) == isinstance(
            comparison_value, bool
        )
        same_error_type = (node.get("cachedValueKind") == "error") == (
            _excel_error_text(raw) is not None
        )
        same_value = saved == comparison_value
        if (
            isinstance(saved, (int, float))
            and not isinstance(saved, bool)
            and isinstance(comparison_value, (int, float))
            and not isinstance(comparison_value, bool)
        ):
            # ISO date caches carry their type in OOXML even with General format.
            if (
                isinstance(raw, (dt.datetime, dt.date, dt.time))
                or node.get("sourceValueProvenance", {}).get("storageType") == "d"
                or is_date_format(node.get("numberFormat") or "General")
            ):
                same_value = temporal_serials_agree(comparison_value, saved)
            else:
                same_value = readings_agree(comparison_value, saved, None) == "same"
        comparison = (
            "equal"
            if same_boolean_type and same_error_type and same_value
            else "different"
        )
    # JSON represents non-finite numbers as text; compare their numeric value
    # first so a literal cache string cannot receive a false agreement verdict.
    return {
        "comparisonValue": _json(comparison_value)
        if isinstance(comparison_value, float)
        else comparison_value,
        "comparison": comparison,
    }


class _MissingFunctions:
    """The functions an engine lacks that a calculation called.

    formualizer 0.17.1 gives ``#NAME?`` for such a function, as Excel does for
    a misspelt one: nothing in the result tells them apart. It refuses to
    register a function it has, so a call to any other goes to a stand-in that
    remembers it. One in a branch that is not taken changes nothing.

    The stand-in has a name of its own: registered under the function's, it
    would also answer for a LAMBDA that another formula binds to that name.
    """

    def __init__(self, engine):
        self.engine = engine
        self.called: set[str] = set()
        #: The stand-in of each function met, or ``None`` when the engine has it.
        self.names: dict[str, str | None] = {
            function["name"]: None for function in engine.list_functions()
        }

    def watch(self, tokens, local) -> None:
        """Redirect the calls of a formula, before it enters the engine."""
        # A LAMBDA bound to a local name is called like a function.
        bound = {token.value.casefold() for token in local}
        for token in tokens:
            if token.type == "FUNC" and token.subtype == "OPEN":
                function = token.value[:-1]
                if function and function.casefold() not in bound:
                    token.value = (self._stand_in(function.upper()) or function) + "("

    def watch_expression(self, expression: str) -> str:
        """The same for what a defined name puts in the place of its name."""
        if "(" not in expression:
            return expression
        tokens = formula_tokens("=" + expression)
        self.watch(tokens, local_tokens(tokens))
        return "".join(token.value for token in tokens)

    def _stand_in(self, name: str) -> str | None:
        if name in self.names:
            return self.names[name]

        def absent(*_):
            self.called.add(name.removeprefix("_XLFN."))
            return {"type": "Error", "kind": "Name"}

        stand_in = f"LINEXCEL.MISSING.{len(self.names)}"
        try:
            self.engine.register_function(name, absent, min_args=0)
        except RuntimeError as exc:
            if "conflicts with a global function" not in str(exc):
                raise
            self.names[name] = None
        else:
            self.engine.unregister_function(name)
            self.engine.register_function(stand_in, absent, min_args=0)
            self.names[name] = stand_in
        return self.names[name]


def _open_engine(nodes, context: dict, iteration: dict | None = None):
    """``(engine, date epoch)``: an engine with the sheets of an index, empty."""
    import formualizer as fz
    from openpyxl.utils.datetime import CALENDAR_MAC_1904, CALENDAR_WINDOWS_1900

    from linexcel.engine import _register_legacy_normal_functions

    epoch = (
        CALENDAR_MAC_1904
        if nodes.meta["dateSystem"] == "1904"
        else CALENDAR_WINDOWS_1900
    )
    config = fz.EvaluationConfig()
    config.enable_parallel = False
    config.date_system = "1904" if epoch.year == 1904 else "1900"
    config.workbook_seed = context["seed"]
    if iteration:
        config.cycle_policy = "iterate"
        config.iterate_max_iterations = iteration["maxIterations"]
        config.iterate_max_change = iteration["maxChange"]
    engine = fz.Workbook(config=fz.WorkbookConfig(eval_config=config))
    engine.set_deterministic_clock(
        dt.datetime.fromisoformat(context["timestampUtc"]), context["timezone"]
    )
    engine.set_temporal_egress("serial")
    _register_legacy_normal_functions(engine, config.date_system)
    for sheet in nodes.meta["sheets"]:
        engine.add_sheet(sheet)
    return engine, epoch


def _add_tables(engine, nodes, node_ids) -> tuple[str, str] | None:
    """Declare the tables that formulas name; ``(code, why)`` when one cannot be."""
    import json

    parts = {part for nid in node_ids for part in nodes[nid].get("nativeTables", [])}
    for part in sorted(parts):
        records = nodes.db.execute(
            "SELECT data FROM table_definitions WHERE part=? LIMIT 2", (part,)
        ).fetchall()
        if len(records) != 1:
            return (
                "table_metadata_invalid",
                f"Table metadata is missing or ambiguous: {part}",
            )
        table = json.loads(records[0][0])
        try:
            engine.add_table(
                table["name"],
                table["sheet"],
                tuple(table["bounds"]),
                table["headers"],
                header_row=bool(table["headerRows"]),
                totals_row=bool(table["totalRows"]),
            )
        except (AttributeError, ValueError, RuntimeError) as exc:
            return (
                "table_engine_unavailable",
                f"Native table metadata rejected: {table['name']}: {exc}",
            )
    return None


def _add_external_sheets(engine, nodes, node_ids) -> dict[str, str]:
    """A sheet for each one of another workbook: ``{sheet in the index: name}``."""
    aliases: dict[str, str] = {}
    occupied = set(nodes.meta["sheets"])
    for nid in sorted(node_ids):
        node = nodes[nid]
        sheet = node.get("sheet")
        if node.get("external") and sheet and sheet not in aliases:
            name = "_linexcel_" + hashlib.sha256(sheet.encode()).hexdigest()[:16]
            while name in occupied:
                name += "_"
            occupied.add(name)
            engine.add_sheet(name)
            aliases[sheet] = name
    return aliases


def _native_formula(node, nodes, external_sheets, missing, formula=None):
    """``(formula the engine reads, its tokens)``, every reference resolved.

    ``formula`` is another one written with the references of the node's own.
    """
    sheet = external_sheets.get(node["sheet"], node["sheet"])
    tokens = formula_tokens(formula or node.get("evaluationFormula", node["formula"]))
    local = local_tokens(tokens)
    missing.watch(tokens, local)
    for token in tokens:
        if token.type != "OPERAND" or token.subtype != "RANGE" or token in local:
            continue
        named = nodes.get(node.get("reference_bindings", {}).get(token.value), {})
        if token.value in node.get("resolvedReferences", {}):
            token.value = node["resolvedReferences"][token.value]
        elif named.get("kind") == "name":
            replacement = _name_expression(named, nodes, aliases=external_sheets)
            assert replacement is not None
            token.value = missing.watch_expression(replacement)
        elif named.get("external"):
            replacement = _binding_expression(named, external_sheets)
            assert replacement is not None
            token.value = replacement
        elif named.get("sheet"):
            # Canonical source sheet spelling also fixes native
            # case-sensitive resolution of Excel references.
            rect = parse_ref(token.value, default_sheet=sheet)
            if rect is not None:
                token.value = replace(rect, sheet=named["sheet"]).to_a1()
    return "=" + "".join(map(native_error, tokens)), tokens


def _reads_visibility(tokens) -> bool:
    """Whether hidden rows can change the result: ``SUBTOTAL`` and ``AGGREGATE``."""
    return any(
        token.type == "FUNC"
        and token.subtype == "OPEN"
        and token.value[:-1].upper().removeprefix("_XLFN.") in {"SUBTOTAL", "AGGREGATE"}
        for token in tokens
    )


#: Differing cells a result carries, and cells where a difference starts.
_MAX_DIFFERENCES = 20


def _differences(
    node_id: str,
    cells: Iterable[str],
    observed: dict[str, str],
    dependencies: dict[str, list[str]],
    order: list[str],
    differing_step: Callable[[str], dict],
) -> dict[str, Any]:
    """The cells a calculation read that differ from their saved result.

    A difference *starts* at a cell when no other cell that differs can bring
    it one: a difference goes through ranges, names and cells with nothing to
    compare, and stops at a cell that gives its saved result. Cells that bring
    it to each other, in a cycle, start nothing. The ``origin`` of a cell says
    whether the difference starts there, where else it can come from, and how
    many cells without a comparison stand on the way.
    """
    state = dict.fromkeys(cells, "unknown") | observed
    differ = {nid for nid, found in state.items() if found == "different"}
    consumers: dict[str, list[str]] = defaultdict(list)
    for nid, deps in dependencies.items() if differ else ():
        for dep in deps:
            consumers[dep].append(nid)
    # Followed from the cells that differ, for a cycle has no order to be read in.
    # Two of them by cell are enough to tell one that is not the cell itself, so
    # that each link is followed three times at most.
    brought: dict[str, list[str]] = {}
    pending = [(nid, nid) for nid in differ]
    while pending:
        nid, source = pending.pop()
        for consumer in consumers.get(nid, ()):
            if state.get(consumer) == "equal":
                continue
            known = brought.setdefault(consumer, [])
            if len(known) < 2 and source not in known:
                known.append(source)
                pending.append((consumer, source))
    starts = {nid for nid in differ if brought.get(nid, [nid]) == [nid]}

    def first(found: set[str]) -> list[str]:
        return [nid for nid in order if nid in found][:_MAX_DIFFERENCES]

    def origin(nid: str) -> dict[str, Any]:
        uncompared, reached = 0, set()
        seen, pending = {nid}, [nid]
        while pending:
            for dep in dependencies.get(pending.pop(), ()):
                if dep in seen or state.get(dep) == "equal":
                    continue
                seen.add(dep)
                uncompared += state.get(dep) == "unknown"
                if dep in starts:
                    reached.add(dep)
                else:
                    pending.append(dep)
        return {
            "startsHere": nid in starts,
            "starts": first(reached),
            "startTotal": len(reached),
            "uncompared": uncompared,
        }

    others = [nid for nid in order if nid in differ and nid != node_id]
    return {
        "total": len(others),
        "cells": [
            differing_step(nid) | {"origin": origin(nid)}
            for nid in others[:_MAX_DIFFERENCES]
        ],
        "startTotal": len(starts),
        "starts": first(starts),
        "origin": origin(node_id),
    }


def evaluate_node(
    path: Path,
    node_id: str,
    refs_dir: Path | None = None,
    *,
    index_path: Path | None = None,
    max_closure_nodes: int = 20000,
    calculation_context: dict | None = None,
) -> dict:
    """Evaluate only the exact requested dependency closure in an isolated worker.

    A prebuilt server index avoids reopening or rescanning the workbook. The
    The explicit-node closure bound excludes literal range members, which stay
    on disk until streamed to the native engine. No truncated closure is ever
    calculated; presentation can be bounded independently of source coverage.
    """
    from tempfile import TemporaryDirectory

    from linexcel.lazy_store import WorkbookIndex, build_index

    if index_path is None:
        with TemporaryDirectory(prefix="linexcel-evaluate-") as directory:
            temporary = Path(directory) / "index.sqlite"
            build_index(path, temporary, refs_dir)
            return evaluate_node(
                path,
                node_id,
                refs_dir,
                index_path=temporary,
                max_closure_nodes=max_closure_nodes,
                calculation_context=calculation_context,
            )
    with WorkbookIndex(index_path) as nodes:
        return _evaluate_index(nodes, node_id, max_closure_nodes, calculation_context)


def _evaluate_index(
    nodes,
    node_id: str,
    max_closure_nodes: int,
    calculation_context=None,
    *,
    readings: dict[str, Any] | None = None,
) -> dict:
    """``evaluate_node`` on an open index.

    ``readings`` receives the ``lazy_batch.Reading`` of every cell the
    calculation went through, whatever the steps presented.
    """
    from itertools import islice

    if node_id not in nodes:
        raise ValueError(f"Unknown node: {node_id}")
    target = nodes[node_id]
    result: dict[str, Any] = {
        "node_id": node_id,
        "nodeId": node_id,
        "patternId": target.get("patternId"),
        "status": "unsupported",
        "value": None,
        "cachedValue": target.get("cached_value"),
        "cached_value": target.get("cached_value"),
        "comparison": "unknown",
        "provenance": None,
        "steps": [],
        "diagnostics": [],
    }
    if target["kind"] not in {"cell", "input", "array_result"}:
        result["diagnostics"] = ["Select a single cell for recalculation."]
        return result
    closure: set[str] = set()
    #: The places read in workbooks not supplied, with their file.
    kept: dict[str, str] = {}
    nodes.prepare_input_selection()
    pending = [node_id]
    reachable_deps: dict[str, list[str]] = {}
    while pending:
        nid = pending.pop()
        if nid in closure:
            continue
        if len(closure) >= max_closure_nodes:
            result["diagnostics"] = [
                f"Exact dependency closure exceeds the {max_closure_nodes:,}-node "
                "calculation budget. No partial calculation was performed."
            ]
            result["dependency_count"] = len(closure)
            result["coverage"] = {"status": "not_evaluated", "closureComplete": False}
            return result
        closure.add(nid)
        node = nodes[nid]
        result["diagnostics"].extend(f"{nid}: {message}" for message in _refusals(node))
        if node.get("linkCache"):
            kept[nid] = node["sourceFile"]
        for diagnostic in node.get("capabilityDiagnostics", []):
            result.setdefault("capabilityDiagnostics", []).append(
                {"nodeId": nid, **diagnostic}
            )
        reachable_deps[nid] = list(node["dependencies"])
        if node["kind"] == "range":
            nodes.select_range_inputs(node["sheet"], node["bounds"])
            members = list(
                islice(
                    nodes.range_members(
                        node["sheet"], node["bounds"], kind="calculated"
                    ),
                    max_closure_nodes + 1,
                )
            )
            if len(members) > max_closure_nodes:
                result["diagnostics"] = [
                    f"Range {nid} exceeds the {max_closure_nodes:,}-formula "
                    "calculation "
                    "budget. No partial calculation was performed."
                ]
                result["coverage"] = {
                    "status": "not_evaluated",
                    "closureComplete": False,
                }
                return result
            pending.extend(members)
            reachable_deps[nid].extend(members)
        elif node["kind"] == "input":
            nodes.select_input(nid)
        elif node["kind"] == "name":
            if _name_expression(node, nodes) is None:
                result["diagnostics"].append(
                    f"{nid}: Only absolute reference, scalar literal or bounded "
                    "static computed defined names support recalculation; relative "
                    "references require an established definition anchor."
                )
        pending.extend(node["dependencies"])
    result["volatile"] = any(nodes[nid].get("volatile", False) for nid in closure)
    input_count = nodes.selected_input_count()
    formula_ids = [nid for nid in sorted(closure) if nodes[nid]["kind"] == "cell"]
    array_result_ids = [
        nid for nid in sorted(closure) if nodes[nid]["kind"] == "array_result"
    ]
    structural_count = sum(
        nodes[nid]["kind"] not in {"cell", "input"} for nid in closure
    )
    total_nodes = len(formula_ids) + structural_count + input_count
    result["dependency_count"] = total_nodes
    # Source inputs stay in the disk set even for million-cell ranges. Check
    # every selected input before starting an engine; an unreadable value must
    # never silently become a blank or let a partial calculation proceed. Only
    # inputs stored as nodes can carry a diagnostic: a grid cell has none.
    for node in nodes.selected_stored_inputs():
        if node["id"] in closure:
            continue
        for message in node.get("diagnostics", []):
            if len(result["diagnostics"]) < 100:
                result["diagnostics"].append(f"{node['id']}: {message}")
            else:
                result["omittedDiagnostics"] = result.get("omittedDiagnostics", 0) + 1
    # Topological removal detects cycles through compact ranges too. Iteration
    # requires explicit source settings and measured native convergence.
    indegrees = {nid: 0 for nid in closure}
    for deps in reachable_deps.values():
        for dep in deps:
            indegrees[dep] += 1
    ready = [nid for nid, degree in indegrees.items() if degree == 0]
    visited = 0
    topological = []
    while ready:
        nid = ready.pop()
        visited += 1
        topological.append(nid)
        for dep in reachable_deps[nid]:
            indegrees[dep] -= 1
            if indegrees[dep] == 0:
                ready.append(dep)
    cyclic = visited != len(closure)
    iteration = nodes.meta.get("calculationSettings", {})
    if cyclic:
        if any(nodes[nid].get("arrayBounds") for nid in closure):
            result["diagnostics"].append(
                "Cyclic declared array regions require additional iteration semantics."
            )
        if not iteration.get("valid") or not iteration.get("enabled"):
            result["diagnostics"].append(
                "Circular dependencies require valid workbook iteration settings."
            )
        elif any(
            nodes[nid].get("external")
            and nodes[nid].get("formula")
            and nodes[nid].get("sourceCalculationSettings") != iteration
            for nid in closure
        ):
            result["diagnostics"].append(
                "Circular external dependencies use different iteration settings."
            )

    # Breadth-first order from the target gives direct (hop-1) sources first,
    # keeping them inside the 200-step presentation cap even on deep closures.
    hop_distance: dict[str, int] = {node_id: 0}
    bfs_order: list[str] = [node_id]
    bfs_queue: deque[str] = deque([node_id])
    while bfs_queue:
        current = bfs_queue.popleft()
        next_hop = hop_distance[current] + 1
        for dep in reachable_deps.get(current, ()):
            if dep in closure and dep not in hop_distance:
                hop_distance[dep] = next_hop
                bfs_order.append(dep)
                bfs_queue.append(dep)
    for nid in sorted(closure):
        if nid not in hop_distance:
            bfs_order.append(nid)

    def make_step(nid):
        node = nodes[nid]
        dependencies = reachable_deps.get(nid, [])
        omitted = 0
        if node["kind"] == "range":
            members = list(
                islice(nodes.range_members(node["sheet"], node["bounds"]), 201)
            )
            dependencies = members[:200]
            if len(members) > 200:
                count = nodes.count_cells(node["sheet"], node["bounds"])
                omitted = count - len(dependencies)
        step = {
            "node_id": nid,
            "nodeId": nid,
            "label": node.get("label", nid),
            "formula": node.get("formula"),
            "cachedValue": node.get("cachedValue"),
            "cachedValueKind": node.get("cachedValueKind", "scalar"),
            "valueSource": node.get("valueSource", "unknown"),
            "numberFormat": node.get("numberFormat"),
            "dependencies": dependencies,
            "kind": node["kind"],
            "comparison": "unknown",
            "evaluationStatus": (
                "not_evaluated"
                if node["kind"] in {"cell", "array_result"}
                else "input"
                if node["kind"] == "input"
                else "structural"
            ),
            "diagnostics": list(node.get("diagnostics", [])),
        }
        if nid in hop_distance:
            step["hop"] = hop_distance[nid]
        for key in (
            "sourceFormula",
            "canonicalFormula",
            "formulaProvenance",
            "sourceValueProvenance",
        ):
            if key in node:
                step[key] = node[key]
        if node.get("formula"):
            step["decompositionFormulaBasis"] = "canonicalFormula"
        if omitted:
            step["dependenciesOmitted"] = omitted
        return step

    # A bounded presentation is independent from exact calculation coverage.
    # Always include the target and its direct dependencies first.
    step_ids = bfs_order[:200]
    seen_steps = set(step_ids)
    for nid in nodes.selected_input_sample(200):
        if len(step_ids) >= 200:
            break
        if nid not in seen_steps:
            seen_steps.add(nid)
            step_ids.append(nid)
    steps: list[dict[str, Any]] = [make_step(nid) for nid in step_ids]
    result["steps"] = steps
    result["stepTotal"] = total_nodes
    result["omittedSteps"] = total_nodes - len(steps)
    result["coverage"] = {
        "status": "not_evaluated",
        "totalNodes": total_nodes,
        "formulaCells": len(formula_ids),
        "arrayResultCells": len(array_result_ids),
        "calculatedArrayResultCells": 0,
        "calculatedFormulaCells": 0,
        "unavailableFormulaCells": 0,
        "unsupportedFormulaCells": 0,
        "notEvaluatedFormulaCells": len(formula_ids),
        "inputCells": input_count,
        "structuralNodes": structural_count,
        "closureComplete": True,
    }
    result["step_semantics"] = (
        "Static dependency closure, including the target and sparse range members. "
        "Formula values are read from engine memory after one target evaluation, "
        "without evaluating steps again or substituting saved formula caches. "
        "The engine may calculate formulas from unselected IF branches; this is "
        "not an execution trace or proof that every value was used by the target. "
        "Inputs are source values; ranges and names are structural. A missing "
        "engine value is unavailable, not zero or the saved cache."
        " Large closures show at most 200 steps and 200 members per range; "
        "omittedSteps/dependenciesOmitted describe presentation omissions only. "
        "Every selected literal input is streamed to the engine."
    )
    if result["diagnostics"]:
        return result

    if target["kind"] == "input":
        # Literal inputs already are deterministic source values. Reading one
        # needs neither a formula engine nor conversion of an error to text.
        value = target.get("value")
        result.update(
            status="completed",
            value=value,
            valueKind=target.get("cachedValueKind", "scalar"),
            comparison="equal",
            provenance="input_read",
        )
        result["coverage"]["status"] = "complete"
        return result

    # Native parser and engine deliberately imported only after closure checks.
    from linexcel.engine import is_too_deep
    from linexcel.implicit_intersection import implicit_intersection_reference

    for nid in closure:
        formula = nodes[nid].get("formula")
        if formula and is_too_deep(formula):
            result["diagnostics"].append(
                f"{nid}: Formula exceeds the native engine's safe complexity limit."
            )
    if result["diagnostics"]:
        return result

    from linexcel.calculation_context import evaluation_context

    context = evaluation_context(calculation_context)
    result["evaluationContext"] = context
    engine, epoch = _open_engine(nodes, context, iteration if cyclic else None)
    if rejected := _add_tables(engine, nodes, closure):
        code, message = rejected
        result["diagnostics"].append(message)
        result.setdefault("capabilityDiagnostics", []).append(
            {"code": code, "feature": "structured_tables", "message": message}
        )
        return result
    registered_visibility_functions = set()
    visibility_nonresults = set()
    external_sheets = _add_external_sheets(engine, nodes, closure)
    concerned: dict[str, str] = {}
    missing = _MissingFunctions(engine)
    for nid in sorted(closure):
        node = nodes[nid]
        if node["kind"] != "cell":
            continue
        sheet = external_sheets.get(node["sheet"], node["sheet"])
        row, column = node["row"], node["column"]
        if node.get("formula"):
            evaluation_formula, tokens = _native_formula(
                node, nodes, external_sheets, missing
            )
            from linexcel.visibility import (
                register_visibility_functions,
                rewrite_visibility_formula,
            )

            if not node.get("arrayBounds") and _may_read_ranges(node):
                # Classified on the expression the engine receives, with
                # names and table references already resolved.
                reference = implicit_intersection_reference(evaluation_formula)
                if reference is not None:
                    concerned[nid] = reference
            if _reads_visibility(tokens):

                def visibility_reference(reference, current_sheet):
                    import json

                    rectangle = parse_ref(reference, default_sheet=current_sheet)
                    if rectangle is None or rectangle.ncells > max_closure_nodes:
                        raise ValueError(
                            "Visibility reference is unresolved or exceeds "
                            "the calculation budget."
                        )
                    source_sheet = next(
                        (
                            source
                            for source, alias in external_sheets.items()
                            if alias == rectangle.sheet
                        ),
                        rectangle.sheet,
                    )
                    details = next(
                        (
                            item
                            for item in nodes.meta["sheetDetails"]
                            if item["name"] == source_sheet
                        ),
                        {},
                    )
                    bounds = [rectangle.r1, rectangle.c1, rectangle.r2, rectangle.c2]
                    filtered = details.get("activeFilters", False)
                    for record in nodes.db.execute(
                        "SELECT data FROM table_definitions WHERE sheet=? "
                        "AND r1<=? AND r2>=? AND c1<=? AND c2>=?",
                        (
                            source_sheet,
                            rectangle.r2,
                            rectangle.r1,
                            rectangle.c2,
                            rectangle.c1,
                        ),
                    ):
                        filtered |= json.loads(record[0]).get("activeFilters", False)
                    return {
                        "expression": rectangle.to_a1(),
                        "bounds": bounds,
                        "cells": [
                            nodes[member]
                            for member in nodes.range_members(source_sheet, bounds)
                        ],
                        "hiddenRows": details.get("hiddenRows", []),
                        "activeFilters": filtered,
                        "visibilityKnown": details.get("status") == "complete",
                    }

                try:
                    visibility_plan = rewrite_visibility_formula(
                        evaluation_formula, sheet, visibility_reference
                    )
                    register_visibility_functions(
                        engine,
                        visibility_plan,
                        registered_visibility_functions,
                        visibility_nonresults,
                    )
                    evaluation_formula = visibility_plan.formula
                    result.setdefault("visibilityEvidence", []).append(
                        {"nodeId": nid, "references": visibility_plan.evidence}
                    )
                except ValueError as exc:
                    result["diagnostics"].append(f"{nid}: {exc}")
                    result.setdefault("capabilityDiagnostics", []).append(
                        {
                            "nodeId": nid,
                            "feature": "visibility_aggregates",
                            "code": "visibility_unresolved",
                            "message": str(exc),
                        }
                    )
                    return result
            engine.set_formula(sheet, row, column, evaluation_formula)
    _load_inputs(engine, nodes.selected_input_cells(), external_sheets)
    if kept:
        _load_kept(engine, nodes, nodes, sorted(closure), external_sheets)
    array_anchors = [
        nodes[nid] for nid in reversed(topological) if nodes[nid].get("arrayBounds")
    ]
    target_address = (
        external_sheets.get(target["sheet"], target["sheet"]),
        target["row"],
        target["column"],
    )
    if array_anchors:
        batch = list(
            dict.fromkeys(
                [
                    *(
                        (
                            external_sheets.get(node["sheet"], node["sheet"]),
                            node["row"],
                            node["column"],
                        )
                        for node in array_anchors
                    ),
                    target_address,
                ]
            )
        )
        values = dict(zip(batch, engine.evaluate_cells(batch), strict=True))
        value = values[target_address]
    else:
        value = engine.evaluate_cell(*target_address)
    for function in sorted(missing.called):
        message = (
            f"The calculation engine has no function {function}: the #NAME? it "
            "gives is not Excel's result."
        )
        result["diagnostics"].append(message)
        result.setdefault("capabilityDiagnostics", []).append(
            {
                "nodeId": node_id,
                "feature": "functions",
                "code": "function_unavailable",
                "message": message,
            }
        )
    if missing.called:
        return result
    if array_anchors:
        spill_evidence = []
        for anchor in array_anchors:
            address = _id(anchor["sheet"], anchor["cell"])
            trace_obj = engine.trace([address])
            root_spill = trace_obj.roots[0].cell.spill if trace_obj.roots else None
            observed = root_spill.to_dict() if root_spill is not None else {}
            extent = parse_ref(observed.get("extent") or "")
            expected = anchor["arrayBounds"]
            spill_evidence.append(
                {"anchor": anchor["id"], "sourceBounds": expected, "observed": observed}
            )
            if (
                extent is None
                and expected[:2] != expected[2:]
                or extent is not None
                and [extent.r1, extent.c1, extent.r2, extent.c2] != expected
            ):
                result["diagnostics"].append(
                    "Array result extent differs from its declared source region: "
                    f"{anchor['id']}. No cached array values were substituted."
                )
        result["arrayEvidence"] = spill_evidence
        if result["diagnostics"]:
            return result
    if cyclic:
        telemetry = engine.last_cycle_telemetry()
        result["iteration"] = {
            **iteration,
            "iteratedComponents": telemetry.iterated_sccs,
            "convergedComponents": telemetry.converged_sccs,
            "cappedComponents": telemetry.capped_sccs,
            "maxPasses": telemetry.max_passes_single_scc,
            "maxDelta": _json(telemetry.max_abs_delta_at_stop),
            "initialValues": (
                "native engine initialization; saved caches not substituted"
            ),
        }
        if (
            telemetry.capped_sccs
            or telemetry.nan_converged
            or telemetry.converged_sccs != telemetry.iterated_sccs
        ):
            result["diagnostics"].append(
                "Iterative calculation did not establish convergence."
            )
            return result
    # get_value reads the current engine cache; it does not open another
    # evaluation request. In particular, never call evaluate_cell per step:
    # that would recalculate volatile functions and break snapshot coherence.
    presented = {step["nodeId"]: step for step in steps}
    observed: dict[str, str] = {}
    # Of the cells that differ only: a step of every cell would weigh too much.
    differing: dict[str, dict] = {}
    for nid in [*formula_ids, *array_result_ids]:
        step = presented.get(nid)
        if step is None:
            step = make_step(nid)
        node = nodes[step["nodeId"]]
        is_formula = node["kind"] == "cell"
        if is_formula:
            result["coverage"]["notEvaluatedFormulaCells"] -= 1
        try:
            raw = (
                value
                if step["nodeId"] == node_id
                else engine.get_value(
                    external_sheets.get(node["sheet"], node["sheet"]),
                    node["row"],
                    node["column"],
                )
            )
        except (ValueError, RuntimeError) as exc:
            step["evaluationStatus"] = "unavailable"
            step["diagnostics"].append(
                "Could not read this operation's engine value: "
                f"{type(exc).__name__}: {exc}"
            )
            if is_formula:
                result["coverage"]["unavailableFormulaCells"] += 1
            continue
        if raw is None and step["nodeId"] != node_id:
            step["evaluationStatus"] = "unavailable"
            step["diagnostics"].append(
                "The engine did not expose a value after this target evaluation. "
                "A blank result cannot be distinguished from an uncomputed cell."
            )
            if is_formula:
                result["coverage"]["unavailableFormulaCells"] += 1
            continue
        try:
            calculated = _engine_value(raw)
        except ValueError as exc:
            step["evaluationStatus"] = "unsupported"
            step["diagnostics"].append(str(exc))
            if is_formula:
                result["coverage"]["unsupportedFormulaCells"] += 1
            continue
        reading = {
            "evaluationStatus": "calculated",
            "calculatedValue": calculated,
            "calculatedValueKind": (
                "error"
                if _excel_error_text(raw) is not None
                else "array"
                if isinstance(calculated, list)
                else "scalar"
            ),
            "calculatedProvenance": "targeted_recalculation",
            **_cache_comparison(node, raw, calculated, epoch),
        }
        step.update(reading)
        observed[nid] = reading["comparison"]
        if reading["comparison"] == "different":
            differing[nid] = reading
        if readings is not None:
            from linexcel.lazy_batch import Reading

            readings[nid] = Reading(
                raw,
                calculated,
                reading["calculatedValueKind"],
                reading["comparison"],
            )
        if is_formula:
            result["coverage"]["calculatedFormulaCells"] += 1
        else:
            result["coverage"]["calculatedArrayResultCells"] += 1
    if _refuse_implicit_intersection(result, concerned, observed, make_step):
        return result
    result["coverage"]["status"] = (
        "complete"
        if result["coverage"]["calculatedFormulaCells"]
        == result["coverage"]["formulaCells"]
        and result["coverage"]["calculatedArrayResultCells"]
        == result["coverage"]["arrayResultCells"]
        else "partial"
    )
    if result["coverage"]["unsupportedFormulaCells"] or visibility_nonresults:
        result["coverage"]["status"] = "partial"
        result["coverage"]["engineLimitationObserved"] = True
        result["diagnostics"].append(
            "A dependency or aggregate reported an engine limitation rather "
            "than an Excel value. A fallback or aggregate cannot establish "
            "a valid target result."
        )
        return result
    try:
        normalized = _engine_value(value)
    except ValueError as exc:
        result["diagnostics"].append(str(exc))
        return result
    result.update(
        status="completed", value=normalized, provenance="targeted_recalculation"
    )
    if kept:
        # Workbooks not supplied: the result rests on what Excel kept of them.
        result["linkCache"] = sorted(set(kept.values()))
    result.update(_cache_comparison(target, value, normalized, epoch))
    result["valueKind"] = (
        "error"
        if _excel_error_text(value) is not None
        else "array"
        if isinstance(normalized, list)
        else "scalar"
    )

    def rests_on(nid: str) -> dict[str, Any]:
        """The same ``linkCache`` for a cell that the calculation read."""
        books, seen, pending = set(), {nid}, [nid] if kept else []
        while pending:
            for dep in reachable_deps[pending.pop()]:
                if dep not in seen:
                    seen.add(dep)
                    pending.append(dep)
                    if dep in kept:
                        books.add(kept[dep])
        return {"linkCache": sorted(books)} if books else {}

    if readings is None and not result["volatile"]:
        result["differences"] = _differences(
            node_id,
            [*formula_ids, *array_result_ids],
            observed,
            reachable_deps,
            bfs_order,
            lambda nid: make_step(nid) | differing[nid] | rests_on(nid),
        )
    return result
