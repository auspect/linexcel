"""Boot the formualizer engine, and make it survive a broken reference.

Extracted mechanically from analyzer.py: instantiate the engine from the
workbook bytes, run the whole-workbook evaluation, and, when that fails
because one formula names something the engine cannot resolve, quarantine
the offending cells and retry, so the rest of the file keeps its computed
values.
"""

from __future__ import annotations

import io
import math
import posixpath
import re
import threading
import zipfile
from array import array
from bisect import bisect_left, bisect_right
from collections import deque
from collections.abc import Callable
from dataclasses import dataclass, field
from typing import Any
from xml.etree import ElementTree
from xml.sax.saxutils import unescape

import formualizer as fz

from linexcel.decompose import SCRATCH_SHEET
from linexcel.excel_compat import (
    CompatibleWorkbook,
    read_name_bindings,
    register_excel_functions,
)
from linexcel.limits import limit_or_default
from linexcel.loader import MAX_CELLS_PER_SHEET, _detect_epoch_1904
from linexcel.progress import Reporter
from linexcel.refs import a1, col_to_num, parse_ref, quote_sheet, split_sheet_prefix

# Guards to stay responsive on large workbooks.
SCAN_CHUNK_ROWS = 20_000
#: Ceiling on one ``get_formulas`` call, in cells. The engine hands back a
#: dense grid of Python strings, so a 16,384-column sheet read 20,000 rows at
#: a time would materialize 327 million of them in one go.
SCAN_CHUNK_CELLS = 1_000_000

#: A bracketed group: an external workbook (``[Budget.xlsx]Sheet1!A1``) or a
#: structured table reference (``SalesTable[Revenue]``). Neither resolves to a
#: cell the engine holds.
_BRACKETED_RE = re.compile(r"\[[^\]]*\]")
#: A 3-D sheet span, such as ``'First:Last'!A1`` or ``First:Last!A1``. The engine reads
#: the span as one sheet name and reports it missing.
_SPAN_RE = re.compile(
    r"'(?:[^']|'')*:(?:[^']|'')*'!|(?<![\w$)])[^\W\d][\w.]*:[^\W\d][\w.]*!"
)
#: Error guards. A formula using one may well have a defined value despite a
#: reference that cannot be resolved, so it is never isolated.
_GUARD_RE = re.compile(r"\b(?:IFERROR|IFNA|ISERROR|ISERR|ISNA)\s*\(", re.IGNORECASE)
#: Visibility-sensitive functions handled by the bounded visibility adapter.
_VISIBILITY_FN_RE = re.compile(r"\b(?:SUBTOTAL|AGGREGATE)\s*\(", re.IGNORECASE)
#: A sheet qualifier, quoted or bare. The lookbehind keeps ``#REF!`` out of the
#: bare form: that is an error literal, not a sheet called REF.
_SHEET_QUALIFIER_RE = re.compile(r"'((?:[^']|'')+)'!|(?<![#\w.$])([A-Za-z_][\w.]*)!")

#: A cell element and its body. ``<c>`` never nests another ``<c>``, so the
#: lazy ``.*?</c>`` is safe; self-closing ``<c/>`` elements carry no formula.
_CELL_RE = re.compile(
    rb'<(?:\w+:)?c\b[^>]*\br="([A-Z]{1,3})(\d+)"[^>]*(?<!/)>(.*?)</(?:\w+:)?c>', re.S
)
#: The ``<f>`` inside a cell body: either ``<f …/>`` (a shared-formula slave)
#: or ``<f …>text</f>``.
_F_RE = re.compile(rb"<(?:\w+:)?f\b([^>]*?)(?:/>|>(.*?)</(?:\w+:)?f>)", re.S)
#: The shared-formula index, ``si="3"``.
_SI_RE = re.compile(rb'\bsi="(\d+)"')
_NATIVE_FORMULA_LIMIT_RE = re.compile(
    r"(?:AST height limit exceeded|Formula nesting too deep|"
    r"(?:Formula )?(?:AST )?node limit exceeded|Formula token limit exceeded|"
    r"Formula source byte limit exceeded) \(max (\d+)\)"
)
_XML_ENTITIES = {"&quot;": '"', "&apos;": "'"}

#: Deepest formula parse tree ``evaluate_all`` is trusted with. The evaluator
#: walks the tree recursively, and past roughly 1,000 nested operations that
#: walk overflows the stack and *aborts the process*, a hard exit no
#: try/except sees (upstream: https://github.com/PSU3D0/formualizer/issues/411).
#: Formulas deeper than this are quarantined before evaluation. Newer parser
#: releases can impose a lower AST-height limit; those parser errors are also
#: detected and quarantined without imposing that lower cap on parser versions
#: that still accept deeper trees. Configurable via ``boot_engine``.
MAX_AST_DEPTH = 900
#: A formula this short cannot exceed Formualizer 0.11's smallest parser
#: budget (72 nested frames); its node, token, byte and AST-height budgets are
#: larger. Longer formulas are checked natively and quarantined only when a
#: parser complexity error confirms rejection.
FORMUALIZER_PARSER_SAFE_LENGTH = 64

#: Whether the engine evaluates independent branches of the dependency graph
#: in parallel. This is formualizer's own default since 0.9; it is stated
#: explicitly so the choice is documented and so a workbook that misbehaves
#: under parallel evaluation has an off switch, ``boot_engine(parallel=False)``,
#: instead of a patched engine. Prototype timings live in
#: ``scripts/perf_probe.py``.
PARALLEL_EVALUATION = True

#: Budgets for the upstream trace behind targeted evaluation; the dependent
#: walk (``_walk_dependents``) keeps to its node, link and work budgets too.
#: The engine's defaults (depth 6, 512 nodes) are an interactive-explorer
#: budget, not an analysis one: a running-total column is a chain exactly as
#: deep as it is long. A trace that still hits one of these reports it through
#: its truncation flag, and the warning names the analysis as partial.
TRACE_MAX_DEPTH = 100_000
TRACE_MAX_NODES = 2_000_000
TRACE_MAX_LINKS = 4_000_000
TRACE_MAX_WORK = 20_000_000
TRACE_RANGE_MEMBERS = 100_000

#: From how many linked calculation steps a workbook counts as chain-heavy.
#: An indicator of risk, not a duration estimate: what long chains do to the
#: step-by-step decomposition is the warning's business, not the stopwatch's.
CHAIN_LAYERS_WARNING = 25


@dataclass
class EngineSession:
    engine: Any
    engine_sheets: set[str]
    engine_alive: bool
    quarantined: dict[tuple[str, int, int], str]
    scratch_ready: bool
    #: Cells of the upstream subgraph, set only by a targeted boot; ``None``
    #: means the whole workbook was evaluated, as before.
    reachable: set[tuple[str, int, int]] | None = None
    unavailable: set[tuple[str, int, int]] = field(default_factory=set)
    trace_incomplete: bool = False


def _open_workbook(data: bytes, parallel: bool):
    """Instantiate the engine with the configured evaluation options."""
    array_regions, all_array_regions = _read_array_regions(data)
    eval_config = fz.EvaluationConfig()
    eval_config.enable_parallel = parallel
    # The importer uses this option while converting formatted numeric cells
    # into dates; setting it after loading cannot undo a 1,462-day shift.
    eval_config.date_system = "1904" if _detect_epoch_1904(data) else "1900"
    iterate, count, delta = _iteration_options(data)
    if iterate:
        eval_config.cycle_policy = "iterate"
        eval_config.iterate_max_iterations = count
        eval_config.iterate_max_change = delta
    else:
        eval_config.cycle_policy = "error"
    workbook = fz.Workbook.from_bytes(
        data, config=fz.WorkbookConfig(eval_config=eval_config)
    )
    register_excel_functions(workbook)
    _register_legacy_normal_functions(workbook, eval_config.date_system)
    compatible = CompatibleWorkbook(workbook, read_name_bindings(data))
    compatible.array_regions = array_regions
    compatible.declared_arrays = {
        sheet: [area for area in regions if area.ncells > 1]
        for sheet, regions in all_array_regions.items()
    }
    compatible.source_limitations = {}
    compatible.visibility_nonresults = set()
    compatible.visibility_cells = {}
    from linexcel.structured_refs import batch_table_resolver

    resolve_table, table_names = batch_table_resolver(data)
    registered_visibility = set()
    visibility_resolver = None
    for sheet, row, col, source_formula in _iter_formulas_xml(data):
        folded = source_formula.casefold()
        if (
            "[" not in source_formula
            and "formulatext" not in folded
            and _SPAN_RE.search(source_formula) is None
            and _VISIBILITY_FN_RE.search(source_formula) is None
            and not any(name in folded for name in table_names)
        ):
            continue
        # Shared slaves must use the importer's translated formula, not their
        # master's unshifted package text.
        formula = workbook.get_formula(sheet, row, col)
        if formula:
            rewritten = formula if formula.startswith("=") else "=" + formula
            try:
                rewritten = _rewrite_source_references(
                    rewritten, sheet, row, col, resolve_table, table_names
                )
                rewritten = _expand_3d_aggregates(rewritten, workbook.sheet_names)
                if _VISIBILITY_FN_RE.search(rewritten):
                    from linexcel.visibility import (
                        batch_visibility_resolver,
                        register_visibility_functions,
                        rewrite_visibility_formula,
                    )

                    if visibility_resolver is None:
                        visibility_resolver = batch_visibility_resolver(
                            data, compatible
                        )
                    plan = rewrite_visibility_formula(
                        rewritten, sheet, visibility_resolver
                    )
                    register_visibility_functions(
                        workbook,
                        plan,
                        registered_visibility,
                        compatible.visibility_nonresults,
                    )
                    compatible.visibility_cells[(sheet, row, col)] = {
                        name for name, _function, _arity in plan.functions
                    }
                    rewritten = plan.formula
            except ValueError as exc:
                compatible.source_limitations[(sheet, row, col)] = str(exc)
                rewritten = "=#N/A"
            if rewritten.removeprefix("=") != formula.removeprefix("="):
                workbook.set_formula(sheet, row, col, rewritten)
                compatible.originals[(sheet, row, col)] = formula
    _restore_empty_text_inputs(compatible, data, all_array_regions)

    def adapt_scratch(formula, sheet):
        rewritten = _rewrite_source_references(
            formula, sheet, None, None, resolve_table, table_names
        )
        rewritten = _expand_3d_aggregates(rewritten, workbook.sheet_names)
        if _VISIBILITY_FN_RE.search(rewritten):
            from linexcel.visibility import (
                batch_visibility_resolver,
                register_visibility_functions,
                rewrite_visibility_formula,
            )

            nonlocal visibility_resolver
            if visibility_resolver is None:
                visibility_resolver = batch_visibility_resolver(data, compatible)
            plan = rewrite_visibility_formula(
                rewritten if rewritten.startswith("=") else "=" + rewritten,
                sheet,
                visibility_resolver,
            )
            register_visibility_functions(
                workbook, plan, registered_visibility, compatible.visibility_nonresults
            )
            rewritten = plan.formula
        return rewritten

    compatible.source_formula_adapter = adapt_scratch
    return compatible


def _rewrite_source_references(formula, sheet, row, col, resolve_table, table_names):
    """Resolve source table geometry and refuse unverified formula text reads."""
    folded = formula.casefold()
    if (
        "[" not in formula
        and "formulatext" not in folded
        and not any(name in folded for name in table_names)
    ):
        return formula
    from linexcel.structured_refs import formula_tokens

    tokens = formula_tokens(formula if formula.startswith("=") else "=" + formula)
    changed = False
    for token in tokens:
        if (
            token.type == "FUNC"
            and token.subtype == "OPEN"
            and token.value[:-1].upper().lstrip("@").removeprefix("_XLFN.")
            == "FORMULATEXT"
        ):
            raise ValueError(
                "FORMULATEXT cannot reproduce verified Excel formula text."
            )
        if token.type == "OPERAND" and token.subtype == "RANGE":
            selection = resolve_table(token.value, sheet, row, col)
            if selection is not None:
                token.value = selection.rectangle.to_a1()
                changed = True
    return "=" + "".join(token.value for token in tokens) if changed else formula


def _expand_3d_aggregates(formula: str, sheets) -> str:
    """Expand only whole reference arguments of supported source 3D aggregates."""
    if not _SPAN_RE.search(formula):
        return formula
    from linexcel.static_refs import aggregate_arguments, sheet_span
    from linexcel.structured_refs import formula_tokens

    tokens = formula_tokens(formula if formula.startswith("=") else "=" + formula)
    eligible = aggregate_arguments(tokens)
    changed = False
    for index, token in enumerate(tokens):
        if token.type != "OPERAND" or token.subtype != "RANGE":
            continue
        rectangles = sheet_span(token.value, sheets)
        if rectangles is None:
            continue
        if index not in eligible:
            raise ValueError("3D reference is not a supported aggregate argument.")
        if len(rectangles) > 253:
            raise ValueError("3D aggregate expansion exceeds 253 references.")
        token.value = ",".join(rectangle.to_a1() for rectangle in rectangles)
        changed = True
    expanded = "=" + "".join(token.value for token in tokens)
    if changed and is_too_deep(expanded):
        raise ValueError("3D aggregate expansion exceeds formula complexity limits.")
    return expanded if changed else formula


def _dynamic_array_cm_indices(archive: zipfile.ZipFile) -> set[int]:
    """Return 1-based cell-metadata (``cm``) indices denoting dynamic arrays."""
    entries = {name.casefold(): name for name in archive.namelist()}
    metadata_entry = None
    rels_entry = entries.get("xl/_rels/workbook.xml.rels")
    if rels_entry is not None:
        try:
            rels_root = ElementTree.fromstring(archive.read(rels_entry))
            for rel in rels_root.findall(".//{*}Relationship"):
                if (rel.get("Type") or "").endswith("/sheetMetadata"):
                    target = (rel.get("Target") or "").replace("\\", "/")
                    if target:
                        normalized = (
                            target.lstrip("/")
                            if target.startswith("/")
                            else posixpath.normpath(f"xl/{target}")
                        )
                        metadata_entry = entries.get(normalized.casefold())
                        if metadata_entry is not None:
                            break
        except ElementTree.ParseError:
            pass
    if metadata_entry is None:
        metadata_entry = entries.get("xl/metadata.xml")
    if metadata_entry is None:
        return set()
    try:
        root = ElementTree.fromstring(archive.read(metadata_entry))
    except ElementTree.ParseError:
        return set()
    xldapr_types = {
        index
        for index, meta_type in enumerate(
            root.findall("{*}metadataTypes/{*}metadataType"), 1
        )
        if meta_type.get("name") == "XLDAPR"
    }
    if not xldapr_types:
        return set()
    dynamic_futures: set[int] = set()
    for future in root.findall("{*}futureMetadata"):
        if future.get("name") != "XLDAPR":
            continue
        for index, block in enumerate(future.findall("{*}bk")):
            props = block.find(".//{*}dynamicArrayProperties")
            if props is not None and props.get("fDynamic", "0") in {"1", "true"}:
                dynamic_futures.add(index)
    if not dynamic_futures:
        return set()
    cm_indices: set[int] = set()
    for cm_index, block in enumerate(root.findall("{*}cellMetadata/{*}bk"), 1):
        for record in block.findall("{*}rc"):
            try:
                type_idx = int(record.get("t", ""))
                val_idx = int(record.get("v", ""))
            except ValueError:
                continue
            if type_idx in xldapr_types and val_idx in dynamic_futures:
                cm_indices.add(cm_index)
                break
    return cm_indices


def _read_array_regions(
    data: bytes,
) -> tuple[dict[tuple[str, int, int], Any], dict[str, list[Any]]]:
    """Read declared source extents of Excel array anchors without rewriting the ZIP.

    Returns ``(dynamic_regions, all_regions_by_sheet)``:

    * ``dynamic_regions`` maps ``(sheet, row, col)`` to the declared ``Rect``
      for Excel dynamic-array anchors (``XLDAPR`` ``cm`` metadata) only.
      Targeted evaluation uses this to pull in anchors reached through saved
      children, and ``_source_unavailable`` uses it to flag changed spill
      extents.
    * ``all_regions_by_sheet`` lists every declared ``<f t="array" ref="...">``
      rectangle (dynamic and legacy CSE) per sheet so input restoration never
      writes a saved array child back into the engine as a blocking literal.

    Formualizer 0.14+ ignores saved dynamic-array children on load, and 0.15+
    evaluates legacy CSE arrays in place in their fixed extent.
    """
    from linexcel.loader import _parse_sheet_targets

    dynamic_regions: dict[tuple[str, int, int], Any] = {}
    all_by_sheet: dict[str, list[Any]] = {}
    with zipfile.ZipFile(io.BytesIO(data)) as archive:
        dynamic_cm = _dynamic_array_cm_indices(archive)
        paths = _parse_sheet_targets(
            archive.read("xl/workbook.xml").decode("utf-8"),
            archive.read("xl/_rels/workbook.xml.rels").decode("utf-8"),
        )
        for sheet, path in paths.items():
            payload = archive.read(path)
            if b't="array"' not in payload:
                continue
            for cell in _CELL_RE.finditer(payload):
                formula = _F_RE.search(cell.group(3))
                if formula is None or b't="array"' not in formula.group(1):
                    continue
                reference = re.search(rb'\bref="([^"]+)"', formula.group(1))
                rectangle = (
                    parse_ref(reference.group(1).decode()) if reference else None
                )
                anchor = (int(cell.group(2)), col_to_num(cell.group(1).decode()))
                if rectangle is None or anchor != (rectangle.r1, rectangle.c1):
                    continue
                all_by_sheet.setdefault(sheet, []).append(rectangle)
                if dynamic_cm:
                    open_tag = cell.group(0).split(b">", 1)[0]
                    cm_match = re.search(rb'\bcm="(\d+)"', open_tag)
                    if cm_match is not None and int(cm_match.group(1)) in dynamic_cm:
                        dynamic_regions[(sheet, *anchor)] = rectangle
    return dynamic_regions, all_by_sheet


def _restore_empty_text_inputs(
    workbook,
    data: bytes,
    array_regions_by_sheet: dict[str, list[Any]] | None = None,
) -> None:
    """Preserve empty/whitespace source strings that lack ``xml:space="preserve"``.

    Real Excel writes ``sharedStrings.xml`` with ``xml:space="preserve"`` which
    formualizer 0.17+ preserves natively; writers such as openpyxl emit bare
    ``<c t="inlineStr"/>`` or ``<t> </t>`` without ``xml:space="preserve"``,
    which the native XML reader trims or drops. Saved array children are
    skipped so they never block spilling or overwrite CSE outputs.
    """
    from linexcel.lazy_store import _decode_xstring
    from linexcel.loader import _parse_sheet_targets

    with zipfile.ZipFile(io.BytesIO(data)) as archive:

        def string_value(element):
            raw_text = "".join(
                text.text or ""
                for text in element.findall("{*}t") + element.findall("{*}r/{*}t")
            )
            try:
                return _decode_xstring(raw_text)
            except UnicodeDecodeError:
                return raw_text

        shared = []
        if "xl/sharedStrings.xml" in archive.namelist():
            shared = [
                string_value(item)
                for item in ElementTree.fromstring(archive.read("xl/sharedStrings.xml"))
            ]
        paths = _parse_sheet_targets(
            archive.read("xl/workbook.xml").decode("utf-8"),
            archive.read("xl/_rels/workbook.xml.rels").decode("utf-8"),
        )
        for sheet, path in paths.items():
            if sheet not in workbook.sheet_names:
                continue
            sheet_arrays = (array_regions_by_sheet or {}).get(sheet, ())
            for _, cell in ElementTree.iterparse(
                io.BytesIO(archive.read(path)), events=("end",)
            ):
                if cell.tag.rsplit("}", 1)[-1] != "c":
                    continue
                if (
                    cell.get("t") in {"inlineStr", "str", "s"}
                    and cell.find("{*}f") is None
                ):
                    raw = cell.findtext("{*}v", "")
                    if cell.get("t") == "inlineStr":
                        inline = cell.find("{*}is")
                        value = "" if inline is None else string_value(inline)
                    elif cell.get("t") == "s":
                        try:
                            value = shared[int(raw)]
                        except (ValueError, IndexError):
                            cell.clear()
                            continue
                    else:
                        try:
                            value = _decode_xstring(raw)
                        except UnicodeDecodeError:
                            value = raw
                    if value == "" or value != value.strip():
                        rect = parse_ref(cell.get("r", ""))
                        if rect is not None and not any(
                            arr.r1 <= rect.r1 <= arr.r2
                            and arr.c1 <= rect.c1 <= arr.c2
                            and (rect.r1, rect.c1) != (arr.r1, arr.c1)
                            for arr in sheet_arrays
                        ):
                            if workbook.get_value(sheet, rect.r1, rect.c1) != value:
                                workbook.set_value(sheet, rect.r1, rect.c1, value)
                cell.clear()


def _register_legacy_normal_functions(workbook, date_system: str) -> None:
    """Enforce Excel's one-argument arity on legacy ``NORMSDIST``.

    Formualizer 0.17.0 exposes both ``NORMDIST`` and ``NORMSDIST`` natively.
    ``NORMDIST`` matches Excel's 4-argument contract natively, whereas
    ``NORMSDIST`` still accepts surplus arguments (e.g. ``NORMSDIST(1,2)``).
    Override only ``NORMSDIST`` using a separate helper workbook that delegates
    valid inputs to native ``NORM.S.DIST``.
    """
    native = None
    lock = threading.Lock()

    def evaluate(arguments: tuple) -> Any:
        nonlocal native
        with lock:
            if native is None:
                config = fz.EvaluationConfig()
                config.enable_parallel = False
                config.date_system = date_system
                native = fz.Workbook(config=fz.WorkbookConfig(eval_config=config))
                for name in ("Result", "Arg1"):
                    native.add_sheet(name)
            references = []
            for index, argument in enumerate(arguments, 1):
                sheet = f"Arg{index}"
                if isinstance(argument, list):
                    rows = argument or [[None]]
                    height, width = len(rows), len(rows[0])
                    native.sheet(sheet).set_values(1, 1, rows)
                    references.append(f"{sheet}!A1:{a1(height, width)}")
                else:
                    native.set_value(sheet, 1, 1, argument)
                    references.append(f"{sheet}!A1")
            references.append("TRUE")
            native.set_formula("Result", 1, 1, f"=NORM.S.DIST({','.join(references)})")
            return native.evaluate_cell("Result", 1, 1)

    workbook.register_function(
        "NORMSDIST",
        lambda *args: evaluate(args),
        min_args=1,
        max_args=1,
        thread_safe=False,
        allow_override_builtin=True,
    )


def _iteration_options(data: bytes) -> tuple[bool, int, float]:
    """Workbook-declared iteration settings, with Excel's default limits."""
    enabled, count, delta = False, 100, 0.001
    try:
        with zipfile.ZipFile(io.BytesIO(data)) as archive:
            properties = ElementTree.fromstring(archive.read("xl/workbook.xml")).find(
                "{*}calcPr"
            )
        if properties is not None:
            enabled = properties.get("iterate", "").strip() in {"1", "true"}
            count = int(properties.get("iterateCount", "100"))
            delta = float(properties.get("iterateDelta", "0.001"))
    except (KeyError, ValueError, ElementTree.ParseError, zipfile.BadZipFile):
        return enabled, 100, 0.001
    return (
        enabled,
        count if count > 0 else 100,
        delta if math.isfinite(delta) and delta >= 0 else 0.001,
    )


def boot_engine(
    data: bytes,
    warnings: list[str],
    reporter: Reporter | None = None,
    *,
    max_ast_depth: int = MAX_AST_DEPTH,
    parallel: bool = PARALLEL_EVALUATION,
    targets: list[tuple[str, int, int]] | None = None,
    max_cells_per_sheet: int | None = None,
    prepare_external: Callable[[Any, set[tuple[str, int, int]] | None], None]
    | None = None,
) -> EngineSession:
    """Instantiate the engine and run its evaluation.

    Some unsupported references still make ``evaluate_all`` raise before the
    workbook finishes calculating. When that happens, the offending formulas
    are cut out of the package bytes and the pass retried on the sanitized
    copy, leaving only them to per-cell recovery. Ordinary spreadsheet errors
    returned by the engine, including missing-sheet ``#REF!`` values, retain
    their native results and can be caught by formula error guards.

    Formulas that exceed the evaluator's recursive-walk budget or are rejected
    by the native parser's AST-height limit are quarantined up front, before
    import or evaluation. This keeps version-specific parser limits from
    aborting the workbook load.

    With ``targets`` the global pass is skipped entirely: the upstream
    subgraph of those cells is traced, only it is evaluated, and the session
    carries the reachable set so the sweep can leave the rest of the
    workbook out of the lineage.

    This is the long silent stretch of a large workbook, and it used to be the
    one phase nothing reported while it ran, so it is a reporter phase like
    the others, with a step per stage rather than a timing printed after.
    """
    reporter = reporter or Reporter()
    with reporter.phase("engine evaluation") as progress:
        progress.step("loading workbook")
        reporter.operation("engine evaluation", "preparing workbook package")
        chartsheets = _chartsheet_names(data)
        if chartsheets:
            warnings.append(
                f"Chartsheet(s) skipped: {', '.join(chartsheets)}. A chartsheet "
                f"holds a chart and no cells; only worksheets are analysed"
            )
        # Import also parses formulas. Inspect the package before the first
        # native call, not after loading the dangerous expression once.
        reporter.operation("engine evaluation", "checking formula complexity")
        too_deep, deepest = _find_too_deep(data, None, max_ast_depth)
        reporter.operation("engine evaluation", "importing workbook into native engine")
        engine = _open_workbook(
            _blank_formulas_in_package(data, too_deep) if too_deep else data,
            parallel,
        )
        engine_sheets = set(engine.sheet_names)
        engine_alive = True
        quarantined: dict[tuple[str, int, int], str] = {}
        unavailable: set[tuple[str, int, int]] = set()
        if too_deep:
            reporter.operation("engine evaluation", "propagating formula quarantine")
            progress.step(f"quarantining {len(too_deep)} over-deep formula(s)")
            quarantined = too_deep
            unavailable = _uncached_dependents(engine, data, too_deep, warnings)
            _mark_uncached_quarantine(engine, quarantined)
            sheet, row, col = deepest
            warnings.append(
                f"{len(too_deep)} cell(s) hold a formula beyond a native "
                f"complexity limit (parser AST-height, nesting, node, token or source "
                f"budget; conservative lexical guard; or evaluator depth over "
                f"{max_ast_depth}). Parser-limited formulas were kept from import; "
                f"formulas beyond the evaluator's recursive limit were kept from "
                f"evaluation. They keep the value stored in the file, if any; "
                f"without a cached value, dependent formulas also remain "
                f"uncomputed. First affected cell: {sheet}!{a1(row, col)}"
            )
        if targets is not None:
            reporter.operation("engine evaluation", "tracing and evaluating targets")
            trace_evidence: dict[str, bool] = {}
            reachable, target_alive = _evaluate_targets(
                engine,
                engine_sheets,
                targets,
                warnings,
                progress,
                max_cells_per_sheet=max_cells_per_sheet,
                trace_evidence=trace_evidence,
                prepare_external=prepare_external,
            )
            reporter.operation("engine evaluation", "checking cycle provenance")
            unavailable |= _cycle_unavailable(
                engine,
                data,
                engine_sheets,
                warnings,
                reachable,
                evaluation_failed=not target_alive,
            )
            unavailable |= _source_unavailable(
                engine, data, warnings, reachable, evaluation_failed=not target_alive
            )
            reporter.operation("engine evaluation", "creating scratch sheet")
            scratch_ready = _ensure_scratch(engine)
            return EngineSession(
                engine,
                engine_sheets,
                target_alive,
                quarantined,
                scratch_ready,
                reachable,
                unavailable,
                trace_incomplete=trace_evidence.get("incomplete", False),
            )
        try:
            if prepare_external is not None:
                prepare_external(engine, None)
            progress.step("evaluating formulas")
            reporter.operation("engine evaluation", "evaluating all formulas")
            engine.evaluate_all()
        except Exception as exc:  # graph remains useful without values
            reporter.operation("engine evaluation", "finding unresolved references")
            unresolvable = _find_unresolvable(data, engine_sheets)
            retried = False
            if unresolvable:
                quarantined |= unresolvable
                progress.step(f"retrying without {len(quarantined)} blocked cell(s)")
                try:
                    reporter.operation(
                        "engine evaluation", "reimporting quarantined workbook"
                    )
                    engine = _open_workbook(
                        _blank_formulas_in_package(data, quarantined), parallel
                    )
                    _mark_uncached_quarantine(engine, quarantined)
                    if prepare_external is not None:
                        prepare_external(engine, None)
                    reporter.operation(
                        "engine evaluation", "evaluating quarantined workbook"
                    )
                    engine.evaluate_all()
                    retried = True
                except Exception:
                    pass
            if retried:
                warnings.append(
                    f"Global evaluation completed after isolating {len(quarantined)} "
                    f"cell(s) whose references the engine cannot resolve. Their "
                    f"stored values are used where available; dependent formulas "
                    f"without sufficient input remain uncomputed. First blocker: {exc}"
                )
            else:
                warnings.append(f"Global evaluation incomplete: {exc}")
                # Values are recovered cell by cell further down.
                engine_alive = False
                reporter.operation(
                    "engine evaluation", "checking formulas after failed evaluation"
                )
                if _formulas_gone(engine, data, engine_sheets, quarantined):
                    # formualizer 0.9.3 keeps the formula map readable after a
                    # failed evaluate_all, so the rebuild is usually a wasted
                    # full from_bytes call. It is paid only when the probe says
                    # the engine really did come back empty.
                    rebuilt_data = (
                        _blank_formulas_in_package(data, too_deep) if too_deep else data
                    )
                    reporter.operation("engine evaluation", "rebuilding native engine")
                    engine = _open_workbook(rebuilt_data, parallel)
                    quarantined = too_deep.copy()
                    _mark_uncached_quarantine(engine, quarantined)
                    if prepare_external is not None:
                        prepare_external(engine, None)

        reporter.operation("engine evaluation", "checking cycle provenance")
        unavailable |= _cycle_unavailable(
            engine, data, engine_sheets, warnings, evaluation_failed=not engine_alive
        )
        unavailable |= _source_unavailable(
            engine, data, warnings, evaluation_failed=not engine_alive
        )
        reporter.operation("engine evaluation", "creating scratch sheet")
        scratch_ready = _ensure_scratch(engine)
    return EngineSession(
        engine,
        engine_sheets,
        engine_alive,
        quarantined,
        scratch_ready,
        unavailable=unavailable,
    )


def _cycle_unavailable(
    engine, data, engine_sheets, warnings, reachable=None, *, evaluation_failed=False
):
    """Keep iteration endpoints from masquerading as converged calculations.

    Telemetry reports convergence per component in aggregate, without cell
    addresses. If any component was capped, all cyclic components and their
    dependents conservatively use file caches. Acyclic branches stay usable.
    """
    try:
        telemetry = engine.last_cycle_telemetry()
    except (AttributeError, RuntimeError):
        return set()
    iterate, _count, _delta = _iteration_options(data)
    capped = telemetry.capped_sccs
    if (
        not evaluation_failed
        and not capped
        and not getattr(telemetry, "nan_converged", False)
        and (not iterate or telemetry.converged_sccs == telemetry.iterated_sccs)
        and (iterate or not telemetry.live_cycles_witnessed)
    ):
        if iterate and telemetry.iterated_sccs:
            warnings.append(
                "Iterative calculation converged under engine criteria for "
                f"{telemetry.converged_sccs} "
                f"cycle component(s) within {telemetry.max_passes_single_scc} "
                "pass(es), using the workbook's iteration limits. A circular "
                "model can have multiple fixed points; the saved values may "
                "reflect different starting values or evaluation order"
            )
        return set()
    cells = {
        (s, r, c): f
        for s, r, c, f in _iter_formulas_xml(data)
        if s in engine_sheets and (reachable is None or (s, r, c) in reachable)
    }
    labels = {f"{quote_sheet(s)}!{a1(r, c)}": (s, r, c) for s, r, c in cells}
    conservative = False
    try:
        reached = _walk_dependents(engine, list(labels))
        # Kahn's algorithm: what keeps an in-degree is on a cycle or below one.
        indegree = array("l", [0]) * len(reached.cells)
        for target in reached.links:
            indegree[target] += 1
        pending = deque(i for i, degree in enumerate(indegree) if degree == 0)
        while pending:
            for target in reached.dependents_of(pending.popleft()):
                indegree[target] -= 1
                if indegree[target] == 0:
                    pending.append(target)
        affected = {i for i, degree in enumerate(indegree) if degree > 0}
        if not affected and not capped and not telemetry.live_cycles_witnessed:
            return set()
        # Static dependents cannot prove a dynamic address independent of a cycle.
        # The walk numbers its roots first, in order: root i is cell i.
        for root, cell in enumerate(labels.values()):
            formula = re.sub(r'"(?:[^"]|"")*"', '""', cells[cell])
            if re.search(r"\b(?:INDIRECT|OFFSET)\s*\(", formula, re.IGNORECASE):
                affected.add(root)
        pending = deque(affected)
        while pending:
            for target in reached.dependents_of(pending.popleft()):
                if target not in affected:
                    affected.add(target)
                    pending.append(target)
        unavailable = set()
        for label in (reached.cells[i] for i in affected):
            rect = parse_ref(label)
            if rect is not None and rect.ncells == 1 and rect.sheet in engine_sheets:
                unavailable.add((rect.sheet, rect.r1, rect.c1))
        if not unavailable:
            raise ValueError("cycle cells could not be located")
    except Exception:
        if evaluation_failed and not capped:
            # Missing-sheet errors can prevent the engine from exposing any
            # dependents at all. Recover the static cell graph from the package so
            # one broken reference does not hide every independent formula.
            unavailable = _static_cycle_dependents(data, cells)
            if not unavailable:
                return set()
            conservative = unavailable == set(cells)
        else:
            conservative = True
            unavailable = set(cells)
    reason = (
        f"Iterative calculation did not converge in {telemetry.max_passes_single_scc} "
        f"pass(es) for {capped} cycle component(s)"
        if capped
        else "Circular calculation was detected without workbook iteration enabled"
    )
    if evaluation_failed and not capped:
        reason = (
            "Circular calculation could not be verified after incomplete evaluation"
        )
    scope = (
        "all formula readings" if conservative else "cyclic cells and their dependents"
    )
    warnings.append(
        f"{reason}: {scope} keep file caches where available and omit decomposition; "
        "iteration endpoints are not reported as verified recalculations"
    )
    return unavailable


def _static_cycle_dependents(data, cells):
    from linexcel.resolver import _collect_ref_strings
    from linexcel.structure import read_structure

    names = {
        name.upper(): refs for name, refs in read_structure(data).defined_names.items()
    }
    by_sheet = {}
    for sheet, row, col in cells:
        by_sheet.setdefault(sheet, []).append((row, col))
    for positions in by_sheet.values():
        positions.sort()
    adjacency = {cell: set() for cell in cells}
    indegree = dict.fromkeys(cells, 0)
    work = 0
    for destination, formula in cells.items():
        if is_too_deep(formula):
            return set(cells)
        try:
            refs = _collect_ref_strings(fz.parse(formula).to_dict())
        except Exception:
            continue
        for ref in refs:
            rect = parse_ref(ref, default_sheet=destination[0])
            for region in [rect] if rect is not None else names.get(ref.upper(), []):
                positions = by_sheet.get(region.sheet, [])
                start = bisect_left(positions, (region.r1, region.c1))
                end = bisect_right(positions, (region.r2, region.c2))
                work += end - start
                if work > TRACE_MAX_WORK:
                    return set(cells)
                for row, col in positions[start:end]:
                    if not region.c1 <= col <= region.c2:
                        continue
                    source = (region.sheet, row, col)
                    if destination not in adjacency[source]:
                        adjacency[source].add(destination)
                        indegree[destination] += 1
    pending = deque(cell for cell, degree in indegree.items() if degree == 0)
    while pending:
        for destination in adjacency[pending.popleft()]:
            indegree[destination] -= 1
            if indegree[destination] == 0:
                pending.append(destination)
    affected = {cell for cell, degree in indegree.items() if degree > 0}
    for cell, formula in cells.items():
        code = re.sub(r'"(?:[^"]|"")*"', '""', formula)
        if re.search(r"\b(?:INDIRECT|OFFSET)\s*\(", code, re.IGNORECASE):
            affected.add(cell)
    pending = deque(affected)
    while pending:
        for destination in adjacency[pending.popleft()]:
            if destination not in affected:
                affected.add(destination)
                pending.append(destination)
    return affected


def _source_unavailable(
    engine, data, warnings, reachable=None, *, evaluation_failed=False
):
    """Keep adapter refusals and stale array extents out of calculated readings."""
    external_cells = getattr(engine, "external_cells", set())
    if external_cells:
        # A fresh native calculation can still depend on a reading supplied
        # by another file or its cache. Keep that provenance on descendants.
        try:
            engine.external_cells = _dependent_cells(engine, external_cells)
        except Exception:
            engine.external_cells = set()
            warnings.append(
                "External reading provenance could not be fully traced; formula "
                "readings conservatively retain file caches."
            )
            return {(s, r, c) for s, r, c, _ in _iter_formulas_xml(data)}
    limitations = dict(getattr(engine, "source_limitations", {}))
    if external_cells:
        for sheet, row, col, formula in _iter_formulas_xml(data):
            if reachable is not None and (sheet, row, col) not in reachable:
                continue
            code = re.sub(r'"(?:[^"]|"")*"', '""', formula)
            if re.search(r"\b(?:INDIRECT|OFFSET)\s*\(", code, re.IGNORECASE):
                limitations.setdefault(
                    (sheet, row, col),
                    "Dynamic reference provenance with external inputs is unverified.",
                )
    array_dependents = {}
    array_budget_exceeded = False
    nonresults = getattr(engine, "visibility_nonresults", set())
    for cell, functions in getattr(engine, "visibility_cells", {}).items():
        if functions & nonresults or evaluation_failed:
            limitations[cell] = (
                "Visibility aggregate returned an unsupported result."
                if functions & nonresults
                else "Visibility aggregate was not verified after evaluation failed."
            )
    for cell, expected in getattr(engine, "array_regions", {}).items():
        if reachable is not None and cell not in reachable:
            continue
        address = f"{quote_sheet(cell[0])}!{a1(cell[1], cell[2])}"
        try:
            trace = engine.trace([address])
            root_spill = trace.roots[0].cell.spill if trace.roots else None
            observed = parse_ref(
                (getattr(root_spill, "extent", None) or "")
                if root_spill is not None
                else ""
            )
            if observed is None and expected.ncells == 1:
                continue
            if observed is not None and (
                observed.r1,
                observed.c1,
                observed.r2,
                observed.c2,
            ) == (expected.r1, expected.c1, expected.r2, expected.c2):
                continue
        except (KeyError, AttributeError, RuntimeError, ValueError):
            pass
        limitations[cell] = (
            "Array result extent differs from its declared source region."
        )
        # A vanished child no longer appears in the native spill graph. Trace
        # dependents from the declared source cells as well, so references to
        # only those children cannot turn the changed extent into a false zero.
        if expected.ncells + len(array_dependents) > TRACE_RANGE_MEMBERS:
            array_budget_exceeded = True
        elif not array_budget_exceeded:
            array_dependents.update(
                ((cell[0], row, col), "array extent mismatch")
                for row in range(expected.r1, expected.r2 + 1)
                for col in range(expected.c1, expected.c2 + 1)
            )
    if not limitations:
        return set()
    for (sheet, row, col), reason in limitations.items():
        warnings.append(
            f"{sheet}!{a1(row, col)} was not verified as a recalculation: {reason} "
            "It and its dependents retain file caches where available."
        )
    if array_budget_exceeded:
        warnings.append(
            "Changed array extents exceed the dependent trace budget; all formula "
            "readings conservatively retain file caches."
        )
        return {(s, r, c) for s, r, c, _ in _iter_formulas_xml(data)}
    return _uncached_dependents(
        engine, data, limitations | array_dependents, warnings, only_uncached=False
    )


def _uncached_dependents(
    engine, data: bytes, too_deep: dict, warnings: list[str], *, only_uncached=True
):
    """Keep engine limitations distinct from spreadsheet errors caught by guards.

    IFERROR can catch our NImpl marker, but its fallback is not evidence of
    what Excel would compute from the missing input. Suppress readings and
    decompositions throughout the dependent closure, retaining file caches.
    """
    roots = [
        cell
        for cell in too_deep
        if not only_uncached or engine.get_value(*cell) is None
    ]
    if not roots:
        return set()
    # Dynamic addresses do not expose all precedents to a static trace. Their
    # independence from an unavailable value cannot be established safely.
    for sheet, row, col, formula in _iter_formulas_xml(data):
        code = re.sub(r'"(?:[^"]|"")*"', '""', formula)
        if re.search(r"\b(?:INDIRECT|OFFSET)\s*\(", code, re.IGNORECASE):
            roots.append((sheet, row, col))
    try:
        return _dependent_cells(engine, roots)
    except Exception:
        warnings.append(
            "The dependents of an unavailable formula could not be fully "
            "traced; formula readings use file caches conservatively because "
            "their independence from the missing input could not be established"
        )
        return {(s, r, c) for s, r, c, _ in _iter_formulas_xml(data)}


@dataclass(frozen=True)
class _Dependents:
    """Cells numbered in the order the walk reached them: distinct roots first,
    in their order, so root ``i`` is cell ``i``.

    The direct dependents of cell ``i`` are ``links[starts[i]:starts[i + 1]]``,
    by number: integer arrays, because the links of 100,000 cells held as sets
    of address strings cost more than the rest of the analysis.
    """

    cells: list[str]
    starts: array
    links: array

    def dependents_of(self, cell: int) -> array:
        return self.links[self.starts[cell] : self.starts[cell + 1]]


def _walk_dependents(engine, roots: list[str]) -> _Dependents:
    """Every cell reachable from ``roots`` through declared dependents.

    One breadth-first walk from all the roots together asks the engine once per
    cell for its direct dependents, so memory grows with the cells and links
    reached. ``Workbook.trace`` was called here before with every root at once:
    formualizer 0.17.1 sets aside about a byte per root for each node reached,
    and one cycle among 100,000 formulas stopped the analysis on its 2 GiB cap
    (tests/test_memory_gate.py). An exceeded budget raises ``ValueError``.
    """
    # XLSX loading defers construction of the dependency graph. A plan
    # materializes it without evaluating formulas; dependents alone refuse it.
    engine.get_eval_plan([])
    cells: list[str] = []
    number: dict[str, int] = {}
    starts = array("l", [0])
    links = array("l")

    def reach(address: str) -> int:
        if address not in number:
            number[address] = len(cells)
            cells.append(address)
        return number[address]

    # Dependents come back in the engine's spelling of a sheet name, which is
    # not quote_sheet's ('Data.1' quoted, 'Données' not, in formualizer
    # 0.17.1): ask the engine to spell each root too, so a cell has one name.
    for root in roots:
        reach(engine.dependents(root, max_results=0, max_work=0).cell)
    # The list grows while it is read: it is the breadth-first queue.
    for address in cells:
        # One link past the budget left is enough to know it is exceeded.
        report = engine.dependents(
            address,
            max_results=TRACE_MAX_LINKS - len(links) + 1,
            max_work=TRACE_MAX_WORK,
        )
        if report.truncation.incomplete:
            raise ValueError(f"dependents of {address} exceed the walk budget")
        links.extend(reach(dependent.cell) for dependent in report.dependents)
        if len(links) > TRACE_MAX_LINKS or len(cells) > TRACE_MAX_NODES:
            raise ValueError("dependent walk budget exhausted")
        starts.append(len(links))
    return _Dependents(cells, starts, links)


def _dependent_cells(engine, roots):
    """Return a complete bounded static dependent closure, or refuse it."""
    reached = _walk_dependents(
        engine, [f"{quote_sheet(s)}!{a1(r, c)}" for s, r, c in roots]
    )
    cells = set(roots)
    for key in reached.cells:
        rect = parse_ref(key)
        if rect is not None and rect.ncells == 1 and rect.sheet is not None:
            cells.add((rect.sheet, rect.r1, rect.c1))
    return cells


def _mark_uncached_quarantine(engine, quarantined: dict) -> None:
    """A missing cached result is unknown, never the numeric value of blank.

    NImpl is an engine error that propagates through arithmetic and ranges,
    and the value resolver already treats it as uncomputed. Cached values
    remain constants so downstream calculations can use the stored reading.
    """
    for sheet, row, col in quarantined:
        if engine.get_value(sheet, row, col) is None:
            engine.set_value(sheet, row, col, {"type": "Error", "kind": "NImpl"})


def _evaluate_targets(
    engine,
    engine_sheets: set[str],
    targets: list[tuple[str, int, int]],
    warnings: list[str],
    progress,
    *,
    max_cells_per_sheet: int | None = None,
    trace_evidence: dict[str, bool] | None = None,
    prepare_external=None,
) -> tuple[set[tuple[str, int, int]], bool]:
    """Evaluate only the upstream subgraph of ``targets``; return its cells.

    The global ``evaluate_all`` is never called: the trace walks the declared
    precedents of the target cells, the closure is evaluated in one
    ``evaluate_cells`` batch, and the reachable set comes back so the sweep
    can skip everything else.

    A native batch failure falls back to evaluating the requested targets
    one at a time and leaves other cells to per-cell recovery. Spreadsheet
    errors returned normally by the engine keep their native provenance.
    """
    cell_limit = limit_or_default(
        "max_cells_per_sheet", max_cells_per_sheet, MAX_CELLS_PER_SHEET
    )
    unknown = sorted({sheet for sheet, _, _ in targets} - engine_sheets)
    if unknown:
        raise ValueError(
            f"--target names sheet(s) this workbook does not have: "
            f"{', '.join(unknown)}. It has: {', '.join(sorted(engine_sheets))}."
        )
    progress.step(f"tracing upstream of {len(targets)} target(s)")
    roots = [f"{quote_sheet(sheet)}!{a1(row, col)}" for sheet, row, col in targets]

    def trace_roots():
        return engine.trace(
            roots,
            direction=fz.TraceDirection.Precedents,
            max_depth=TRACE_MAX_DEPTH,
            max_nodes=TRACE_MAX_NODES,
            max_links=TRACE_MAX_LINKS,
            max_work=TRACE_MAX_WORK,
            range_member_budget=TRACE_RANGE_MEMBERS,
        )

    trace = trace_roots()
    # Formualizer 0.17.0 traces cell/range defined names natively, but stops at
    # formula-defined names (resolution.kind == Formula, targets == []), and
    # before the first recalculation does not connect a saved dynamic-array
    # child to its anchor. Expand both in a single fixed-point loop so names on
    # dynamic-array anchors and dynamic arrays reached via names are both
    # recovered into the traced subgraph.
    name_bindings = getattr(engine, "names", None)
    sheet_names = getattr(name_bindings, "sheet_names", {}) if name_bindings else {}
    pending_arrays = dict(getattr(engine, "array_regions", {}))
    roots_set = set(roots)
    expanded_names: set[tuple[str | None, str]] = set()
    name_trace_incomplete = False
    while True:
        added_any = False
        if name_bindings:
            for link in getattr(trace, "links", ()):
                ref = getattr(link, "reference", None)
                res = getattr(ref, "resolution", None)
                if getattr(res, "kind", None) != fz.NameResolutionKind.Formula:
                    continue
                raw_name = getattr(ref, "name", None) or ""
                qualified_name, bare_name = split_sheet_prefix(raw_name)
                source_rect = parse_ref(getattr(link.source, "address", "") or "")
                source_sheet = source_rect.sheet if source_rect else None
                if qualified_name is not None:
                    initial_scope = sheet_names.get(
                        qualified_name.casefold(), qualified_name
                    )
                elif source_sheet is not None:
                    initial_scope = sheet_names.get(
                        source_sheet.casefold(), source_sheet
                    )
                else:
                    initial_scope = None
                key = (initial_scope, bare_name.upper())
                if key in expanded_names:
                    continue
                expanded_names.add(key)
                pending_exprs = [
                    (getattr(res, "formula", None) or "", initial_scope, 0)
                ]
                seen_names: set[tuple[str | None, str]] = {key}
                while pending_exprs:
                    expr, scope, depth = pending_exprs.pop()
                    if not expr:
                        continue
                    if depth > 32 or is_too_deep(expr):
                        name_trace_incomplete = True
                        continue
                    try:
                        parsed = fz.parse(expr if expr.startswith("=") else "=" + expr)
                    except Exception:
                        name_trace_incomplete = True
                        continue
                    for r in parsed.walk_refs():
                        if isinstance(r, fz.CellRef):
                            ref_sheet = r.sheet or scope
                            if ref_sheet:
                                ref_sheet = sheet_names.get(
                                    ref_sheet.casefold(), ref_sheet
                                )
                            if ref_sheet in engine_sheets:
                                addr = f"{quote_sheet(ref_sheet)}!{a1(r.row, r.col)}"
                                if addr not in roots_set:
                                    roots_set.add(addr)
                                    roots.append(addr)
                                    added_any = True
                            continue
                        if isinstance(r, fz.RangeRef):
                            if r.start is None or r.end is None:
                                name_trace_incomplete = True
                                continue
                            ref_sheet = r.sheet or scope
                            if ref_sheet:
                                ref_sheet = sheet_names.get(
                                    ref_sheet.casefold(), ref_sheet
                                )
                            if ref_sheet not in engine_sheets:
                                continue
                            r1, r2 = (
                                min(r.start.row, r.end.row),
                                max(r.start.row, r.end.row),
                            )
                            c1, c2 = (
                                min(r.start.col, r.end.col),
                                max(r.start.col, r.end.col),
                            )
                            if (r2 - r1 + 1) * (c2 - c1 + 1) > TRACE_RANGE_MEMBERS:
                                name_trace_incomplete = True
                                continue
                            for row in range(r1, r2 + 1):
                                for col in range(c1, c2 + 1):
                                    addr = f"{quote_sheet(ref_sheet)}!{a1(row, col)}"
                                    if addr not in roots_set:
                                        roots_set.add(addr)
                                        roots.append(addr)
                                        added_any = True
                            continue
                        if isinstance(r, fz.NamedRangeRef):
                            qualified, bare = split_sheet_prefix(r.name)
                            upper = bare.upper()
                            if qualified is not None:
                                lookup_scope = sheet_names.get(
                                    qualified.casefold(), qualified
                                )
                                nested = name_bindings.get((lookup_scope, upper))
                                next_scope = lookup_scope
                            else:
                                canonical_scope = (
                                    sheet_names.get(scope.casefold(), scope)
                                    if scope
                                    else None
                                )
                                nested = name_bindings.get((canonical_scope, upper))
                                if nested is not None:
                                    next_scope = canonical_scope
                                else:
                                    nested = name_bindings.get((None, upper))
                                    next_scope = scope
                            seen_key = (next_scope, upper)
                            if nested and seen_key not in seen_names:
                                seen_names.add(seen_key)
                                pending_exprs.append((nested, next_scope, depth + 1))
        if pending_arrays:
            rectangles = [parse_ref(address) for address in trace.nodes.keys()]
            added_arrays = [
                cell
                for cell, bounds in pending_arrays.items()
                if any(
                    rect is not None
                    and rect.sheet == cell[0]
                    and rect.r1 <= bounds.r2
                    and rect.r2 >= bounds.r1
                    and rect.c1 <= bounds.c2
                    and rect.c2 >= bounds.c1
                    for rect in rectangles
                )
            ]
            for sheet, row, col in added_arrays:
                pending_arrays.pop((sheet, row, col))
                address = f"{quote_sheet(sheet)}!{a1(row, col)}"
                if address not in roots_set:
                    roots_set.add(address)
                    roots.append(address)
                    added_any = True
        if not added_any:
            break
        trace = trace_roots()
    reachable: set[tuple[str, int, int]] = set(targets)
    for key in trace.nodes.keys():
        rect = parse_ref(key)
        if rect is not None and rect.ncells == 1 and rect.sheet in engine_sheets:
            reachable.add((rect.sheet, rect.r1, rect.c1))
    counts: dict[str, int] = {}
    for sheet, _row, _col in reachable:
        counts[sheet] = counts.get(sheet, 0) + 1
    for sheet, count in counts.items():
        if count > cell_limit:
            raise ValueError(
                f"Targeted lineage on sheet '{sheet}' needs {count:,} traced "
                f"cells, exceeding max_cells_per_sheet={cell_limit:,}; raise "
                f"the limit to preserve the complete traced lineage. "
                f"Target evaluation was not started"
            )
    if trace.truncation.incomplete or name_trace_incomplete:
        if trace_evidence is not None:
            trace_evidence["incomplete"] = True
        warnings.append(
            "The upstream trace of the target cell(s) hit its budget: part of "
            "the subgraph is missing from the lineage. The engine may still "
            "evaluate omitted precedents to compute the requested targets"
        )
    # FormulaPlane can keep copied formulas compressed, so its evaluation
    # plan no longer exposes the full dependency depth. The trace is already
    # bounded above; measure its longest acyclic formula path without expanding
    # ranges or building another graph. This remains a risk indicator, not a
    # duration estimate.
    layers = _trace_formula_depth(trace, TRACE_MAX_WORK)
    if layers is not None and layers >= CHAIN_LAYERS_WARNING:
        warnings.append(
            f"Long dependency chains: the upstream trace contains at least "
            f"{layers:,} linked calculation steps along an acyclic formula "
            f"path. "
            f"Such workbooks are where the "
            f"step-by-step decomposition hits its time budget (raise it with "
            f"--time-budget) and where an analysis runs long — a risk "
            f"indicator, not a duration estimate"
        )
    if prepare_external is not None:
        prepare_external(engine, reachable)
    progress.step(f"evaluating {len(reachable):,} cell(s)")
    succeeded = True
    try:
        engine.evaluate_cells(sorted(reachable))
    except Exception as exc:
        succeeded = False
        failed = []
        for sheet, row, col in targets:
            try:
                engine.evaluate_cell(sheet, row, col)
            except Exception:
                failed.append(f"{sheet}!{a1(row, col)}")
        note = (
            f"the target(s) themselves did not evaluate: {', '.join(failed)}. "
            if failed
            else "the requested targets were evaluated one by one instead. "
        )
        warnings.append(
            f"Targeted evaluation of {len(reachable):,} cell(s) failed as one "
            f"batch ({exc}); {note}Cells that keep the value stored in the "
            f"file are listed by the per-cell recovery"
        )
    return reachable, succeeded


def _trace_formula_depth(trace: Any, work_limit: int = TRACE_MAX_WORK) -> int | None:
    """Measure formula-path depth in an already-bounded native trace.

    The native evaluation plan can report no layers for formulas held in a
    compressed span. Trace links still expose the declared cell dependencies.
    Only links whose endpoints are formula cells contribute to chain depth;
    range membership is not expanded here. A cycle edge is skipped. The walk
    stops at the warning threshold, returning that lower bound, and returns
    unknown if it reaches its work budget first.
    """
    try:
        formulas = {
            address: node
            for address in trace.nodes.keys()
            if (node := trace.nodes[address]).cell.formula is not None
        }
        if not formulas:
            return 0

        state: dict[str, int] = {}  # 1 = on current path, 2 = complete
        depths: dict[str, int] = {}
        work = 0
        for root, root_node in formulas.items():
            if state.get(root) == 2:
                continue
            state[root] = 1
            stack = [_TraceDepthFrame(root, root_node.links)]
            while stack:
                frame = stack[-1]
                if frame.link_index >= len(frame.links):
                    state[frame.address] = 2
                    depths[frame.address] = frame.best
                    stack.pop()
                    if frame.best >= CHAIN_LAYERS_WARNING:
                        return CHAIN_LAYERS_WARNING
                    if stack:
                        stack[-1].best = max(stack[-1].best, frame.best + 1)
                    continue

                link = frame.links[frame.link_index]
                targets = link.targets
                if frame.target_index >= len(targets):
                    frame.link_index += 1
                    frame.target_index = 0
                    continue
                target = targets[frame.target_index].node.address
                frame.target_index += 1
                work += 1
                if work > work_limit:
                    return None
                if target not in formulas or state.get(target) == 1:
                    continue
                if state.get(target) == 2:
                    frame.best = max(frame.best, depths[target] + 1)
                    continue

                stack.append(_TraceDepthFrame(target, formulas[target].links))
                state[target] = 1
                # The active path contains distinct formula cells: it already
                # proves this lower bound, without walking a long chain to its
                # leaf before the first depth can be propagated back upward.
                if len(stack) >= CHAIN_LAYERS_WARNING:
                    return CHAIN_LAYERS_WARNING

        return max(depths.values(), default=0)
    except Exception:
        # An unavailable or malformed trace cannot support a useful warning.
        return None


@dataclass
class _TraceDepthFrame:
    address: str
    links: Any
    link_index: int = 0
    target_index: int = 0
    best: int = 1


def _formulas_gone(
    engine,
    data: bytes,
    engine_sheets: set[str],
    quarantined: dict[tuple[str, int, int], str],
) -> bool:
    """Whether the failed evaluation took the formulas down with it.

    A rebuild from the bytes was the unconditional answer to a failed
    ``evaluate_all``, on the grounds that the engine then reports no formula
    at all. On 0.9.3 that is no longer what happens, since ``get_formulas`` and
    per-cell ``evaluate_cell`` still answer after the failure (measured on a
    missing-sheet reference), so the third ``from_bytes`` is probed for
    rather than paid: one formula cell the quarantine did not blank is read
    back, and only an empty answer sends the run through the rebuild.
    """
    for sheet, row, col, _formula in _iter_formulas_xml(data):
        if sheet not in engine_sheets or (sheet, row, col) in quarantined:
            continue
        try:
            return not engine.get_formula(sheet, row, col)
        except Exception:
            return True
    return False


def _find_unresolvable(
    data: bytes, engine_sheets: set[str]
) -> dict[tuple[str, int, int], str]:
    """The formulas that stop ``evaluate_all``, keyed by their cell.

    Only ever called after a global evaluation has already failed, so both ways
    of being wrong are safe: quarantining a formula that would in fact have
    evaluated costs it the same per-cell recovery every cell was getting anyway,
    and missing one simply leaves the retry failing as before.

    The suspects are read from the sheet XML, never from the engine. Reading
    them with ``get_formulas`` would force the engine to build its dependency
    graph one cell at a time. That was measured as quadratic, about 18 s for
    20,000 cells, i.e. half an hour for the kind of workbook that lands here,
    and that graph build is exactly what the failed ``evaluate_all`` proved
    impossible. The XML scan streams the parts the file already carries and
    stays linear.
    """
    suspects: dict[tuple[str, int, int], str] = {}
    from linexcel.structured_refs import batch_table_resolver

    resolve_table, table_names = batch_table_resolver(data)
    ordered_sheets = [
        sheet
        for sheet in read_name_bindings(data).sheet_names.values()
        if sheet in engine_sheets
    ]
    for sheet, row, col, formula in _iter_formulas_xml(data):
        evaluation_formula = formula
        try:
            evaluation_formula = _rewrite_source_references(
                formula, sheet, row, col, resolve_table, table_names
            )
            evaluation_formula = _expand_3d_aggregates(
                evaluation_formula, ordered_sheets
            )
        except ValueError:
            pass
        if sheet in engine_sheets and _is_unresolvable(
            evaluation_formula, engine_sheets
        ):
            suspects[(sheet, row, col)] = formula
    return suspects


def _iter_formulas_xml(data: bytes):
    """Yield ``(sheet, row, col, formula)`` for every formula cell in the package.

    The text is the file's own, ``=``-prefixed to match what the engine hands
    back from ``get_formulas``, with XML entities resolved. Shared formulas
    (``<f t="shared" si="n"/>``) yield their master's text untranslated: the
    relative references a translation would shift are exactly the ones no
    suspect check looks at, and the sheet qualifiers and brackets it does look
    at are identical in every cell of the share group.
    """
    from linexcel.loader import _parse_sheet_targets

    try:
        with zipfile.ZipFile(io.BytesIO(data)) as zf:
            wb_xml = zf.read("xl/workbook.xml").decode("utf-8", "ignore")
            rels = zf.read("xl/_rels/workbook.xml.rels").decode("utf-8", "ignore")
            for name, zpath in _parse_sheet_targets(wb_xml, rels).items():
                if not zpath.endswith(".xml"):
                    continue
                try:
                    sheet_xml = zf.read(zpath)
                except KeyError:
                    continue
                if (
                    b"<f" not in sheet_xml
                    and re.search(rb"<\w+:f\b", sheet_xml) is None
                ):
                    continue
                shared: dict[bytes, bytes] = {}
                for cell in _CELL_RE.finditer(sheet_xml):
                    f = _F_RE.search(cell.group(3))
                    if f is None:
                        continue
                    text = f.group(2)
                    if not text:
                        # A shared-formula slave: same formula as its master.
                        si = _SI_RE.search(f.group(1))
                        text = shared.get(si.group(1)) if si else None
                        if text is None:
                            continue
                    elif b't="shared"' in f.group(1):
                        si = _SI_RE.search(f.group(1))
                        if si:
                            shared[si.group(1)] = text
                    formula = "=" + unescape(
                        text.decode("utf-8", "replace"), _XML_ENTITIES
                    )
                    yield (
                        name,
                        int(cell.group(2)),
                        col_to_num(cell.group(1).decode("ascii")),
                        formula,
                    )
    except Exception:
        # A package this best-effort scan cannot read leaves the retry to fail
        # as it did before quarantine existed.
        return


def _lexical_depth_bound(formula: str) -> int:
    """Conservative nesting bound without invoking a native formula parser.

    Operators in an argument can form a chain; sibling function arguments
    cannot. Frames retain the longest argument and deepest child. Strings,
    quoted sheet names and structured references are atomic. Whitespace is
    counted conservatively because it can denote reference intersection.
    This is an admission guard, not a measurement of actual AST depth.
    """
    # Each frame: operators, deepest child, completed argument, separator flag.
    frames = [[0, 1, 0, False]]
    index = 1 if formula.startswith("=") else 0
    while index < len(formula):
        char = formula[index]
        if char in {'"', "'"}:
            quote = char
            index += 1
            while index < len(formula):
                if formula[index] == quote:
                    index += 1
                    if index < len(formula) and formula[index] == quote:
                        index += 1
                        continue
                    break
                index += 1
            continue
        if char == "[":
            nesting = 1
            index += 1
            while index < len(formula) and nesting:
                nesting += (formula[index] == "[") - (formula[index] == "]")
                if nesting > MAX_AST_DEPTH:
                    return MAX_AST_DEPTH + 1
                index += 1
            continue
        frame = frames[-1]
        if char in "({":
            previous = index - 1
            while previous >= 0 and formula[previous].isspace():
                previous -= 1
            is_function = previous >= 0 and (
                formula[previous].isalnum() or formula[previous] in "_."
            )
            frames.append([0, 1, 0, char == "{" or is_function])
        elif char in ")}" and len(frames) > 1:
            depth = max(frame[2], frame[0] + frame[1]) + 2
            frames.pop()
            frames[-1][1] = max(frames[-1][1], depth)
        elif char in ",;" and frame[3]:
            frame[2] = max(frame[2], frame[0] + frame[1])
            frame[0], frame[1] = 0, 1
        elif char in "+-*/^&=<>%:,;" or char.isspace():
            frame[0] += 1
            if char.isspace():
                while index + 1 < len(formula) and formula[index + 1].isspace():
                    index += 1
        # Bound unfinished nesting as well; very deep parentheses must never
        # reach even parse(), regardless of how to_dict() represents them.
        if (
            len(frames) * 2 > MAX_AST_DEPTH
            or max(frames[-1][2], frames[-1][0] + frames[-1][1]) > MAX_AST_DEPTH
        ):
            return MAX_AST_DEPTH + 1
        index += 1
    return max(frames[0][2], frames[0][0] + frames[0][1])


def ast_depth(formula: str) -> int | None:
    """AST depth, or ``None`` when parsing is unsafe or unsuccessful.

    The walk is iterative: a recursive one would hit Python's own recursion
    limit on exactly the formulas this exists to measure. ``fz.parse`` itself
    and its ``to_dict`` conversion can themselves abort on long chains.
    A lexical guard runs before either native operation.
    """
    return _ast_depth_and_parser_limit(formula)[0]


def _ast_depth_and_parser_limit(
    formula: str, lexical_depth: int | None = None
) -> tuple[int | None, bool]:
    """Return AST depth and whether a native parser budget rejected it."""
    if lexical_depth is None:
        lexical_depth = _lexical_depth_bound(formula)
    if lexical_depth > MAX_AST_DEPTH:
        return None, False
    try:
        root = fz.parse(formula if formula.startswith("=") else "=" + formula).to_dict()
    except Exception as exc:
        return None, bool(_NATIVE_FORMULA_LIMIT_RE.search(str(exc)))
    depth = 0
    stack: list[tuple[object, int]] = [(root, 1)]
    while stack:
        node, level = stack.pop()
        depth = max(depth, level)
        if isinstance(node, dict):
            children = node.values()
        elif isinstance(node, list):
            children = node
        else:
            continue
        stack.extend((v, level + 1) for v in children if isinstance(v, (dict, list)))
    return depth, False


def is_too_deep(formula: str, max_depth: int = MAX_AST_DEPTH) -> bool:
    """Whether parsing or evaluating ``formula`` exceeds a native depth limit.

    Lexically shallow formulas avoid native parsing. Deeper formulas are parsed
    once; a parser-reported AST-height limit is distinct from an unrelated
    syntax/unsupported-formula error. The latter remains the importer's
    responsibility as before.
    """
    lexical_depth = _lexical_depth_bound(formula)
    if lexical_depth > MAX_AST_DEPTH:
        return True
    if len(formula) <= FORMUALIZER_PARSER_SAFE_LENGTH and lexical_depth <= max_depth:
        return False
    depth, parser_limit = _ast_depth_and_parser_limit(formula, lexical_depth)
    if depth is not None:
        return depth > max_depth
    return parser_limit


def _find_too_deep(
    data: bytes, engine_sheets: set[str] | None, max_depth: int = MAX_AST_DEPTH
) -> tuple[dict[tuple[str, int, int], str], tuple[str, int, int]]:
    """The cells whose formula is too deep to evaluate safely, keyed by cell.

    Read from the sheet XML like the other quarantine suspects, never from the
    engine. The scan must stay linear and must not ask the engine to build
    the very graph the evaluation is about to choke on. Also returned: the
    first offender, so the warning can name a cell rather than a count.
    """
    suspects: dict[tuple[str, int, int], str] = {}
    first: tuple[str, int, int] | None = None
    for sheet, row, col, formula in _iter_formulas_xml(data):
        if (
            engine_sheets is not None and sheet not in engine_sheets
        ) or not is_too_deep(formula, max_depth):
            continue
        suspects[(sheet, row, col)] = formula
        if first is None:
            first = (sheet, row, col)
    return suspects, first or ("", 0, 0)


def _chartsheet_names(data: bytes) -> list[str]:
    """Return the names of any chartsheets in the package without rewriting it.

    Formualizer 0.13+ ignores chartsheets natively on load; linexcel still
    lists their names in warnings so users know why they are absent from the
    worksheet lineage.
    """
    try:
        with zipfile.ZipFile(io.BytesIO(data)) as zf:
            rels_root = ElementTree.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
            wb_root = ElementTree.fromstring(zf.read("xl/workbook.xml"))
    except Exception:
        return []
    chartsheet_ids = {
        rel.get("Id")
        for rel in rels_root.findall(".//{*}Relationship")
        if (rel.get("Type") or "").endswith("/chartsheet") and rel.get("Id")
    }
    if not chartsheet_ids:
        return []

    names: list[str] = []
    for sheet in wb_root.findall(".//{*}sheet"):
        rid = next(
            (v for k, v in sheet.attrib.items() if k.rsplit("}", 1)[-1] == "id"),
            None,
        )
        if rid in chartsheet_ids:
            names.append(sheet.get("name") or "?")
    return names


def _blank_formulas_in_package(
    data: bytes, quarantined: dict[tuple[str, int, int], str]
) -> bytes:
    """Copy the package with the quarantined cells' ``<f>`` elements cut out.

    Blanking through the engine (``set_value`` / ``set_values``) costs it
    a graph notice per cell, measured near 1.5 ms each even batched, so the
    tens of thousands of external-reference cells a real workbook lands here
    with meant minutes spent mutating. Cutting the elements out of the XML is a
    linear pass, and a cell that keeps its cached ``<v>`` comes back as the
    constant the user last saw, which is exactly the fallback value the
    quarantine used to throw away.

    A shared-formula master carries the text its slaves only name by index, so
    a group is cut whole or not at all; the suspect scan reads every slave as
    its master's text, which guarantees that.
    """
    from linexcel.loader import _parse_sheet_targets

    doomed: dict[str, set[tuple[int, int]]] = {}
    for sheet, row, col in quarantined:
        doomed.setdefault(sheet, set()).add((row, col))

    with zipfile.ZipFile(io.BytesIO(data)) as zf:
        wb_xml = zf.read("xl/workbook.xml").decode("utf-8", "ignore")
        rels = zf.read("xl/_rels/workbook.xml.rels").decode("utf-8", "ignore")
        path_of = _parse_sheet_targets(wb_xml, rels)
        sheet_of_path = {path: name for name, path in path_of.items()}
        out = io.BytesIO()
        with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
            for entry in zf.infolist():
                payload = zf.read(entry.filename)
                cells = doomed.get(sheet_of_path.get(entry.filename, ""))
                if cells:

                    def strip(m: re.Match[bytes], cells=cells) -> bytes:
                        key = (int(m.group(2)), col_to_num(m.group(1).decode("ascii")))
                        if key not in cells:
                            return m.group(0)
                        return _F_RE.sub(b"", m.group(0), count=1)

                    payload = _CELL_RE.sub(strip, payload)
                zout.writestr(entry, payload)
    return out.getvalue()


def _is_unresolvable(formula: str, engine_sheets: set[str]) -> bool:
    """Whether ``formula`` names something the engine cannot resolve.

    A guarded formula is never isolated, however broken its reference looks.
    ``IFERROR(NOSHEET!A1, 456)`` *has* a correct value, 456, and blanking it
    does not merely cost that cell its own value: every range that spans it
    silently loses a term, so a `SUM` over the column returns a different
    number. Quarantine is only safe where there was no value to lose.
    """
    if _GUARD_RE.search(formula):
        return False
    if _BRACKETED_RE.search(formula) or _SPAN_RE.search(formula):
        return True
    # A sheet qualifier naming a sheet the engine never loaded.
    for match in _SHEET_QUALIFIER_RE.finditer(formula):
        name = match.group(1)
        name = name.replace("''", "'") if name else match.group(2)
        if name and name not in engine_sheets:
            return True
    return False


def _ensure_scratch(engine) -> bool:
    try:
        engine.add_sheet(SCRATCH_SHEET)
        return True
    except Exception:
        return SCRATCH_SHEET in set(engine.sheet_names)


def _chunk_rows(max_col: int) -> int:
    """How many rows to read per ``get_formulas`` call on a sheet that wide.

    Rows alone are the wrong unit: the engine returns a dense grid of Python
    strings, so 20,000 rows of a 16,384-column sheet is 327 million of them in
    a single call. Never zero. One row at a time is the floor, however wide.
    """
    return max(1, min(SCAN_CHUNK_ROWS, SCAN_CHUNK_CELLS // max(max_col, 1)))
