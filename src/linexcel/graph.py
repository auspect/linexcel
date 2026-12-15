"""Builds the graph's nodes and edges.

Extracted mechanically from analyzer.py: the eight closures of
``analyze_workbook`` that mutually capture ``nodes``/``edges``/``cell_owner``/
etc. become methods of ``GraphBuilder``, one state object that owns those
dicts instead of a function-local tangle every closure reaches into.

Built up in micro-commits, in this order: node selection, edge/node
infrastructure (``add_edge``, ``ensure_opaque_node``, ``ensure_input_node``,
``resolve_rect_edges``), defined names, formula nodes, VBA, Power Query.
"""

from __future__ import annotations

import hashlib
from bisect import bisect_left, bisect_right
from collections import Counter, defaultdict
from collections.abc import Callable
from pathlib import Path
from typing import Any

import formualizer as fz

from linexcel.decompose import _collect_step_exprs, _decompose, typed_ast_dict
from linexcel.engine import is_too_deep
from linexcel.external import macro_files, parse_external_refs
from linexcel.limits import limit_or_default
from linexcel.loader import _stepped
from linexcel.powerquery import Query, QuerySource
from linexcel.refs import Rect, a1, parse_ref, parse_ref_detailed, stretch_ref
from linexcel.resolver import (
    _collect_ref_strings,
    _external_name,
    _range_end_refs,
    _ValueResolver,
)
from linexcel.structure import MAX_NODES_PER_SHEET
from linexcel.structured_refs import member_rectangles
from linexcel.sweep import FormulaGroup, _target_ranges
from linexcel.tables import _enrich_with_table
from linexcel.values import _jsonable
from linexcel.vba import VbaProc, analyze_vba, extract_vba_modules

SMALL_RANGE_CELLS = 20_000
MAX_VALUE_SAMPLE = 5
MAX_VBA_CODE_CHARS = 6_000
MAX_QUERY_CODE_CHARS = 6_000


class _TooDeepError(Exception):
    """Internal: skip the AST of a formula too deep to walk safely."""


def _merge_rects(rects: list[Rect]) -> list[Rect]:
    seen: set[tuple] = set()
    out = []
    for r in rects:
        key = (r.sheet, r.r1, r.c1, r.r2, r.c2)
        if key not in seen:
            seen.add(key)
            out.append(r)
    return out


def _bbox_a1(grp: FormulaGroup) -> str:
    r1, c1, r2, c2 = grp.bbox
    if (r1, c1) == (r2, c2):
        return a1(r1, c1)
    return f"{a1(r1, c1)}:{a1(r2, c2)}"


def _spread_cells(cells: list[tuple[int, int]], n: int) -> list[tuple[int, int]]:
    """``n`` cells spread evenly over a group, in reading order.

    The head of a stretch is made of near-identical neighbours: sampling
    ``B2, C2, B3`` out of 400,000 cells says nothing about the far end, which
    is exactly where a pattern that broke, such as a hard-coded cell dropped
    into the middle of a column, shows up. First and last are always included.
    """
    ordered = sorted(cells)
    if n < 2:
        return ordered[: max(n, 0)]
    if len(ordered) <= n:
        return ordered
    last = len(ordered) - 1
    picks = sorted({round(i * last / (n - 1)) for i in range(n)})
    return [ordered[i] for i in picks]


def _resolve_call(
    callee: str,
    caller_module: str,
    proc_ids: dict[str, str | None],
    procs_by_name: dict[str, list[str]],
) -> str | None:
    """Resolve a VBA call to a procedure node id.

    A callee already qualified with its module (``Module1.Taux``) resolves
    directly. VBA looks an unqualified name up in the calling module first,
    then in the other modules; a name declared by several other modules stays
    unresolved rather than pointing at an arbitrary one. All lookups are
    case-insensitive, as the language is.
    """
    if "." in callee:
        return proc_ids.get(callee.lower())
    same_module = f"{caller_module}.{callee}".lower()
    if same_module in proc_ids:
        return proc_ids[same_module]
    candidates = procs_by_name.get(callee.lower(), [])
    if len(candidates) == 1:
        return proc_ids[candidates[0]]
    return None


def _sample_range_values(resolver: _ValueResolver, rect: Rect) -> list:
    if rect.sheet is None:
        return []
    out = []
    for r in range(rect.r1, min(rect.r2, rect.r1 + MAX_VALUE_SAMPLE - 1) + 1):
        for c in range(rect.c1, min(rect.c2, rect.c1 + MAX_VALUE_SAMPLE - 1) + 1):
            if len(out) >= MAX_VALUE_SAMPLE:
                return out
            value, source, date_text = resolver.value(rect.sheet, r, c)
            out.append(
                {
                    "addr": a1(r, c),
                    "value": value,
                    "source": source,
                    "date": date_text,
                }
            )
    return out


class GraphBuilder:
    """Owns the graph's nodes/edges; the analyzer's closures become methods."""

    def __init__(
        self,
        resolver: _ValueResolver,
        sheet_dims: dict[str, tuple[int, int]],
        table_index: dict[str, list[dict[str, Any]]],
        defined_names: dict[str, list],
        warnings: list[str],
        reporter: Any,
        *,
        max_nodes_per_sheet: int | None = None,
        table_resolver: Callable[..., Any] | None = None,
    ) -> None:
        self.max_nodes_per_sheet = limit_or_default(
            "max_nodes_per_sheet", max_nodes_per_sheet, MAX_NODES_PER_SHEET
        )
        #: Resolves a declared table reference to the rectangle it reads.
        self.table_resolver = table_resolver
        self.resolver = resolver
        self.sheet_dims = sheet_dims
        self.table_index = table_index
        self.defined_names = defined_names
        self.warnings = warnings
        self.reporter = reporter
        self._reachable_by_sheet: dict[str, list[tuple[int, int]]] = defaultdict(list)
        if resolver.reachable is not None:
            for sheet, row, col in resolver.reachable:
                self._reachable_by_sheet[sheet].append((row, col))
            for cells in self._reachable_by_sheet.values():
                cells.sort()

        self.nodes: dict[str, dict[str, Any]] = {}
        self.edges: dict[tuple[str, str, str], dict[str, Any]] = {}
        self.input_nodes: dict[str, str] = {}  # full A1 key -> node id
        self.name_nodes: dict[str, str] = {}
        self.cell_owner: dict[str, dict[tuple[int, int], str]] = defaultdict(dict)
        self.ast_cache: dict[str, Any] = {}
        self.kept_groups: list[tuple[str, FormulaGroup]] = []
        #: Largest self-referencing group seen, in cells. A running-total
        #: column is one group whose members chain through each other, so its
        #: size is the order of magnitude of a chain no inter-node path sees.
        self.intra_chain = 0

    def select_nodes(self, groups: dict[tuple[str, str], FormulaGroup]) -> None:
        """Cap nodes per sheet; fold what's dropped into one 'misc' node."""
        per_sheet_groups: dict[str, list[FormulaGroup]] = defaultdict(list)
        for grp in groups.values():
            per_sheet_groups[grp.sheet].append(grp)

        for sheet, sheet_groups in per_sheet_groups.items():
            sheet_groups.sort(key=lambda g: (-len(g.cells), g.rep))
            kept = sheet_groups[: self.max_nodes_per_sheet]
            dropped = sheet_groups[self.max_nodes_per_sheet :]
            for grp in kept:
                rep_r, rep_c = grp.rep
                if len(grp.cells) == 1:
                    node_id = f"c:{sheet}!{a1(rep_r, rep_c)}"
                else:
                    node_id = f"g:{sheet}!{a1(rep_r, rep_c)}#{len(grp.cells)}"
                self.kept_groups.append((node_id, grp))
                for cell in grp.cells:
                    self.cell_owner[sheet][cell] = node_id
            if dropped:
                n_cells = sum(len(g.cells) for g in dropped)
                misc_id = f"misc:{sheet}"
                self.nodes[misc_id] = {
                    "id": misc_id,
                    "kind": "misc",
                    "sheet": sheet,
                    "label": f"{len(dropped)} other patterns ({n_cells} cells)",
                    "count": n_cells,
                    "patterns": len(dropped),
                }
                self.warnings.append(
                    f"Sheet '{sheet}': {len(dropped)} formula patterns aggregated "
                    f"into a 'misc' node (limit {self.max_nodes_per_sheet})"
                )
                for grp in dropped:
                    for cell in grp.cells:
                        self.cell_owner[sheet][cell] = misc_id

    def ensure_opaque_node(self, ref: str) -> str:
        """A reference the graph cannot follow, named as precisely as it can be.

        An external reference is one of those, but it is not opaque to the
        *reader*: the file says which workbook it points at, and the node
        carries that, with the value when the workbook could be read.
        """
        external = parse_external_refs(ref)
        if not external:
            return self.ensure_input_node(Rect(None, 1, 1, 1, 1), opaque_label=ref)
        first = external[0]
        books = self.resolver.external_books(ref)
        name = books[0]["name"] if books else _external_name(first)
        label = f"[{name}]{first.sheet}!{first.cell}" if first.sheet else f"[{name}]"
        node_id = self.input_nodes.get(label)
        if node_id:
            return node_id
        node_id = f"x:{label}"
        node: dict[str, Any] = {
            "id": node_id,
            "kind": "opaque",
            "label": label,
            "sheet": None,
            "ref": ref,
            "externalBooks": books,
        }
        value, source = self.resolver.external_value(first)
        if source is not None:
            node["value"] = _jsonable(value)
            node["valueSource"] = source
        self.nodes[node_id] = node
        self.input_nodes[label] = node_id
        return node_id

    def ensure_input_node(self, rect: Rect, opaque_label: str | None = None) -> str:
        label = opaque_label or rect.to_a1()
        node_id = self.input_nodes.get(label)
        if node_id:
            return node_id
        if opaque_label is not None:
            node_id = f"x:{opaque_label}"
            self.nodes[node_id] = {
                "id": node_id,
                "kind": "opaque",
                "label": opaque_label,
                "sheet": None,
            }
        else:
            node_id = f"i:{label}"
            node: dict[str, Any] = {
                "id": node_id,
                "kind": "input",
                "label": label,
                "sheet": rect.sheet,
                "addr": label.split("!")[-1],
                "count": rect.ncells,
                "values": _sample_range_values(self.resolver, rect),
            }
            if rect.ncells == 1 and rect.sheet is not None:
                node.update(self.resolver.describe(rect.sheet, rect.r1, rect.c1))
                _enrich_with_table(node, self.table_index, rect.sheet, rect.r1, rect.c1)
            self._link_array_result(node, rect)
            self.nodes[node_id] = node
        self.input_nodes[label] = node_id
        return node_id

    def _link_array_result(self, node: dict, rect: Rect) -> None:
        """A saved child has no formula of its own. Link the declared owner
        before targeted pruning, without materializing the array's cells.
        """
        regions = getattr(self.resolver.engine, "declared_arrays", {})
        if not rect.sheet or not regions:
            return
        matches = (
            area for area in regions.get(rect.sheet, ()) if area.intersects(rect)
        )
        area = next(matches, None)
        if area is None or next(matches, None) is not None:
            return
        owner = self.cell_owner[rect.sheet].get((area.r1, area.c1))
        if owner is None:
            return
        self.add_edge(owner, node["id"], "dep")
        if (
            area.r1 <= rect.r1 <= rect.r2 <= area.r2
            and area.c1 <= rect.c1 <= rect.c2 <= area.c2
        ):
            node["kind"] = "array_result"

    def add_edge(self, src: str, dst: str, kind: str, approx: bool = False) -> None:
        if src == dst:
            return
        key = (src, dst, kind)
        e = self.edges.get(key)
        if e is None:
            self.edges[key] = {
                "id": f"e{len(self.edges)}",
                "source": src,
                "target": dst,
                "kind": kind,
                "approx": approx,
            }
        elif not approx:
            e["approx"] = False

    def resolve_rect_edges(
        self, rect: Rect, node_id: str, kind: str = "dep", *, write: bool = False
    ) -> bool:
        """Wire a referenced range to ``node_id``; say whether it met a node.

        A formula, a name or a query *reads* a range: edges run from precedent to
        ``node_id``. A VBA write *feeds* the range instead, so direction
        reverses, an out-of-bounds range still gets an edge to the address as
        given (a macro can write past the sheet's current extent, unlike a
        read which then has nothing to point at), and a huge range is not
        split against the group boxes it happens to overlap: one aggregate
        edge to the range's input node says "this got written" without
        pretending to know which formulas actually depend on which part.

        A read meets no node when the range lies past the sheet's cells, or
        when a targeted analysis traced none of its cells.
        """
        met = False

        def edge(other: str, approx: bool = False) -> None:
            nonlocal met
            met = True
            if write:
                self.add_edge(node_id, other, kind, approx=approx)
            else:
                self.add_edge(other, node_id, kind, approx=approx)

        sheet = rect.sheet
        if sheet not in self.sheet_dims:
            # A sheet this file does not have, another workbook most often:
            # ``'[1]Annual'!B4`` parses as a sheet name, brackets and all.
            opaque = (
                self.ensure_input_node(rect, opaque_label=rect.to_a1())
                if write
                else self.ensure_opaque_node(rect.to_a1())
            )
            edge(opaque)
            return met
        clipped = rect.clipped(*self.sheet_dims[sheet])
        if clipped is None:
            if not write:
                return met
            clipped = rect
        owners = self.cell_owner.get(sheet, {})
        if self.resolver.reachable is not None:
            candidates = self._reachable_by_sheet[sheet]
            start = bisect_left(candidates, (clipped.r1, clipped.c1))
            end = bisect_right(candidates, (clipped.r2, clipped.c2))
            seen: set[str] = set()
            plain = []
            for row, col in candidates[start:end]:
                if not clipped.c1 <= col <= clipped.c2:
                    continue
                owner = owners.get((row, col))
                if owner is None:
                    plain.append((row, col))
                elif owner not in seen:
                    seen.add(owner)
                    edge(owner)
            for r1, c1, r2, c2 in _target_ranges(plain):
                edge(self.ensure_input_node(Rect(sheet, r1, c1, r2, c2)))
            return met
        if clipped.ncells <= SMALL_RANGE_CELLS:
            seen: set[str] = set()
            has_plain = False
            for r in range(clipped.r1, clipped.r2 + 1):
                for c in range(clipped.c1, clipped.c2 + 1):
                    owner = owners.get((r, c))
                    if owner is None:
                        has_plain = True
                    elif owner not in seen:
                        seen.add(owner)
                        edge(owner)
            if has_plain:
                edge(self.ensure_input_node(clipped))
        elif write:
            edge(self.ensure_input_node(clipped))
        else:
            # Huge range: approximate intersection with node bounding boxes.
            for other_id, grp in self.kept_groups:
                if grp.sheet != sheet:
                    continue
                r1, c1, r2, c2 = grp.bbox
                if clipped.intersects(Rect(sheet, r1, c1, r2, c2)):
                    edge(other_id, approx=True)
            edge(self.ensure_input_node(clipped), approx=True)
        return met

    def build_names(self) -> None:
        """A node per defined name, wired to whatever it points at."""
        wanted_names: set[str] | None = None
        if self.resolver.reachable is not None:
            wanted_names = set()
            for _, grp in self.kept_groups:
                for formula in grp.formulas.values():
                    if is_too_deep(formula):
                        continue
                    try:
                        expr = formula if formula.startswith("=") else "=" + formula
                        refs = _collect_ref_strings(fz.parse(expr).to_dict())
                    except Exception:
                        continue
                    wanted_names.update(ref.upper() for ref in refs)
        for name, targets in self.defined_names.items():
            if wanted_names is not None and name.upper() not in wanted_names:
                continue
            node_id = f"n:{name}"
            self.name_nodes[name.upper()] = node_id
            value_fields: dict[str, Any] = {"value": None}
            if targets:
                first = targets[0]
                if (
                    first.sheet is not None
                    and first.r1 == first.r2
                    and first.c1 == first.c2
                ):
                    value_fields = self.resolver.describe(
                        first.sheet, first.r1, first.c1
                    )
                else:
                    val_samples = _sample_range_values(self.resolver, first)
                    if val_samples:
                        value_fields = {"value": val_samples[0]["value"]}
            self.nodes[node_id] = {
                "id": node_id,
                "kind": "name",
                "label": name,
                "sheet": targets[0].sheet if targets else None,
                "targets": [t.to_a1() for t in targets],
                **value_fields,
            }
            for rect in targets:
                self.resolve_rect_edges(rect, node_id, kind="name")

    def retain_upstream(self, targets: list[tuple[str, int, int]]) -> None:
        """Remove unrelated names, macros and queries from a targeted report.

        Follow incoming provenance edges from the requested cells, retaining
        relevant query loads and macro writes alongside formula precedents.
        Mutate the dictionaries in place: the analyzer already holds them.
        """
        incoming: dict[str, set[str]] = defaultdict(set)
        for edge in self.edges.values():
            incoming[edge["target"]].add(edge["source"])
        wanted = set()
        for sheet, row, col in targets:
            owner = self.cell_owner.get(sheet, {}).get((row, col))
            if owner is not None:
                wanted.add(owner)
            else:
                label = Rect(sheet, row, col, row, col).to_a1()
                node_id = self.input_nodes.get(label)
                if node_id is not None:
                    wanted.add(node_id)
        pending = list(wanted)
        while pending:
            for source in incoming[pending.pop()]:
                if source not in wanted:
                    wanted.add(source)
                    pending.append(source)
        for node_id in list(self.nodes):
            if node_id not in wanted:
                del self.nodes[node_id]
        for edge_id, edge in list(self.edges.items()):
            if edge["source"] not in wanted or edge["target"] not in wanted:
                del self.edges[edge_id]

    def build_formula_nodes(self) -> None:
        """A node per kept formula pattern, wired to its precedents.

        Reported one node at a time: this is where a dense workbook spends
        its minutes, and where a run that looks stuck actually is. A phase
        that prints only when it ends cannot tell anyone that.
        """
        for node_id, grp in _stepped(
            self.reporter.phase("nodes+edges", total=len(self.kept_groups)),
            self.kept_groups,
            "building",
        ):
            rep_r, rep_c = grp.rep
            formula = grp.formulas.get((rep_r, rep_c)) or next(
                iter(grp.formulas.values())
            )
            sheet = grp.sheet
            is_group = len(grp.cells) > 1
            try:
                # An over-deep formula was quarantined before evaluation; it
                # parses fine, but the recursive walks below would hit Python's
                # own recursion limit on it. It keeps a node, not a tree.
                if is_too_deep(formula):
                    raise _TooDeepError
                ast = self.ast_cache.get(formula)
                if ast is None:
                    ast = self.ast_cache[formula] = fz.parse(
                        formula if formula.startswith("=") else "=" + formula
                    )
                ast_dict = typed_ast_dict(ast)
                refs = _collect_ref_strings(ast_dict)
                range_ends = _range_end_refs(ast_dict)
            except Exception:
                ast, ast_dict, refs, range_ends = None, None, [], set()
            rmin, cmin, rmax, cmax = grp.bbox
            agg_rects: list[Rect] = []
            table_reads: list[tuple[str, list[Rect]]] = []
            for ref in refs:
                detail = parse_ref_detailed(ref, default_sheet=sheet)
                if (
                    detail is None
                    and self.table_resolver is not None
                    # ``Table[Jan]:Table[Mar]`` reads February too, which
                    # neither end says: what a range is written with stays
                    # named, ``INDEX(Table[Jan], 1)`` as an end included.
                    and ref not in range_ends
                ):
                    # A table reference reads the declared table's cells. Its
                    # rectangles are already those of every cell of the group:
                    # they are not stretched like a relative A1 reference.
                    reads = member_rectangles(
                        self.table_resolver, ref, sheet, grp.cells
                    )
                    if reads is not None:
                        rectangles, complete = reads
                        table_reads.append((ref, rectangles))
                        if not complete:
                            # What the resolver refused stays named as written.
                            self.add_edge(self.ensure_opaque_node(ref), node_id, "dep")
                        continue
                if detail is None:
                    up = ref.upper()
                    if up in self.name_nodes:
                        self.add_edge(self.name_nodes[up], node_id, "name")
                    else:
                        self.add_edge(self.ensure_opaque_node(ref), node_id, "dep")
                    continue
                rect = (
                    stretch_ref(detail, rep_r, rep_c, (rmin, rmax), (cmin, cmax))
                    if is_group
                    else detail.rect
                )
                agg_rects.append(rect)

            table_rects = [rect for _ref, rects in table_reads for rect in rects]
            if is_group and (agg_rects or table_rects):
                # A group whose stretched references overlap its own cells is
                # chained through itself: ``=R[-1]C+1`` down a column is one
                # group on the graph but a chain as deep as it is long.
                bbox_rect = Rect(sheet, rmin, cmin, rmax, cmax)
                chained = any(
                    rect.sheet == sheet and rect.intersects(bbox_rect)
                    for rect in agg_rects
                )
                if not chained:
                    # A table rectangle is what the cells read, not a box
                    # stretched over them: the box of two tables side by side
                    # covers columns neither formula reads. Ask the cells.
                    near = [
                        rect
                        for rect in table_rects
                        if rect.sheet == sheet and rect.intersects(bbox_rect)
                    ]
                    chained = any(
                        rect.r1 <= row <= rect.r2 and rect.c1 <= column <= rect.c2
                        for rect in near
                        for row, column in grp.cells
                    )
                if chained:
                    self.intra_chain = max(self.intra_chain, len(grp.cells))

            met = {
                rect: self.resolve_rect_edges(rect, node_id)
                for rect in _merge_rects(agg_rects + table_rects)
            }
            for ref, rectangles in table_reads:
                if not any(met[rect] for rect in rectangles):
                    # None of the cells it reads is on the graph: a table
                    # without cells, or cells a targeted analysis did not
                    # trace. The reference stays named rather than vanish.
                    self.add_edge(self.ensure_opaque_node(ref), node_id, "dep")

            value_fields = self.resolver.describe(sheet, rep_r, rep_c, formula)
            samples = None
            if is_group:
                samples = [
                    {
                        "addr": a1(r, c),
                        **self.resolver.describe(sheet, r, c, grp.formulas.get((r, c))),
                    }
                    for r, c in _spread_cells(grp.cells, MAX_VALUE_SAMPLE)
                ]
                # A group stands for every cell it folds: its verdict is the
                # worst of the representative cell and the sampled ones. Taken
                # from the representative alone, it can say "matches" over a
                # sample that drifted, giving a green banner on a red row. Cells with
                # no recorded verdict (nothing cached to compare against) simply
                # do not vote: an uncomparable cell must not downgrade a group,
                # and a group with no verdict anywhere stays without one.
                rank = {"same": 0, "format": 1, "differ": 2}
                verdicts = [value_fields.get("cachedAgreement")] + [
                    s.get("cachedAgreement") for s in samples
                ]
                known = [v for v in verdicts if v in rank]
                if known:
                    value_fields["groupCachedAgreement"] = max(
                        known, key=rank.__getitem__
                    )

            steps = None
            # A volatile cell is shown as *not* recalculated, so decomposing it
            # would contradict its own card: every step under `=TODAY()+7`
            # would carry a figure computed from today's clock.
            if (
                ast_dict is not None
                and value_fields.get("valueSource") != "volatile"
                and (sheet, rep_r, rep_c) not in self.resolver.unavailable
            ):
                # The root step is the formula itself: when the engine computed
                # the cell, its value is that step's value and needs no
                # scratch pass.
                root_value = (
                    value_fields["value"]
                    if value_fields.get("valueSource") == "engine"
                    else None
                )
                step_exprs = _collect_step_exprs(
                    ast_dict, skip_root=root_value is not None
                )
                if step_exprs:
                    self.resolver.preload_steps(step_exprs, sheet)
                steps = _decompose(
                    ast_dict,
                    sheet,
                    self.resolver,
                    self.defined_names,
                    root_value=root_value,
                )

            node: dict[str, Any] = {
                "id": node_id,
                "kind": "group" if is_group else "cell",
                "sheet": sheet,
                "addr": a1(rep_r, rep_c),
                "label": (
                    f"{sheet}!{a1(rep_r, rep_c)}"
                    + (f" x{len(grp.cells)}" if is_group else "")
                ),
                "formula": formula if formula.startswith("=") else "=" + formula,
                "r1c1": grp.r1c1,
                "count": len(grp.cells),
                "bbox": _bbox_a1(grp),
                **value_fields,
                "samples": samples,
                "steps": steps,
            }
            books = self.resolver.external_books(formula)
            if books:
                node["externalBooks"] = books
            _enrich_with_table(node, self.table_index, sheet, rep_r, rep_c)
            self.nodes[node_id] = node

    def build_vba(
        self, data: bytes, filename: str, refs_dir: str | Path | None
    ) -> None:
        """Nodes for every VBA procedure, wired by call and by cell access."""
        module_origins: dict[str, dict] = {}
        external_modules: set[str] = set()
        self.vba_modules = extract_vba_modules(
            data, filename, self.warnings, provenance=module_origins
        )
        self.vba_procs: list[VbaProc] = (
            analyze_vba(self.vba_modules) if self.vba_modules else []
        )
        # Code a workbook calls often does not live in it: an .xlam add-in
        # holds the functions, and the workbook only names them. Given the
        # folder, that code is read too, and each module says which file it
        # came from.
        if refs_dir is not None:
            for addin in macro_files(Path(refs_dir)):
                extra_origins: dict[str, dict] = {}
                extra = extract_vba_modules(
                    addin.read_bytes(),
                    addin.name,
                    self.warnings,
                    provenance=extra_origins,
                )
                if not extra:
                    continue
                origin = {f"{addin.name}:{name}": code for name, code in extra.items()}
                self.vba_modules.update(origin)
                external_modules.update(origin)
                module_origins.update(
                    {
                        f"{addin.name}:{name}": info
                        for name, info in extra_origins.items()
                    }
                )
                for proc in analyze_vba(extra):
                    proc.module = f"{addin.name}:{proc.module}"
                    proc.calls = [
                        f"{addin.name}:{callee}" if "." in callee else callee
                        for callee in proc.calls
                    ]
                    self.vba_procs.append(proc)
        # Node ids keep the declared spelling, but both lookups are keyed on
        # the lowercased name: VBA is case-insensitive, so Module1.Taux and
        # module1.TAUX designate the same procedure. proc_ids resolves a
        # qualified name, procs_by_name the unqualified ones _find_calls
        # reports.
        multiplicity = Counter(f"{p.module}.{p.name}".lower() for p in self.vba_procs)
        scoped_ids: dict[str, dict[str, str | None]] = defaultdict(dict)
        scoped_names: dict[str, dict[str, list[str]]] = defaultdict(
            lambda: defaultdict(list)
        )
        source_ids: dict[int, str] = {}
        for proc in self.vba_procs:
            qualified = f"{proc.module}.{proc.name}"
            pid = f"vp:{qualified}"
            scope = module_origins.get(proc.module, {}).get("sourceFile", filename)
            duplicate = multiplicity[qualified.lower()] > 1
            if duplicate:
                pid += f"@{proc.kind.replace(' ', '')}:{proc.line_start}"
            source_ids[id(proc)] = pid
            scoped_ids[scope][qualified.lower()] = None if duplicate else pid
            scoped_names[scope][proc.name.lower()].append(qualified.lower())
            self.nodes[pid] = {
                "id": pid,
                "kind": "vba",
                "label": f"{proc.module}.{proc.name}",
                "sheet": None,
                "module": proc.module,
                "proc": proc.name,
                "procKind": proc.kind,
                "lines": [proc.line_start, proc.line_end],
                "code": proc.code[:MAX_VBA_CODE_CHARS],
                "vbaProvenance": {
                    **module_origins.get(proc.module, {}),
                    "procedureSha256": hashlib.sha256(proc.code.encode()).hexdigest(),
                    "codeTruncated": len(proc.code) > MAX_VBA_CODE_CHARS,
                    "totalCodeCharacters": len(proc.code),
                    "referenceSemantics": (
                        "static heuristic literals; only explicit ThisWorkbook "
                        "in the source workbook can bind to its cells; bare, "
                        "ActiveWorkbook, alias and add-in references remain "
                        "unresolved, never proof of runtime binding"
                    ),
                },
            }
        for proc in self.vba_procs:
            pid = source_ids[id(proc)]
            scope = module_origins.get(proc.module, {}).get("sourceFile", filename)
            for callee in proc.calls:
                target = _resolve_call(
                    callee, proc.module, scoped_ids[scope], scoped_names[scope]
                )
                if target is not None:
                    self.add_edge(pid, target, "call")
                else:
                    self.warnings.append(
                        f"Unresolved or ambiguous static VBA call in {scope}: "
                        f"{proc.module}.{proc.name} -> {callee}"
                    )
            for ref in proc.refs:
                detail = parse_ref_detailed(ref.ref, default_sheet=ref.sheet)
                ambiguous_book = (
                    ref.workbook is None or ref.workbook.lower() != "thisworkbook"
                )
                if (
                    proc.module in external_modules
                    or ambiguous_book
                    or detail is None
                    or detail.rect.sheet is None
                ):
                    opaque_id = self.ensure_input_node(
                        Rect(None, 1, 1, 1, 1),
                        opaque_label=(
                            "VBA:"
                            + (
                                f"{scope}:"
                                if proc.module in external_modules or ambiguous_book
                                else ""
                            )
                            + (f"{ref.workbook}:" if ref.workbook else "")
                            + f"{ref.sheet or '?'}!{ref.ref}"
                        ),
                    )
                    if ref.access == "write":
                        self.add_edge(pid, opaque_id, "vba-write")
                    else:
                        self.add_edge(opaque_id, pid, "vba-read")
                    continue
                if ref.access == "write":
                    self.resolve_rect_edges(
                        detail.rect, pid, kind="vba-write", write=True
                    )
                else:
                    self.resolve_rect_edges(detail.rect, pid, kind="vba-read")

        for edge in self.edges.values():
            if edge["kind"] in {"call", "vba-read", "vba-write"}:
                edge["scope"] = "static_vba_heuristic"
                edge["approx"] = True

    def build_queries(self, queries: list[Query]) -> None:
        """A node per Power Query query, wired to its sources and loads."""
        # Keyed on the exact name: M is case-sensitive, so folding here would
        # let two queries that differ only in case collapse onto one node.
        query_ids = {q.name: f"q:{q.name}" for q in queries}
        tables_by_name = {
            table["name"].casefold(): (sheet, table["ref"])
            for sheet, entries in self.table_index.items()
            for table in entries
            if table.get("name") and table.get("ref")
        }

        for query in queries:
            qid = query_ids[query.name]
            self.nodes[qid] = {
                "id": qid,
                "kind": "query",
                "label": query.name,
                "sheet": query.loaded_to[0].sheet if query.loaded_to else None,
                "code": query.source[:MAX_QUERY_CODE_CHARS],
                "loadedTo": [d.as_dict() for d in query.loaded_to],
                "sources": [s.as_dict() for s in query.sources],
            }
        for query in queries:
            qid = query_ids[query.name]
            for source in query.sources:
                if source.kind == "query":
                    upstream = query_ids.get(source.target)
                    if upstream is not None:
                        self.add_edge(upstream, qid, "query")
                    continue
                if source.kind == "table":
                    # ``Excel.CurrentWorkbook`` reads a table or a defined
                    # name of this very file: that end of the link is in the
                    # graph already.
                    placed = tables_by_name.get(source.target.casefold())
                    if placed is not None:
                        rect = parse_ref(placed[1], default_sheet=placed[0])
                        if rect is not None:
                            self.resolve_rect_edges(rect, qid, kind="query")
                            continue
                    named = self.name_nodes.get(source.target.upper())
                    if named is not None:
                        self.add_edge(named, qid, "query")
                        continue
                self.add_edge(self._query_source_node(source), qid, "query")
            for destination in query.loaded_to:
                rect = (
                    parse_ref(destination.ref, default_sheet=destination.sheet)
                    if destination.ref
                    else None
                )
                if rect is not None:
                    if self.resolver.reachable is not None:
                        self.resolve_rect_edges(
                            rect, qid, kind="query-load", write=True
                        )
                    else:
                        self.add_edge(qid, self.ensure_input_node(rect), "query-load")

    def _query_source_node(self, source: QuerySource) -> str:
        """A node for something a query reads that is not in this workbook."""
        node_id = self.ensure_input_node(
            Rect(None, 1, 1, 1, 1), opaque_label=source.target
        )
        self.nodes[node_id].setdefault("sourceKind", source.kind)
        self.nodes[node_id].setdefault("function", source.function)
        return node_id
