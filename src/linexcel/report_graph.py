"""The whole of a workbook on one bounded graph, as ``linexcel analyze`` writes it.

Everything comes from the index that the questions of ``linexcel.queries`` read:
a node stands for a formula and its copies, its sources are the ones the index
holds for each of these cells, and its results are those of ``calc``
(``linexcel.lazy_batch``). Runs in the isolated worker of ``linexcel serve``.

What a limit leaves out is counted in ``meta.analysisCoverage.omissions`` and
said in ``meta.warnings``, with the option that raises it.
"""

from __future__ import annotations

import datetime
import json
import re
import time
from collections import Counter, defaultdict
from collections.abc import Callable, Iterable, Iterator
from dataclasses import dataclass, field, replace
from itertools import chain
from typing import Any

import formualizer as fz
from openpyxl.utils.cell import coordinate_to_tuple

from linexcel.decompose import decompose, step_expressions, typed_ast_dict
from linexcel.facts import MAX_NOTES, relabelled, short
from linexcel.highlights import cell_label
from linexcel.lazy import tiles
from linexcel.lazy_batch import Reading, Results, unbound_references
from linexcel.lazy_store import WorkbookIndex
from linexcel.link_facts import NAMES_NOTE, QUERIES_NOTE
from linexcel.refs import Rect, a1, parse_ref
from linexcel.rewrite import canonical_r1c1
from linexcel.values import (
    EPOCH_EARLY_1900,
    readings_agree,
    serial_to_date_text,
    serial_to_time_text,
)

#: Detailed formulas of a sheet, and of the workbook; the others are counted.
MAX_NODES_PER_SHEET = 400
DEFAULT_NODES = 2_000
MAX_NODES = 20_000
#: Cells of a copied formula whose result is shown, spread from first to last.
MAX_SAMPLES = 5
#: Separate places one node may read before they are drawn as one area.
MAX_PLACES = 60
#: Ranges that side by side are still taken for the arguments of one function.
MAX_ARGUMENTS = 8
MAX_CODE_CHARS = 6_000
#: Differences named one by one in the warnings.
MAX_LISTED = 10
_MILLISECONDS = 86_400_000

_VBA_REFERENCES = (
    "static heuristic literals; only explicit ThisWorkbook in the source workbook can "
    "bind to its cells; bare, ActiveWorkbook, alias and add-in references remain "
    "unresolved, never proof of runtime binding"
)

Cell = tuple[int, int]
Bounds = tuple[int, int, int, int]


@dataclass
class _Group:
    """A formula and its copies on one sheet."""

    sheet: str
    count: int
    first: Cell
    r1c1: str
    #: Its pattern in the index, or its cells when they are known one by one.
    pattern: str | None = None
    cells: list[Cell] = field(default_factory=list)
    id: str = ""

    @property
    def name(self) -> str:
        place = f"{self.sheet}!{a1(*self.first)}"
        return f"c:{place}" if self.count == 1 else f"g:{place}#{self.count}"


@dataclass(frozen=True)
class Limits:
    """What a report may hold, and how long its results may take."""

    nodes: int = DEFAULT_NODES
    nodes_per_sheet: int = MAX_NODES_PER_SHEET
    #: Of each sheet, row by row, those whose formulas are drawn: an option of
    #: the Python API that linexcel 2.0 removes.
    cells_per_sheet: int | None = None
    #: ``False`` shows saved values only.
    calculate: bool = True
    #: Asked between two calculations: results first, then their parts.
    out_of_time: Callable[[], bool] = lambda: False
    steps_out_of_time: Callable[[], bool] = lambda: False


def run(
    store: WorkbookIndex,
    question: dict[str, Any],
    out_of_time: Callable[[], bool] = lambda: False,
    steps_out_of_time: Callable[[], bool] = lambda: False,
) -> dict[str, Any]:
    """The graph that ``analyzer`` asks for, with the time each phase took."""
    from linexcel.semantic_checks import annotate_semantic_risks

    seconds: dict[str, float] = {}
    started = last = time.monotonic()
    current = "start"

    def phase(name: str) -> None:
        nonlocal current, last
        now = time.monotonic()
        seconds[current] = round(now - last, 3)
        current, last = name, now

    if question.get("stepSeconds") is not None:
        most = question["stepSeconds"]

        def steps_over() -> bool:
            return time.monotonic() - last >= most or steps_out_of_time()
    else:
        steps_over = steps_out_of_time
    asked = question["nodes"], question["nodesPerSheet"]
    graph = build(
        store,
        question["targets"],
        Limits(
            DEFAULT_NODES if asked[0] is None else asked[0],
            MAX_NODES_PER_SHEET if asked[1] is None else asked[1],
            question.get("cellsPerSheet"),
            not question.get("savedOnly"),
            out_of_time,
            steps_over,
        ),
        phase,
    )
    annotate_semantic_risks(graph)
    phase("end")
    del seconds["start"]
    seconds["report"] = round(time.monotonic() - started, 3)
    graph["meta"]["phaseSeconds"] = seconds
    return graph


def build(
    store: WorkbookIndex,
    targets: Iterable[str] = (),
    limits: Limits = Limits(),
    phase: Callable[[str], None] = lambda _: None,
) -> dict[str, Any]:
    """The graph of an indexed workbook, or of what its ``targets`` read."""
    report = _Report(store, tuple(targets), limits)
    phase("formulas")
    report.select()
    phase("lineage")
    report.names()
    for group in report.kept:
        report.sources(group)
    phase("macros and queries")
    report.macros()
    report.queries()
    if report.targets:
        report.keep_upstream()
    else:
        report.spread_writes()
    phase("results")
    report.results()
    phase("steps")
    report.steps()
    phase("graph")
    return report.graph()


class _Report:
    def __init__(self, store: WorkbookIndex, targets: tuple[str, ...], limits: Limits):
        self.store, self.targets, self.limits = store, targets, limits
        self.meta = store.meta
        self.local = {sheet["name"] for sheet in self.meta["sheetDetails"]}
        self.nodes: dict[str, dict[str, Any]] = {}
        self.edges: dict[tuple[str, str, str], dict[str, Any]] = {}
        self.warnings: list[str] = []
        self.omissions: list[dict[str, Any]] = []
        self.kept: list[_Group] = []
        self._owner: dict[str, str] = {}
        self._first: dict[str, Rect] = {}
        self._reached: set[str] | None = None
        self._named: dict[str, str] = {}
        self._extents: dict[str, Cell] = {}
        self._members: dict[tuple[str | None, Bounds], tuple[set[str], int]] = {}
        self._tables = _tables(store)
        self._results = Results(store, limits.out_of_time)

    # Formulas and their copies ----------------------------------------------

    def select(self) -> None:
        """The formulas that get a node of their own, the most copied first."""
        by_sheet: dict[str, list[_Group]] = defaultdict(list)
        groups = self._groups()
        if self.limits.cells_per_sheet is not None:
            groups = self._among_first_cells(groups, self.limits.cells_per_sheet)
        for group in groups:
            by_sheet[group.sheet].append(group)
        for groups in by_sheet.values():
            groups.sort(key=lambda group: (-group.count, group.first))
        share = _share(
            [min(len(g), self.limits.nodes_per_sheet) for g in by_sheet.values()],
            self.limits.nodes,
        )
        for sheet, kept in zip(by_sheet, share, strict=True):
            groups = by_sheet[sheet]
            for group in groups[:kept]:
                group.first = self._samples(group)[0]
                group.id = group.name
                self.kept.append(group)
                self._first[group.id] = Rect(sheet, *group.first, *group.first)
            if left := groups[kept:]:
                self._leave_out(sheet, left, kept < self.limits.nodes_per_sheet)
            for group in groups:
                for pattern in self._patterns_of(group):
                    self._owner[pattern] = group.id

    def _leave_out(self, sheet: str, groups: list[_Group], total: bool) -> None:
        cells = sum(group.count for group in groups)
        node_id = f"misc:{sheet}"
        self.nodes[node_id] = {
            "id": node_id,
            "kind": "misc",
            "sheet": sheet,
            "label": f"{len(groups)} other patterns ({cells} cells)",
            "count": cells,
            "patterns": len(groups),
        }
        for group in groups:
            group.id = node_id
        limit = (
            f"--nodes {self.limits.nodes} for the workbook, which can be raised"
            if total
            else f"{self.limits.nodes_per_sheet} a sheet"
        )
        self.warnings.append(
            f"Sheet '{sheet}': {len(groups)} formula patterns aggregated into a "
            f"'misc' node (limit {limit}). linexcel trace and cell still answer "
            "for each of their cells"
        )
        self.omissions.append(
            {
                "phase": "graph",
                "reason": "node_limit",
                "sheet": sheet,
                "omittedPatterns": len(groups),
                "omittedCells": cells,
                "nodeIds": [node_id],
            }
        )

    def _groups(self) -> Iterator[_Group]:
        if self.targets:
            yield from self._reached_groups()
            return
        # A formula the index could not compare with its neighbours stands
        # alone there. Its text, made relative, still tells its copies.
        alone: dict[tuple[str, str], _Group] = {}
        self._alone: dict[int, list[str]] = {}
        for pattern, sheet, count, data in self.store.db.execute(
            "SELECT id,sheet,member_count,data FROM patterns ORDER BY rowid"
        ):
            if sheet not in self.local:
                continue  # A formula of another workbook is not one of this one.
            found = json.loads(data)
            first = _place(found["representativeId"])
            signature = found["signature"].removeprefix("=")
            if found["status"] == "canonical":
                yield _Group(sheet, count, first, signature, pattern=pattern)
                continue
            key = canonical_r1c1(found["representativeFormula"], *first)
            group = alone.setdefault((sheet, key), _Group(sheet, 0, first, key))
            group.count += 1
            group.cells.append(first)
            self._alone.setdefault(id(group), []).append(pattern)
        for group in alone.values():
            group.cells.sort()
            group.first = group.cells[0]
            yield group

    def _among_first_cells(
        self, groups: Iterable[_Group], most: int
    ) -> Iterator[_Group]:
        """The formulas among the first cells of their sheet, row by row.

        What targets read is wherever it is: it is counted, and taken whole.
        """
        left: Counter[str] = Counter()
        counted: Counter[str] = Counter()
        for group in groups:
            cells = group.cells or list(self.store.copies(group.pattern))
            if self.targets:
                counted[group.sheet] += len(cells)
                if counted[group.sheet] > most:
                    raise ValueError(
                        f"Sheet '{group.sheet}' has more than max_cells_per_sheet="
                        f"{most:,} formulas that the targets read: raise the limit to "
                        "keep the complete traced lineage"
                    )
                yield group
                continue
            rows, rest = divmod(most, self._extent(group.sheet)[1])
            within = [c for c in cells if c <= (rows, 1 << 14) or c <= (rows + 1, rest)]
            left[group.sheet] += len(cells) - len(within)
            if within:
                patterns = self._patterns_of(group)
                kept = _Group(
                    group.sheet, len(within), within[0], group.r1c1, cells=within
                )
                self._alone[id(kept)] = patterns
                yield kept
        for sheet, cells in left.items():
            if cells:
                self.warnings.append(
                    f"Sheet '{sheet}': {cells} formulas lie past its first {most:,} "
                    "cells (max_cells_per_sheet) and are missing from the lineage"
                )
                self.omissions.append(
                    {
                        "phase": "extraction",
                        "reason": "cell_limit",
                        "sheet": sheet,
                        "omittedFormulaCount": cells,
                    }
                )

    def _patterns_of(self, group: _Group) -> list[str]:
        return [group.pattern] if group.pattern else self._alone[id(group)]

    def _reached_groups(self) -> Iterator[_Group]:
        """The same, for the cells that the targets depend on."""
        self._reached, self._alone = self._upstream(), {}
        groups: dict[tuple[str, str], _Group] = {}
        for node_id in self._reached:
            row = self.store.formula_pattern(node_id)
            if row is None or row[0] not in self.local:
                continue
            sheet, *cell, pattern, data = row
            found = json.loads(data)
            key = (
                found["signature"].removeprefix("=")
                if found["status"] == "canonical"
                else canonical_r1c1(found["representativeFormula"], *cell)
            )
            group = groups.setdefault((sheet, key), _Group(sheet, 0, (0, 0), key))
            group.cells.append(tuple(cell))
            patterns = self._alone.setdefault(id(group), [])
            if pattern not in patterns[-1:]:
                patterns.append(pattern)
        for group in groups.values():
            group.cells.sort()
            group.count, group.first = len(group.cells), group.cells[0]
            yield group

    def _upstream(self) -> set[str]:
        """The formulas the targets read, however far, and their own."""
        reached: set[str] = set()
        seen, pending = set(self.targets), list(self.targets)
        while pending:
            name = pending.pop()
            node = self.store.get(name) or self.store.implicit_array_member(name)
            if node is None:
                continue
            found = list(node["dependencies"])
            if node["kind"] == "cell":
                reached.add(name)
            elif node["kind"] == "range":
                found += self.store.range_members(
                    node["sheet"], node["bounds"], kind="calculated"
                )
            for source in found:
                if source not in seen:
                    seen.add(source)
                    pending.append(source)
        return reached

    # What each one reads ----------------------------------------------------

    def sources(self, group: _Group) -> None:
        """Link a formula to all that its copies read, taken from the index."""
        cells: dict[str, list[Cell]] = defaultdict(list)
        areas: dict[str, list[Bounds]] = defaultdict(list)
        outside: dict[str, list[tuple[Rect, str, dict[str, Any]]]] = defaultdict(list)
        order = _Order(self, group)
        # Here, in the order of the file; its values come last.
        self.nodes[group.id] = {"id": group.id, "kind": "cell", "label": group.id}
        spans: list[tuple[str | None, str, str | None]] = []
        for kind, source, owner in chain(self._read_by(group), _drained(spans)):
            if kind == "cell" and owner in self._owner:
                order.formula(self._owner[owner])
            elif kind == "name":
                order.named(source, self._name(source), "name")
            elif kind in {None, "input", "array_result"} and not _foreign(source):
                sheet, cell = _located(source)
                cells[sheet].append(cell)
            else:
                node = self.store.get(source) or {}
                if kind == "range" and not node.get("external"):
                    areas[node["sheet"]].append(tuple(node["bounds"]))
                elif kind == "sheet_span":
                    spans += [
                        self.store.source_of(name) for name in node["dependencies"]
                    ]
                elif group.count > 1 and (rect := _written_place(source, node)):
                    outside[rect.sheet or ""].append((rect, source, node))
                else:
                    order.named(source, self._outside(source, node))
        for written in self._unresolved_in(group):
            order.named(written, self._outside(written, {}))
        along = self._along(group)
        for sheet in dict.fromkeys([*cells, *areas]):
            # What is copied down reads each column apart, as it is written.
            wide = _united(areas.get(sheet, []), along)
            singles = [(*cell, *cell) for cell in cells.get(sheet, [])]
            if group.count > 1:
                # A range may be one cell long where the formula was first written.
                alone = [c for c in singles if not any(_inside(c, w) for w in wide)]
                singles = _runs([cell[:2] for cell in alone], along)
            places, approximate = self._few([*singles, *wide], group, sheet)
            for place in places:
                rect = Rect(sheet, *place)
                order.area(rect, self._within(rect), approximate)
        for sheet, found in outside.items():
            named = {(r.r1, r.c1, r.r2, r.c2): (name, node) for r, name, node in found}
            lone = [place[:2] for place in named if place[:2] == place[2:]]
            wide = [place for place in named if place[:2] != place[2:]]
            places, approximate = self._few([*_runs(lone, along), *wide], group, sheet)
            for place in places:
                name, node = named.get(place) or found[0][1:]
                rect = Rect(sheet, *place)
                order.area(rect, [self._outside(name, node, rect)], approximate)
        for source, kind, approximate in order.sources():
            self._link(source, group.id, kind, approximate)

    def _unresolved_in(self, group: _Group) -> list[str]:
        """The references that the index has no node for, as they are written."""
        if group.pattern:
            return []  # It is only compared with others once all are resolved.
        found: dict[str, None] = {}
        for cell in group.cells:
            node = self._cell(group.sheet, cell)
            if node["diagnostics"]:
                found.update(dict.fromkeys(unbound_references(node)))
                for said in node.get("capabilityDiagnostics", ()):
                    if reference := said.get("reference"):
                        found[reference] = None
        return list(found)

    def _along(self, group: _Group) -> str:
        """Which way a formula was copied, in blocks of one line only."""
        r1, c1, r2, c2 = self._box(group)
        if c1 == c2 or r1 == r2:
            return "rows" if c1 == c2 else "columns"
        if group.pattern and group.count == (r2 - r1 + 1) * (c2 - c1 + 1):
            return ""
        blocks = tiles(group.cells or self.store.copies(group.pattern))
        if all(c1 == c2 for _, c1, _, c2 in blocks):
            return "rows"
        return "columns" if all(r1 == r2 for r1, _, r2, _ in blocks) else ""

    def _few(
        self, places: list[Bounds], group: _Group, sheet: str
    ) -> tuple[list[Bounds], bool]:
        """The places, or one area around them and ``True`` when they are many."""
        places = list(dict.fromkeys(places))
        if len(places) <= MAX_PLACES:
            return places, False
        self.omissions.append(
            {
                "phase": "graph",
                "reason": "source_limit",
                "nodeIds": [group.id],
                "sheet": sheet,
                "places": len(places),
            }
        )
        return [_around(places)], True

    def _read_by(self, group: _Group) -> Iterator[tuple[str | None, str, str | None]]:
        """``(kind, source, its pattern)`` of what the copies read."""
        if group.pattern:
            yield from self.store.copies_sources(group.pattern)
            return
        for cell in group.cells:
            yield from self.store.sources(Rect(group.sheet, *cell, *cell).to_a1())

    def _reads(
        self,
        rect: Rect,
        reader: str,
        kind: str = "dep",
        *,
        write: bool = False,
        approximate: bool = False,
    ) -> None:
        """Link a place of this workbook to what reads it, or what writes there."""
        for other in self._within(rect):
            pair = (reader, other) if write else (other, reader)
            self._link(*pair, kind, approximate)

    def _within(self, rect: Rect) -> list[str]:
        """The nodes of a place: its formulas row by row, then the rest of it."""
        last_row, last_column = self._extent(rect.sheet)
        rect = rect.clipped(last_row, last_column) or rect
        owners, formulas = self._formulas_in(rect)
        found = sorted(owners, key=self._reading_order)
        return found + ([self._input(rect)] if formulas < rect.ncells else [])

    def place_of(self, node_id: str) -> Rect | None:
        """The first cell of a formula, if it has a node of its own."""
        return self._first.get(node_id)

    def _reading_order(self, node_id: str) -> tuple[bool, int, int, str]:
        place = self._first.get(node_id)
        return (False, place.r1, place.c1, "") if place else (True, 0, 0, node_id)

    def _formulas_in(self, rect: Rect) -> tuple[set[str], int]:
        key = (rect.sheet, (rect.r1, rect.c1, rect.r2, rect.c2))
        if key not in self._members:
            owners, cells = set(), 0
            for pattern, count in self.store.patterns_in(*key):
                cells += count
                if pattern in self._owner:
                    owners.add(self._owner[pattern])
            self._members[key] = owners, cells
        return self._members[key]

    def _extent(self, sheet: str | None) -> Cell:
        """The last row and the last column that hold a cell."""
        if sheet is None:
            return 1, 1
        if sheet not in self._extents:
            self._extents[sheet] = (
                self.store.last_row(sheet) or 1,
                self.store.last_column(sheet) or 1,
            )
        return self._extents[sheet]

    def _link(
        self, source: str, target: str, kind: str = "dep", approximate: bool = False
    ) -> None:
        if source == target:
            return
        edge = self.edges.setdefault(
            (source, target, kind),
            {
                "id": f"e{len(self.edges)}",
                "source": source,
                "target": target,
                "kind": kind,
                "approx": approximate,
            },
        )
        edge["approx"] = edge["approx"] and approximate

    def _input(self, rect: Rect) -> str:
        """The node of a place that holds more than formulas."""
        label = rect.to_a1()
        node_id = f"i:{label}"
        if node_id in self.nodes:
            return node_id
        node: dict[str, Any] = {
            "id": node_id,
            "kind": "input",
            "label": label,
            "sheet": rect.sheet,
            "addr": label.rpartition("!")[2],
            "count": rect.ncells,
            "values": [],
        }
        self.nodes[node_id] = node
        bounds = (rect.r1, rect.c1, rect.r2, rect.c2)
        anchors = self.store.array_anchors(rect.sheet, bounds, limit=2)
        if len(anchors) == 1:
            # The cells an array formula fills have none of their own.
            _, _, pattern = self.store.source_of(anchors[0])
            if owner := self._owner.get(pattern or ""):
                self._link(owner, node_id)
            place = self.store.get(anchors[0]) or {}
            if _inside(bounds, place.get("arrayBounds")):
                node["kind"] = "array_result"
        return node_id

    def names(self) -> None:
        """A node for each defined name, with what it points at."""
        if self._reached is not None:
            return  # Those that a kept formula reads get one as they are met.
        found = list(self.store.defined_names())
        for name in found[: self.limits.nodes]:
            self._name(name)
        if left := len(found) - self.limits.nodes:
            if left > 0:
                self.warnings.append(
                    f"{left} defined names have no node of their own unless a "
                    f"formula shown reads them (limit --nodes {self.limits.nodes}, "
                    "which can be raised)"
                )
                self.omissions.append(
                    {"phase": "names", "reason": "node_limit", "omittedNames": left}
                )

    def _name(self, name: str) -> str:
        if name in self._named:
            return self._named[name]
        node = self.store.get(name) or {}
        label = node.get("name", name)
        node_id = f"n:{label}"
        if node_id in self.nodes:
            # The same name on a sheet of its own.
            label = f"{node.get('sheet')}!{label}"
            node_id = f"n:{label}"
        self._named[name] = node_id
        shown = self.nodes[node_id] = {
            "id": node_id,
            "kind": "name",
            "label": label,
            "sheet": node.get("sheet"),
            "targets": (places := []),
            "expression": node.get("formula"),
            "value": node.get("value"),
        }
        for source in node.get("dependencies", ()):
            kind, _, _ = self.store.source_of(source)
            found = self.store.get(source) or {}
            if kind == "name":
                self._link(self._name(source), node_id, "name")
            elif kind == "unresolved" or found.get("external"):
                self._link(self._outside(source, found), node_id, "name")
            else:
                if bounds := found.get("bounds"):
                    rect = Rect(found["sheet"], *bounds)
                else:
                    sheet, cell = _located(source)
                    rect = Rect(sheet, *cell, *cell)
                places.append(rect.to_a1())
                shown["sheet"] = shown["sheet"] or rect.sheet
                self._reads(rect, node_id, "name")
        return node_id

    def _outside(
        self, name: str, node: dict[str, Any], place: Rect | None = None
    ) -> str:
        """The node of what the index cannot follow, named as it is written.

        ``place`` is all that the copies of a formula read there.
        """
        if not node.get("external"):
            label = place.to_a1() if place else node.get("reference") or name
            node_id = f"x:{label}"
            self.nodes.setdefault(
                node_id,
                {"id": node_id, "kind": "opaque", "label": label, "sheet": None},
            )
            return node_id
        own = name.split(":", 2)[2].rpartition("!")[2]
        address = replace(place, sheet=None).to_a1() if place else own
        label = f"[{node['sourceFile']}]{node['sourceSheet']}!{address}"
        node_id = f"x:{label}"
        if node_id not in self.nodes:
            fact = self._link_of(name)
            shown = self.nodes[node_id] = {
                "id": node_id,
                "kind": "opaque",
                "label": label,
                "sheet": None,
                "ref": node.get("reference"),
                "externalBooks": [self._book(fact)] if fact else [],
            }
            kept = (fact or {}).get("cached", [])
            if address != own:
                pass  # Several cells have no single value.
            elif node["kind"] != "unresolved":
                shown["valueSource"] = "external"
                shown["value"] = node.get("value")
            elif len(kept) == 1 and kept[0]["value"] is not None:
                shown["valueSource"] = "external-cache"
                shown["value"] = kept[0]["value"]
        return node_id

    def _link_of(self, name: str) -> dict[str, Any] | None:
        """What the file says of a place in another workbook."""
        for (reader,) in self.store.db.execute(
            "SELECT target FROM edges WHERE source=? LIMIT 1", (name,)
        ):
            for fact in self._links_of(reader):
                if fact["placeholder"] == name:
                    return fact
        return None

    def _links_of(self, reader: str) -> list[dict[str, Any]]:
        return [
            json.loads(data)
            for (data,) in self.store.db.execute(
                "SELECT data FROM external_facts WHERE node=? ORDER BY ordinal",
                (reader,),
            )
        ]

    def _book(self, fact: dict[str, Any]) -> dict[str, Any]:
        book = {"name": fact["filename"], "path": fact["relationshipPath"]}
        if _supplied(self.store, fact["filename"]) == "read":
            return {**book, "read": "folder", "file": fact["filename"]}
        return {**book, "read": "cache" if fact["cached"] else "none"}

    # Macros and queries -----------------------------------------------------

    def macros(self) -> None:
        """The procedures of the workbook and its add-ins, never executed."""
        found = [(name, self.store.get(name) or {}) for name in self.store.macro_ids()]
        shown = {}
        for name, node in found:
            if node["kind"] == "vba":
                shown[name] = name
                kept = ("label", "sheet", "module", "proc", "procKind", "lines")
                self.nodes[name] = {
                    "id": name,
                    "kind": "vba",
                    **{key: node[key] for key in kept},
                    "code": node["code"][:MAX_CODE_CHARS],
                    "vbaProvenance": {
                        **node["vbaProvenance"],
                        "referenceSemantics": _VBA_REFERENCES,
                    },
                }
                for remark in node["diagnostics"]:
                    self.warnings.append(f"{node['label']}: {remark}")
        for name, node in found:
            if node["kind"] == "vba":
                for source in node["dependencies"]:
                    if source in shown:
                        self._heuristic(source, name, "call")
                    else:
                        self._macro_reads(source, name)
            else:
                for source in node["dependencies"]:
                    self._macro_reads(name, source, write=True)

    def _macro_reads(self, literal: str, procedure: str, *, write: bool = False):
        kind = "vba-write" if write else "vba-read"
        node = self.store.get(literal) or {}
        said = node.get("literal", {})
        rect = parse_ref(said.get("reference") or "", default_sheet=said.get("sheet"))
        # Only ThisWorkbook, in this workbook, says which cells are meant.
        if (
            rect is not None
            and rect.sheet in self.local
            and said["file"] == self.meta["filename"]
            and str(said["workbook"]).casefold() == "thisworkbook"
        ):
            before = set(self.edges)
            self._reads(rect, procedure, kind, write=write, approximate=True)
            for key in set(self.edges) - before:
                self.edges[key]["scope"] = "static_vba_heuristic"
            return
        label = f"VBA:{node.get('reference', literal)}"
        node_id = f"x:{label}"
        self.nodes.setdefault(
            node_id, {"id": node_id, "kind": "opaque", "label": label, "sheet": None}
        )
        pair = (procedure, node_id) if write else (node_id, procedure)
        self._heuristic(*pair, kind)

    def _heuristic(self, source: str, target: str, kind: str) -> None:
        self._link(source, target, kind, True)
        if (source, target, kind) in self.edges:
            self.edges[source, target, kind]["scope"] = "static_vba_heuristic"

    def queries(self) -> None:
        """The Power Query queries, what they read and where they load."""
        queries = json.loads(self.store.note(QUERIES_NOTE) or "[]")
        ids = {query["name"]: f"q:{query['name']}" for query in queries}
        tables = {
            table["name"].casefold(): Rect(table["sheet"], *table["bounds"])
            for tables in self._tables.values()
            for table in tables
            if table["kind"] == "dynamic"
        }
        for query in queries:
            loaded = query["loadedTo"]
            self.nodes[ids[query["name"]]] = {
                "id": ids[query["name"]],
                "kind": "query",
                "label": query["name"],
                "sheet": loaded[0]["sheet"] if loaded else None,
                "code": query["code"][:MAX_CODE_CHARS],
                "loadedTo": loaded,
                "sources": query["sources"],
            }
        for query in queries:
            node_id = ids[query["name"]]
            for source in query["sources"]:
                kind, target = source["kind"], source["target"]
                named = f"n:{target}".casefold()
                name = next((n for n in self.nodes if n.casefold() == named), None)
                if kind == "query":
                    if target in ids:
                        self._link(ids[target], node_id, "query")
                elif kind == "table" and target.casefold() in tables:
                    self._reads(tables[target.casefold()], node_id, "query")
                elif kind == "table" and name:
                    self._link(name, node_id, "query")
                else:
                    other = f"x:{target}"
                    self.nodes.setdefault(
                        other,
                        {
                            "id": other,
                            "kind": "opaque",
                            "label": target,
                            "sheet": None,
                            "sourceKind": kind,
                            "function": source["function"],
                        },
                    )
                    self._link(other, node_id, "query")
            for place in query["loadedTo"]:
                rect = place["ref"] and parse_ref(
                    place["ref"], default_sheet=place["sheet"]
                )
                if rect:
                    self._reads(rect, node_id, "query-load", write=True)
        if said := _query_warning(queries):
            self.warnings.append(said)

    def spread_writes(self) -> None:
        """Link what a macro or a query fills to each node drawn inside it."""
        places = [
            (name, rect)
            for name, node in self.nodes.items()
            if node["kind"] in {"input", "array_result"}
            and (rect := parse_ref(node["label"])) is not None
        ]
        for writer, area, kind in list(self.edges):
            whole = kind in {"query-load", "vba-write"} and parse_ref(
                self.nodes[area]["label"]
            )
            if not whole:
                continue
            for name, rect in places:
                if rect.sheet == whole.sheet and rect.intersects(whole):
                    self._link(writer, name, kind, kind == "vba-write")
                    if kind == "vba-write" and name != area:
                        self.edges[writer, name, kind]["scope"] = "static_vba_heuristic"

    def keep_upstream(self) -> None:
        """Leave out what does not lead to the targets."""
        wanted = set()
        for target in self.targets:
            _, _, pattern = self.store.source_of(target)
            sheet, cell = _located(target)
            # One without a formula can still be filled by an array's, or a query.
            wanted.add(
                self._owner.get(pattern or "") or self._input(Rect(sheet, *cell, *cell))
            )
        self.spread_writes()
        incoming = defaultdict(list)
        for source, target, _ in self.edges:
            incoming[target].append(source)
        pending = list(wanted)
        while pending:
            for source in incoming[pending.pop()]:
                if source not in wanted:
                    wanted.add(source)
                    pending.append(source)
        self.nodes = {k: v for k, v in self.nodes.items() if k in wanted}
        self.edges = {
            k: v for k, v in self.edges.items() if k[0] in wanted and k[1] in wanted
        }
        self.kept = [group for group in self.kept if group.id in wanted]

    # Results ----------------------------------------------------------------

    def results(self) -> None:
        """What each formula gives, beside the value saved in the file."""
        shown = {group.id: self._samples(group) for group in self.kept}
        # First cell of each, then the others: time may not allow all of them.
        ids = [
            Rect(sheet, *cell, *cell).to_a1()
            for sheet, cell in (
                *((g.sheet, shown[g.id][0]) for g in self.kept),
                *((g.sheet, c) for g in self.kept for c in shown[g.id][1:]),
            )
        ]
        for node in self.nodes.values():
            if node["kind"] == "array_result" and (rect := parse_ref(node["label"])):
                ids += [Rect(rect.sheet, *c, *c).to_a1() for c in _corner(rect)]
        finished = not self.limits.calculate or self._results.settle(
            name for name in ids if name in self.store
        )
        for group in self.kept:
            self._describe_group(group, shown[group.id])
        for node in self.nodes.values():
            if node["kind"] in {"input", "array_result"}:
                self._describe_input(node)
            elif node["kind"] == "name" and len(node["targets"]) == 1:
                rect = parse_ref(node["targets"][0])
                if rect is not None and node["value"] is None:
                    self._describe_name(node, rect)
        if not self.limits.calculate:
            said = "Nothing was calculated: the values are those saved in the file"
            self.warnings.append(said)
            self.omissions.append(
                {"phase": "results", "reason": "memory_limit", "omittedCells": len(ids)}
            )
        if not finished:
            known = self._results.readings.keys() | self._results.refused.keys()
            left = sum(1 for name in ids if name not in known)
            self.warnings.append(
                f"Time ran out before {left} of the {len(ids)} results shown were "
                "calculated: these cells keep the value saved in the file. Allow "
                "more with --analysis-seconds, or ask for fewer formulas with "
                "--target"
            )
            self.omissions.append(
                {"phase": "results", "reason": "time_limit", "omittedCells": left}
            )

    def _samples(self, group: _Group) -> list[Cell]:
        """The first cell of a formula, then others spread over its copies."""
        picks = sorted(
            {
                round(i * (group.count - 1) / (MAX_SAMPLES - 1))
                for i in range(MAX_SAMPLES)
            }
        )
        if group.cells:
            return [group.cells[i] for i in picks]
        return [self.store.copy_at(group.pattern, pick) for pick in picks]

    def _box(self, group: _Group) -> Bounds:
        if group.cells:
            return _around([(r, c, r, c) for r, c in group.cells])
        return self.store.copies_bounds(group.pattern)

    def _describe_group(self, group: _Group, cells: list[Cell]) -> None:
        box = Rect(None, *self._box(group))
        source = self._cell(group.sheet, cells[0])
        many = group.count > 1
        samples = [
            {
                "addr": a1(*cell),
                **self._value(node := self._cell(group.sheet, cell)),
                **_evidence(node),
            }
            for cell in cells
        ]
        for sample, cell in zip(samples, cells, strict=True) if many else ():
            if sample.get("cachedAgreement") == "differ" or "notCalculated" in sample:
                # The report lists it on its own: say what a person reads there.
                sample["label"] = cell_label(self.store, group.sheet, *cell)
        node = self.nodes[group.id]
        node.update(
            kind="group" if many else "cell",
            sheet=group.sheet,
            addr=a1(*group.first),
            label=f"{group.sheet}!{a1(*group.first)}"
            + (f" x{group.count}" if many else ""),
            formula=source["formula"],
            r1c1=group.r1c1,
            count=group.count,
            bbox=box.to_a1() if box.ncells > 1 else a1(box.r1, box.c1),
            **{k: samples[0][k] for k in samples[0] if k not in {"addr", "label"}},
            samples=samples if many else None,
            steps=None,
            cellLabels=self.store.cell_labels(group.sheet, *group.first),
        )
        # A node stands for all its copies: the worst of what they show.
        agreements = [s["cachedAgreement"] for s in samples if "cachedAgreement" in s]
        if many and agreements:
            order = ("differ", "format", "same")
            node["groupCachedAgreement"] = min(agreements, key=order.index)
        if links := self._links_of(source["id"]):
            node["externalBooks"] = list(
                {fact["filename"]: self._book(fact) for fact in links}.values()
            )
        self._in_table(node, group.sheet, *group.first)

    def _cell(self, sheet: str, cell: Cell) -> dict[str, Any]:
        name = Rect(sheet, *cell, *cell).to_a1()
        found = self.store.get(name) or self.store.implicit_array_member(name)
        return found or {"id": name, "kind": "input", "sheet": sheet, "value": None}

    def _value(self, node: dict[str, Any]) -> dict[str, Any]:
        """The value of a cell, where it comes from, and the one that was saved."""
        saved = _saved(node)
        fields: dict[str, Any] = {"value": saved}
        calculated = node["kind"] != "input"
        reading = self._results.readings.get(node["id"]) if calculated else None
        kind = node.get("cachedValueKind")
        if calculated and node["id"] in self._results.volatile:
            # Another value each time: only the saved one says something.
            source = "volatile"
        elif reading is not None:
            source, kind = "engine", reading.kind
            fields["value"] = _scalar(reading.value)
            if kept := self._results.kept.get(node["id"]):
                source = "external-cache"
                fields["linkCache"] = sorted(kept)
        else:
            source = "file"
            if calculated and (why := self._results.refused.get(node["id"])):
                fields["notCalculated"] = relabelled(self.store, why)
        if fields["value"] is not None or source == "volatile":
            fields["valueSource"] = source
        if fields["value"] is not None:
            fields["valueKind"] = _kind(kind, fields["value"])
        if saved is not None:
            fields["cachedValue"] = saved
            fields["cachedValueKind"] = _kind(node.get("cachedValueKind"), saved)
            if calculated and (verdict := _verdict(source, reading, saved)):
                fields["cachedAgreement"] = verdict
        if date := self._date(node, reading):
            fields["valueDate"] = date
        # What it takes to write both values as the workbook displays them.
        if written := node.get("numberFormat"):
            fields["numberFormat"] = written
        serial = node.get("cached_comparison_value")
        if isinstance(saved, str) and isinstance(serial, (int, float)):
            fields["cachedSerial"] = serial
        return fields

    def _date(self, node: dict[str, Any], reading: Reading | None) -> str | None:
        from openpyxl.styles.numbers import is_date_format, is_timedelta_format

        written = node.get("numberFormat") or "General"
        if not is_date_format(written) or is_timedelta_format(written):
            return None  # An elapsed time is no moment.
        serial = reading.value if reading else node.get("cached_comparison_value")
        if isinstance(serial, bool) or not isinstance(serial, (int, float)):
            return None
        epoch_1904 = self.meta["dateSystem"] == "1904"
        saved_time = isinstance(
            node.get("cached_comparison_value"), (int, float)
        ) and re.match(r"\d\d:\d\d:\d\d", str(node.get("cached_value")))
        if saved_time and (time := serial_to_time_text(serial)):
            return time  # The day is not the reader's when only a time was saved.
        if not epoch_1904:
            # A reader adds the rounded fraction to the day given here. Two
            # days without a label of their own round up to one that has it:
            # day zero, and the 29 February 1900 that Excel counts.
            rounds_up = round(serial % 1 * _MILLISECONDS) == _MILLISECONDS
            if rounds_up and 0 < serial < 1:
                return EPOCH_EARLY_1900.date().isoformat()
            if rounds_up and 60 <= serial < 61:
                return "1900-02-28"
        return serial_to_date_text(serial, epoch_1904) or serial_to_time_text(serial)

    def _describe_input(self, node: dict[str, Any]) -> None:
        rect = parse_ref(node["label"])
        if rect is None or rect.sheet is None:
            return
        if rect.ncells == 1:
            found = self._cell(rect.sheet, (rect.r1, rect.c1))
            node.update(self._value(found), **_evidence(found))
            self._in_table(node, rect.sheet, rect.r1, rect.c1)
            node["cellLabels"] = self.store.cell_labels(rect.sheet, rect.r1, rect.c1)
        node["values"] = [
            {
                "addr": a1(*cell),
                "value": value["value"],
                "source": source,
                "date": date,
                **_evidence(found),
            }
            for cell in _corner(rect)
            for found in [self._cell(rect.sheet, cell)]
            for value in [self._value(found)]
            for source, date in [(value.get("valueSource"), value.get("valueDate"))]
        ]

    def _describe_name(self, node: dict[str, Any], rect: Rect) -> None:
        if rect.sheet is None:
            return
        value = self._value(self._cell(rect.sheet, (rect.r1, rect.c1)))
        node.update(value if rect.ncells == 1 else {"value": value["value"]})

    def _in_table(self, node: dict[str, Any], sheet: str, row: int, column: int):
        for table in self._tables.get(sheet, ()):
            r1, c1, r2, c2 = table["bounds"]
            if r1 <= row <= r2 and c1 <= column <= c2:
                headers, index = table["headers"], column - c1
                node["table_name"] = table["name"]
                node["table_kind"] = table["kind"]
                node["table_column"] = headers[index] if index < len(headers) else None
                node["table_row"] = max(0, row - table["first_row"])
                return

    # Parts of the formulas --------------------------------------------------

    def steps(self) -> None:
        """The value of each part of a formula, as its first cell reads it."""
        wanted: dict[str, tuple[str, dict[str, Any], list[str]]] = {}
        for group in self.kept:
            node = self.nodes[group.id]
            if node.get("valueSource") not in {"engine", "external-cache"}:
                continue
            try:
                tree = typed_ast_dict(fz.parse(node["formula"]))
            except Exception:
                continue
            name = Rect(group.sheet, *group.first, *group.first).to_a1()
            wanted[name] = group.id, tree, step_expressions(tree)
        self._results.out_of_time = self.limits.steps_out_of_time
        done = 0
        for name, values in self._results.parts(
            {name: expressions for name, (_, _, expressions) in wanted.items()}
        ):
            node_id, tree, _ = wanted[name]
            node = self.nodes[node_id]
            cell = self.store[name]
            node["steps"] = decompose(
                tree,
                lambda part, values=values: (values.get(part), part in values),
                lambda ref, cell=cell: self._preview(cell, ref),
                node["value"],
            )
            node["decompositionFormulaBasis"] = "canonicalFormula"
            done += 1
        if done < len(wanted):
            self.warnings.append(
                f"Step-by-step decomposition stopped by its time limit: "
                f"{len(wanted) - done} formulas keep their values and show no "
                "breakdown. Raise it with --time-budget"
            )
            self.omissions.append(
                {
                    "phase": "decomposition",
                    "reason": "budget_exhausted",
                    "omittedStepCount": None,
                    "omittedNodes": len(wanted) - done,
                }
            )

    def _preview(self, cell: dict[str, Any], ref: str) -> tuple[Any, str | None]:
        """``(value, date)`` of a reference, as a step shows what it reads."""
        source = cell.get("reference_bindings", {}).get(ref)
        kind, _, _ = self.store.source_of(source) if source else (None, None, None)
        node = self.store.get(source) if source else None
        if node is None:
            return None, None
        if kind == "name":
            targets = node["dependencies"]
            if len(targets) != 1:
                return node.get("value"), None
            node = self.store.get(targets[0]) or {}
        if node.get("kind") == "range":
            rect = Rect(node["sheet"], *node["bounds"])
            return {"range": rect.to_a1(), "n": rect.ncells}, None
        if place := node.get("linkCache"):
            sheet = f"[{node['sourceFile']}]{node['sourceSheet']}"
            rect = Rect(sheet, *node["bounds"])
            if rect.ncells > 1:
                return {"range": rect.to_a1(), "n": rect.ncells}, None
            (kept,) = self.store.kept_cells(place, node["bounds"])
            return kept["cached_comparison_value"], None
        if node.get("kind") not in {"cell", "input", "array_result"}:
            return None, None
        value = self._value(node)
        return value["value"], value.get("valueDate")

    # The whole --------------------------------------------------------------

    def graph(self) -> dict[str, Any]:
        details = self.meta["sheetDetails"]
        macro_only = self.meta.get("macroOnly", False)
        if macro_only:
            self.warnings.append(
                "Add-in: static VBA only; worksheet cells, saved values and the "
                "execution of its functions were not analyzed."
            )
            self.omissions.append(
                {"phase": "worksheet lineage", "reason": "addin_macro_source_only"}
            )
        for sheet in details:
            if sheet["status"] != "complete":
                self.omissions.append(
                    {
                        "phase": "import",
                        "sheet": sheet["name"],
                        "reason": sheet.get("reason") or sheet["status"],
                    }
                )
        for said in self.meta["diagnostics"]:
            self.warnings.append(str(said.get("message", said)))
        around = [o for o in self.omissions if o["reason"] == "source_limit"]
        if around:
            first = around[0]
            self.warnings.append(
                f"{len(around)} time(s), a copied formula reads more than "
                f"{MAX_PLACES} separate places of a sheet: one area around them is "
                f"drawn, as for {first['nodeIds'][0]}. linexcel trace gives the "
                "exact cells"
            )
        self._mark_linked()
        self._say_differences()
        self._say_refusals()
        books = _books(self.store, self.meta)
        if books:
            self.warnings.append(_books_warning(books))
        if self.targets:
            self.warnings.append(
                f"Targeted analysis of {', '.join(self.targets)}: the graph holds "
                f"only what feeds them, {len(self._reached or ()):,} formula cell(s)"
            )
        unknown = self.meta.get("unknownReads", {"formulas": 0})
        if unknown["formulas"]:
            self.omissions.append(
                {
                    "phase": "trace",
                    "reason": "unresolved_reference",
                    "formulas": unknown["formulas"],
                    "first": unknown["first"],
                }
            )
        read = sum(1 for book in books if book["read"] == "folder")
        vba = self.meta["vba"]
        queries = json.loads(self.store.note(QUERIES_NOTE) or "[]")
        kinds = Counter(node["kind"] for node in self.nodes.values())
        return {
            "meta": {
                "filename": self.meta["filename"],
                "sourceSha256": self.meta["sha256"],
                "dateSystem": self.meta.get("dateSystem", "1900"),
                "analyzedAt": datetime.datetime.now(datetime.UTC).isoformat(),
                "engine": "oletools.olevba (static source)"
                if macro_only
                else "formualizer (Rust)",
                **({"macroOnly": True, "vba": self.meta["vba"]} if macro_only else {}),
                "warnings": self.warnings,
                "analysisCoverage": {
                    "requested": "macro_source_only"
                    if macro_only
                    else "targeted_static_closure"
                    if self.targets
                    else "workbook",
                    "extractedFormulaCells": None
                    if macro_only
                    else self.meta["formulaCount"],
                    "omissions": self.omissions,
                    "dependencyCompleteness": "incomplete"
                    if unknown["formulas"]
                    or self._left_open()
                    or any(sheet["status"] != "complete" for sheet in details)
                    else "not_certified",
                    "groupValues": "representatives_and_bounded_samples",
                },
                "definedNameEvidence": json.loads(
                    self.store.note(NAMES_NOTE) or "null"
                ),
                "analysisLimits": {
                    "nodes": self.limits.nodes,
                    "nodesPerSheet": self.limits.nodes_per_sheet,
                    **(
                        {}
                        if self.limits.cells_per_sheet is None
                        else {"cellsPerSheet": self.limits.cells_per_sheet}
                    ),
                },
                "stats": {
                    "sheets": [
                        {
                            "name": sheet["name"],
                            "rows": self._extent(sheet["name"])[0],
                            "cols": self._extent(sheet["name"])[1],
                            "formulaCells": sheet["formulas"],
                            "formulas": sheet["formulas"],
                            "inputs": sheet["inputs"],
                        }
                        for sheet in details
                    ],
                    "totalFormulas": sum(sheet["formulas"] for sheet in details),
                    "totalNodes": len(self.nodes),
                    "totalEdges": len(self.edges),
                    "groupedPatterns": kinds["group"],
                    "vbaModules": vba["modules"],
                    "vbaProcs": vba["procedures"],
                    "definedNames": kinds["name"],
                    "tables": sum(len(tables) for tables in self._tables.values()),
                    "externalWorkbooks": len(books),
                    "externalWorkbooksRead": read,
                    "queries": len(queries),
                    "queriesLoaded": sum(1 for q in queries if q["loadedTo"]),
                },
            },
            **({"targets": list(self.targets)} if self.targets else {}),
            "sheets": [sheet["name"] for sheet in details],
            "nodes": list(self.nodes.values()),
            "edges": list(self.edges.values()),
        }

    def _left_open(self) -> bool:
        """Whether a reference leads to a place the index does not have."""
        return any(
            self.store.first_id(f"{kind}:")
            for kind in ("unresolved", "external-unresolved")
        )

    def _mark_linked(self) -> None:
        """Say ``external`` of results that rest on another workbook, however far."""
        readers = defaultdict(list)
        for source, target, _ in self.edges:
            readers[source].append(target)
        pending = [
            name
            for name, node in self.nodes.items()
            if node["kind"] == "opaque" and node.get("externalBooks")
        ]
        seen = set(pending)
        while pending:
            for reader in readers[pending.pop()]:
                if reader not in seen:
                    seen.add(reader)
                    pending.append(reader)
                    node = self.nodes[reader]
                    for cell in [node, *(node.get("samples") or [])]:
                        if cell.get("valueSource") == "engine":
                            cell["valueSource"] = "external"

    def _say_differences(self) -> None:
        found = []
        for node in self.nodes.values():
            for cell in node.get("samples") or [node]:
                if cell.get("cachedAgreement") == "differ":
                    found.append(
                        f"{node['sheet']}!{cell['addr']}: recalculated "
                        f"{cell['value']} differs from file value "
                        f"{cell['cachedValue']}"
                    )
        self.warnings += found[:MAX_LISTED]
        if len(found) > MAX_LISTED:
            self.warnings.append(
                f"{len(found) - MAX_LISTED} more of the results shown differ from "
                "the file. linexcel risks --kind stale lists them all"
            )

    def _say_refusals(self) -> None:
        found = {
            f"{node['sheet']}!{cell['addr']}": cell["notCalculated"]
            for node in self.nodes.values()
            if node["kind"] in {"cell", "group"}
            for cell in node["samples"] or [node]
            if "notCalculated" in cell
        }
        if not found:
            return
        names, reasons = list(found), list(dict.fromkeys(found.values()))
        more = len(names) - MAX_LISTED
        self.warnings.append(
            f"{len(names)} cell(s) could not be calculated and keep the value "
            f"saved in the file: {', '.join(names[:MAX_LISTED])}"
            + (f", and {more} more" if more > 0 else "")
            + f". {' '.join(short(reason) for reason in reasons[:MAX_NOTES])}"
            + (
                f" And {len(reasons) - MAX_NOTES} other reasons: see notCalculated."
                if reasons[MAX_NOTES:]
                else ""
            )
        )


# The order of what a formula reads ------------------------------------------


class _Order:
    """What a formula reads, in the order it names it, as its first cell does.

    The index gives sources in any order.
    """

    def __init__(self, report: _Report, group: _Group):
        self._report = report
        self._found: list[tuple[tuple, int, str, str, bool]] = []
        self._ids: dict[str, int] = {}
        self._areas: list[tuple[Rect, int]] = []
        store = report.store
        node = report._cell(group.sheet, group.first)
        pending = [(name, n) for n, name in enumerate(node.get("dependencies", ()))]
        for name, rank in pending:
            self._ids.setdefault(name, rank)
            kind, _, pattern = store.source_of(name)
            if kind == "cell" and pattern in report._owner:
                self._ids.setdefault(report._owner[pattern], rank)
            if kind == "sheet_span":
                pending += [(member, rank) for member in store[name]["dependencies"]]
            elif kind != "name":
                found = store.get(name) or {}
                if found.get("kind") == "range" and not found.get("external"):
                    place = Rect(found["sheet"], *found["bounds"])
                else:
                    place = _written_place(name, found) or parse_ref(name)
                if place is not None:
                    self._areas.append((place, rank))

    def _rank(self, rect: Rect) -> int:
        """That of the first reference to a place, or to its row or column.

        The other copies of a formula read beside what the first one reads.
        """
        last = len(self._ids)
        ranks = {
            (
                rect.r1 > place.r2 or place.r1 > rect.r2,
                rect.c1 > place.c2 or place.c1 > rect.c2,
            ): rank
            for place, rank in reversed(self._areas)
            if place.sheet == rect.sheet
        }
        for apart in ((False, False), (True, False), (False, True)):
            if apart in ranks:
                return ranks[apart]
        return last

    def formula(self, owner: str) -> None:
        rank, cell = self._ids.get(owner), (0, 0)
        if place := self._report.place_of(owner):
            cell = place.r1, place.c1
            rank = self._rank(place) if rank is None else rank
        rank = len(self._ids) if rank is None else rank
        self._found.append(((rank, *cell), len(self._found), owner, "dep", False))

    def named(self, name: str, source: str, kind: str = "dep") -> None:
        key = self._ids.get(name, len(self._ids)), 0, 0
        self._found.append((key, len(self._found), source, kind, False))

    def area(self, rect: Rect, sources: list[str], approximate: bool) -> None:
        key = self._rank(rect), rect.r1, rect.c1
        for source in sources:
            self._found.append((key, len(self._found), source, "dep", approximate))

    def sources(self) -> Iterator[tuple[str, str, bool]]:
        for _, _, source, kind, approximate in sorted(self._found):
            yield source, kind, approximate


# Places ---------------------------------------------------------------------


def _drained(items: list[Any]) -> Iterator[Any]:
    """What a list holds, and what is added to it meanwhile."""
    while items:
        yield items.pop()


def _place(name: str) -> Cell:
    return coordinate_to_tuple(name.rpartition("!")[2])


def _located(name: str) -> tuple[str, Cell]:
    rect = parse_ref(name)
    if rect is None or rect.sheet is None:
        raise ValueError(f"{name!r} is not a cell of the index.")
    return rect.sheet, (rect.r1, rect.c1)


def _foreign(name: str) -> bool:
    """Whether a node of the index is elsewhere than in this workbook."""
    return name.startswith(("external:", "external-unresolved:", "unresolved:"))


def _around(places: Iterable[Bounds]) -> Bounds:
    r1, c1, r2, c2 = zip(*places, strict=True)
    return min(r1), min(c1), max(r2), max(c2)


def _runs(cells: list[Cell], along: str) -> list[Bounds]:
    """Cells as rectangles, kept to one column or one row when asked.

    A line in more than ``MAX_ARGUMENTS`` pieces is taken from end to end.
    """
    if not along:
        return tiles(cells)
    lines: dict[int, list[Cell]] = defaultdict(list)
    for cell in cells:
        lines[cell[1] if along == "rows" else cell[0]].append(cell)
    found: list[Bounds] = []
    for _, line in sorted(lines.items()):
        pieces = tiles(line)
        found += pieces if len(pieces) <= MAX_ARGUMENTS else [_around(pieces)]
    return found


def _united(areas: list[Bounds], along: str) -> list[Bounds]:
    """The ranges that a copied formula reads, those that slide made one.

    Ranges side by side stay apart, as ``SUMIFS`` reads its columns, unless
    there are too many of them to be written in one formula.
    """
    areas = list(dict.fromkeys(areas))
    gap = 1 if len(areas) > MAX_ARGUMENTS else 0
    for turn, way in (("columns", "rows"), ("rows", "columns")):
        if along == turn:
            continue
        turned = [_turned(area) if way == "columns" else area for area in areas]
        merged: list[Bounds] = []
        for area in sorted(turned, key=lambda a: (a[1], a[3], a[0], a[2])):
            last = merged[-1] if merged else None
            if last and last[1::2] == area[1::2] and area[0] <= last[2] + gap:
                merged[-1] = (last[0], last[1], max(last[2], area[2]), last[3])
            else:
                merged.append(area)
        areas = [_turned(area) if way == "columns" else area for area in merged]
    return sorted(areas)


def _turned(area: Bounds) -> Bounds:
    """Rows taken for columns, and back."""
    r1, c1, r2, c2 = area
    return c1, r1, c2, r2


def _written_place(name: str, node: dict[str, Any]) -> Rect | None:
    """Where an unresolved or external node is, when it is a plain place."""
    if node.get("external"):
        address = name.split(":", 2)[2].rpartition("!")[2]
        sheet = f"[{node['sourceFile']}]{node['sourceSheet']}"
        return parse_ref(address, default_sheet=sheet)
    rect = parse_ref(node.get("reference") or "")
    return rect if rect is not None and rect.sheet else None


def _inside(bounds: Bounds, area: Any) -> bool:
    return bool(area) and (
        area[0] <= bounds[0]
        and area[1] <= bounds[1]
        and bounds[2] <= area[2]
        and bounds[3] <= area[3]
    )


def _corner(rect: Rect) -> list[Cell]:
    """The first cells of a place, row by row."""
    rows = range(rect.r1, min(rect.r2, rect.r1 + MAX_SAMPLES - 1) + 1)
    columns = range(rect.c1, min(rect.c2, rect.c1 + MAX_SAMPLES - 1) + 1)
    return [(r, c) for r in rows for c in columns][:MAX_SAMPLES]


def _share(wanted: list[int], total: int) -> list[int]:
    """``total`` shared between sheets, none waiting on a larger one."""
    given = [0] * len(wanted)
    left = total
    for position, index in enumerate(
        sorted(range(len(wanted)), key=wanted.__getitem__)
    ):
        given[index] = min(wanted[index], left // (len(wanted) - position))
        left -= given[index]
    return given


# Values ---------------------------------------------------------------------


def _saved(node: dict[str, Any]) -> Any:
    """The saved value, a date without a time spelt as a date."""
    value = node.get("cached_value", node.get("value"))
    if isinstance(value, str) and node.get("sourceDataType") in {"n", "d", "f"}:
        found = re.fullmatch(r"(\d{4}-\d\d-\d\d)T(\d\d:\d\d:\d\d.*)", value)
        if found and not isinstance(node.get("cached_comparison_value"), str):
            date, time = found.groups()
            return date if time == "00:00:00" else f"{date} {time}"
    return value


def _scalar(value: Any) -> Any:
    """What a cell shows of an array: its first value."""
    while isinstance(value, list) and value:
        value = value[0]
    return value


def _verdict(source: str, reading: Reading | None, saved: Any) -> str | None:
    """``calc``'s comparison, and ``format`` for a text that only its separators
    tell from the saved one: ``6.7 €`` and ``6,7 €``."""
    if source == "volatile" or reading is None:
        return "same"  # The saved value is the one shown.
    if reading.comparison == "unknown":
        return None
    if reading.comparison == "equal":
        return "same"
    texts = isinstance(reading.value, str) and isinstance(saved, str)
    if texts and readings_agree(reading.value, saved, None) == "format":
        return "format"
    return "differ"


def _kind(kind: str | None, value: Any) -> str:
    if kind == "error":
        return "error"
    return "text" if isinstance(value, str) else "value"


def _evidence(node: dict[str, Any]) -> dict[str, Any]:
    """What the XML of the file holds for a cell."""
    kept = (
        "sourceFormula",
        "canonicalFormula",
        "formulaProvenance",
        "sourceValueProvenance",
    )
    return {key: node[key] for key in kept if key in node}


def _tables(store: WorkbookIndex) -> dict[str, list[dict[str, Any]]]:
    """Declared tables, then the blocks that read like one, sheet by sheet."""
    from linexcel.insights import (
        MAX_TABLES_PER_SHEET,
        STATIC_TABLE_SCAN_COLS,
        STATIC_TABLE_SCAN_ROWS,
        static_tables_from_rows,
    )

    found: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for sheet, data in store.db.execute("SELECT sheet,data FROM table_definitions"):
        table = json.loads(data)
        if len(found[sheet]) < MAX_TABLES_PER_SHEET:
            found[sheet].append(
                {
                    "name": table["name"],
                    "kind": "dynamic",
                    "sheet": sheet,
                    "bounds": tuple(table["bounds"]),
                    "first_row": table["bounds"][0] + (table["headerRows"] or 0),
                    "headers": table["headers"],
                }
            )
    for sheet in store.meta["sheets"]:
        rows: list[list[Any]] = [
            [None] * STATIC_TABLE_SCAN_COLS for _ in range(STATIC_TABLE_SCAN_ROWS)
        ]
        for row, column, formula, value, *_ in store.compared_cells(
            sheet, 1, STATIC_TABLE_SCAN_ROWS
        ):
            if column <= STATIC_TABLE_SCAN_COLS:
                text = value[1] if value else None
                if value and value[0] != "text" and not isinstance(text, (int, float)):
                    text = 0  # Only whether it is a heading matters.
                rows[row - 1][column - 1] = formula or text
        for table in static_tables_from_rows(
            rows, [table["bounds"] for table in found.get(sheet, ())]
        ):
            found[sheet].append(
                {
                    **table,
                    "sheet": sheet,
                    "bounds": (
                        table["header_row"],
                        table["first_col"],
                        table["last_row"],
                        table["last_col"],
                    ),
                }
            )
    return found


# Other workbooks and queries ------------------------------------------------


def _supplied(store: WorkbookIndex, name: str) -> str:
    """``read``, ``absent``, or why the file that was given could not be read."""
    given = {found.casefold() for found in store.meta.get("reference_files", ())}
    if name.casefold() not in given:
        return "absent"
    for kind in ("external", "external-unresolved"):
        found = store.first_id(f"{kind}:{name}:")
        if found and kind == "external":
            return "read"
        if found:
            return str((store[found]["diagnostics"] or ["not read"])[0])
    for (reader,) in store.db.execute(
        "SELECT node FROM external_facts WHERE json_extract(data,'$.filename')=? "
        "LIMIT 1",
        (name,),
    ):
        for said in (store.get(reader) or {}).get("diagnostics", ()):
            return str(said)
    return "read"


def _books(store: WorkbookIndex, meta: dict[str, Any]) -> list[dict[str, str]]:
    cached = {
        name
        for (name,) in store.db.execute(
            "SELECT DISTINCT json_extract(data,'$.filename') FROM external_facts "
            "WHERE json_array_length(data,'$.cached')>0"
        )
    }
    names = [book["filename"] for book in meta.get("externalBooks", ())]
    names += [found[0] for found in store.workbook_readers()]
    books = []
    for name in dict.fromkeys(filter(None, names)):
        given = _supplied(store, name)
        read = "folder" if given == "read" else "cache" if name in cached else "none"
        books.append({"name": name, "read": read})
        if given not in {"read", "absent"}:
            books[-1]["why"] = given
    return books


def _books_warning(books: list[dict[str, str]]) -> str:
    said = [f"This workbook reads {len(books)} external workbook(s)."]
    for read, text in (
        ("folder", "Read from the reference folder"),
        (
            "cache",
            "Not supplied: formulas are calculated from the values Excel kept of them",
        ),
        ("none", "Neither supplied nor kept in the file"),
    ):
        if names := sorted(
            book["name"] for book in books if book["read"] == read and "why" not in book
        ):
            said.append(f"{text}: {', '.join(names)}.")
    for book in books:
        if "why" in book:
            said.append(
                f"{book['name']} is there but could not be read: {book['why']}."
            )
    if any(book["read"] != "folder" for book in books):
        said.append("A formula is not calculated when a value it reads is missing.")
        if any(book["read"] != "folder" and "why" not in book for book in books):
            said.append(
                "Pass refs_dir= (CLI: --refs-dir DIR) to read the referenced files."
            )
    return " ".join(said)


def _query_warning(queries: list[dict[str, Any]]) -> str | None:
    from linexcel.powerquery import Destination, Query, QuerySource, query_warning

    return query_warning(
        [
            Query(
                query["name"],
                query["code"],
                [QuerySource(**source) for source in query["sources"]],
                [Destination(**place) for place in query["loadedTo"]],
            )
            for query in queries
        ]
    )
