"""Where the values of one workbook come from, and what depends on them.

``LocalTraversal`` is the walk of the library (``linexcel.catalog_lineage``)
inside one index. A link to another workbook ends it, unless that file was
supplied with this one: the index then holds what it says.

Distances count cells. A range or a name costs nothing to cross, so two cells
are as far apart from either end.
"""

from __future__ import annotations

import json
import threading
from collections.abc import Iterator
from itertools import islice
from typing import Any

from linexcel.catalog_lineage import Traversal, range_node, unstored_cell
from linexcel.lazy_store import WorkbookIndex
from linexcel.refs import Rect, quote_sheet

#: A range that holds more cells than this is one node: of its cells, only the
#: formulas are visited, for the others have no source of their own.
LISTED_MEMBERS = 50
#: Nodes that stand for the cells behind them.
STRUCTURAL = frozenset({"range", "name", "sheet_span"})


def is_blank(node: dict[str, Any]) -> bool:
    """A cell the index holds because a formula reads it; the file has none."""
    return node.get("provenance") == "saved_blank" and not node.get("arrayAnchor")


class LocalTraversal(Traversal):
    # A cycle is closed, not cut, by the edge that returns to a nearer node.
    closes_at_depth = True

    def __init__(
        self, store: WorkbookIndex, *, cancelled: threading.Event, **limits: Any
    ):
        super().__init__(**limits)
        self.store, self.cancelled = store, cancelled

    def walk(self, rect: Rect) -> None:
        """Walk from a cell or a range of the workbook, stored or not."""
        nid = rect.to_a1()
        root = self.store.get(nid)
        if root is None and rect.ncells == 1:
            root = unstored_cell(self.store, rect)
        elif root is None:
            root = range_node(rect.sheet, (rect.r1, rect.c1, rect.r2, rect.c2))
        self.add(None, nid, 0, synthetic=root)
        self.run(nid)

    def expired(self):
        return self.cancelled.is_set() or super().expired()

    def key(self, pid, nid):
        return nid

    def index(self, pid):
        return self.store

    def connections(self):
        return [self.store.db]

    def describe(self, key, pid, nid, raw):
        return raw

    def hop(self, raw, level):
        # The cells of a starting range are the start: what they read is one
        # cell away. What reads the range is too, whatever it reads it by.
        crossed = level or self.direction == "upstream"
        return 0 if crossed and raw["kind"] in STRUCTURAL else 1

    def ends(self, key, raw):
        if raw.get("external") and raw["kind"] == "unresolved":
            self.boundary(key, "unresolved_external")
            return True
        if any(
            "data-table result region" in str(d) for d in raw.get("diagnostics", [])
        ):
            # A result of Excel's what-if table, which no formula here explains.
            self.boundary(key, "unsupported_reference")
        return False

    def members(self, key, index, raw):
        # Only what the file holds: the caller takes as many as it may visit,
        # and a blank among them would hide a cell without a word.
        sheet, bounds = raw["sheet"], raw["bounds"]
        if index.count_file_cells(sheet, bounds) <= LISTED_MEMBERS:
            return index.file_members(sheet, bounds)
        return index.range_members(sheet, bounds, kind="calculated")

    def follows(self, key, pid, neighbor, kind):
        if neighbor in self.nodes:
            return True
        if len(self.nodes) >= self.limit:
            # Said before the node is read: thousands can follow.
            self.boundary(key, "node_budget")
            return False
        node = self.store.get(neighbor) or {}
        if self.direction == "downstream" and node.get("arrayOwnershipUnknown"):
            self.boundary(key, "unsupported_reference")
            return False
        return True

    def missing(self, parent, pid, nid):
        self.boundary(parent, "unsupported_reference")

    def range_readers(self, key, raw, level):
        if level:
            # A range met on the way stands for the one cell that led to it.
            return
        sheet, (r1, c1, r2, c2) = raw["sheet"], raw["bounds"]
        yield from (
            (node, "range")
            for (node,) in self.store.db.execute(
                "SELECT node FROM lineage_ranges WHERE sheet=? AND r1<=? AND r2>=? "
                "AND c1<=? AND c2>=? AND node<>? ORDER BY node",
                (sheet.lower(), r2, r1, c2, c1, key),
            )
        )
        # Once each: the caller takes as many as it may link, and one formula can
        # read more cells than that. It bounds what is remembered too.
        seen = set()
        for member in self.store.range_members(sheet, raw["bounds"]):
            if self.expired():
                self.boundary(key, "time_budget")
                return
            for (target,) in self.store.db.execute(
                "SELECT target FROM edges WHERE source=? ORDER BY target", (member,)
            ):
                if target not in seen:
                    seen.add(target)
                    yield target, "formula"


# Links ----------------------------------------------------------------------


def linked_workbooks(store: WorkbookIndex) -> list[dict[str, Any]]:
    """The other workbooks of the file, with the formulas that read each."""
    supplied = {name.casefold() for name in store.meta.get("reference_files", [])}
    books = {
        book["filename"]: {
            "path": book["relationshipPath"],
            "sheets": book["sheets"],
            "formulas": 0,
            "unresolved": 0,
            "example": None,
        }
        for book in store.meta.get("externalBooks", [])
    }
    for name, path, formulas, unresolved, example in store.workbook_readers():
        book = books.setdefault(name, {"path": path, "sheets": []})
        book.update(formulas=formulas, unresolved=unresolved, example=example)
    return [
        {"name": name, "supplied": name.casefold() in supplied, **book}
        for name, book in sorted(books.items())
    ]


#: ``(position, id, formula, sources)`` of a formula, in the order of the file.
Reader = tuple[int, str, str, list[str]]


def readers_of_workbook(
    store: WorkbookIndex, name: str, after: int, limit: int
) -> Iterator[Reader]:
    """The formulas that read another workbook, whatever they read of it."""
    for position, node, formula in store.formulas_reading_workbook(name, after, limit):
        facts = [
            json.loads(data)
            for (data,) in store.db.execute(
                "SELECT data FROM external_facts WHERE node=? ORDER BY ordinal", (node,)
            )
        ]
        sources = [
            external_label(name, fact["sheet"], fact["address"])
            if fact["supported"]
            else fact["reference"]
            for fact in facts
            if fact["filename"] == name
        ]
        yield position, node, formula, list(dict.fromkeys(sources))


def external_label(workbook: str, sheet: str, address: str) -> str:
    """A place in another workbook, spelt as Excel does: ``'[b.xlsx]S'!A1``."""
    return f"{quote_sheet(f'[{workbook}]{sheet}')}!{address}"


def link_cache(store: WorkbookIndex, nid: str) -> dict[str, Any] | None:
    """What this file keeps of one cell of another workbook: ``value``, ``error``."""
    readers = store.db.execute("SELECT target FROM edges WHERE source=?", (nid,))
    for (reader,) in islice(readers, 1):
        for (data,) in store.db.execute(
            "SELECT data FROM external_facts WHERE node=?", (reader,)
        ):
            fact = json.loads(data)
            if fact["placeholder"] == nid and len(fact["cached"]) == 1:
                return fact["cached"][0]
    return None
