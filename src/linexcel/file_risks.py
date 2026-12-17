"""What deserves a second look in a workbook, found in its index.

Each kind of finding is read from the references and the saved values of the
index, never from the text of a formula as such: ``"NOW()"`` between quotes is
not a call. Nothing is calculated here: ``with_results`` adds what the
calculation worker found.

The search goes through the sheets a few rows at a time, in order, and holds
those rows only. It can stop between two steps when its time runs out, and a
cursor is enough to go on.
"""

from __future__ import annotations

import heapq
from bisect import bisect_right
from collections.abc import Iterator
from operator import itemgetter
from typing import Any

from openpyxl.formula.translate import Translator

from linexcel.contract import Clock, Row
from linexcel.facts import calculated_value, cell_facts
from linexcel.lazy import VOLATILE_FUNCTIONS
from linexcel.lazy_store import WorkbookIndex
from linexcel.refs import Rect, a1, parse_ref, quote_sheet
from linexcel.structured_refs import formula_tokens
from linexcel.values import EXCEL_ERRORS

KINDS = {
    "constant": "a number typed inside a formula",
    "unread": "a typed number that no formula reads",
    "inconsistent": "a cell that differs from the copied formula around it",
    "error": "a saved error, or a reference that is gone",
    "external": "a formula that reads another workbook",
    "dynamic": "a reference built by OFFSET or INDIRECT",
    "volatile": "a formula whose result changes by itself, like NOW or RAND",
    "stale": "a saved result that a calculation does not give",
}
#: It takes a calculation; the others read saved facts.
ON_REQUEST = ("stale",)
_NUMBERS = {kind: number for number, kind in enumerate(KINDS)}
_DYNAMIC = frozenset({"OFFSET", "INDIRECT"})
_VOLATILE = VOLATILE_FUNCTIONS | {"CELL", "INFO"}
#: Functions whose bare numbers are positions, sizes or modes, not amounts.
_POSITIONAL = frozenset(
    "ROUND ROUNDUP ROUNDDOWN MROUND TRUNC VLOOKUP HLOOKUP LOOKUP XLOOKUP MATCH "
    "XMATCH INDEX OFFSET INDIRECT ADDRESS CHOOSE CHOOSECOLS CHOOSEROWS TAKE DROP "
    "LEFT RIGHT MID SMALL LARGE SUBTOTAL AGGREGATE WEEKDAY WEEKNUM".split()
)
#: What the text of a formula holds at least to be a finding of these kinds.
_WORDS: dict[str, frozenset[str]] = {
    "error": frozenset({"#REF!"}),
    "external": frozenset({"["}),
    "dynamic": _DYNAMIC,
    "volatile": _VOLATILE,
}
#: What an item lists of its numbers, functions or workbooks; then how many more.
MAX_LISTED = 10
#: Cells a break in a column or a row can span.
_GAP = 3
#: A run of inputs is cut at each multiple of this row, so that its length is
#: known without reading a million cells first.
_RUN_ROWS = 50_000

#: Row, column, kind and item of a finding in one sheet.
_Found = tuple[int, int, int, dict[str, Any]]


def rows(
    store: WorkbookIndex,
    kinds: tuple[str, ...],
    after: tuple[int, ...] | None,
    clock: Clock,
) -> Iterator[Row]:
    """The findings past a position, by sheet, row and column."""
    last = after or (0, 0, 0, -1)
    if last[0] == 0:
        for number, (_, _, name) in enumerate(store.name_records(), 1):
            if name.get("external"):
                continue  # A name of a workbook supplied with this one.
            for _, _, risk, item in _formula_findings(store, name, kinds, 0, 0):
                key = (0, number, 0, risk)
                if key > last:
                    yield key, item
    for number, sheet in enumerate(store.meta["sheetDetails"], 1):
        if number < last[0]:
            continue
        search = _Sheet(store, sheet["name"], kinds)
        first = last[1] if number == last[0] else 1
        for top, bottom in clock.steps(first, store.last_row(sheet["name"])):
            if bottom is None:
                yield (number, top, 0, 0), None
                return
            previous = last
            for row, column, risk, item in search.step(top, bottom):
                key = (number, row, column, risk)
                if key > previous:
                    previous = key
                    yield key, item


def with_results(
    store: WorkbookIndex,
    found: Iterator[Row],
    compared: dict[str, Any],
    after: tuple[int, ...] | None,
) -> Iterator[Row]:
    """The findings with the stale results, as far as both were looked for."""

    def stale() -> Iterator[Row]:
        for number, row, column, result in compared["found"]:
            key = (number, row, column, _NUMBERS["stale"])
            if after is None or key > after:
                facts = {"calculated": calculated_value(result)}
                if kept := result.get("linkCache"):
                    facts["linkCache"] = _listed(kept)
                yield key, _item(store, store[result["nodeId"]], "stale", facts)
        if compared["reached"]:
            yield (*compared["reached"], len(KINDS)), None

    for key, item in heapq.merge(found, stale(), key=itemgetter(0)):
        yield key, item
        if item is None:
            return


# Formulas -------------------------------------------------------------------


def _listed(values: list[Any]) -> list[Any]:
    values = list(dict.fromkeys(values))
    if len(values) > MAX_LISTED:
        return [*values[:MAX_LISTED], f"{len(values) - MAX_LISTED} more"]
    return values


def _numbers(tokens: list[Any]) -> list[Any]:
    """The numbers of a formula that stand for an amount.

    Neither 0 and 1, nor one that is alone as an argument of a function where
    it counts columns, digits or places.
    """
    found: list[Any] = []
    functions: list[str] = []
    tokens = [token for token in tokens if token.type != "WHITE-SPACE"]
    for position, token in enumerate(tokens):
        if token.subtype == "OPEN":
            functions.append(token.value[:-1].upper().removeprefix("_XLFN."))
        elif token.subtype == "CLOSE" and functions:
            functions.pop()
        if token.type != "OPERAND" or token.subtype != "NUMBER":
            continue
        before, after = position - 1, position + 1
        negative = before >= 0 and tokens[before].type == "OPERATOR-PREFIX"
        before -= negative
        if after < len(tokens) and tokens[after].type == "OPERATOR-POSTFIX":
            found.append(("-" if negative else "") + token.value + "%")
            continue
        number: float = float(token.value)
        alone = (
            functions
            and functions[-1] in _POSITIONAL
            and (tokens[before].subtype == "OPEN" or tokens[before].type == "SEP")
            and (tokens[after].subtype == "CLOSE" or tokens[after].type == "SEP")
        )
        if number not in {0, 1} and not alone:
            number = -number if negative else number
            found.append(int(number) if number == int(number) else number)
    return found


def _formula_findings(
    store: WorkbookIndex,
    node: dict[str, Any],
    kinds: tuple[str, ...],
    row: int,
    column: int,
) -> Iterator[_Found]:
    """What one formula, or one defined name, shows by itself."""
    formula = node.get("formula")
    if not formula:
        return
    facts: dict[str, dict[str, Any]] = {}
    if "external" in kinds and (books := store.linked_workbooks(node["id"])):
        facts["external"] = {"workbooks": _listed(books)}
    if {"constant", "dynamic", "volatile", "error"} & set(kinds):
        try:
            tokens = formula_tokens(formula)
        except Exception:
            tokens = []  # The notes of the item say that it could not be read.
        calls = [
            token.value[:-1].upper().removeprefix("_XLFN.")
            for token in tokens
            if token.type == "FUNC" and token.subtype == "OPEN"
        ]
        # Naming a constant is what a formula should do with it.
        if node["kind"] == "cell" and (numbers := _numbers(tokens)):
            facts["constant"] = {"numbers": _listed(numbers)}
        if found := [call for call in calls if call in _DYNAMIC]:
            facts["dynamic"] = {"functions": _listed(found)}
        if found := [call for call in calls if call in _VOLATILE]:
            facts["volatile"] = {"functions": _listed(found)}
        if any(t.type == "OPERAND" and _is_gone(t) for t in tokens):
            facts["error"] = {}
    for kind in kinds:
        if kind in facts:
            item = _item(store, node, kind, facts[kind])
            if node["kind"] == "cell":
                _with_group(item, store.formula_group(node["id"]))
            yield row, column, _NUMBERS[kind], item


def _is_gone(token: Any) -> bool:
    return token.subtype in {"ERROR", "RANGE"} and "#REF!" in token.value


def _item(
    store: WorkbookIndex, node: dict[str, Any], kind: str, facts: dict[str, Any]
) -> dict[str, Any]:
    item = cell_facts(node["id"], node)
    if node["kind"] == "name":
        scope = node.get("sheet")
        item.update(kind="name", id=node["name"])
        del item["saved"]
        if scope:
            item["id"] = f"{quote_sheet(scope)}!{node['name']}"
    return {"kind": item.pop("kind"), "id": item.pop("id"), "risk": kind, **item} | (
        facts
    )


def _with_group(item: dict[str, Any], group: tuple[int, str] | None) -> None:
    """How many cells share a finding, and the last of them."""
    if group and group[0] > 1:
        item["cells"], item["last"] = group


# One sheet ------------------------------------------------------------------


class _Sheet:
    """The findings of one sheet, for rows that follow one another."""

    def __init__(self, store: WorkbookIndex, sheet: str, kinds: tuple[str, ...]):
        self.store, self.sheet, self.kinds = store, sheet, kinds
        self.readers = _Readers(store, sheet) if "unread" in kinds else None
        #: The (formula, error) pairs already counted, or first seen before.
        self.errors: set[tuple[str, str]] = set()
        #: Per column, the last row known to continue a run, and its category.
        self.runs: dict[int, tuple[int, Any]] = {}

    def step(self, top: int, bottom: int) -> Iterator[_Found]:
        found = [self._formulas(top, bottom)]
        if {"unread", "error"} & set(self.kinds):
            found.append(self._inputs(top, bottom))
        if "error" in self.kinds:
            found.append(self._saved_errors(top, bottom))
        if "inconsistent" in self.kinds:
            found.append(self._breaks(top, bottom))
        return heapq.merge(*found, key=lambda item: item[:3])

    def _node(self, row: int, column: int) -> dict[str, Any] | None:
        return self.store.get(f"{quote_sheet(self.sheet)}!{a1(row, column)}")

    def _formulas(self, top: int, bottom: int) -> Iterator[_Found]:
        """The first cell of each copied formula stands for them all."""
        words = None
        if "constant" not in self.kinds:  # Any formula can hold a number.
            words = {w for kind in self.kinds for w in _WORDS.get(kind, ())}
            if not words:
                return
        for row, column, node in self.store.first_formulas(
            self.sheet, top, bottom, words
        ):
            yield from _formula_findings(self.store, node, self.kinds, row, column)

    def _saved_errors(self, top: int, bottom: int) -> Iterator[_Found]:
        """Formulas whose saved result is an error, one for each error."""
        for row, column, node_id, pattern, error in self.store.saved_as(
            self.sheet, top, bottom, EXCEL_ERRORS
        ):
            if (pattern, error) in self.errors:
                continue
            item = _item(self.store, self.store[node_id], "error", {})
            if item["saved"].get("type") != "error":
                continue  # A text spelt like an error.
            if pattern:
                self.errors.add((pattern, error))
                cells, first, last = self.store.group_errors(pattern, error)
                if first != node_id:
                    continue
                _with_group(item, (cells, last))
            yield row, column, _NUMBERS["error"], item

    def _inputs(self, top: int, bottom: int) -> Iterator[_Found]:
        """Runs of typed cells down a column: unread numbers, or one error."""
        previous: dict[int, Any] = {}
        current: dict[int, Any] = {}
        at = top - 1
        for row, column, value, kind in self.store.literal_values(
            self.sheet, (max(1, top - 1), 1, bottom, 1 << 31)
        ):
            if row != at:
                previous, current = (current if row == at + 1 else {}), {}
                at = row
            category = self._category(row, column, value, kind)
            if category is None:
                continue
            current[column] = category
            if row < top or (
                previous.get(column) == category and (row - 1) % _RUN_ROWS
            ):
                continue
            last = self._run(row, column, category)
            name, _ = category
            item = _item(self.store, self._node(row, column) or {}, name, {})
            if last > row:
                rect = Rect(self.sheet, row, column, last, column)
                item.update(kind="range", id=rect.to_a1(), cells=last - row + 1)
            yield row, column, _NUMBERS[name], item

    def _category(self, row: int, column: int, value: Any, kind: str) -> Any:
        known, category = self.runs.get(column, (0, None))
        if row <= known:
            return category
        if kind == "error":
            return ("error", value) if "error" in self.kinds else None
        if self.readers is None or kind not in {"number", "date", "boolean"}:
            return None
        return None if self.readers.read(row, column) else ("unread", None)

    def _run(self, row: int, column: int, category: Any) -> int:
        """The last row of the run that starts here."""
        end = row - (row - 1) % _RUN_ROWS + _RUN_ROWS - 1
        last = row
        for below, _, value, kind in self.store.literal_values(
            self.sheet, (row + 1, column, end, column)
        ):
            if below != last + 1 or category != self._category(
                below, column, value, kind
            ):
                break
            last = below
        self.runs[column] = (last, category)
        return last

    # Breaks ------------------------------------------------------------------

    def _breaks(self, top: int, bottom: int) -> Iterator[_Found]:
        """Cells between two copies of one formula, which hold something else.

        At least two copies have to follow each other on one side: formulas on
        every other row are a layout.
        """
        waiting: list[Any] = []
        above: dict[int, list[tuple[int, str]]] = {}
        left: list[tuple[int, str]] = []
        at = 0
        for row, column, pattern in self.store.formula_patterns(
            self.sheet, max(1, top - _GAP - 1), bottom + _GAP
        ):
            if row != at:
                at, left = row, []
                yield from self._settled(waiting, row - _GAP, top, bottom)
            history = above.setdefault(column, [])
            for line, place, vertical in ((history, row, True), (left, column, False)):
                if line and line[-1] != (place - 1, pattern):
                    for before, other in reversed(line):
                        if other == pattern or place - before > _GAP + 1:
                            break
                    if other == pattern and 1 < place - before <= _GAP + 1:
                        for between in range(before + 1, place):
                            cell = (between, column) if vertical else (row, between)
                            heapq.heappush(
                                waiting, (*cell, (before, place, vertical, pattern))
                            )
                line.append((place, pattern))
                del line[: -_GAP - 1]
        yield from self._settled(waiting, bottom + 1, top, bottom)

    def _settled(
        self, waiting: list[Any], before: int, top: int, bottom: int
    ) -> Iterator[_Found]:
        """The breaks above a row: no other can come before them."""
        done = None
        while waiting and waiting[0][0] < before:
            row, column, (first, last, vertical, pattern) = heapq.heappop(waiting)
            if not top <= row <= bottom or (row, column) == done:
                continue
            item = self._break(row, column, first, last, vertical, pattern)
            if item is not None:
                done = (row, column)
                yield row, column, _NUMBERS["inconsistent"], item

    def _break(
        self, row: int, column: int, first: int, last: int, vertical: bool, pattern: str
    ) -> dict[str, Any] | None:
        def place(position: int) -> tuple[int, int]:
            return (position, column) if vertical else (row, position)

        if not any(
            self.store.pattern_at(self.sheet, *place(beyond)) == pattern
            for beyond in (first - 1, last + 1)
            if beyond > 0
        ):
            return None
        node = self._node(row, column)
        if node is None or node["kind"] == "array_result":
            return None
        if not node.get("formula") and node.get("value") in {None, ""}:
            return None
        if node.get("formula"):
            if (self.store.formula_group(node["id"]) or (1, ""))[0] > 2:
                # Copied the other way too, as the totals of a table are.
                own = self.store.pattern_at(self.sheet, row, column)
                beside = ((0, 1), (0, -1)) if vertical else ((1, 0), (-1, 0))
                if any(
                    self.store.pattern_at(self.sheet, row + down, column + right) == own
                    for down, right in beside
                ):
                    return None
            above = place(first)
            for source in node.get("dependencies", []):
                rect = parse_ref(source)
                if rect and rect.ncells > 1 and _holds(rect, *above):
                    return None  # It adds up the cells it stands among.
        origin = self._node(*place(first))
        assert origin is not None
        expected = Translator(origin["formula"], origin["cell"])
        facts = {"expected": expected.translate_formula(a1(row, column))}
        return _item(self.store, node, "inconsistent", facts)


def _holds(rect: Rect, row: int, column: int) -> bool:
    return rect.r1 <= row <= rect.r2 and rect.c1 <= column <= rect.c2


class _Readers:
    """Which cells of a sheet some formula reads, directly or in a range."""

    def __init__(self, store: WorkbookIndex, sheet: str):
        self.store, self.sheet = store, quote_sheet(sheet)
        self.unused = store.unused_names()
        #: Rows read, merged, for each span of columns.
        self.spans: dict[tuple[int, int], tuple[list[int], list[int]]] = {}
        self.columns: dict[int, list[tuple[list[int], list[int]]]] = {}
        for r1, c1, r2, c2 in store.read_ranges(sheet, self.unused):
            starts, ends = self.spans.setdefault((c1, c2), ([], []))
            if ends and r1 <= ends[-1] + 1:
                ends[-1] = max(ends[-1], r2)
            else:
                starts.append(r1)
                ends.append(r2)

    def read(self, row: int, column: int) -> bool:
        spans = self.columns.get(column)
        if spans is None:
            spans = self.columns[column] = [
                rows for (c1, c2), rows in self.spans.items() if c1 <= column <= c2
            ]
        for starts, ends in spans:
            at = bisect_right(starts, row) - 1
            if at >= 0 and row <= ends[at]:
                return True
        node_id = f"{self.sheet}!{a1(row, column)}"
        return any(
            reader not in self.unused for reader in self.store.readers_of(node_id)
        )
