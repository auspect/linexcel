"""What changed between two versions of a workbook, read from their indexes.

Both indexes hold their cells by sheet, row and column, so a comparison is a
merge of two ordered streams: what it holds does not grow with the workbook.

Rows inserted or deleted move every cell below them, and Excel rewrites the
references to those cells. ``Alignment`` finds such rows first. Cells are then
compared with the one they come from, and a formula with what Excel would have
made of the old one: only a change somebody made is left.
"""

from __future__ import annotations

import re
import sqlite3
from array import array
from bisect import bisect_right
from collections.abc import Callable, Generator, Iterator
from contextlib import contextmanager
from dataclasses import dataclass, field
from itertools import accumulate, groupby
from operator import itemgetter
from typing import Any

from linexcel.contract import Clock, Row
from linexcel.facts import saved_value
from linexcel.formula_scope import local_tokens
from linexcel.lazy_store import WorkbookIndex
from linexcel.refs import MAX_ROW, a1, quote_sheet, split_sheet_prefix
from linexcel.structured_refs import formula_tokens

KINDS = {
    "input": "a typed value that changed, came or went",
    "formula": "a formula or a defined name that changed, came or went",
    "result": "a saved result that changed while its formula did not",
}
#: A change of one input changes the results of all that depends on it.
ON_REQUEST = ("result",)

#: Rows looked at ahead for the one that should be here.
_LOOK_AHEAD = 20_000
#: Rows around that show a row was changed in place.
_NEAR = 3
#: Rows that have to match after one found that far, and after one found farther.
_CLOSE, _CONFIRM = 10, (1, 3)
_ROWS = re.compile(
    r"(?P<c1>\$?[A-Za-z]{1,3})?(?P<a1>\$?)(?P<r1>[1-9]\d*)"
    r"(?::(?P<c2>\$?[A-Za-z]{1,3})?(?P<a2>\$?)(?P<r2>[1-9]\d*))?"
)
_BOOK = re.compile(r"\[(\d+)\]")


# Rows that moved ------------------------------------------------------------


@dataclass(frozen=True)
class Cut:
    """Whole rows that came (``rows`` > 0) or went (< 0).

    ``old`` and ``new`` are the first row of the block, or the one after it,
    in each version.
    """

    old: int
    new: int
    rows: int


@dataclass
class Alignment:
    """Where the rows of one version of a sheet are in the other."""

    cuts: list[Cut] = field(default_factory=list)
    #: Rows after the last one of the other version: they move no reference.
    tail: Cut | None = None

    def __post_init__(self):
        self._starts = [cut.old for cut in self.cuts]
        self._offsets = [0, *accumulate(cut.rows for cut in self.cuts)]

    def moved(self, row: int) -> int | None:
        """The row that an old one is now, or ``None`` if it was deleted."""
        at = bisect_right(self._starts, row)
        if at and row < self._starts[at - 1] - self.cuts[at - 1].rows:
            return None
        return min(MAX_ROW, row + self._offsets[at])

    def bound(self, row: int, *, last: bool) -> int:
        """The same for a range, which a deletion shortens: one of its ends."""
        while (now := self.moved(row)) is None:
            cut = self.cuts[bisect_right(self._starts, row) - 1]
            row = cut.old - 1 if last else cut.old - cut.rows
            if row < 1:
                return 0
        return now


def align(
    old_rows: array, old_marks: array, new_rows: array, new_marks: array
) -> Alignment:
    """Match the rows of two versions by what they hold.

    ``rows`` are the numbers of the rows that hold something and ``marks``
    what tells one from another. A row whose mark changed is taken for the
    same row, unless the rows around show that others came or went.
    """
    olds, news = len(old_rows), len(new_rows)
    i = j = offset = 0
    while (
        i < olds
        and i < news
        and old_marks[i] == new_marks[i]
        and old_rows[i] == new_rows[i]
    ):
        i += 1
    j = i
    end_i, end_j, after = olds, news, None
    if i < olds and j < news:
        after = new_rows[-1] - old_rows[-1]
        while (
            end_i > i
            and end_j > j
            and old_marks[end_i - 1] == new_marks[end_j - 1]
            and new_rows[end_j - 1] - old_rows[end_i - 1] == after
        ):
            end_i, end_j = end_i - 1, end_j - 1
    cuts: list[Cut] = []

    def follow(a: int, b: int) -> bool:
        """Whether the rows after two that match do too, as far apart."""
        apart = new_rows[b] - old_rows[a]
        for step in range(1, _CONFIRM[abs(apart - offset) > _CLOSE] + 1):
            if a + step >= olds or b + step >= news:
                return a + step >= olds and b + step >= news or step > 1
            if (
                old_marks[a + step] != new_marks[b + step]
                or new_rows[b + step] - old_rows[a + step] != apart
            ):
                return False
        return True

    def in_place(a: int, b: int) -> bool:
        """Whether the next rows are where they were."""
        near = {}
        for step in range(1, _NEAR + 1):
            if b + step < news:
                near[new_rows[b + step]] = new_marks[b + step]
        return any(
            a + step < olds
            and near.get(old_rows[a + step] + offset) == old_marks[a + step]
            for step in range(1, _NEAR + 1)
        )

    def find(marks: array, mark: int, start: int, stop: int, ok: Callable) -> int:
        while start < stop:
            try:
                start = marks.index(mark, start, stop)
            except ValueError:
                break
            if ok(start):
                return start
            start += 1
        return -1

    misses = 0
    while i < end_i and j < end_j:
        here, there = old_rows[i] + offset, new_rows[j]
        if here == there and old_marks[i] == new_marks[j]:
            i, j = i + 1, j + 1
            continue
        if not in_place(i, j):
            # Where nothing matches any more, looking far for every row would
            # cost the square of the sheet.
            ahead = max(_NEAR, _LOOK_AHEAD // (1 + misses))
            k = find(
                new_marks,
                old_marks[i],
                j,
                min(end_j, j + ahead),
                lambda b: new_rows[b] > here and follow(i, b),
            )
            m = -1
            if k < 0:
                m = find(
                    old_marks,
                    new_marks[j],
                    i,
                    min(end_i, i + ahead),
                    lambda a: old_rows[a] + offset > there and follow(a, j),
                )
            if k >= 0 or m >= 0:
                a, b = (i, k) if k >= 0 else (m, j)
                rows = new_rows[b] - (old_rows[a] + offset)
                if rows > 0:
                    cuts.append(Cut(old_rows[a], old_rows[a] + offset, rows))
                else:
                    cuts.append(Cut(old_rows[a] + rows, new_rows[b], rows))
                offset += rows
                i, j, misses = a, b, 0
                continue
            misses += 1
        i += here <= there
        j += there <= here
    if end_i < olds:
        assert after is not None
        rows, a, b = after - offset, old_rows[end_i], new_rows[end_j]
        if rows > 0:
            cuts.append(Cut(a, b - rows, rows))
        elif rows < 0:
            cuts.append(Cut(a + rows, b, rows))
        return Alignment(cuts)
    last_old = old_rows[-1] if olds else 0
    last_new = new_rows[-1] if news else 0
    rows = last_new - (last_old + offset)
    if rows > 0:
        return Alignment(cuts, Cut(last_old + 1, last_old + offset + 1, rows))
    if rows < 0:
        return Alignment(cuts, Cut(last_new - offset + 1, last_new + 1, rows))
    return Alignment(cuts)


def _marks(side: Side, sheet: str, patterns: bool, clock: Clock) -> tuple[array, array]:
    """The rows of a sheet that hold something, each with its mark.

    Typed values make the mark: an inserted row changes the formulas of many
    others. A row of formulas alone has nothing else than their patterns.
    """
    rows, marks = array("q"), array("q")
    inputs = groupby(
        side.read("literal_values", sheet, (1, 1, 1 << 31, 1 << 31)), itemgetter(0)
    )
    formulas = groupby(side.read("calculated_cells", sheet), itemgetter(0))
    typed, copied = next(inputs, None), next(formulas, None)
    while typed or copied:
        row = min(found[0] for found in (typed, copied) if found)
        if not row % 4096:
            clock.check()
        mark: list[Any] = []
        if typed and typed[0] == row:
            mark += [cell[1:3] for cell in typed[1]]
            typed = next(inputs, None)
        alone = not mark
        if copied and copied[0] == row:
            mark += [
                (cell[1], cell[2] if alone and patterns else None) for cell in copied[1]
            ]
            copied = next(formulas, None)
        rows.append(row)
        marks.append(hash(tuple(mark)))
    return rows, marks


# Two workbooks --------------------------------------------------------------


@dataclass(frozen=True)
class Side:
    """One version: its index, and the sheets it was asked to compare."""

    store: WorkbookIndex
    #: Says that this index, and not the other, is damaged.
    damaged: Callable[[Exception], Exception]

    @contextmanager
    def reading(self) -> Generator[WorkbookIndex]:
        try:
            yield self.store
        except sqlite3.DatabaseError as exc:
            raise self.damaged(exc) from None

    def read(self, method: str, *arguments: Any) -> Iterator[Any]:
        with self.reading() as store:
            yield from getattr(store, method)(*arguments)

    def node(self, node_id: str) -> dict[str, Any]:
        with self.reading() as store:
            return store[node_id]

    def sheets(self) -> dict[str, dict[str, Any]]:
        details = self.store.meta["sheetDetails"]
        return {sheet["name"].casefold(): sheet for sheet in details}


class Comparison:
    """The differences between two indexes, in the order of the new one."""

    def __init__(
        self,
        old: Side,
        new: Side,
        kinds: tuple[str, ...],
        renamed: dict[str, str],
        clock: Clock,
    ):
        self.old, self.new, self.kinds, self.clock = old, new, kinds, clock
        #: Whether results were seen to change without being asked for.
        self.unasked = False
        before, after = old.sheets(), new.sheets()
        #: ``(old, new)`` details of each sheet there is in both versions.
        self.pairs: list[tuple[dict[str, Any], dict[str, Any]]] = []
        back = {name.casefold(): key for key, name in renamed.items()}
        self.added, self.renamed = [], renamed
        for key, sheet in after.items():
            source = back.get(key, key)
            if source in before and (key in back or source not in renamed):
                pair = before.pop(source), sheet
                self.pairs.append(pair)
                if pair[0]["name"] != sheet["name"]:  # Perhaps only its case.
                    self.renamed = {**self.renamed, source: sheet["name"]}
            else:
                self.added.append(sheet)
        self.removed = list(before.values())
        self.alignments: dict[str, Alignment] = {}
        self.books = [
            {
                book["bookKey"]: book["filename"]
                for book in side.store.meta.get("externalBooks", [])
            }
            for side in (old, new)
        ]

    def align(self, known: dict[str, Any] | None) -> dict[str, Any]:
        """Find the rows that moved, or take what an earlier call found."""
        for old, new in self.pairs:
            key = old["name"].casefold()
            if known is not None:
                cuts, tail = known[key]
                found = Alignment([Cut(*c) for c in cuts], tail and Cut(*tail))
            elif "not_imported" in {old["status"], new["status"]}:
                found = Alignment()
            else:
                # A pattern names its sheet, and a formula not read has none.
                same = old["name"] == new["name"]
                same &= old["status"] == new["status"] == "complete"
                found = align(
                    *_marks(self.old, old["name"], same, self.clock),
                    *_marks(self.new, new["name"], same, self.clock),
                )
            self.alignments[key] = found
        self.shifted = bool(self.renamed) or any(
            found.cuts for found in self.alignments.values()
        )
        return {
            key: [
                [[cut.old, cut.new, cut.rows] for cut in found.cuts],
                found.tail and [found.tail.old, found.tail.new, found.tail.rows],
            ]
            for key, found in self.alignments.items()
        }

    def rows(self, after: tuple[int, ...] | None) -> Iterator[Row]:
        """The differences past a position: names, sheets, then cells."""
        last = after or (0, 0, 0, 0, 0)
        if last[0] == 0:
            for number, item in enumerate(self._names(), 1):
                if number > last[1] and item:
                    yield (0, number, 0, 0, 0), item
        whole = [(sheet, "removed") for sheet in self.removed]
        whole += [(sheet, "added") for sheet in self.added]
        for number, (sheet, change) in enumerate(whole, 1):
            if (1, number, 0, 0, 0) > last:
                item = {"kind": "sheet", "id": sheet["name"], "change": change}
                if sheet["status"] != "not_imported":
                    item |= {k: sheet[k] for k in ("formulas", "inputs")}
                yield (1, number, 0, 0, 0), item
        for number, (old, new) in enumerate(self.pairs, 2):
            if number < last[0] or "not_imported" in {old["status"], new["status"]}:
                continue
            found = self._sheet(old, new, last[1:] if number == last[0] else None)
            for key, item in found:
                yield (number, *key), item
                if item is None:
                    return

    # Names -------------------------------------------------------------------

    def _names(self) -> Iterator[dict[str, Any] | None]:
        """One element for each name of either version, changed or not."""

        names = (
            self.old.read("names_in_order", self.renamed),
            self.new.read("names_in_order", {}),
        )
        for _, *ids in _merged(*names):
            old, new = (
                side.node(node_id) if node_id else None
                for side, node_id in zip((self.old, self.new), ids, strict=True)
            )
            if "formula" not in self.kinds or (
                old and new and self._same_formula(old, new, None, 0, 0)
            ):
                yield None
                continue
            node = new or old
            assert node is not None
            scope = node.get("sheet")
            label = f"{quote_sheet(scope)}!{node['name']}" if scope else node["name"]
            item = {"kind": "name", "id": label, "change": _change(old, new)}
            yield item | {
                side: {"formula": found["formula"]} if found else None
                for side, found in (("old", old), ("new", new))
            }

    # Sheets ------------------------------------------------------------------

    def _sheet(
        self, old: dict[str, Any], new: dict[str, Any], after: tuple[int, ...] | None
    ) -> Iterator[Row]:
        """``((new row, old row, 0 or 1, column), item)`` of one sheet."""
        alignment = self.alignments[old["name"].casefold()]
        last = after or (0, 0, 0, 0)
        row, offset = 1, 0  # In the new version.
        ends = []
        for side, sheet in ((self.old, old), (self.new, new)):
            with side.reading() as store:
                ends.append(store.last_row(sheet["name"]))
        cuts = [*alignment.cuts, *([alignment.tail] if alignment.tail else [])]
        for cut in [*cuts, None]:
            bottom = cut.new - 1 if cut else max(ends[0] + offset, ends[1])
            for top, end in self.clock.steps(max(row, last[0]), bottom):
                if end is None:
                    yield (top, 0, 0, 0), None
                    return
                for key, item in self._cells(old, new, top, end, offset):
                    if key > last:
                        yield key, item
            if cut is None:
                break
            key = (cut.new, cut.old, 0, 0)
            lacking = old if cut.rows > 0 else new
            # What a partial index lacks at its end was perhaps only not read.
            known = cut is not alignment.tail or lacking["status"] == "complete"
            if key > last and known:
                yield key, self._block(old, new, cut)
            offset += cut.rows
            row = cut.new + max(0, cut.rows)

    def _block(
        self, old: dict[str, Any], new: dict[str, Any], cut: Cut
    ) -> dict[str, Any]:
        came = cut.rows > 0
        side, sheet = (self.new, new) if came else (self.old, old)
        first = cut.new if came else cut.old
        last = first + abs(cut.rows) - 1
        with side.reading() as store:
            cells = store.count_cells(sheet["name"], (first, 1, last, 1 << 31))
        return {
            "kind": "rows",
            "id": f"{quote_sheet(sheet['name'])}!{first}:{last}",
            "change": "added" if came else "removed",
            "cells": cells,
        }

    def _cells(
        self,
        old: dict[str, Any],
        new: dict[str, Any],
        top: int,
        bottom: int,
        offset: int,
    ) -> Iterator[tuple[tuple[int, int, int, int], dict[str, Any]]]:
        before = (
            ((cell[0] + offset, cell[1]), cell)
            for cell in self.old.read(
                "compared_cells", old["name"], top - offset, bottom - offset
            )
        )
        after = (
            (cell[:2], cell)
            for cell in self.new.read("compared_cells", new["name"], top, bottom)
        )
        for (row, column), was, now in _merged(before, after):
            if not (was and now):
                lacking = new if was else old
                if lacking["status"] != "complete":
                    continue  # Not read, perhaps.
            kind = self._changed(old["name"], was, now)
            if kind is None:
                continue
            if kind not in self.kinds:
                self.unasked |= kind == "result"
                continue
            address = f"{quote_sheet(new['name'])}!{a1(row, column)}"
            item = {"kind": "cell", "id": address, "type": kind}
            item["change"] = _change(was, now)
            if was:
                source = f"{quote_sheet(old['name'])}!{a1(was[0], column)}"
                if source != address:
                    item["was"] = source
            for name, cell in (("old", was), ("new", now)):
                item[name] = None
                if cell:
                    node = cell[6]()
                    item[name] = {"saved": saved_value(node)}
                    if cell[2] and kind == "formula":
                        item[name] = {"formula": cell[2], **item[name]}
            if kind == "result" and now and now[2]:
                item["formula"] = now[2]
            yield (row, row - offset, 1, column), item

    def _changed(self, sheet: str, was: Any, now: Any) -> str | None:
        """The kind of a change between two cells, if there is one."""
        formulas = [cell[2] for cell in (was, now) if cell]
        if any(formulas):
            if len(formulas) < 2 or None in formulas:
                return "formula"
            if not self._same_formula(
                {"formula": was[2], "sheet": sheet, "pattern": was[4]},
                {"formula": now[2], "pattern": now[4]},
                sheet,
                was[0],
                now[0],
            ):
                return "formula"
            return None if was[3] == now[3] else "result"
        if was and now and was[3] == now[3]:
            return None
        return "result" if any(cell and cell[5] for cell in (was, now)) else "input"

    # Formulas ----------------------------------------------------------------

    def _same_formula(
        self,
        old: dict[str, Any],
        new: dict[str, Any],
        sheet: str | None,
        was: int,
        now: int,
    ) -> bool:
        """Whether a formula is the old one, as Excel would have moved it."""
        before, after = old["formula"], new["formula"]
        if "[" in before and self.books[0] != self.books[1]:
            before, after = (
                _BOOK.sub(lambda m, b=books: f"[{b.get(m[1], m[1])}]", text)
                for text, books in zip((before, after), self.books, strict=True)
            )
        if not self.shifted:
            return before == after
        pattern = old.get("pattern")
        if pattern and pattern == new.get("pattern"):
            return self._moves_alike(pattern, before, sheet, was, now - was)
        return self._moved(before, sheet or old.get("sheet")) == after

    def _moves_alike(
        self, pattern: str, formula: str, sheet: str | None, row: int, offset: int
    ) -> bool:
        """The same for two cells of one copied formula, without rewriting it.

        Their references are alike from where each cell is. They are the same
        when what they point at moved as far as the cell did.
        """
        if not hasattr(self, "_patterns"):
            self._patterns: dict[str, list[tuple[Alignment, bool, int]]] = {}
        rows = self._patterns.get(pattern)
        if rows is None:
            if len(self._patterns) > 10_000:
                self._patterns.clear()
            rows = self._patterns[pattern] = []
            for _, alignment, match in self._references(formula_tokens(formula), sheet):
                if alignment is None or match is None:
                    continue
                for fixed, number in ((match["a1"], "r1"), (match["a2"], "r2")):
                    if match[number]:
                        at = int(match[number])
                        rows.append((alignment, bool(fixed), at if fixed else at - row))
        for alignment, fixed, at in rows:
            place = at if fixed else row + at
            if alignment.moved(place) != place + (0 if fixed else offset):
                return False
        return True

    def _references(
        self, tokens: list[Any], sheet: str | None
    ) -> Iterator[tuple[Any, Alignment | None, re.Match | None]]:
        """The references of a formula, with the rows each names.

        Without rows for a whole column, a name or a sheet not compared.
        """
        local = local_tokens(tokens)
        for token in tokens:
            if token.type == "OPERAND" and token.subtype == "RANGE":
                if token in local or "[" in token.value:
                    continue
                prefix, body = split_sheet_prefix(token.value)
                alignment = self.alignments.get((prefix or sheet or "").casefold())
                match = _ROWS.fullmatch(body)
                if match and not (match["c1"] or match["r2"]):
                    match = None  # ``5`` alone names no row.
                yield token, alignment, match

    def _moved(self, formula: str, sheet: str | None) -> str:
        """What Excel makes of a formula when rows move and sheets are renamed."""
        try:
            tokens = formula_tokens(formula)
            found = list(self._references(tokens, sheet))
        except Exception:
            return formula
        for token, alignment, match in found:
            prefix, body = split_sheet_prefix(token.value)
            if alignment and match:
                body = _moved_rows(alignment, match)
            if prefix is not None:
                name = self.renamed.get(prefix.casefold(), prefix)
                written = token.value[: token.value.rindex("!")]
                prefix = quote_sheet(name) if name != prefix else written
                body = f"{prefix}!{body}"
            token.value = body
        return "=" + "".join(token.value for token in tokens)


def _moved_rows(alignment: Alignment, match: re.Match) -> str:
    first = int(match["r1"])
    if match["r2"] is None:
        now = alignment.moved(first)
        return f"{match['c1']}{match['a1']}{now}" if now else "#REF!"
    start = alignment.bound(first, last=False)
    end = alignment.bound(int(match["r2"]), last=True)
    if start > end or not end:
        return "#REF!"
    return (
        f"{match['c1'] or ''}{match['a1']}{start}:{match['c2'] or ''}{match['a2']}{end}"
    )


def _change(old: Any, new: Any) -> str:
    return "changed" if old and new else "added" if new else "removed"


def _merged(
    old: Iterator[tuple[Any, Any]], new: Iterator[tuple[Any, Any]]
) -> Iterator[tuple[Any, Any, Any]]:
    """``(key, old, new)`` of two streams in the order of their keys."""
    was, now = next(old, None), next(new, None)
    while was or now:
        if now is None or (was and was[0] < now[0]):
            assert was is not None
            yield was[0], was[1], None
            was = next(old, None)
        elif was is None or now[0] < was[0]:
            yield now[0], None, now[1]
            now = next(new, None)
        else:
            yield was[0], was[1], now[1]
            was, now = next(old, None), next(new, None)
