"""What changed between two versions of a workbook, read from their indexes.

Both indexes hold their cells by sheet, row and column, so a comparison is a
merge of two ordered streams: what it holds does not grow with the workbook.

Rows inserted or deleted move every cell below them, and Excel rewrites the
references to those cells. ``Alignment`` finds such rows first. Cells are then
compared with the one they come from, and a formula with what Excel would have
made of the old one: only a change somebody made is left.
"""

from __future__ import annotations

import heapq
import math
import random
import re
import sqlite3
import time
from array import array
from bisect import bisect_left, bisect_right
from collections import Counter, defaultdict
from collections.abc import Callable, Generator, Iterator
from contextlib import closing, contextmanager
from dataclasses import dataclass, field, replace
from itertools import accumulate, groupby
from operator import itemgetter
from typing import Any

from linexcel.contract import Clock, Row
from linexcel.facts import saved_value
from linexcel.formula_scope import local_tokens
from linexcel.lazy_store import WorkbookIndex
from linexcel.refs import MAX_ROW, a1, quote_sheet, split_sheet_prefix
from linexcel.row_identity import Cells, telling_columns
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
#: Rows that have to match right after one found that far, and after one found
#: farther, before what follows them is weighed.
_CLOSE, _CONFIRM = 10, (1, 3)
#: Rows weighed ahead, and places weighed for one row.
_AROUND, _TRIES = 128, 512
#: A row in its place differs that often, where edits were made.
_EDITED = 0.1
#: Rows that say how common a mark is.
_SAMPLE = 2_000
#: Rows always looked at, and how far evidence can fall before it stops.
_NEAR, _MARGIN = 3, 5
#: Rows that match in a row before the search looks as far as at first again.
_SETTLED = 1_000
#: Under this share of rows found again in their place, rows that came or went
#: cannot be told.
_UNSURE = 0.5
#: Marks and cells read to know, blocks of rows looked at, and how many times.
_WEIGHED, _CELLS_READ, _LOOKED_AT, _LOOKS = 8_000, 40_000, 100, 3
#: Cells that a row takes the room of, besides its own.
_A_ROW = 5
#: Rows that can take the place of one another, and the share of them that can be
#: moved by hand, before a sheet was sorted.
_SWAPPED, _BY_HAND = 2, 0.3
#: Seconds that matching the rows can take past the time allowed. An index just
#: built can leave none, and the next call would have to match them all the same.
GRACE = 5
#: Those it takes at most to look at what some rows hold.
_A_LOOK = 2
#: Cells that moved along their row before a column is said to have come or gone,
#: and rows nothing names before one that came, or went, before it is in doubt.
_MANY = 5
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
    #: Rows came, went or were sorted, and what names them does not say which.
    unsure: bool = False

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
    old_rows: array,
    old_marks: array,
    new_rows: array,
    new_marks: array,
    check: Callable[[], None] = lambda: None,
) -> Alignment:
    """Match the rows of two versions by what they hold.

    ``rows`` are the numbers of the rows that hold something and ``marks``
    what tells one from another. A row whose mark changed is taken for the
    same row, unless those after it show that others came or went: they have to
    match elsewhere, and more tellingly than they would by chance. ``check`` can
    stop the search, which is called before each one.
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
    misses = matches = 0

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

    # Drawn, not one row in so many: rows can come round at the same pace.
    sample = new_marks
    if news > _SAMPLE:
        sample = random.Random(0).choices(new_marks, k=_SAMPLE)
    common = Counter(sample)
    #: How far apart the last rows are: where all blocks together lead.
    last = new_rows[-1] - old_rows[-1] if olds and news else 0
    weights: dict[int, tuple[float, float]] = {}
    #: How unlikely it is, over the sheet, that rows alike are not the same.
    doubt = math.log(max(olds, news, 1))

    def weight(mark: int) -> tuple[float, float]:
        """What a row says for a place, when it matches there and when not.

        Two rows that hold the same amount are one row; two that hold the same
        rating say little. These are the logarithms of how much likelier each
        is in the right place than in another.
        """
        if mark not in weights:
            if len(weights) >= _SAMPLE:
                weights.clear()
            share = max(1, common[mark]) / len(sample)
            weights[mark] = (
                math.log((1 - _EDITED) / share),
                min(0.0, math.log(_EDITED / max(1 - share, _EDITED))),
            )
        return weights[mark]

    def evidence(a: int, apart: int, enough: float = math.inf) -> float:
        """How much the rows from an old one on say that they are ``apart``.

        As far as they say more: past another block, they are elsewhere.
        """
        best = total = 0.0
        b = bisect_left(new_rows, old_rows[a] + apart)
        for at in range(a, min(olds, a + _AROUND)):
            place, mark = old_rows[at] + apart, old_marks[at]
            while b < news and new_rows[b] < place:
                b += 1
            known = weights.get(mark) or weight(mark)
            if b < news and new_rows[b] == place and new_marks[b] == mark:
                total += known[0]
                best = max(best, total)
                if best >= enough:
                    break
            else:
                total += known[1]
                if total < best - doubt - _MARGIN:
                    break
        return best

    def needed(rows: int) -> float:
        """The evidence a block takes, for chance alone to give it hardly ever.

        The longer it is, the more there are like it, but for the one that ends
        where the sheet does; and the more rows were looked for in vain, the
        more often chance was tried.
        """
        others = 0.0 if offset + rows == last else math.log(2 * abs(rows))
        return doubt + others + 2 * math.log(1 + misses)

    def alike(at: int, apart: int) -> bool:
        b = bisect_left(new_rows, place := old_rows[at] + apart)
        return b < news and new_rows[b] == place and new_marks[b] == old_marks[at]

    def typed_over(a: int) -> range | None:
        """The rows from an old one on, up to where they match in place again."""
        total, end = 0.0, a
        for at in range(a, min(olds, a + _AROUND)):
            total += weight(old_marks[at])[0 if alike(at, offset) else 1]
            if total <= 0:
                total, end = 0.0, at + 1
            elif total >= needed(1):
                return range(a, end)
        return None

    def simpler(typed: range, a: int, rows: int) -> bool:
        """Whether rows typed over tell less of a story than a block does.

        If what follows is in its place, as many rows went as came.
        """
        ahead = range(a, min(olds, a + len(typed)))
        left = sum(not alike(at, offset + rows) for at in ahead)
        return sum(not alike(at, offset) for at in typed) <= 2 * abs(rows) + left

    def block(a: int, b: int, rows: int) -> Cut:
        """The rows that came or went before two that match.

        They end there, unless they all hold nothing from some row on: the
        blank rows between were there before. ``i`` and ``j`` are the first
        rows not matched yet.
        """
        if rows > 0:
            at = old_rows[a] + offset
            if j < b and new_rows[j] < at and new_rows[b - 1] < new_rows[j] + rows:
                at = new_rows[j]
            return Cut(at - offset, at, rows)
        at = old_rows[a] + rows
        if i < a and old_rows[i] < at and old_rows[a - 1] < old_rows[i] - rows:
            at = old_rows[i]
        return Cut(at, at + offset, rows)

    def places(i: int, j: int, ahead: int) -> Iterator[tuple[int, int]]:
        """Rows that may be the same: the old one further on, or the new one."""
        here, there = old_rows[i] + offset, new_rows[j]
        for mark, marks, start, stop, came in (
            (old_marks[i], new_marks, j, min(end_j, j + ahead), True),
            (new_marks[j], old_marks, i, min(end_i, i + ahead), False),
        ):
            tries = 0
            while start < stop and tries < _TRIES:
                try:
                    start = marks.index(mark, start, stop)
                except ValueError:
                    break
                a, b = (i, start) if came else (start, j)
                farther = new_rows[b] > here if came else old_rows[a] + offset > there
                if farther and follow(a, b):
                    tries += 1
                    yield a, b
                start += 1

    while i < end_i and j < end_j:
        here, there = old_rows[i] + offset, new_rows[j]
        if here == there and old_marks[i] == new_marks[j]:
            i, j, matches = i + 1, j + 1, matches + 1
            if matches == _SETTLED:
                misses = 0
            continue
        matches = 0
        stay = evidence(i, offset, needed(1))
        if stay < needed(1):
            check()
            # Where nothing matches any more, looking far for every row would
            # cost the square of the sheet.
            ahead = max(_NEAR, _LOOK_AHEAD // (1 + misses))
            found, best = None, 0.0
            typed: range | None = range(-1, 0)  # Not looked at yet.
            for a, b in places(i, j, ahead):
                rows = new_rows[b] - (old_rows[a] + offset)
                gain = evidence(a, offset + rows) - needed(rows)
                if gain > stay and gain > best:
                    if typed is not None and typed.start < 0:
                        typed = typed_over(i)
                    if typed is None or not simpler(typed, a, rows):
                        found, best = (a, b, rows), gain
            if found:
                a, b, rows = found
                cuts.append(block(a, b, rows))
                offset += rows
                i, j, misses = a, b, 0
                continue
            misses += 1
        i += here <= there
        j += there <= here
    # Rows at the end that match one another can match in their place as well: what
    # came or went is then past the last one, where it moves no reference.
    if end_i < olds and not _stayed(
        old_rows, old_marks, new_rows, new_marks, end_i, end_j, offset
    ):
        assert after is not None
        if rows := after - offset:
            cuts.append(block(end_i, end_j, rows))
        return Alignment(cuts)
    last_old = old_rows[-1] if olds else 0
    last_new = new_rows[-1] if news else 0
    rows = last_new - (last_old + offset)
    if rows > 0:
        return Alignment(cuts, Cut(last_old + 1, last_old + offset + 1, rows))
    if rows < 0:
        return Alignment(cuts, Cut(last_new - offset + 1, last_new + 1, rows))
    return Alignment(cuts)


def _stayed(
    old_rows: array,
    old_marks: array,
    new_rows: array,
    new_marks: array,
    i: int,
    j: int,
    offset: int,
) -> bool:
    """Whether the last rows of one version all match at the same offset."""
    sides = (
        (old_rows, old_marks, i, new_rows, new_marks, offset),
        (new_rows, new_marks, j, old_rows, old_marks, -offset),
    )
    for rows, marks, start, others, other_marks, apart in sides:
        at = bisect_left(others, rows[start] + apart)
        left = len(rows) - start
        if at + left <= len(others) and all(
            others[at + step] == rows[start + step] + apart
            and other_marks[at + step] == marks[start + step]
            for step in range(left)
        ):
            return True
    return False


#: The rows of a sheet that hold something, and the mark of each.
Marked = tuple[array, array]


@dataclass(frozen=True)
class Lost:
    """Rows in a row that are not found again where an alignment puts them.

    As places in the rows of each version, with those that came or went after.
    """

    old: range
    new: range
    rows: int
    #: Whether rows came or went right after: perhaps it was before, or between.
    open: bool

    def past(self, numbers: array, named: list[int]) -> Lost:
        """Those after the last row that is named."""
        end = self.old.start + self.rows
        last = bisect_right(named, numbers[end - 1])
        first = bisect_right(numbers, named[last - 1]) if last else 0
        return replace(self, rows=min(self.rows, end - first))


@dataclass(frozen=True)
class _Fit:
    """An alignment, and how well the rows are found again where it puts them."""

    found: Alignment
    placed: float
    lost: list[Lost]
    sorted: bool


def _lost(
    found: Alignment, old: Marked, new: Marked
) -> tuple[float, list[Lost], array]:
    """The share of the rows found again in their place, and those that are not.

    With the marks of all of those, and of the rows said to have gone.
    Every other row can be lost: the most rows in a row are kept, one more than
    are looked at, and first those that can hide where others came or went.
    """
    (rows, marks), (others, other_marks) = old, new
    most: list[tuple[bool, int, int, Lost]] = []
    astray = array("q")
    same = 0

    def add(one: Lost) -> None:
        item = (one.open and one.rows >= _MANY, one.rows, -one.old.start, one)
        if len(most) <= _LOOKED_AT:
            heapq.heappush(most, item)
        else:
            heapq.heappushpop(most, item)

    start = offset = 0
    for cut in [*found.cuts, *([found.tail] if found.tail else []), None]:
        stop = bisect_left(rows, cut.old) if cut else len(rows)
        b = bisect_left(others, rows[start] + offset) if start < len(rows) else 0
        begun = None
        for a in range(start, stop):
            place = rows[a] + offset
            while b < len(others) and others[b] < place:
                b += 1
            if b < len(others) and others[b] == place and other_marks[b] == marks[a]:
                same += 1
                if begun:
                    ends = range(begun[0], a), range(begun[1], b)
                    add(Lost(*ends, a - begun[0], False))
                    begun = None
            else:
                astray.append(marks[a])
                begun = begun or (a, b)
        if cut:
            start = bisect_left(rows, cut.old + max(0, -cut.rows))
            astray.extend(marks[stop:start])
            offset += cut.rows
        else:
            start = len(rows)
        if begun:
            b = bisect_left(others, cut.new + max(0, cut.rows)) if cut else len(others)
            ends = range(begun[0], start), range(begun[1], max(begun[1], b))
            add(Lost(*ends, stop - begun[0], cut is not None))
    fewest = min(len(rows), len(others))
    placed = same / fewest if fewest else 1.0
    return placed, [item[-1] for item in most], astray


def _sorted(found: Alignment, old: Marked, new: Marked, astray: array) -> bool:
    """Whether rows are found again, but not where an alignment puts them.

    Some can be moved by hand: they went from one place and came to another.
    Told by the marks that are ``astray``, or some thousands of them, on rows
    like no other.
    """
    step = 1 + len(astray) // _WEIGHED
    wanted = {mark for mark in astray if not mark % step}
    sides: list[dict[int, int]] = []
    for rows, marks in (old, new):
        places: dict[int, int] = {}
        for row, mark in zip(rows, marks, strict=True):
            if mark in wanted:
                places[mark] = 0 if mark in places else row
        sides.append(places)
    cuts = [*found.cuts, *([found.tail] if found.tail else [])]
    came = [(cut.new, cut.new + cut.rows) for cut in cuts if cut.rows > 0]
    lost = strayed = 0
    for mark, row in sides[0].items():
        place = sides[1].get(mark, 0)
        if not row or not place:
            continue
        if (here := found.moved(row)) != place:
            lost += 1
            at = bisect_right(came, (place, math.inf))
            strayed += here is not None and not (at and place < came[at - 1][1])
    few = min(len(old[1]), len(new[1])) * _BY_HAND / step
    return strayed > _SWAPPED or lost > max(_SWAPPED, few)


def _windows(
    lost: list[Lost], olds: int, news: int, rows: float
) -> tuple[list[range], list[range]]:
    """Where to look in each version for what names the lost rows: there and around.

    As many windows on both sides, in the same order, that do not overlap, of
    so many ``rows`` together if they can.
    """
    windows: tuple[list[range], list[range]] = [], []
    most = sorted(lost, key=lambda one: (not one.open, -one.rows))[:_LOOKED_AT]
    left = int(rows / len(most) / 2)
    for one in sorted(most, key=lambda one: one.old.start):
        # Enough rows, in all windows, for one value to show that it is common.
        around = max(_NEAR, min(_AROUND - one.rows, left - one.rows))
        wide = [
            range(max(0, part.start - around), min(size, part.stop + around))
            for part, size in ((one.old, olds), (one.new, news))
        ]
        if windows[0] and any(
            part.start <= side[-1].stop
            for part, side in zip(wide, windows, strict=True)
        ):
            wide = [
                range(side[-1].start, max(side.pop().stop, part.stop))
                for part, side in zip(wide, windows, strict=True)
            ]
        for part, side in zip(wide, windows, strict=True):
            side.append(part)
    return windows


def _typed(
    side: Side,
    sheet: str,
    rows: array,
    windows: list[range],
    check: Callable[[], None],
) -> tuple[dict[int, Cells], bool]:
    """What is typed in some rows, by column, and whether all of them were read.

    Whole rows, until enough cells are read: from the top of each window, then
    down to its bottom.
    """
    found: dict[int, Cells] = {}
    enough = _CELLS_READ // (2 * len(windows))
    whole = True

    def read(window: range) -> int:
        """The place after the last row read."""
        if not window:
            return window.stop
        bounds = (rows[window.start], 1, rows[window.stop - 1], 1 << 31)
        cells = 0
        with closing(side.read("literal_values", sheet, bounds)) as values:
            for row, held in groupby(values, itemgetter(0)):
                check()
                found[row] = {column: (kind, value) for _, column, value, kind in held}
                cells += len(found[row]) + _A_ROW
                if cells >= enough:
                    return bisect_right(rows, row)
        return window.stop

    for window in windows:
        at = read(window)
        left = window.stop - at
        if left > 0:
            many = min(left, at - window.start)
            whole &= many == left
            whole &= read(range(window.stop - many, window.stop)) == window.stop
    return found, whole


def _marks(
    side: Side,
    sheet: str,
    patterns: bool,
    check: Callable[[], None],
    telling: frozenset[int] | None = None,
) -> Marked:
    """The rows of a sheet that hold something, each with its mark.

    Typed values make the mark: an inserted row changes the formulas of many
    others. A row of formulas alone has nothing else than their patterns.
    ``telling`` keeps the columns that name the rows, where a row has any.
    """
    rows, marks = array("q"), array("q")
    everywhere = (1, 1, 1 << 31, 1 << 31)
    # Closed here even if time runs out: the index is closed soon after.
    with (
        closing(side.read("literal_values", sheet, everywhere)) as values,
        closing(side.read("calculated_cells", sheet)) as results,
    ):
        inputs = groupby(values, itemgetter(0))
        formulas = groupby(results, itemgetter(0))
        typed, copied = next(inputs, None), next(formulas, None)
        while typed or copied:
            row = min(found[0] for found in (typed, copied) if found)
            if not len(rows) % 4096:
                check()
            mark: list[Any] = []
            if typed and typed[0] == row:
                mark += [cell[1:3] for cell in typed[1]]
                typed = next(inputs, None)
            typed_in = tuple(mark)
            alone = not mark
            if copied and copied[0] == row:
                mark += [
                    (cell[1], cell[2] if alone and patterns else None)
                    for cell in copied[1]
                ]
                copied = next(formulas, None)
            if telling:
                mark = [cell for cell in typed_in if cell[0] in telling] or mark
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

    def read(self, method: str, *arguments: Any) -> Generator[Any]:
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
        late: Callable[[], Exception],
    ):
        self.old, self.new, self.kinds, self.clock = old, new, kinds, clock
        #: The error of rows not matched in time.
        self.late = late
        #: Whether results were seen to change without being asked for.
        self.unasked = False
        #: Per sheet, whether most changes are values that moved along their row.
        self._slid: dict[str, bool] = {}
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
        #: Per sheet, the cells changed and those that moved along their row.
        self._counts: defaultdict[str, tuple[int, int]] = defaultdict(lambda: (0, 0))
        self.books = [
            {
                book["bookKey"]: book["filename"]
                for book in side.store.meta.get("externalBooks", [])
            }
            for side in (old, new)
        ]

    def align(self, known: dict[str, Any] | None) -> dict[str, Any]:
        """Find the rows that moved, or take what an earlier call found.

        All of them or none: a formula can read any sheet.
        """
        end = max(self.clock.deadline, time.monotonic() + GRACE)

        def check() -> None:
            self.clock.check()
            if time.monotonic() > end:
                raise self.late()

        for old, new in self.pairs:
            key = old["name"].casefold()
            if known is not None:
                cuts, tail, unsure = known[key]
                found = Alignment([Cut(*c) for c in cuts], tail and Cut(*tail), unsure)
            elif "not_imported" in {old["status"], new["status"]}:
                found = Alignment()
            else:
                found = self._match(old, new, end, check)
            self.alignments[key] = found
        self.shifted = bool(self.renamed) or any(
            found.cuts for found in self.alignments.values()
        )
        return {
            key: [
                [[cut.old, cut.new, cut.rows] for cut in found.cuts],
                found.tail and [found.tail.old, found.tail.new, found.tail.rows],
                found.unsure,
            ]
            for key, found in self.alignments.items()
        }

    def _match(
        self,
        old: dict[str, Any],
        new: dict[str, Any],
        end: float,
        check: Callable[[], None],
    ) -> Alignment:
        """Where the rows of one sheet are, by all that is typed in them.

        Or by the columns that name them, when rows are not found whole: a new
        period fills a column, and no row is what it was. What they say is
        checked on the whole sheet, and looked at again where it fails.
        """
        # A pattern names its sheet, and a formula not read has none.
        same = old["name"] == new["name"]
        same &= old["status"] == new["status"] == "complete"
        pair = (self.old, old["name"]), (self.new, new["name"])

        def fitted(telling: frozenset[int] | None = None) -> tuple[_Fit, list[array]]:
            was, now = (_marks(*side, same, check, telling) for side in pair)
            found = align(*was, *now, check)
            placed, lost, astray = _lost(found, was, now)
            fit = _Fit(found, placed, lost, _sorted(found, was, now, astray))
            return fit, [was[0], now[0]]  # A million marks weigh.

        started = time.monotonic()
        fit, numbers = fitted()
        # Reading the rows again takes as long: without the time, what is known
        # already is better than an error.
        again = time.monotonic() - started
        # By where the sheet ends: a blank row filled in moves nothing.
        uneven = numbers[0][-1:] != numbers[1][-1:]
        # Rows that can be read, with some margin for the wide ones.
        sizes = zip((old, new), numbers, strict=True)
        widest = max(side["inputs"] / max(1, len(rows)) for side, rows in sizes)
        afford = 0.8 * _CELLS_READ / (widest + _A_ROW)
        telling, doubt, thin = None, False, False
        for look in range(_LOOKS + 1):
            if not any(one.open for one in fit.lost) and (
                sum(one.rows for one in fit.lost) <= _SWAPPED
            ):
                break
            if look == _LOOKS or end - time.monotonic() < _A_LOOK:
                doubt = True
                break
            windows = _windows(fit.lost, *map(len, numbers), afford)
            samples = [
                _typed(*side, rows, where, check)
                for side, rows, where in zip(pair, numbers, windows, strict=True)
            ]
            names = telling_columns(samples[0][0], samples[1][0], fit.found.moved)
            doubt |= names.disputed
            thin |= names.thin
            if not names.columns:
                break
            agreed = all(fit.found.moved(a) == b for a, b in names.pairs)
            whole = all(read for _, read in samples) and len(fit.lost) <= _LOOKED_AT
            if agreed and whole:
                # What is left to find is past the last row they name.
                named = [a for a, _ in names.pairs]
                lost = [one.past(numbers[0], named) for one in fit.lost]
                fit = replace(fit, placed=max(fit.placed, _UNSURE), lost=lost)
                break
            # Those that follow elsewhere too: where they do not, look again.
            columns = names.columns | (names.also & (telling or names.also))
            del samples, names  # They weigh as much as the marks to come.
            better = None
            if columns != telling and again < (end - time.monotonic()) / 2:
                numbers = []
                better, numbers = fitted(columns)
            if better is None or better.placed <= fit.placed:
                unread = not whole and any(one.rows >= _MANY for one in fit.lost)
                doubt |= unread or not agreed
                break
            fit, telling = better, columns
        late = any(one.open and one.rows >= _MANY for one in fit.lost)
        few = fit.placed < _UNSURE or (thin and bool(fit.lost))
        fit.found.unsure = doubt or late or fit.sorted or (uneven and few)
        return fit.found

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
                    # Past the block these rows follow, which has the same row.
                    yield (top, top - offset, 0, 0), None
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

    def columns_moved(self) -> list[str]:
        """The sheets where a column came or went, by what was compared so far."""
        return [name for name, slid in self._slid.items() if slid]

    def rows_unsure(self) -> list[str]:
        """The sheets that gained or lost rows nobody can tell from the others."""
        return [
            new["name"]
            for old, new in self.pairs
            # None is looked at when both versions are the same.
            if self.alignments.get(old["name"].casefold(), Alignment()).unsure
        ]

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
        at, held, differ, slid = 0, (set(), set()), *self._counts[old["name"]]
        for (row, column), was, now in _merged(before, after):
            if not (was and now):
                lacking = new if was else old
                if lacking["status"] != "complete":
                    continue  # Not read, perhaps.
            kind = self._changed(old["name"], was, now)
            if kind is None:
                continue
            if kind != "result":
                if row != at:
                    at, held = row, (set(), set())
                differ += 1
                # What one version holds here, the other held to the left. A cell
                # that still holds it went nowhere, whatever its formula is now.
                if (was and was[3]) != (now and now[3]):
                    slid += any(
                        cell and cell[3] and cell[3] in others
                        for cell, others in ((was, held[1]), (now, held[0]))
                    )
                    for cell, values in zip((was, now), held, strict=True):
                        if cell and cell[3]:
                            values.add(cell[3])
                self._counts[old["name"]] = differ, slid
                self._slid[new["name"]] = slid >= _MANY and 2 * slid >= differ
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
            if self._moves_alike(pattern, before, sheet, was, now - was):
                return True
            # A range can also have lost the row it started or ended at.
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
            # A lost reference, ``Data!#REF!``, still names its sheet.
            lost = token.subtype == "ERROR" and not token.value.startswith("#")
            if token.type == "OPERAND" and (token.subtype == "RANGE" or lost):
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
        now = {}
        for token, alignment, match in found:
            prefix, body = split_sheet_prefix(token.value)
            if alignment and match:
                body = _moved_rows(alignment, match)
            if prefix is not None:
                body = f"{self._prefix(prefix, token.value)}!{body}"
            now[id(token)] = body
        # The tokens keep one of several spaces: what is between them is taken
        # from the formula itself.
        parts, at = [], 0
        for token in tokens:
            start = formula.find(token.value, at)
            if start < 0:
                return formula
            parts += [formula[at:start], now.get(id(token), token.value)]
            at = start + len(token.value)
        return "".join(parts) + formula[at:]

    def _prefix(self, prefix: str, reference: str) -> str:
        """The sheet of a reference, or its first and last, under its new name."""
        names = [self.renamed.get(n.casefold(), n) for n in prefix.split(":")]
        if ":".join(names) == prefix:
            # As written. A lost reference ends with a ``!`` of its own.
            return reference[: -len(split_sheet_prefix(reference)[1]) - 1]
        if all(quote_sheet(name) == name for name in names):
            return ":".join(names)
        return "'" + ":".join(names).replace("'", "''") + "'"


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
