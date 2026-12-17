"""Which columns say that a row of one version is a row of the other.

A model that is updated every quarter gets a new value in each row: compared
whole, no row is found again. Some of its columns still name the rows. Others
only seem to: a line number or a rank holds the same values in both versions,
on other rows.

So rows are paired by each promising column, or columns, and the pairings are
judged by what they say together:

- Rows that came or went leave the others in their order. A pairing that does
  not is a rank, or the table was sorted.
- Numbers that count the rows are the same wherever a row came: they say
  nothing. Any other column whose values all moved by as many rows at some
  place did not do so by chance.
- Between two pairings that say as much, the one that finds most typed cells
  unchanged is right. Formulas are alike on any two rows.

What is left in doubt is said to be: the answer may be wrong, never silently.
"""

from __future__ import annotations

import math
import re
from bisect import bisect_left, bisect_right
from collections import Counter, defaultdict
from collections.abc import Callable, Hashable, Iterable, Mapping
from dataclasses import dataclass
from itertools import pairwise

#: What some rows hold in each column, by the number of the row.
Cells = Mapping[int, Hashable]
Rows = Mapping[int, Cells]
Columns = tuple[int, ...]
Pairs = list[tuple[int, int]]

#: Pairings weighed, and columns left out in turn of those taken together.
_WEIGHED, _TOGETHER = 32, 8
#: A column follows its row when at least that share of its cells did; a pairing
#: is proof when it tells that share of the rows.
_FOLLOWS = 0.5
#: A column that follows so well is kept even if it tells no row more.
_ALWAYS = 0.98
#: Columns stay together while each one tells that share of rows more.
_GAIN = 0.01
#: A pairing that leaves fewer rows in their order follows no row.
_ORDERED = 0.6
#: A column whose values are nearly all found again has to find them in place:
#: that share of what it would if no row had moved, and not by chance alone.
_AGAIN, _IN_PLACE, _TELLS = 0.8, 0.8, 0.2
#: Rows that are not a chance.
_FEW = 4
#: One that finds that share of what the best one does is as good, if they
#: disagree on more rows than a slip, or than that share of them.
_CLOSE, _SLIP, _DISAGREE = 0.9, 2, 0.02
#: The share of even steps that makes numbers a count.
_EVEN = 0.9
_DIGITS = re.compile(r"\d{1,15}")


@dataclass(frozen=True)
class Names:
    """What names the rows, as far as can be told."""

    #: Empty when nothing does.
    columns: frozenset[int] = frozenset()
    #: Columns that follow those rows as well, and need not.
    also: frozenset[int] = frozenset()
    #: The rows they say are the same, in order.
    pairs: tuple[tuple[int, int], ...] = ()
    #: Other columns say otherwise, or rows are found again in another order.
    disputed: bool = False
    #: Too few rows are told to know where one came or went.
    thin: bool = False


@dataclass(frozen=True)
class _Pairing:
    columns: Columns
    pairs: Pairs
    #: Rows it says are elsewhere than the first ones are.
    moved: int


def telling_columns(
    old: Rows, new: Rows, moved: Callable[[int], int | None] = lambda row: row
) -> Names:
    """The columns to find the rows by.

    ``moved`` is where the rows of the old version seem to be, when compared whole.
    """
    before, after = _by_column(old), _by_column(new)
    fewest = min(len(old), len(new))
    ends = max(old, default=0), max(new, default=0)
    found: list[_Pairing] = []
    shared: list[int] = []
    crossed = 0  # Rows told by a column that does not leave them in order.
    again: list[int] = []
    words: Pairs = []  # Such as the total under line numbers.
    for column in sorted(before.keys() & after.keys()):
        was, now = before[column], after[column]
        pairs = _pairs(was, now)
        ordered = _in_order(pairs)
        if _counts_rows(was, now, ordered, fewest):
            words += [pair for pair in ordered if _number(was[pair[0]]) is None]
            continue
        if found_again := _share(was, now) >= _FOLLOWS:
            again.append(column)
        if not _keeps_order(ordered, pairs):
            crossed = max(crossed, len(pairs))
        else:
            if found_again:
                shared.append(column)
            if ordered:
                found.append(_Pairing((column,), ordered, _moved(ordered, ends)))
    for columns in _together(shared, before, after, found):
        pairs = _pairs(*(_keys(rows, columns) for rows in (old, new)))
        ordered = _in_order(pairs)
        if ordered and _keeps_order(ordered, pairs):
            found.append(_Pairing(columns, ordered, _moved(ordered, ends)))
    most = max((len(pairing.pairs) for pairing in found), default=0)
    if most < max(1, fewest * _FOLLOWS):
        disputed = crossed > _FEW or any(pairing.moved > _SLIP for pairing in found)
        disputed |= any(_strayed(before[c], after[c], moved) for c in again)
        return Names(disputed=disputed, thin=True)

    found = [pairing for pairing in found if len(pairing.pairs) >= most * _FOLLOWS]
    found.sort(key=lambda pairing: (-pairing.moved, -len(pairing.pairs)))
    scores = [_unchanged(old, new, pairing.pairs) for pairing in found[:_WEIGHED]]
    farthest = found[0].moved
    best = max(
        range(len(scores)),
        key=lambda at: (found[at].moved >= farthest * _FOLLOWS, scores[at], -at),
    )
    chosen = found[best]
    disputed = any(
        _disagree(chosen.pairs, rival.pairs)
        and (rival.moved >= farthest * _FOLLOWS or score >= scores[best] * _CLOSE)
        for rival, score in zip(found, scores, strict=False)
    )
    placed = _placed(chosen.pairs)
    # Together they can name rows that one of them, alone, finds elsewhere.
    disputed |= len(chosen.columns) > 1 and any(
        _strayed(before[c], after[c], placed) for c in chosen.columns
    )
    astray = [pair for pair in words if placed(pair[0]) != pair[1]]
    disputed |= ends in astray or len(astray) > _SLIP
    followed = _followed(old, new, chosen.pairs)
    # A year moves to the next month when the oldest one goes: a column has to
    # follow the rows that are elsewhere, besides all the others.
    stakes = [(a, b) for a, b in chosen.pairs if moved(a) != b]
    for column, share in _followed(old, new, stakes).items():
        if share < _FOLLOWS:
            followed[column] = 0.0
    return Names(
        _kept(old, new, chosen, followed),
        frozenset(c for c in shared if followed.get(c, 0) >= _ALWAYS),
        tuple(chosen.pairs),
        disputed,
    )


def _kept(
    old: Rows, new: Rows, chosen: _Pairing, followed: Mapping[int, float]
) -> frozenset[int]:
    """The columns that follow the rows of a pairing, without those of no use."""
    stable = [column for column, share in followed.items() if share >= _FOLLOWS]
    columns = tuple(c for c in stable if c in chosen.columns)

    def told(columns: Columns) -> int:
        return len(_pairs(*(_keys(rows, columns) for rows in (old, new))))

    count = told(columns)
    # Those with the most cells: the others tell few rows more.
    held = Counter(column for row in old.values() for column in row)
    stable.sort(key=lambda column: -held[column])
    del stable[_WEIGHED:]
    while rest := [column for column in stable if column not in columns]:
        more, column = max((told((*columns, column)), -column) for column in rest)
        if more <= count * (1 + _GAIN):
            break
        columns, count = (*columns, -column), more
    return frozenset(columns)


def _together(
    shared: list[int],
    before: Mapping[int, Cells],
    after: Mapping[int, Cells],
    found: list[_Pairing],
) -> list[Columns]:
    """Columns that may name the rows together, where none does alone.

    One that follows the place and not the row spoils all the others: those that
    stay in place most are left out first.
    """
    stays = {
        column: sum(after[column].get(row) == v for row, v in before[column].items())
        for column in shared
    }
    alone = {pairing.columns[0] for pairing in found}
    tried = [tuple(shared), tuple(c for c in shared if c not in alone)]
    for most in sorted(set(stays.values()), reverse=True)[:_TOGETHER]:
        tried.append(tuple(c for c in shared if stays[c] < most))
    return [columns for columns in dict.fromkeys(tried) if len(columns) > 1]


def _by_column(rows: Rows) -> dict[int, dict[int, Hashable]]:
    columns: defaultdict[int, dict[int, Hashable]] = defaultdict(dict)
    for row, cells in rows.items():
        for column, held in cells.items():
            columns[column][row] = held
    return columns


def _keys(rows: Rows, columns: Columns) -> dict[int, Hashable]:
    """What each row holds in some columns, if it holds anything there."""
    kept = frozenset(columns)
    keys = (
        (row, tuple(part for cell in cells.items() if cell[0] in kept for part in cell))
        for row, cells in rows.items()
    )
    return {row: key for row, key in keys if key}


def _pairs(was: Cells, now: Cells) -> Pairs:
    """The rows of both versions that hold what no other row does."""
    sides: list[dict[Hashable, int]] = []
    for keys in (was, now):
        rows: dict[Hashable, int] = {}
        for row, key in keys.items():
            rows[key] = 0 if key in rows else row
        sides.append(rows)
    return [(a, b) for key, a in sides[0].items() if a and (b := sides[1].get(key, 0))]


def _in_order(pairs: Pairs) -> Pairs:
    """As many of the pairs as can be, such that no two rows cross.

    Without one that contradicts those before and after it: it is a chance.
    """
    ends: list[int] = []  # The last new row of the best chain of each length…
    last: list[int] = []  # … and the pair it is in.
    before: list[int] = []
    for at, (_, b) in enumerate(pairs):
        length = bisect_left(ends, b)
        before.append(last[length - 1] if length else -1)
        ends[length:length] = [b] if length == len(ends) else []
        last[length:length] = [at] if length == len(last) else []
        ends[length], last[length] = b, at
    chain, at = [], last[-1] if last else -1
    while at >= 0:
        chain.append(pairs[at])
        at = before[at]
    chain.reverse()
    apart = [None, *(b - a for a, b in chain), None]
    return [
        pair
        for pair, left, here, right in zip(
            chain, apart, apart[1:], apart[2:], strict=False
        )
        if left is None or left != right or here == left
    ]


def _keeps_order(ordered: Pairs, pairs: Pairs) -> bool:
    """Whether so many rows stay in order that chance does not do it.

    It leaves twice the square root of them.
    """
    chance = min(2 * math.sqrt(len(pairs)) + 1, len(pairs) - 1)
    return len(ordered) >= max(len(pairs) * _ORDERED, chance)


def _placed(pairs: Pairs) -> Callable[[int], int]:
    """Where the rows around those of a pairing are: as far as the one before."""
    rows = [a for a, _ in pairs]

    def moved(row: int) -> int:
        a, b = pairs[max(0, bisect_right(rows, row) - 1)]
        return row + b - a

    return moved


def _strayed(was: Cells, now: Cells, moved: Callable[[int], int | None]) -> bool:
    """Whether a column has its values again, and they are not where they should."""
    sides = [Counter(side.values()) for side in (was, now)]
    size = len(was) * len(now)
    chance = sum(many * sides[1][held] for held, many in sides[0].items()) / size
    places = {row: moved(row) for row in was}
    same = {a: b for a, b in places.items() if b and now.get(b) == was[a]}
    share, placed = _share(was, now), len(same) / min(len(was), len(now))
    if share >= _AGAIN and share - chance >= _TELLS:
        if placed - chance < (share - chance) * _IN_PLACE:
            return True
    # Only some rows moved: what is not in its place is found again nearby.
    here = set(same.values())
    left = {row: held for row, held in was.items() if row not in same}
    other = {row: held for row, held in now.items() if row not in here}
    return (
        chance < _TELLS
        and min(len(left), len(other)) > _FEW
        and _share(left, other) >= _AGAIN
    )


def _moved(pairs: Pairs, ends: tuple[int, int]) -> int:
    """How many rows are not as far from their old place as the first one.

    One alone can be a chance, except the last one: a total stays under its table.
    """
    apart = [b - a for a, b in pairs]
    return sum(
        here != apart[0]
        and (
            here in apart[max(0, at - 1) : at] + apart[at + 1 : at + 2] or pair == ends
        )
        for at, (here, pair) in enumerate(zip(apart, pairs, strict=True))
    )


def _counts_rows(was: Cells, now: Cells, pairs: Pairs, rows: int) -> bool:
    """Whether a column counts the rows: ``1, 2, 3`` or ``Line 1, Line 2``.

    No number left its place, or all did when the first one did. A title above or
    a total below can hold a number too, and rows can be missing in between, but
    not most of the ``rows``: years written once each do not count them.
    """
    counts: list[dict[int, float]] = []
    for side in (was, now):
        numbers = [(row, n) for row, held in side.items() if (n := _number(held))]
        if len(numbers) < rows * _FOLLOWS:
            return False
        gaps = Counter(b - a for (a, _), (b, _) in pairwise(numbers))
        gap = gaps.most_common(1)[0][0] if gaps else 0
        near = [(a, b) for a, b in pairwise(numbers) if b[0] - a[0] == gap]
        steps = [b - a for (_, a), (_, b) in near]
        step, often = Counter(steps).most_common(1)[0] if steps else (0, 0)
        if not step or often + _SLIP < len(steps) * _EVEN:
            return False
        count: dict[int, float] = {}
        for (here, following), apart in zip(near, steps, strict=True):
            if apart == step:
                count |= (here, following)
        counts.append(count)
    first = [next(iter(count.values())) for count in counts]
    places = {b - a for a, b in pairs if a in counts[0] and b in counts[1]}
    return places == {0} or (first[0] == first[1] and len(places) == 1)


def _number(held: Hashable) -> float | None:
    """The number in a cell, or the last one in its text. A date is a name."""
    kind, value = held if isinstance(held, tuple) else (None, held)
    if kind == "number" and isinstance(value, int | float):
        return value
    digits = _DIGITS.findall(value) if isinstance(value, str) else ()
    return int(digits[-1]) if digits else None


def _unchanged(old: Rows, new: Rows, pairs: Pairs) -> int:
    """How many cells a pairing finds again in their row."""
    return sum(len(old[a].items() & new[b].items()) for a, b in pairs)


def _followed(old: Rows, new: Rows, pairs: Pairs) -> dict[int, float]:
    """The share of the cells of each column that stayed with their row."""
    held: Counter[int] = Counter()
    same: Counter[int] = Counter()
    for a, b in pairs:
        was, now = old[a], new[b]
        held.update(was.keys() | now.keys())
        same.update(column for column, _ in was.items() & now.items())
    return {column: same[column] / held[column] for column in sorted(held)}


def _share(was: Cells, now: Cells) -> float:
    """The share of the values of a column found in both, on whatever row."""
    sides = [Counter(side.values()) for side in (was, now)]
    return (sides[0] & sides[1]).total() / min(len(was), len(now))


def _disagree(pairs: Iterable[tuple[int, int]], others: Pairs) -> bool:
    """Whether two pairings find the same rows in different places."""
    known = dict(pairs)
    both = [known[a] != b for a, b in others if a in known]
    return sum(both) > max(_SLIP, len(both) * _DISAGREE)
