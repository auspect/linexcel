"""Which columns say that a row of one version is a row of the other.

A model that is updated every quarter gets a new value in each row: compared
whole, no row is found again. Some of its columns still name the rows. Others
only seem to: a rank or a line number holds the same values in both versions,
on other rows.

So the columns are judged by what they explain. Rows are paired by each
promising column, and the pairing that finds most cells unchanged is right:
the columns that followed their row in it are those that tell.
"""

from __future__ import annotations

from collections import Counter
from collections.abc import Hashable, Iterable, Mapping

#: A row, as what it holds in each column.
Cells = Mapping[int, Hashable]
Columns = tuple[int, ...]

#: Columns tried alone.
_SEEDS = 6
#: A column follows its row when at least that share of its cells did.
_FOLLOWS = 0.5
#: Columns stay together while each one tells that share of rows more.
_GAIN = 0.01


def telling_columns(old: list[Cells], new: list[Cells]) -> frozenset[int] | None:
    """The columns to find rows by, or ``None`` if all of them do as well."""
    everything = tuple(sorted({c for side in (old, new) for row in side for c in row}))
    found = {column: len(_pairs(old, new, (column,))) for column in everything}
    seeds: list[Columns] = [
        (column,)
        for column in sorted(everything, key=lambda c: (-found[c], c))[:_SEEDS]
        if found[column]
    ]
    if shared := tuple(c for c in everything if _share(old, new, c) >= _FOLLOWS):
        seeds.append(shared)
    best = max(
        seeds, key=lambda columns: _unchanged(old, new, columns), default=everything
    )
    pairs = _pairs(old, new, best)
    stable = [c for c in everything if _followed(old, new, pairs, c) >= _FOLLOWS]
    chosen = tuple(c for c in best if c in stable)
    told = len(_pairs(old, new, chosen))
    while rest := [column for column in stable if column not in chosen]:
        more, column = max(
            (len(_pairs(old, new, (*chosen, column))), -column) for column in rest
        )
        if more <= told * (1 + _GAIN):
            break
        chosen, told = (*chosen, -column), more
    if _unchanged(old, new, chosen) <= _unchanged(old, new, everything):
        return None
    return frozenset(chosen)


def _rows(rows: list[Cells], columns: Columns) -> dict[Hashable, int]:
    """The rows that hold in some columns what no other row does."""
    found: dict[Hashable, int] = {}
    for at, row in enumerate(rows):
        key = tuple(map(row.get, columns))
        if any(value is not None for value in key):
            found[key] = -1 if key in found else at
    return found


def _pairs(old: list[Cells], new: list[Cells], columns: Columns) -> list:
    """The rows of both versions that some columns say are the same."""
    if not columns:
        return []
    after = _rows(new, columns)
    return [
        (a, b)
        for key, a in _rows(old, columns).items()
        if a >= 0 and (b := after.get(key, -1)) >= 0
    ]


def _unchanged(old: list[Cells], new: list[Cells], columns: Columns) -> int:
    """How many cells a pairing finds again in their row."""
    return sum(
        len(old[a].items() & new[b].items()) for a, b in _pairs(old, new, columns)
    )


def _followed(
    old: list[Cells], new: list[Cells], pairs: Iterable[tuple[int, int]], column: int
) -> float:
    """The share of the cells of a column that stayed with their row."""
    same = held = 0
    for a, b in pairs:
        was, now = old[a].get(column), new[b].get(column)
        held += was is not None or now is not None
        same += was is not None and was == now
    return same / held if held else 0.0


def _share(old: list[Cells], new: list[Cells], column: int) -> float:
    """The share of the values of a column found in both, on whatever row."""
    sides = [
        Counter(row[column] for row in rows if column in row) for rows in (old, new)
    ]
    fewest = min(side.total() for side in sides)
    return (sides[0] & sides[1]).total() / fewest if fewest else 0.0
