#!/usr/bin/env python3
"""Exhaustive bounded check of the precedents of a copied formula.

Property (a group's precedents are what its cells read). A report folds the
copies of a formula into one node and links it to the places they read, taken
from the index. For every run of copies:

- one node: the copies of one formula are one node, and only they are in it;
- complete: every cell that a copy reads is in a place the node is linked to.
  Otherwise a precedent is silently missing;
- exact: no linked place holds a cell that no copy reads. Otherwise the node
  shows a precedent that does not exist.

Supporting property (keys separate different references). At one cell, two
different references never get the same key. Without it a node could mix
formulas that do not carry the same logic.

The check runs the real code from a workbook to the graph: it writes a file,
indexes it and builds its report. Nothing is modelled by hand except the
oracle: each reference is generated from integers and copied by adding to them,
so the cells it reads are known by construction, without parsing.

    uv run python <this file>             the check, about half a minute
    uv run python <this file> --quick     a smaller window, for the commit hook
    uv run python <this file> --mutants   prove the check can fail: it breaks the
                                          code in memory, one way after another

Exit codes: 0 no violation; 1 a violation, or (with --mutants) a broken variant
that went unnoticed or whose text is no longer in the code.
"""

from __future__ import annotations

import argparse
import itertools
import sys
import tempfile
import time
import types
from collections import defaultdict
from contextlib import contextmanager
from dataclasses import dataclass
from pathlib import Path

ROOT = Path(__file__).resolve().parents[4]
sys.path.insert(0, str(ROOT / "src"))

from openpyxl import Workbook  # noqa: E402

from linexcel import lazy, lazy_store, refs, report_graph  # noqa: E402
from linexcel.lazy_store import WorkbookIndex, build_index  # noqa: E402

#: The data sheet is filled to here: whole rows and columns stop there.
LAST = 9
DATA = "Data 1"
#: How a formula is copied: down, across, as a block, and with a gap.
COPIES = {
    "down": ((0, 0), (1, 0), (2, 0)),
    "across": ((0, 0), (0, 1), (0, 2)),
    "block": ((0, 0), (0, 1), (1, 0), (1, 1)),
    "gap": ((0, 0), (1, 0), (3, 0)),
}

# Broken variants: the module, the text it replaces and the new one. Each must
# make the check report a violation that the unbroken code does not.
MUTANTS = [
    (
        "ranges that slide keep the end of the first one",
        report_graph,
        "max(last[2], area[2])",
        "last[2]",
    ),
    (
        "ranges with a gap between them are taken for one",
        report_graph,
        "area[0] <= last[2] + gap",
        "area[0] <= last[2] + gap + 2",
    ),
    (
        "cells kept apart from the nodes are not linked",
        lazy_store,
        "AND (s.kind IS NULL OR s.kind<>'cell')",
        "AND s.kind<>'cell'",
    ),
    (
        "the last row of a sheet is left out",
        report_graph,
        "self.store.last_row(sheet) or 1,",
        "self.store.last_row(sheet) - 1,",
    ),
    (
        "the key writes an anchored row like a relative one",
        refs,
        'r = f"R{row}" if abs_row else _rel("R", row - base_row)',
        'r = _rel("R", row - base_row)',
    ),
    (
        "the key drops the column of a cell reference",
        refs,
        "        return r + c\n",
        "        return r\n",
    ),
]


def letters(column: int) -> str:
    """Column letters, written here so the oracle does not use linexcel."""
    out = ""
    while column > 0:
        column, rest = divmod(column - 1, 26)
        out = chr(65 + rest) + out
    return out


@dataclass(frozen=True)
class Ref:
    """A reference as numbers: its ends, and whether each one is anchored."""

    #: ``(row, its anchor, column, its anchor)``; a row or a column can be none.
    ends: tuple[tuple[int | None, bool, int | None, bool], ...]

    def copied(self, down: int, across: int) -> Ref:
        """What Excel writes in a cell that many rows and columns further."""
        return Ref(
            tuple(
                (
                    row if row is None or fixed_row else row + down,
                    fixed_row,
                    column if column is None or fixed_column else column + across,
                    fixed_column,
                )
                for row, fixed_row, column, fixed_column in self.ends
            )
        )

    @property
    def text(self) -> str:
        return ":".join(
            ("" if column is None else "$" * fixed_column + letters(column))
            + ("" if row is None else "$" * fixed_row + str(row))
            for row, fixed_row, column, fixed_column in self.ends
        )

    @property
    def cells(self) -> set[tuple[int, int]]:
        rows = [end[0] for end in self.ends]
        columns = [end[2] for end in self.ends]
        first_row, last_row = (1, LAST) if None in rows else (min(rows), max(rows))
        first, last = (1, LAST) if None in columns else (min(columns), max(columns))
        return {
            (row, column)
            for row in range(first_row, last_row + 1)
            for column in range(first, last + 1)
        }


def generate(rows: tuple[int, ...], columns: tuple[int, ...]):
    """Every reference with its ends in a window, however anchored and ordered."""
    flags = (False, True)
    ends = [
        (row, fixed_row, column, fixed_column)
        for row in rows
        for column in columns
        for fixed_row in flags
        for fixed_column in flags
    ]
    for end in ends:
        yield Ref((end,))
    for first, second in itertools.product(ends, ends):
        yield Ref((first, second))
    whole = [(None, False, column, fixed) for column in columns for fixed in flags]
    yield from (Ref(pair) for pair in itertools.product(whole, whole))
    whole = [(row, fixed, None, False) for row in rows for fixed in flags]
    yield from (Ref(pair) for pair in itertools.product(whole, whole))


def workbook(runs: list[tuple[Ref, str]], path: Path) -> list[list[tuple[int, int]]]:
    """Write the runs, each one a formula of its own; the cells of each."""
    book = Workbook()
    data = book.active
    data.title = DATA
    for row, column in itertools.product(range(1, LAST + 1), repeat=2):
        data.cell(row, column, 1)
    sheet = book.create_sheet("F")
    places = []
    for number, (ref, way) in enumerate(runs):
        top, left = number // 400 * 5 + 1, number % 400 * 4 + 1
        places.append([])
        for down, across in COPIES[way]:
            cell = top + down, left + across
            # The number keeps two runs from being one formula.
            sheet.cell(
                *cell, f"=SUM('{DATA}'!{ref.copied(down, across).text})+{number}"
            )
            places[-1].append(cell)
    book.save(path)
    return places


def violations(refs_checked: list[Ref], build=report_graph.build) -> list[str]:
    """What the report of these references gets wrong, as sentences."""
    runs = [(ref, way) for ref in refs_checked for way in COPIES]
    with tempfile.TemporaryDirectory(
        prefix="linexcel-lineage-", ignore_cleanup_errors=True
    ) as folder:
        path, index = Path(folder) / "runs.xlsx", Path(folder) / "index.sqlite"
        places = workbook(runs, path)
        build_index(path, index)
        with WorkbookIndex(index) as store:
            # Only the lineage is checked: no time is left for the results.
            limits = report_graph.Limits(
                10**6, 10**6, out_of_time=lambda: True, steps_out_of_time=lambda: True
            )
            graph = build(store, limits=limits)
    nodes = {node["id"]: node for node in graph["nodes"]}
    linked = defaultdict(set)
    for edge in graph["edges"]:
        linked[edge["target"]].add(edge["source"])
    found = []
    for (ref, way), cells in zip(runs, places, strict=True):
        first = f"{letters(cells[0][1])}{cells[0][0]}"
        what = f"=SUM('{DATA}'!{ref.text}) copied {way} from {first}"
        name = f"g:F!{first}#{len(cells)}"
        if name not in nodes:
            split = [n for n in nodes if n.partition("#")[0][2:] == f"F!{first}"]
            found.append(f"{what}: its copies are not one node, but {split}")
            continue
        read = set().union(*(ref.copied(*step).cells for step in COPIES[way]))
        read = {c for c in read if max(c) <= LAST}
        drawn = set()
        for source in linked[name]:
            rect = refs.parse_ref(nodes[source]["label"])
            if rect is None or rect.sheet != DATA:
                found.append(f"{what}: linked to {source}")
                continue
            drawn |= set(
                itertools.product(
                    range(rect.r1, rect.r2 + 1), range(rect.c1, rect.c2 + 1)
                )
            )
        for kind, cells_wrong in (
            ("not linked to", read - drawn),
            ("linked, though no copy reads it, to", drawn - read),
        ):
            if cells_wrong:
                named = ", ".join(
                    f"{letters(c)}{r}" for r, c in sorted(cells_wrong)[:4]
                )
                found.append(
                    f"{what}: {kind} {named}"
                    + (" …" if len(cells_wrong) > 4 else "")
                    + f" (sources: {sorted(linked[name])})"
                )
    return found


def collisions(refs_checked: list[Ref]) -> list[str]:
    """Two references that one cell would hold under the same key."""
    found = []
    for cell in ((1, 1), (2, 3), (9, 2)):
        seen: dict[str | None, Ref] = {}
        for ref in refs_checked:
            key = lazy.ref_to_r1c1(ref.text, *cell)
            other = seen.setdefault(key, ref)
            # Both spellings of one range are one reference: ``B2:A1`` is A1:B2.
            if other is not ref and (
                other.cells != ref.cells or _moves(other) != _moves(ref)
            ):
                found.append(
                    f"{letters(cell[1])}{cell[0]}: {other.text} and {ref.text} have "
                    f"the same key {key}"
                )
    return found


def _moves(ref: Ref) -> tuple[frozenset[tuple[int, int]], ...]:
    """What a reference reads once copied: the same for the same logic."""
    return tuple(frozenset(ref.copied(*step).cells) for step in ((0, 1), (1, 0)))


@contextmanager
def broken(module: types.ModuleType, text: str, new: str):
    """The graph builder with one piece of the code replaced, in memory."""
    source = Path(module.__file__).read_text(encoding="utf-8")
    if source.count(text) != 1:
        raise LookupError(text)
    variant = types.ModuleType(module.__name__)
    variant.__file__ = module.__file__
    # Dataclasses look their module up by its name.
    kept = sys.modules[module.__name__]
    sys.modules[module.__name__] = variant
    try:
        exec(compile(source.replace(text, new), module.__file__, "exec"), vars(variant))
    finally:
        sys.modules[module.__name__] = kept
    if module is report_graph:
        yield variant.build
        return
    owner, name = (
        (WorkbookIndex, "copies_sources")
        if module is lazy_store
        else (lazy, "ref_to_r1c1")
    )
    original = getattr(owner, name)
    replaced = variant.WorkbookIndex if module is lazy_store else variant
    setattr(owner, name, getattr(replaced, name))
    try:
        yield report_graph.build
    finally:
        setattr(owner, name, original)


def check(window: list[Ref], build=report_graph.build) -> list[str]:
    return collisions(window) + violations(window, build)


def main() -> int:
    parser = argparse.ArgumentParser(
        description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter
    )
    parser.add_argument("--quick", action="store_true", help="a smaller window")
    parser.add_argument("--mutants", action="store_true", help="break the code first")
    args = parser.parse_args()
    started = time.monotonic()
    small = list(generate((2, 4), (2, 3)))
    window = small if args.quick or args.mutants else list(generate((2, 3, 5), (2, 3)))
    found = check(window)
    for line in found[:10]:
        print(line)
    print(
        f"{len(window)} references, {len(window) * len(COPIES)} copied formulas, "
        f"{len(found)} violation(s), {time.monotonic() - started:.0f} s"
    )
    if found:
        print("RESULT: FAIL")
        return 1
    if not args.mutants:
        print("RESULT: PASS")
        return 0
    missed = 0
    for what, module, text, new in MUTANTS:
        try:
            with broken(module, text, new) as build:
                caught = check(window, build)
        except LookupError:
            print(f"STALE  {what}: its text is not in {module.__name__} once")
            missed += 1
            continue
        print(f"{'caught' if caught else 'MISSED'}  {what}")
        if caught:
            print(f"        {caught[0]}")
        missed += not caught
    print(
        f"RESULT: {'FAIL' if missed else 'PASS'}, "
        f"{len(MUTANTS) - missed} of {len(MUTANTS)} broken variants were caught"
    )
    return 1 if missed else 0


if __name__ == "__main__":
    raise SystemExit(main())
