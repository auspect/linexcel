---
name: check-group-precedents
description: >-
  Exhaustive bounded check that the node of a copied formula is linked to
  exactly the cells its copies read. Use before and after changing how
  `src/linexcel/report_graph.py` groups formulas or draws their sources, how the
  index records patterns and edges (`_index_dependencies` in `lazy_store.py`,
  `_pattern_signature` in `lazy.py`), or the references of `src/linexcel/refs.py`
  (`parse_ref_detailed`, `ref_to_r1c1`, `cell_to_r1c1`); when a report shows a
  formula group with missing or surprising precedents; and when asked to verify,
  prove or model-check lineage grouping.
---

# Check that a formula group claims what its cells read

## The promise, and the harm when it breaks

**Property.** A report folds the copies of a formula into one node. That node is
linked to the places its copies read: every cell one of them reads, and no other.

**Harm.** If a place is missing, cells that feed the formulas have no edge and may
not appear in the report at all, with no warning: a reader auditing a column of
formulas is told it depends on less than it does. If a place is too large, the
report shows a dependency that does not exist.

Four things are checked:

- **one node**: the copies of one formula are one node;
- **complete**: every cell that a copy reads is in a linked place;
- **exact**: no linked place holds a cell that no copy reads;
- **keys separate**: at one cell, two different references never get the same
  key, so a node never mixes formulas with different logic.

## How it works

The script writes a workbook, indexes it and builds its report, with the code of
the product from end to end. Each reference is made from integers: the rows and
columns of its ends, each anchored or not, in either order, whole rows and columns
included. It is copied down, across, as a block and with a gap by adding to these
integers, as Excel does. So the cells that each copy reads are known without
parsing anything. They are compared, cell by cell, with the places the node is
linked to.

## Run it

```
uv run python .agents/skills/check-group-precedents/scripts/check_group_precedents.py
```

The last line is `RESULT: PASS` (exit 0) or `RESULT: FAIL` (exit 1). Each violation
is one line: the formula, how and from where it was copied, what is missing or too
much, and the places the node is linked to. For example:

```
=SUM('Data 1'!B2:$B2) copied across from JQ1: not linked to D2 (sources: ["i:'Data 1'!B2:C2"])
```

CI runs `--quick` and `--mutants` as the `lineage` and `lineage-mutants` gates of
`scripts/check.py`, and the commit hook runs `lineage`:
`uv run python scripts/check.py lineage lineage-mutants`.

To see one case in a real report:

```
uv run python .agents/skills/check-group-precedents/scripts/reproduce_missing_precedents.py
```

## Check that the check can fail

```
uv run python .agents/skills/check-group-precedents/scripts/check_group_precedents.py --mutants
```

It breaks the code six ways, in memory, and requires each break to produce a
violation. `MISSED` means the check got weaker: fix the check. `STALE` means that
the text a variant replaces is no longer in the code: rewrite that entry of
`MUTANTS` against the new code. Run this after any edit to the script.

## What it has caught

- Until 2026-11-19 (v1.19.3 and earlier), a group was linked to the rectangle of
  its first cell, stretched over the group. A range with one end anchored and one
  moving lost the cells its later copies read. The stretching is gone since
  `analyze` takes the sources of each copy from the index.

## What it does not cover

- The window is bounded: ends in rows 2, 3 and 5 and columns B and C, three or
  four copies. A fault that needs more would pass.
- One reference a formula, on another sheet. Tables, names, `OFFSET`, `INDIRECT`
  and external references have their own tests (`tests/test_table_lineage.py`,
  `tests/test_calculation_oracle.py`, `tests/test_analyze_core.py`).
- A formula that reads more than 60 separate places of a sheet is linked to one area
  around them, marked as approximate and counted in the report.
