"""Saved results compared with a calculation, cell after cell.

Runs in the isolated worker of ``linexcel serve``, with its evaluator: what
that refuses to calculate is not compared, and said. Calculating a cell
calculates all that it depends on, and settles those cells too. The last rows
of a sheet often depend on the ones above, so each step starts from its end.
"""

from __future__ import annotations

from collections.abc import Callable
from typing import Any

from linexcel.cell_grid import cell_id
from linexcel.lazy import _evaluate_index
from linexcel.lazy_store import WorkbookIndex

#: Cells one result may depend on, and rows of the longest step.
_MAX_CLOSURE, _MAX_ROWS = 20_000, 2_048


def stale_results(
    store: WorkbookIndex,
    start: tuple[int, int, int],
    limit: int,
    out_of_time: Callable[[], bool],
) -> dict[str, Any]:
    """The results that differ, from a ``(sheet number, row, column)``.

    ``found`` holds ``[sheet number, row, column, result]`` in order, ``limit``
    of them at most. ``reached`` is the last cell looked at when that is not
    the end. One step is always finished, whatever the time.
    """
    found: list[list[Any]] = []
    unchecked: dict[str, Any] = {"cells": 0}
    finished = False
    for number, sheet in enumerate(store.meta["sheetDetails"], 1):
        if number < start[0]:
            continue
        top, left = start[1:] if number == start[0] else (1, 0)
        end, rows = store.last_row(sheet["name"]), 1
        while top <= end:
            bottom = min(end, top + rows - 1)
            stop = out_of_time if finished else lambda: False
            places = (sheet["name"], top, bottom, left)
            step = _step(store, places, limit - len(found), stop, unchecked)
            if step is None:
                return _reply(found, [number, top, left], unchecked)
            finished = True
            found += [[number, *each] for each in step]
            if len(found) >= limit:
                return _reply(found, found[-1][:3], unchecked)
            top, left = bottom + 1, 0
            rows = min(_MAX_ROWS, rows * 2)
    return _reply(found, None, unchecked)


def _reply(found: list[Any], reached: Any, unchecked: dict[str, Any]) -> dict[str, Any]:
    return {"found": found, "reached": reached, "unchecked": unchecked}


def _step(
    store: WorkbookIndex,
    places: tuple[str, int, int, int],
    limit: int,
    out_of_time: Callable[[], bool],
    unchecked: dict[str, Any],
) -> list[list[Any]] | None:
    """The differences of some rows, or ``None`` when time ran out among them."""
    sheet, top, bottom, left = places
    cells = {
        cell_id(sheet, row, column): (row, column)
        for row, column, formula, value, _, member, _ in store.compared_cells(
            sheet, top, bottom
        )
        if (formula or member)
        and value
        and value[0] != "unreadable"
        and (row, column) >= (top, left)
    }
    settled: dict[str, str] = {}
    results: dict[str, dict[str, Any]] = {}
    refused: list[tuple[str, str]] = []

    def calculate(node_id: str) -> dict[str, Any]:
        readings: dict[str, Any] = {}
        result = _evaluate_index(store, node_id, _MAX_CLOSURE, readings=readings)
        # Its steps weigh far more than what is shown of it.
        shown = {k: result.get(k) for k in ("nodeId", "value", "valueKind")}
        if result.get("linkCache"):
            shown["linkCache"] = result["linkCache"]
        if result["status"] != "completed":
            settled[node_id] = "refused"
            refused.append((node_id, str(result["diagnostics"][0])))
        elif result.get("volatile"):
            settled[node_id] = "volatile"  # Never the same twice.
        else:
            settled[node_id] = result["comparison"]
            for other, reading in readings.items():
                if other in cells:
                    settled.setdefault(other, reading.comparison)
        return shown

    for node_id in reversed(cells):
        if node_id not in settled:
            if out_of_time():
                return None
            result = calculate(node_id)
            if settled[node_id] == "different":
                results[node_id] = result
    found: list[list[Any]] = []
    for node_id, (row, column) in cells.items():
        if len(found) < limit and settled[node_id] == "different":
            if out_of_time():
                return None
            # Calculated for itself: the result shown is the one ``calc`` gives.
            result = results.get(node_id) or calculate(node_id)
            if settled[node_id] == "different":
                found.append([row, column, result])
    if refused:
        unchecked["cells"] += len(refused)
        if "first" not in unchecked:
            unchecked["first"], unchecked["why"] = refused[-1]
    return found
