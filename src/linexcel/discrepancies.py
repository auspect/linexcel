"""Rows of the discrepancy table: the saved result, the calculated one, and why.

Every fact is read from the disk index or from a calculation already recorded;
nothing is calculated here. A verdict is never softened by what is missing: a
cell that was not calculated, or has no saved result, says so.
"""

from __future__ import annotations

import json
from collections import deque
from decimal import Decimal
from itertools import islice
from typing import Any

from openpyxl.styles.numbers import is_date_format

from linexcel.excel_presentation import format_display, plain_text
from linexcel.facts import node_name, saved_value
from linexcel.highlights import cell_label
from linexcel.lazy_store import WorkbookIndex
from linexcel.values import serial_to_date_text

#: The order of the table: what differs, what could not be checked, the rest.
VERDICTS = (
    "different",
    "refused",
    "missing",
    "pending",
    "volatile",
    "equal",
    "input",
    "group",
)
#: Cells of one trace, how deep it goes, and the cells listed under one of them.
MAX_TRACE, MAX_TRACE_DEPTH, MAX_TRACE_CHILDREN = 40, 6, 12
#: Cells named in the reason of a row.
MAX_STARTS = 3


def verdict(node: dict, result: dict | None) -> str:
    if node.get("kind") == "input":
        return "input"
    if node.get("kind") not in {"cell", "array_result"}:
        return "group"
    if result is None:
        return "pending"
    if result.get("status") != "completed":
        return "refused"
    if result.get("volatile"):
        return "volatile"
    comparison = result.get("comparison")
    return comparison if comparison in {"equal", "different"} else "missing"


def _number(value: Any) -> float | int | None:
    number = isinstance(value, (int, float)) and not isinstance(value, bool)
    return value if number else None


def shown(value: Any, serial: Any, number_format: str | None, epoch1904: bool) -> str:
    """A value as the workbook displays it, never with the noise of a float."""
    if value is None:
        return ""
    if isinstance(value, (list, dict)):
        return json.dumps(value, ensure_ascii=False)
    serial = _number(serial)
    text, status = format_display(value, number_format, raw=serial, epoch1904=epoch1904)
    if status == "unsupported" and serial is not None and is_date_format(number_format):
        text = serial_to_date_text(serial, epoch1904) or text
    return text or plain_text(value) or '""'


def _saved(node: dict) -> tuple[Any, Any]:
    """The saved value of a node and, for a number or a date, its number."""
    raw = node.get("cached_comparison_value", node.get("cached_value"))
    return node.get("value"), raw


def compare(node: dict, result: dict, epoch1904: bool, language: str) -> dict:
    """Both results as text, and what separates them when both are numbers."""
    number_format = node.get("numberFormat")
    value, raw = _saved(node)
    before = _number(raw)
    after = _number(result.get("comparisonValue", result.get("value")))
    saved = shown(value, raw, number_format, epoch1904)
    calculated = shown(result.get("value"), after, number_format, epoch1904)
    found: dict[str, Any] = {"saved": saved, "calculated": calculated}
    if result.get("comparison") != "different":
        return found
    if before is None or after is None:
        if saved == calculated:  # A text and a number that look the same.
            for side, kept in (("saved", value), ("calculated", result.get("value"))):
                if isinstance(kept, str):
                    found[side] = json.dumps(kept, ensure_ascii=False)
        return found
    delta = Decimal(str(after)) - Decimal(str(before))
    if saved == calculated:  # The format hides what differs: show the digits.
        number_format = "General"
        found["saved"], found["calculated"] = plain_text(before), plain_text(after)
    size, sign = plain_text(float(abs(delta))), "+" if delta > 0 else "-"
    if is_date_format(number_format or "General"):
        days = "jour" if language == "fr" else "day"
        size = f"{size} {days}{'' if abs(delta) == 1 else 's'}"
    elif "%" in (number_format or ""):
        # The change of a rate is read in points; a share of a share misleads.
        size = f"{plain_text(float(f'{abs(delta) * 100:.3g}'))} pt"
    else:
        formatted = shown(float(abs(delta)), None, number_format, epoch1904)
        if formatted != shown(0.0, None, number_format, epoch1904):
            size = formatted
        if before:
            share = delta / abs(Decimal(str(before))) * 100
            digits = f"{share:+,.0f}" if abs(share) >= 100 else f"{share:+.3g}"
            if abs(share) < Decimal("0.01"):
                digits = "< 0.01"
            found["relative"] = digits + (" %" if language == "fr" else "%")
    found["difference"] = sign + size
    found["amount"] = float(abs(delta))
    found["share"] = float(abs(delta) / abs(Decimal(str(before)))) if before else None
    return found


def readings(result: dict | None) -> dict[str, dict]:
    """What a calculation gave for each cell it presents, by cell."""
    if not result or result.get("status") != "completed":
        return {}
    steps = list(result.get("steps") or ())
    if not result.get("volatile"):
        steps += (result.get("differences") or {}).get("cells") or ()
    return {
        step["nodeId"]: step
        for step in steps
        if step.get("evaluationStatus") == "calculated"
    }


def _step_result(step: dict, volatile: bool = False) -> dict:
    return {
        "status": "completed",
        "value": step.get("calculatedValue"),
        "comparisonValue": step.get("comparisonValue", step.get("calculatedValue")),
        "comparison": "unknown" if volatile else step.get("comparison"),
    }


def _sources(index: WorkbookIndex, node: dict) -> tuple[list[str], int]:
    """The cells a node reads first, and how many more it reads."""
    if node.get("kind") == "range" and node.get("bounds"):
        place = node["sheet"], node["bounds"]
        members = index.range_members(*place)
        found = list(islice(members, MAX_TRACE_CHILDREN))
        return found, max(0, index.count_cells(*place) - len(found))
    found: list[str] = list(node.get("dependencies") or ())
    return found[:MAX_TRACE_CHILDREN], max(0, len(found) - MAX_TRACE_CHILDREN)


def trace(
    index: WorkbookIndex,
    node_id: str,
    calculated: dict[str, dict],
    epoch1904: bool,
    *,
    volatile: bool = False,
) -> dict:
    """What a cell reads, as a tree, nearest first.

    A cell read twice is developed once; ``more`` counts the sources left out,
    and ``cut`` marks a cell whose sources are beyond the depth or the size.
    """

    def entry(nid: str) -> tuple[dict, dict]:
        node = index.get(nid) or {}
        item: dict[str, Any] = {"id": nid, "name": node_name(nid, node)}
        if node.get("sheet") and node.get("row") and node.get("column"):
            item["label"] = cell_label(
                index, node["sheet"], node["row"], node["column"]
            )
        formula = node.get("sourceFormula") or node.get("canonicalFormula")
        if formula or node.get("formula"):
            item["formula"] = formula or node["formula"]
        if node.get("kind") in {"cell", "input", "array_result"}:
            step = calculated.get(nid)
            result = _step_result(step, volatile) if step else {}
            found = compare(node, result, epoch1904, "en")
            item["saved"] = found["saved"]
            if step and found["calculated"]:
                item["calculated"] = found["calculated"]
                item["differs"] = result["comparison"] == "different"
        return item, node

    root, node = entry(node_id)
    seen = {node_id}
    queue = deque([(root, node, 1)])
    while queue:
        item, node, depth = queue.popleft()
        sources, more = _sources(index, node)
        if not sources:
            continue
        room = MAX_TRACE - len(seen)
        if depth > MAX_TRACE_DEPTH or room <= 0:
            item["cut"] = True
            continue
        item["children"] = []
        for nid in sources:
            if nid in seen:
                name = node_name(nid, index.get(nid))
                item["children"].append({"id": nid, "name": name, "repeated": True})
            elif len(seen) < MAX_TRACE:
                seen.add(nid)
                child, child_node = entry(nid)
                item["children"].append(child)
                queue.append((child, child_node, depth + 1))
            else:
                more += 1
        if more:
            item["more"] = more
    return root


def _differing(tree: dict) -> set[str]:
    found = {tree["id"]} if tree.get("differs") else set()
    return found.union(*(_differing(child) for child in tree.get("children", ())))


def _reason(
    index: WorkbookIndex, node_id: str, result: dict | None, starts: list[str] | None
) -> dict:
    """Where the difference starts, or what stopped the calculation."""
    if not result:
        return {}
    if result.get("status") != "completed":
        notes = result.get("diagnostics") or []
        first = notes[0] if notes else ""
        for step in result.get("steps") or ():  # A note starts with its cell's id.
            if first.startswith(f"{step['nodeId']}: "):
                nid = step["nodeId"]
                first = node_name(nid, index.get(nid)) + first[len(nid) :]
                break
        return {"refusal": first, "refusals": len(notes)}
    differences = result.get("differences")
    if starts is None and differences is not None:
        starts = differences["starts"]
    if starts is None:
        return {}
    others = [nid for nid in starts if nid != node_id]
    total = max(len(starts), (differences or {}).get("startTotal", 0))
    return {
        "startsHere": node_id in starts,
        "starts": others[:MAX_STARTS],
        "startTotal": total - (node_id in starts),
        "uncompared": (differences or {}).get("uncompared", 0),
    }


def discrepancy_row(
    index: WorkbookIndex,
    node_id: str,
    result: dict | None,
    *,
    language: str,
    within: tuple[str, dict] | None = None,
) -> dict:
    """One line of the table. ``within`` is the calculation that came across the
    cell, with its own cell, when the cell was not calculated for itself."""
    epoch1904 = index.meta.get("dateSystem") == "1904"
    node = index[node_id]
    starts = None
    if within:
        parent = within[1]
        calculated = readings(parent)
        result = _step_result(calculated[node_id])
    else:
        calculated = readings(result)
    tree = trace(
        index,
        node_id,
        calculated,
        epoch1904,
        volatile=bool(result and result.get("volatile")),
    )
    if within:
        # The calculation knows where its own differences start: of those, the
        # ones this cell reads. None shown means further up than the trace.
        known = set(within[1]["differences"]["starts"])
        starts = [nid for nid in sorted(_differing(tree)) if nid in known]
    code = verdict(node, result)
    row = {
        "id": node_id,
        "sheet": node.get("sheet"),
        "cell": node.get("cell"),
        "position": [
            (index.meta.get("sheets") or []).index(node["sheet"])
            if node.get("sheet") in (index.meta.get("sheets") or [])
            else 10**6,
            node.get("row") or 0,
            node.get("column") or 0,
        ],
        "label": tree.get("label", ""),
        "verdict": code,
        "trace": tree,
        "reason": _reason(index, node_id, result, starts),
    }
    if saved_value(node)["status"] == "unreadable":
        row["unreadable"] = True
    if within:
        row["foundIn"] = within[0]
    if code == "group":
        return row
    found = compare(node, result or {}, epoch1904, language)
    if code in {"pending", "refused", "input"}:
        del found["calculated"]
    return row | found


def discrepancy_rows(
    index: WorkbookIndex,
    chosen: list[tuple[str, dict | None]],
    recorded: list[tuple[str, dict]],
    *,
    language: str,
    limit: int,
) -> tuple[list[dict], int]:
    """The chosen cells, then every other known discrepancy up to ``limit``.

    ``recorded`` are the other cells whose last calculation differs. With them
    come the cells that a calculation read and found different, so that a
    result that matches cannot hide a stale one behind it. Also returns how many
    known discrepancies were left out, at least.
    """
    rows = [
        discrepancy_row(index, node_id, result, language=language)
        for node_id, result in chosen
    ]
    listed = {node_id for node_id, _ in chosen}
    found: dict[str, tuple[dict | None, tuple[str, dict] | None]] = {}
    least = 0
    for node_id, result in recorded:
        if node_id not in listed:
            found[node_id] = (result, None)
    for node_id, result in [*chosen, *recorded]:
        differences = (result or {}).get("differences")
        if not result or not differences:
            continue
        least = max(least, differences["total"])
        for step in differences["cells"]:
            if step["nodeId"] not in listed:
                found.setdefault(step["nodeId"], (None, (node_id, result)))
    rows += [
        discrepancy_row(index, node_id, result, language=language, within=within)
        for node_id, (result, within) in islice(found.items(), limit)
        if node_id in index
    ]
    shown_differing = sum(row["verdict"] == "different" for row in rows)
    return rows, max(len(found) - limit, least - shown_differing, 0)
