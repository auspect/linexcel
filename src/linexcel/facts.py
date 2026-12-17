"""What the index says of a cell, as every query result writes it.

The command line and the MCP server show ``cell_facts``. The library, the
lineage and the questions of the application show ``library_facts``, whose
names their interface and their saved answers rely on. Both are written here,
so that what a fact means cannot drift between them.
"""

from __future__ import annotations

from typing import Any

from linexcel.refs import Rect, quote_sheet

#: Notes are the import's remarks on an item: the first ones, shortened.
MAX_NOTES, MAX_NOTE_CHARS = 3, 300


def external_label(workbook: str, sheet: str, address: str) -> str:
    """A place in another workbook, spelt as Excel does: ``'[b.xlsx]S'!A1``."""
    return f"{quote_sheet(f'[{workbook}]{sheet}')}!{address}"


def node_name(node_id: str, node: dict[str, Any] | None) -> str:
    """How Excel spells a node; a cell of this workbook is its own name."""
    marked = (
        "name:",
        "sheet-span:",
        "unresolved:",
        "external:",
        "external-unresolved:",
    )
    if not node_id.startswith(marked):
        return node_id
    node = node or {}
    if node.get("kind") == "name":
        scope = node.get("sheet")
        return f"{quote_sheet(scope)}!{node['name']}" if scope else node["name"]
    if node.get("external"):
        place = node_id.split(":", 2)[2]
        return external_label(
            node["sourceFile"], node["sourceSheet"], place.rpartition("!")[2]
        )
    return node.get("reference") or node_id


def relabelled(store: Any, note: str) -> str:
    """``external:…: why``, where the evaluator names a node of the index."""
    at = note.find(": ")
    while at > 0:
        node = store.get(note[:at])
        if node is not None:
            return node_name(note[:at], node) + note[at:]
        at = note.find(": ", at + 1)
    return note


def cell_facts(node_id: str, node: dict[str, Any]) -> dict[str, Any]:
    item = {
        "kind": "cell",
        "id": node_id,
        "formula": node.get("formula"),
        "saved": saved_value(node),
        "numberFormat": node.get("numberFormat"),
    }
    if anchor := node.get("arrayAnchor"):
        item["array"] = {"anchor": anchor}
    elif bounds := node.get("arrayBounds"):
        r1, c1, r2, c2 = bounds
        item["array"] = {"anchor": node_id, "range": Rect(None, r1, c1, r2, c2).to_a1()}
    return with_notes(item, node.get("diagnostics", []))


def library_facts(node: dict[str, Any]) -> dict[str, Any]:
    return {
        "value": saved_value(node).get("value"),
        "valueProvenance": node.get("provenance", "unknown"),
        "cacheStatus": node.get("cache_status"),
        "formula": node.get("formula"),
    }


def saved_value(node: dict[str, Any]) -> dict[str, Any]:
    """The value stored in the file, told apart from none and from unreadable."""
    origin = node.get("sourceValueProvenance", {})
    value = node.get("value")
    if value is None:
        unreadable = origin.get("status") == "unreadable"
        return {"status": "unreadable" if unreadable else "absent"}
    storage = origin.get("storageType")
    saved = {"status": "present", "type": "text", "value": value}
    if storage == "b":
        saved["type"] = "boolean"
    elif storage == "e":
        saved["type"] = "error"
    elif storage in {"n", "d"}:
        if isinstance(value, str):
            # A date as ISO 8601; a time or a duration as hours:minutes:seconds.
            saved["type"] = "date" if value[4:5] == "-" else "time"
            serial = node.get("cached_comparison_value")
            if isinstance(serial, (int, float)):
                saved["serial"] = serial
        else:
            saved["type"] = "number"
    formula = node.get("provenance") in {"saved_cache", "external_formula_cache"}
    saved["source"] = "formula_cache" if formula else "input"
    return saved


def typed_value(value: Any) -> dict[str, Any]:
    if isinstance(value, bool):
        return {"type": "boolean", "value": value}
    if isinstance(value, (int, float)):
        # 12.0 is 12 in Excel, and in the saved values beside it.
        whole = isinstance(value, float) and value.is_integer() and abs(value) < 2**53
        return {"type": "number", "value": int(value) if whole else value}
    return {"type": "blank" if value is None else "text", "value": value}


def calculated_value(result: dict[str, Any]) -> dict[str, Any]:
    typed = typed_value(result["value"])
    if result["valueKind"] != "scalar":
        typed["type"] = result["valueKind"]
    return {"status": "completed", **typed}


def short(text: str) -> str:
    return text if len(text) <= MAX_NOTE_CHARS else text[: MAX_NOTE_CHARS - 1] + "…"


def with_notes(item: dict[str, Any], notes: list[str]) -> dict[str, Any]:
    if notes:
        item["notes"] = [short(note) for note in notes[:MAX_NOTES]]
        if len(notes) > MAX_NOTES:
            item["notes"].append(f"{len(notes) - MAX_NOTES} more")
    return item
