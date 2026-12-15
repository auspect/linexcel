"""What the index says of a cell, as every query result writes it."""

from __future__ import annotations

from typing import Any

from linexcel.refs import Rect

#: Notes are the import's remarks on an item: the first ones, shortened.
MAX_NOTES, MAX_NOTE_CHARS = 3, 300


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


def short(text: str) -> str:
    return text if len(text) <= MAX_NOTE_CHARS else text[: MAX_NOTE_CHARS - 1] + "…"


def with_notes(item: dict[str, Any], notes: list[str]) -> dict[str, Any]:
    if notes:
        item["notes"] = [short(note) for note in notes[:MAX_NOTES]]
        if len(notes) > MAX_NOTES:
            item["notes"].append(f"{len(notes) - MAX_NOTES} more")
    return item
