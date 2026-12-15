"""The questions an agent can ask about a workbook, one function each.

``answer`` takes a ``Request`` and returns a ``Reply`` or raises a
``QueryError`` (``linexcel.contract``). It prints nothing and knows no
transport: the command line calls it, and an MCP server can.

Every question here reads facts saved in the file. Nothing is calculated, no
macro runs and no link is followed.
"""

from __future__ import annotations

import heapq
import sqlite3
from collections.abc import Callable, Iterable, Iterator
from dataclasses import replace
from itertools import groupby
from typing import Any

from openpyxl.utils.cell import coordinate_to_tuple

from linexcel.contract import (
    DEFAULT_ITEMS,
    MAX_BYTES,
    MAX_ITEMS,
    Code,
    Coverage,
    Cursors,
    Draft,
    QueryError,
    Reply,
    Request,
    Row,
)
from linexcel.file_index import FileIndexes, Index, Limits
from linexcel.refs import Rect, parse_ref, quote_sheet, split_sheet_prefix
from linexcel.web_limits import (
    MAX_TASK_SECONDS,
    physical_memory_mb,
)

MIN_MEMORY_MB = 128
#: Notes are the import's remarks on an item: the first ones, shortened.
MAX_NOTES, MAX_NOTE_CHARS = 3, 300
MAX_LISTED_BOOKS = 20

#: The fields of each question: those shown by default, then the others.
FIELDS: dict[str, tuple[tuple[str, ...], tuple[str, ...]]] = {
    "inspect": (
        (
            "bytes",
            "sha256",
            "sheets",
            "externalWorkbooks",
            "indexed",
            "limits",
            "state",
            "declared",
        ),
        (),
    ),
    "index": (("reused", "bytes", "sheets", "formulas", "inputs", "diagnostics"), ()),
    "sheets": (("state", "status", "formulas", "inputs", "notes"), ()),
    "cell": (("formula", "saved", "array", "notes"), ("labels", "numberFormat")),
}


def answer(request: Request) -> Reply:
    """Answer one question within its limits."""
    request = _checked(request)
    try:
        return _ANSWERS[request.op](request)
    except sqlite3.DatabaseError as exc:
        # Opening an index checks its first page only.
        stored = request.workbook.startswith("@")
        rebuild = replace(
            request, op="index", refs=(), fields=None, cursor=None, rebuild=True
        )
        raise QueryError(
            request.op,
            Code.INTERNAL,
            f"The index is damaged: {exc}. Build it again.",
            "index",
            retry=None if stored else replace(rebuild, limit=DEFAULT_ITEMS).argv(),
        ) from None


# The questions --------------------------------------------------------------


def _inspect(request: Request) -> Reply:
    """What the file declares, read without its cells and without an index."""
    from linexcel.structure import declared_workbook

    if request.workbook.startswith("@"):
        raise _usage(
            request,
            "inspect reads the workbook itself: give its path.",
            replace(request, op="sheets", fields=None, cursor=None),
        )
    files = FileIndexes(request)
    source = files.source()
    try:
        declared = declared_workbook(source.path)
    except ValueError as exc:
        raise QueryError(
            request.op, Code.UNREADABLE, f"{source.path}: {exc}", "source"
        ) from None
    limits = Limits.of(request)
    books = declared["externalWorkbooks"]
    workbook = {
        "kind": "workbook",
        "id": source.path.name,
        "bytes": source.size,
        "sha256": source.sha256,
        "sheets": len(declared["sheets"]),
        "externalWorkbooks": {"count": len(books), "names": books[:MAX_LISTED_BOOKS]},
        "indexed": files.indexed(source),
        "limits": {
            "limit": request.limit,
            "bytes": request.max_bytes,
            "seconds": limits.seconds,
            "memoryMb": limits.memory_mb,
            "storageMb": limits.storage_mb,
        },
    }
    sheets = [
        {
            "kind": "sheet",
            "id": sheet["name"],
            "state": sheet["state"],
            "declared": sheet["declared"],
        }
        for sheet in declared["sheets"]
    ]
    cursors = Cursors(request, (request.fields,), source.snapshot)
    draft = Draft(cursors, source.snapshot, Coverage(True, "declared_metadata"))
    return draft.page(_after(cursors.position(), [workbook, *sheets], request))


def _index(request: Request) -> Reply:
    """Build the index, or find it. The other questions do so by themselves."""
    files = FileIndexes(request)
    with files.open() as index:
        meta = index.store.meta
        if index.stopped:
            raise files.limit(
                index.stopped,
                replace(Limits.of(request), **_stop_value(index)),
                "import",
                index.snapshot,
            )
        item = {
            "kind": "index",
            "id": index.snapshot,
            "reused": index.reused,
            "bytes": index.bytes,
            "sheets": len(meta["sheetDetails"]),
            "formulas": meta["formulaCount"],
            "inputs": meta["inputCount"],
            "diagnostics": len(meta["diagnostics"]),
        }
        cursors = Cursors(request, (request.fields,), index.revision)
        return _draft(cursors, index, "workbook").page(
            _after(cursors.position(), [item], request)
        )


def _sheets(request: Request) -> Reply:
    """What the index holds of each sheet, in workbook order."""
    with FileIndexes(request).open() as index:
        items = []
        for sheet in index.store.meta["sheetDetails"]:
            item = {
                "kind": "sheet",
                "id": sheet["name"],
                "state": sheet["state"],
                "status": sheet["status"],
                "formulas": sheet["formulas"],
                "inputs": sheet["inputs"],
            }
            if sheet["status"] == "not_imported":
                # Zero would say the sheet is empty; nothing was read.
                item.update(formulas=None, inputs=None)
            items.append(_with_notes(item, sheet["diagnostics"]))
        cursors = Cursors(request, (request.fields,), index.revision)
        return _draft(cursors, index, "workbook").page(
            _after(cursors.position(), items, request)
        )


def _cell(request: Request) -> Reply:
    """The saved facts of cells, by sheet, row and column.

    A cell asked for by its own address is always answered, even when the
    file has none there; a range gives the cells it holds.
    """
    asked = [_reference(request, ref) for ref in request.refs]
    if not asked:
        raise _usage(request, "Name at least one cell or range, as in Sheet1!B2.")
    files = FileIndexes(request)
    with files.open() as index:
        details = index.store.meta["sheetDetails"]
        numbers = {sheet["name"].casefold(): n for n, sheet in enumerate(details)}
        wanted: dict[int, set[Rect]] = {}
        for rect in asked:
            number = numbers.get((rect.sheet or "").casefold())
            if number is None:
                raise QueryError(
                    request.op,
                    Code.UNKNOWN_SHEET,
                    f"No sheet is named {rect.sheet!r}.",
                    "request",
                    retry=replace(
                        request, op="sheets", refs=(), fields=None, cursor=None
                    ).argv(),
                    snapshot=index.snapshot,
                )
            wanted.setdefault(number, set()).add(
                replace(rect, sheet=details[number]["name"])
            )
        sheets = [details[number] for number in sorted(wanted)]
        for sheet in sheets:
            if sheet["status"] == "not_imported" and index.stopped:
                raise files.limit(
                    index.stopped,
                    replace(Limits.of(request), **_stop_value(index)),
                    "import",
                    index.snapshot,
                )
        query = [
            (number, sorted((r.r1, r.c1, r.r2, r.c2) for r in rects))
            for number, rects in sorted(wanted.items())
        ]
        cursors = Cursors(request, (query, request.fields), index.revision)
        rows = _cell_rows(index, wanted, cursors.position(), _shown(request))
        return _draft(cursors, index, "saved_facts", sheets).page(rows)


_ANSWERS: dict[str, Callable[[Request], Reply]] = {
    "inspect": _inspect,
    "index": _index,
    "sheets": _sheets,
    "cell": _cell,
}


# Cells ----------------------------------------------------------------------


def _cell_rows(
    index: Index,
    wanted: dict[int, set[Rect]],
    after: tuple[int, ...] | None,
    fields: frozenset[str],
) -> Iterator[Row]:
    store = index.store
    for number, rects in sorted(wanted.items()):
        if after and number < after[0]:
            continue
        resume = after[1:] if after and number == after[0] else (0, 0)
        merged = heapq.merge(*(_positions(store, rect, resume) for rect in rects))
        for (row, column), group in groupby(merged, key=lambda found: found[:2]):
            rect = Rect(next(iter(rects)).sheet, row, column, row, column)
            node_id = rect.to_a1()
            node = store.get(node_id) or store.implicit_array_member(node_id)
            if node and node.get("provenance") == "saved_blank":
                # Formulas read it; the file has no cell there.
                node = node if node.get("arrayAnchor") else None
            if node is None and not any(named for *_, named in group):
                continue
            item = _cell_item(node_id, node or {})
            if "labels" in fields:
                item["labels"] = [
                    {"cell": label["cell"], "text": label["text"]}
                    for label in store.cell_labels(rect.sheet, row, column)
                ]
            yield (number, row, column), _projected(item, fields)


def _positions(
    store: Any, rect: Rect, after: tuple[int, ...]
) -> Iterator[tuple[int, int, bool]]:
    """``(row, column, named)`` of the cells of a reference, past a position."""
    sheet, row, column = rect.sheet, *after
    if rect.ncells == 1:
        if (rect.r1, rect.c1) > (row, column):
            yield rect.r1, rect.c1, True
        return
    bounds = [(max(rect.r1, row + 1), rect.c1, rect.r2, rect.c2)]
    if rect.r1 <= row <= rect.r2:
        # What is left of the row a page stopped in.
        bounds.insert(0, (row, max(rect.c1, column + 1), row, rect.c2))
    for r1, c1, r2, c2 in bounds:
        if r1 <= r2 and c1 <= c2:
            for node_id in store.range_members(sheet, (r1, c1, r2, c2)):
                yield (*coordinate_to_tuple(node_id.rpartition("!")[2]), False)


def _cell_item(node_id: str, node: dict[str, Any]) -> dict[str, Any]:
    item = {
        "kind": "cell",
        "id": node_id,
        "formula": node.get("formula"),
        "saved": _saved(node),
        "numberFormat": node.get("numberFormat"),
    }
    if anchor := node.get("arrayAnchor"):
        item["array"] = {"anchor": anchor}
    elif bounds := node.get("arrayBounds"):
        r1, c1, r2, c2 = bounds
        item["array"] = {"anchor": node_id, "range": Rect(None, r1, c1, r2, c2).to_a1()}
    return _with_notes(item, node.get("diagnostics", []))


def _saved(node: dict[str, Any]) -> dict[str, Any]:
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
    formula = node.get("provenance") == "saved_cache"
    saved["source"] = "formula_cache" if formula else "input"
    return saved


# Requests -------------------------------------------------------------------


def _checked(request: Request) -> Request:
    """Refuse what cannot work, before anything is read or built."""
    if request.op not in _ANSWERS:
        raise _usage(request, f"Unknown command {request.op!r}.")
    for name, option, unit, least, most in (
        ("limit", "--limit", "items", 1, MAX_ITEMS),
        ("max_bytes", "--bytes", "bytes", 1, MAX_BYTES),
        ("seconds", "--seconds", "s", 0, MAX_TASK_SECONDS),
        ("memory_mb", "--memory-mb", "MiB", MIN_MEMORY_MB, physical_memory_mb()),
        ("storage_mb", "--storage-mb", "MiB", 1, None),
    ):
        value = getattr(request, name)
        if value is None:
            continue
        if not value >= least or value <= 0:  # NaN is not at least anything.
            bound: float = least
        elif most is not None and value > most:
            bound = most
        else:
            continue
        raise QueryError(
            request.op,
            Code.USAGE,
            f"{option} {value:g} is out of bounds: from {least:g}"
            + (f" to {most:g} {unit}." if most else f" {unit}."),
            "request",
            limit=option,
            value=bound,
            unit=unit,
            retry=replace(request, **{name: bound}).argv() if bound else None,
        )
    if request.fields is not None:
        known = [name for group in FIELDS[request.op] for name in group]
        unknown = [name for name in request.fields if name not in known]
        if unknown or not request.fields:
            raise _usage(
                request,
                f"Unknown field {', '.join(unknown)!r}. "
                f"{request.op} has: {', '.join(known)}.",
                replace(request, fields=None, cursor=None),
            )
        # The order of the names changes nothing: one spelling for cursors.
        request = replace(
            request, fields=tuple(n for n in known if n in request.fields)
        )
    return request


def _reference(request: Request, text: str) -> Rect:
    """One cell or range, spelt as in a formula or as a person types it."""
    sheet, address = split_sheet_prefix(text)
    if sheet is None:
        # ``Saved Facts!A1``: a name that a formula would have to quote.
        sheet, _, address = text.rpartition("!")
    rect = parse_ref(address)
    if rect is not None and rect.sheet is not None:
        raise _usage(
            request,
            f"{text} names two sheets: keep one. A sheet whose own name holds ! "
            "is quoted, as in 'My!Sheet'!A1.",
        )
    if not sheet or rect is None:
        raise _usage(
            request,
            f"{text!r} is not a cell or range with its sheet, as in Sheet1!B2, "
            "'My sheet'!A1:C9 or Sheet1!A:A.",
        )
    return replace(rect, sheet=sheet)


def _usage(request: Request, message: str, instead: Request | None = None):
    return QueryError(
        request.op,
        Code.USAGE,
        message,
        "request",
        retry=instead.argv() if instead else None,
    )


# Replies --------------------------------------------------------------------


def _shown(request: Request) -> frozenset[str]:
    chosen = FIELDS[request.op][0] if request.fields is None else request.fields
    return frozenset(chosen)


def _projected(item: dict[str, Any], fields: Iterable[str]) -> dict[str, Any]:
    """What was asked for, and always what the item is."""
    return {k: v for k, v in item.items() if k in {"kind", "id"} or k in fields}


def _after(
    after: tuple[int, ...] | None, items: list[dict[str, Any]], request: Request
) -> Iterator[Row]:
    fields = _shown(request)
    first = after[0] + 1 if after else 0
    for number, item in enumerate(items[first:], first):
        yield (number,), _projected(item, fields)


def _short(text: str) -> str:
    return text if len(text) <= MAX_NOTE_CHARS else text[: MAX_NOTE_CHARS - 1] + "…"


def _with_notes(item: dict[str, Any], notes: list[str]) -> dict[str, Any]:
    if notes:
        item["notes"] = [_short(note) for note in notes[:MAX_NOTES]]
        if len(notes) > MAX_NOTES:
            item["notes"].append(f"{len(notes) - MAX_NOTES} more")
    return item


def _stop_value(index: Index) -> dict[str, Any]:
    name = "seconds" if index.stopped == "--seconds" else "storage_mb"
    return {name: index.stopped_at}


def _draft(
    cursors: Cursors, index: Index, scope: str, sheets: list[dict] | None = None
) -> Draft:
    """The frame of a reply, saying what the import could not read.

    ``sheets`` are those the answer rests on, all of them by default.
    """
    meta = index.store.meta
    whole = sheets is None
    sheets = meta["sheetDetails"] if sheets is None else sheets
    partial = [sheet["name"] for sheet in sheets if sheet["status"] != "complete"]
    reasons = []
    if partial:
        names = ", ".join(quote_sheet(name) for name in partial[:MAX_NOTES])
        more = f" and {len(partial) - MAX_NOTES} more" if partial[MAX_NOTES:] else ""
        reasons.append(f"Not read completely: {names}{more}.")
    elif whole and meta["diagnostics"]:
        first = _short(str(meta["diagnostics"][0].get("message", "")))
        reasons.append(f"{len(meta['diagnostics'])} remarks of the import: {first}")
    warnings = ()
    if index.stopped:
        option = index.stopped
        warnings = (
            f"The import stopped at its limit: {option} was {index.stopped_at:g}.",
        )
    return Draft(
        cursors, index.snapshot, Coverage(not reasons, scope, tuple(reasons)), warnings
    )
