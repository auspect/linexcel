"""The questions an agent can ask about a workbook, one function each.

``answer`` takes a ``Request`` and returns a ``Reply`` or raises a
``QueryError`` (``linexcel.contract``). It prints nothing and knows no
transport: the command line calls it, and an MCP server can.

Every question here but ``calc``, and ``risks`` when it is asked for stale
results, reads facts saved in the file. No macro runs
and no recorded path to another workbook is followed.
"""

from __future__ import annotations

import heapq
import sqlite3
import time
from collections.abc import Callable, Generator, Iterable, Iterator, Mapping
from contextlib import contextmanager
from dataclasses import dataclass, field, replace
from itertools import groupby, islice
from typing import Any

from openpyxl.utils.cell import coordinate_to_tuple

from linexcel import file_diff, file_risks
from linexcel.catalog_lineage import Traversal
from linexcel.contract import (
    DIRECTIONS,
    MAX_BYTES,
    MAX_ITEMS,
    MAX_NODES,
    OPTIONS,
    Advice,
    Clock,
    Code,
    Coverage,
    Cursors,
    Draft,
    QueryError,
    Reply,
    Request,
    Row,
    encode,
)
from linexcel.facts import (
    MAX_NOTES,
    calculated_value,
    cell_facts,
    short,
    typed_value,
    with_notes,
)
from linexcel.file_index import FileIndexes, Index, Limits
from linexcel.file_lineage import (
    STRUCTURAL,
    LocalTraversal,
    Reader,
    external_label,
    is_blank,
    link_cache,
    linked_workbooks,
    readers_of_workbook,
)
from linexcel.lazy_store import NOT_ANALYZED, only_import_incomplete
from linexcel.refs import Rect, parse_ref, quote_sheet, split_sheet_prefix
from linexcel.web_limits import (
    MAX_TASK_SECONDS,
    physical_memory_mb,
)

MIN_MEMORY_MB = 128
MAX_LISTED_BOOKS = 20
#: Nodes an item names as its readers or its sources; their number follows.
MAX_NEIGHBORS = 10


@dataclass(frozen=True)
class Operation:
    """A question, its inputs on Request and the facts it can return."""

    run: Callable[[Request], Reply]
    summary: str
    shown: tuple[str, ...]
    others: tuple[str, ...] = ()
    parameters: tuple[str, ...] = ("limit", "cursor")
    snapshots: bool = True
    #: One cell or range at a time, not several.
    one_ref: bool = False
    #: Runs the calculation engine: the others read saved facts only.
    calculates: bool = False
    #: What ``kind`` can ask for, with what each is.
    kinds: Mapping[str, str] = field(default_factory=dict)
    #: Those it leaves out unless they are named.
    on_request: tuple[str, ...] = ()

    @property
    def inputs(self) -> tuple[str, ...]:
        return (
            "workbook",
            *self.parameters,
            "fields",
            "max_bytes",
            "refs_dir",
            "data_dir",
            "seconds",
            "memory_mb",
            "storage_mb",
        )


def answer(request: Request) -> Reply:
    """Answer one question within its limits."""
    request.check_cancelled()
    request = _checked(request)
    try:
        return OPERATIONS[request.op].run(request)
    except sqlite3.DatabaseError as exc:
        raise FileIndexes(request).damaged(exc) from None


# The questions --------------------------------------------------------------


def _inspect(request: Request) -> Reply:
    """What the file declares, read without its cells and without an index."""
    from linexcel.structure import declared_workbook

    if request.workbook.startswith("@"):
        raise _usage(
            request,
            "inspect reads the workbook itself: give its path.",
            request.instead("sheets"),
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
            raise files.incomplete(index)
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
            items.append(with_notes(item, sheet["diagnostics"]))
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
        wanted: dict[int, set[Rect]] = {}
        for rect in asked:
            number, found = _located(files, index, rect)
            wanted.setdefault(number, set()).add(found)
        sheets = [details[number] for number in sorted(wanted)]
        query = [
            (number, sorted((r.r1, r.c1, r.r2, r.c2) for r in rects))
            for number, rects in sorted(wanted.items())
        ]
        cursors = Cursors(request, (query, request.fields), index.revision)
        rows = _cell_rows(index, wanted, cursors.position(), _shown(request))
        return _draft(cursors, index, "saved_facts", sheets).page(rows)


def _trace(request: Request) -> Reply:
    """What a cell or a range reads, or what reads it, nearest first."""
    asked = _one_reference(request)
    files = FileIndexes(request)
    with files.open() as index:
        _, start = _located(files, index, asked)
        walk = LocalTraversal(
            index.store,
            direction="upstream"
            if request.direction == DIRECTIONS[0]
            else "downstream",
            depth=request.depth,
            limit=request.nodes,
            # Enough for every node of an ordinary workbook; one limit to raise.
            edges=5 * request.nodes,
            deadline=files.deadline,
            cancelled=request.cancelled,
        )
        walk.walk(start)
        request.check_cancelled()
        if "time_budget" in walk.caps:
            raise files.out_of_time("trace", index.snapshot)
        if index.stopped and walk.direction == "upstream":
            root = walk.nodes[start.to_a1()]
            if NOT_ANALYZED in root.get("diagnostics", []):
                raise files.incomplete(index)
        query = (start.to_a1(), request.direction, request.depth, request.nodes)
        cursors = Cursors(request, (*query, request.fields), index.revision)
        draft = _draft(cursors, index, request.direction, _read_sheets(walk, index))
        reasons = [*draft.coverage.reasons, *_open_ends(request, walk, index)]
        coverage = Coverage(not reasons, request.direction, tuple(reasons))
        warnings = (*draft.warnings, *_circular(index, walk.cycles))
        rows = _trace_rows(index, walk, cursors.position(), _shown(request))
        return replace(draft, coverage=coverage, warnings=warnings).page(rows)


def _links(request: Request) -> Reply:
    """What crosses the edge of the workbook, or of one of its sheets.

    Without ``source``: each linked workbook, then each pair of sheets where
    the formulas of one read the other. With it: those formulas, one by one.
    """
    files = FileIndexes(request)
    with files.open() as index, _deadline(files, index, "links"):
        sheets = index.store.meta["sheetDetails"]
        query = (request.source and request.source.casefold(), request.fields)
        cursors = Cursors(request, query, index.revision)
        after = cursors.position()
        draft = _draft(cursors, index, "formulas", sheets)
        if unknown := _unknown_reads(index):
            reason = f"A reference that could not be resolved may be one: {unknown}."
            reasons = (*draft.coverage.reasons, reason)
            draft = replace(draft, coverage=Coverage(False, "formulas", reasons))
        if request.source is None:
            return draft.page(_after(after, _crossings(index), request))
        found = _readers(request, index, after[0] if after else 0)
        fields = _shown(request)
        return draft.page(
            (
                (position,),
                _projected(
                    {
                        "kind": "name" if node.startswith("name:") else "cell",
                        "id": _label(index, node),
                        "formula": formula,
                        "reads": _neighbors(index, sources),
                    },
                    fields,
                ),
            )
            for position, node, formula, sources in found
        )


def _calc(request: Request) -> Reply:
    """What one cell calculates to, beside the value saved in the file."""
    asked = _one_reference(request)
    if asked.ncells > 1:
        raise _usage(request, "calc calculates one cell, as in Sheet1!B2.")
    files = FileIndexes(request)
    with files.open() as index:
        number, cell = _located(files, index, asked)
        node_id = cell.to_a1()
        stored = index.store.get(node_id)
        node = stored or index.store.implicit_array_member(node_id) or {}
        item = cell_facts(node_id, {} if is_blank(node) else node)
        complete, reasons = True, []
        # A remark on a cell without a formula is a reason not to trust its value.
        if not any(node.get(k) for k in ("formula", "arrayAnchor", "diagnostics")):
            item["calculated"] = {"status": "no_formula"}
        elif stored is None:
            raise _uncalculated(
                request,
                index,
                item,
                [
                    f"The file does not store {node_id}, which the array formula of "
                    f"{node['arrayAnchor']} fills. Calculate that cell."
                ],
            )
        else:
            result = files.calculate(index, node_id)
            if result["status"] != "completed":
                if index.stopped and only_import_incomplete(result["diagnostics"]):
                    raise files.incomplete(index)
                raise _uncalculated(request, index, item, result["diagnostics"])
            item["calculated"] = calculated_value(result)
            item["comparison"] = result["comparison"]
            if result.get("volatile"):
                item["volatile"] = True
            complete = result["coverage"]["status"] == "complete"
            if not complete:
                reasons = ["Some cells it depends on gave no value to check."]
            if kept := result.get("linkCache"):
                item["linkCache"] = _books(kept)
                complete = False
                reasons.append(
                    Advice(
                        "In place of a workbook not supplied (see --refs-dir), the "
                        "values Excel kept of it: {}.",
                        ", ".join(item["linkCache"]),
                    )
                )
        cursors = Cursors(request, (node_id, request.fields), index.revision)
        sheet = [index.store.meta["sheetDetails"][number]]
        draft = _draft(cursors, index, "target_closure", sheet)
        coverage = Coverage(complete, "target_closure", tuple(reasons))
        rows = _after(cursors.position(), [item], request)
        return replace(draft, coverage=coverage).page(rows)


def _risks(request: Request) -> Reply:
    """What deserves a second look, by sheet, row and column."""
    kinds = _kinds(request)
    files = FileIndexes(request)
    with files.open() as index:
        cursors = Cursors(request, (kinds, request.fields), index.revision)
        draft = _draft(cursors, index, ",".join(kinds))
        sheets = index.store.meta["sheetDetails"]
        if "unread" in kinds and any(s["status"] != "complete" for s in sheets):
            # Any formula that was not read can be the one that reads an input.
            kinds = tuple(kind for kind in kinds if kind != "unread")
            reason = "unread was not looked for: it needs every formula."
            reasons = (*draft.coverage.reasons, reason)
            draft = replace(draft, coverage=replace(draft.coverage, reasons=reasons))
        elif "unread" in kinds and (unknown := _unknown_reads(index)):
            reason = (
                "An input called unread may be read by a reference that could not be "
                f"resolved: {unknown}."
            )
            draft = replace(
                draft, coverage=Coverage(False, draft.coverage.scope, (reason,))
            )
        after, compared, open_before = cursors.position(), None, False
        if "stale" in kinds:
            if after:
                *place, open_before = after
                after = tuple(place)
            # First: while it waits for its turn, the index can be replaced.
            # The other kinds keep a part of the time.
            share = 1 if kinds == ("stale",) else 0.75
            start = after[:3] if after and after[0] else (1, 1, 0)
            # Two more than a page: the one it stopped at, and the one after.
            compared = files.compare_results(index, start, request.limit + 2, share)
            if count := compared["unchecked"]["cells"]:
                first, why = (compared["unchecked"][k] for k in ("first", "why"))
                why = why.removeprefix(f"{first}: ")
                reason = (
                    f"{count} saved result{'s' if count > 1 else ''} could not be "
                    f"checked by a calculation, the first in {first}: "
                    + short(_relabelled(index, why))
                )
            elif open_before:
                reason = (
                    "Saved results met on an earlier page could not be checked by a "
                    "calculation."
                )
            if count or open_before:
                reasons = (*draft.coverage.reasons, reason)
                coverage = Coverage(False, draft.coverage.scope, reasons)
                draft = replace(draft, coverage=coverage)
        clock = Clock(files.deadline, request.check_cancelled)
        rows = file_risks.rows(index.store, kinds, after, clock)
        if compared:
            rows = file_risks.with_results(index.store, rows, compared, after)
            # Whether something is left open goes with the cursor: the last page
            # would otherwise pass for a complete answer.
            left = int(open_before or bool(compared["unchecked"]["cells"]))
            rows = (((*key, left), item) for key, item in rows)
        return draft.page(_chosen(rows, request))


def _kinds(request: Request) -> tuple[str, ...]:
    operation = OPERATIONS[request.op]
    return request.kind or tuple(
        kind for kind in operation.kinds if kind not in operation.on_request
    )


def _chosen(rows: Iterator[Row], request: Request) -> Iterator[Row]:
    fields = _shown(request)
    for key, item in rows:
        yield key, item and _projected(item, fields)


def _diff(request: Request) -> Reply:
    """What changed from one workbook to another, in the order of the new one."""
    if not request.new_workbook:
        raise _usage(request, "Name the two workbooks: the old one, then the new one.")
    asked = _kinds(request)
    first = FileIndexes(request)
    with (
        first.open() as old,
        first.beside(old, request.new_workbook) as (second, new),
    ):
        renamed = _renamed(request, old, new)
        query = (asked, sorted(renamed.items()), request.fields)
        cursors = Cursors(request, query, f"{old.revision} {new.revision}")
        after = cursors.position()
        comparison = file_diff.Comparison(
            file_diff.Side(old.store, first.damaged),
            file_diff.Side(new.store, second.damaged),
            asked,
            renamed,
            Clock(second.deadline, request.check_cancelled),
            lambda: second.out_of_time("matching the rows", new.snapshot),
        )
        if old.snapshot == new.snapshot:
            rows = iter(())
        else:
            second.kept(new, (old.revision, *query[1:2]), comparison.align)
            rows = comparison.rows(after)
        scope = ",".join(asked)
        drafts = [_draft(cursors, index, scope) for index in (old, new)]
        names = request.workbook, request.new_workbook
        reasons, warnings = (
            [
                _about(name, sentence)
                for name, sentences in zip(names, said, strict=True)
                for sentence in sentences
            ]
            for said in (
                [draft.coverage.reasons for draft in drafts],
                [draft.warnings for draft in drafts],
            )
        )
        if comparison.removed and comparison.added:
            warnings.append(_ONE_SIDED)
        # Room is kept for what only the search can tell.
        maybe = (_COLUMNS,) if "result" in asked else (_COLUMNS, _RESULTS)
        reply = Draft(
            cursors,
            old.snapshot,
            Coverage(not reasons, scope, tuple(reasons)),
            (*warnings, *maybe),
            new.snapshot,
        ).page(_chosen(rows, request))
        seen = {_COLUMNS: comparison.columns_moved, _RESULTS: comparison.unasked}
        kept = tuple(text for text in reply.warnings if seen.get(text, True))
        return replace(reply, warnings=kept)


_ONE_SIDED = Advice(
    "The cells of a sheet found in one version only are not listed. If a sheet was "
    "renamed, pair its two names, as in --renamed Old=New."
)
_COLUMNS = (
    "In a sheet, most of the changed cells hold what another cell of their row held: "
    "a column was probably inserted or deleted. The cells after it are compared at "
    "their address, not with the ones they come from."
)
_RESULTS = Advice(
    "Saved results changed too, where the formula did not: list them with "
    "--kind result."
)


def _about(workbook: str, sentence: str) -> str:
    """A sentence about one of two workbooks."""
    if isinstance(sentence, Advice):
        return Advice("{}: " + sentence.text, workbook, *sentence.values)
    return f"{workbook}: {sentence}"


def _renamed(request: Request, old: Index, new: Index) -> dict[str, str]:
    """``{old name: new name}``, the first in lower case, of the paired sheets."""
    before, after = (
        {s["name"].casefold(): s["name"] for s in index.store.meta["sheetDetails"]}
        for index in (old, new)
    )
    pairs: dict[str, str] = {}
    for text in request.renamed:
        # The name of a sheet can hold an equals sign.
        names = [
            (text[:at].strip().casefold(), text[at + 1 :].strip().casefold())
            for at, character in enumerate(text)
            if character == "="
        ]
        found = [(a, b) for a, b in names if a in before and b in after]
        if not found:
            raise _usage(
                request,
                f"{text!r} does not pair a sheet of each workbook, as in Old=New.",
                replace(request, renamed=(), cursor=None),
            )
        pairs[found[0][0]] = after[found[0][1]]
    return pairs


OPERATIONS = {
    "inspect": Operation(
        _inspect,
        "Read what a workbook declares, without indexing it.",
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
        snapshots=False,
    ),
    "index": Operation(
        _index,
        "Index a workbook now, rather than at its first question.",
        ("reused", "bytes", "sheets", "formulas", "inputs", "diagnostics"),
        parameters=("rebuild",),
    ),
    "sheets": Operation(
        _sheets,
        "List the sheets, with what the index holds of each.",
        ("state", "status", "formulas", "inputs", "notes"),
    ),
    "cell": Operation(
        _cell,
        "Read the formulas and saved values of cells and ranges.",
        ("formula", "saved", "array", "notes"),
        ("labels", "numberFormat"),
        parameters=("refs", "limit", "cursor"),
    ),
    "trace": Operation(
        _trace,
        "List what a cell reads, or what depends on it, nearest first.",
        (
            "distance",
            "formula",
            "saved",
            "array",
            "cells",
            "workbook",
            "resolved",
            "feeds",
            "reads",
            "boundary",
            "notes",
        ),
        ("labels", "numberFormat"),
        parameters=("refs", "direction", "depth", "nodes", "limit", "cursor"),
        one_ref=True,
    ),
    "links": Operation(
        _links,
        "List the links to other workbooks and between sheets.",
        (
            "path",
            "supplied",
            "sheets",
            "from",
            "to",
            "formulas",
            "unresolved",
            "example",
            "formula",
            "reads",
        ),
        parameters=("source", "limit", "cursor"),
    ),
    "calc": Operation(
        _calc,
        "Calculate one cell and compare the result with the saved value.",
        (
            "formula",
            "saved",
            "calculated",
            "comparison",
            "volatile",
            "linkCache",
            "array",
            "notes",
        ),
        ("numberFormat",),
        parameters=("refs", "limit", "cursor"),
        one_ref=True,
        calculates=True,
    ),
    "risks": Operation(
        _risks,
        "List what deserves a second look: typed constants, breaks, errors, links.",
        (
            "formula",
            "saved",
            "cells",
            "last",
            "numbers",
            "expected",
            "functions",
            "workbooks",
            "calculated",
            "linkCache",
            "notes",
        ),
        ("array", "numberFormat"),
        parameters=("kind", "limit", "cursor"),
        kinds=file_risks.KINDS,
        on_request=file_risks.ON_REQUEST,
    ),
    "diff": Operation(
        _diff,
        "List what changed between two versions of a workbook.",
        ("old", "new", "was", "formula", "cells", "formulas", "inputs"),
        parameters=("new_workbook", "renamed", "kind", "limit", "cursor"),
        kinds=file_diff.KINDS,
        on_request=file_diff.ON_REQUEST,
    ),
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
            if node and is_blank(node):
                node = None
            if node is None and not any(named for *_, named in group):
                continue
            item = cell_facts(node_id, node or {})
            if "labels" in fields:
                item["labels"] = _labels(store, rect.sheet, row, column)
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


def _labels(
    store: Any, sheet: str | None, row: int, column: int
) -> list[dict[str, str]]:
    return [
        {"cell": label["cell"], "text": label["text"]}
        for label in store.cell_labels(sheet, row, column)
    ]


# Traces ---------------------------------------------------------------------


def _trace_rows(
    index: Index,
    walk: LocalTraversal,
    after: tuple[int, ...] | None,
    fields: frozenset[str],
) -> Iterator[Row]:
    """The nodes of a walk, in the order it met them: nearest first."""
    toward, feeds = {}, walk.direction == "upstream"
    for edge in walk.edges.values():
        # From each node to the nearer ones that led to it.
        node, nearer = edge["source"], edge["target"]
        if not feeds:
            node, nearer = nearer, node
        toward.setdefault(node, {})[nearer] = None
    reasons: dict[str, set[str]] = {}
    for boundary in walk.boundaries:
        if boundary["reason"] != "input_constant":
            reasons.setdefault(boundary["node"], set()).add(boundary["reason"])
    first = after[0] + 1 if after else 0
    for number, node_id in islice(enumerate(walk.nodes), first, None):
        item = _node_item(index, node_id, walk.nodes[node_id], fields)
        item["distance"] = walk.distances[node_id]
        if nearer := list(toward.get(node_id, ())):
            item["feeds" if feeds else "reads"] = _neighbors(index, nearer)
        if node_id in reasons:
            item["boundary"] = sorted(reasons[node_id])
        yield (number,), _projected(item, fields)


def _neighbors(index: Index, nodes: list[str]) -> list[str]:
    labels = [_label(index, node) for node in nodes[:MAX_NEIGHBORS]]
    if len(nodes) > MAX_NEIGHBORS:
        labels.append(f"{len(nodes) - MAX_NEIGHBORS} more")
    return labels


def _node_item(
    index: Index, node_id: str, node: dict[str, Any], fields: frozenset[str]
) -> dict[str, Any]:
    store, kind = index.store, node["kind"]
    label = _label(index, node_id, node)
    if kind in STRUCTURAL:
        item: dict[str, Any] = {"kind": "name" if kind == "name" else "range"}
        item["id"] = label
        if kind == "name":
            item["formula"] = node.get("formula")
        elif kind == "range":
            item["cells"] = store.count_file_cells(node["sheet"], node["bounds"])
        with_notes(item, node.get("diagnostics", []))
    elif kind == "unresolved":
        item = {"kind": "unresolved", "id": label}
        if node.get("external") and ":" in label.rpartition("!")[2]:
            item["kind"] = "range"
        elif node.get("external"):
            item.update(kind="cell", saved={"status": "absent"})
            kept = link_cache(store, node_id)
            if kept and kept["value"] is not None:
                typed = typed_value(kept["value"])
                if kept.get("error"):
                    typed["type"] = "error"
                item["saved"] = {"status": "present", **typed, "source": "link_cache"}
    else:
        item = cell_facts(label, {} if is_blank(node) else node)
        if "labels" in fields and not node.get("external"):
            place = node["sheet"], node["row"], node["column"]
            item["labels"] = _labels(store, *place)
        if dynamic := node.get("dynamicReferences"):
            item["resolved"] = [
                {
                    "expression": short(found["sourceExpression"]),
                    "reference": found["resolvedReference"],
                }
                for found in dynamic[:MAX_NEIGHBORS]
            ]
    if node.get("external"):
        item["workbook"] = node["sourceFile"]
    return item


def _label(index: Index, node_id: str, node: dict[str, Any] | None = None) -> str:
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
    node = node or index.store.get(node_id) or {}
    if node.get("kind") == "name":
        scope = node.get("sheet")
        return f"{quote_sheet(scope)}!{node['name']}" if scope else node["name"]
    if node.get("external"):
        place = node_id.split(":", 2)[2]
        return external_label(
            node["sourceFile"], node["sourceSheet"], place.rpartition("!")[2]
        )
    return node.get("reference") or node_id


def _read_sheets(walk: LocalTraversal, index: Index) -> list[dict[str, Any]]:
    """The sheets an answer rests on: a formula of any of them can read a cell."""
    sheets = index.store.meta["sheetDetails"]
    if walk.direction == "downstream":
        return sheets
    visited = {node.get("sheet") for node in walk.nodes.values()}
    return [sheet for sheet in sheets if sheet["name"] in visited]


def _open_ends(request: Request, walk: Traversal, index: Index) -> Iterator[str]:
    """Why there can be more than a walk found, and what would show it."""
    ends: dict[str, list[str]] = {}
    for boundary in walk.boundaries:
        ends.setdefault(boundary["reason"], []).append(boundary["node"])

    def named(reason: str) -> str:
        nodes = list(dict.fromkeys(ends[reason]))
        labels = ", ".join(_label(index, node) for node in nodes[:MAX_NOTES])
        rest = len(nodes) - MAX_NOTES
        return labels + (f" and {rest} more" if rest > 0 else "")

    if {"node_budget", "edge_budget"} & ends.keys():
        yield Advice(
            f"Stopped at --nodes {request.nodes}"
            + (
                f": at most {MAX_NODES} are allowed."
                if request.nodes < MAX_NODES
                else ", the most allowed: trace from one of the cells it reached."
            )
        )
    if "depth" in ends:
        yield Advice(
            "More lies beyond --depth {}, past {}.", request.depth, named("depth")
        )
    if "unresolved_external" in ends:
        links = named("unresolved_external")
        yield Advice("In a workbook not supplied (see --refs-dir): {}.", links)
    if "unsupported_reference" in ends:
        yield f"Not resolved, so it can read more: {named('unsupported_reference')}."
    for reason, kind in (("power_query", "Power Query"), ("macro", "a macro")):
        if reason in ends:
            yield f"Filled by {kind}, which is not followed: {named(reason)}."
    if walk.direction == "downstream" and (unknown := _unknown_reads(index)):
        yield f"A reference that could not be resolved may read it too: {unknown}."


def _unknown_reads(index: Index) -> str:
    """The formulas whose sources are not all known: the first ones, by name."""
    unknown = index.store.meta["unknownReads"]
    count, first = unknown["formulas"], unknown["first"]
    if not count:
        return ""
    names = ", ".join(_label(index, node) for node in first)
    return names + (f" and {count - len(first)} more" if count > len(first) else "")


def _circular(index: Index, cycles: list[list[str]]) -> Iterator[str]:
    for nodes in cycles[:MAX_NOTES]:
        yield f"Circular reference: {', '.join(_neighbors(index, nodes))}."
    if len(cycles) > MAX_NOTES:
        yield f"Circular references: {len(cycles) - MAX_NOTES} more."


# Links ----------------------------------------------------------------------


def _crossings(index: Index) -> list[dict[str, Any]]:
    store = index.store
    items: list[dict[str, Any]] = []
    for book in linked_workbooks(store):
        book["sheets"] = book["sheets"][:MAX_LISTED_BOOKS]
        if example := book["example"]:
            book["example"] = _label(index, example)
        items.append({"kind": "workbook", "id": book.pop("name"), **book})
    names = [sheet["name"] for sheet in store.meta["sheetDetails"]]
    order = {name: number for number, name in enumerate(names)}
    for name in names if len(names) > 1 else ():
        for reader, formulas, first in sorted(
            store.sheets_reading(name), key=lambda found: order[found[0]]
        ):
            items.append(
                {
                    "kind": "sheets",
                    "id": f"{quote_sheet(name)} -> {quote_sheet(reader)}",
                    "from": name,
                    "to": reader,
                    "formulas": formulas,
                    "example": first,
                }
            )
    return items


def _readers(request: Request, index: Index, after: int) -> Iterator[Reader]:
    """The formulas that read ``--from``, past a position of the index."""
    store, wanted = index.store, (request.source or "").casefold()
    # One more than a page holds, to know whether there is another.
    for book in linked_workbooks(store):
        if book["name"].casefold() == wanted:
            return readers_of_workbook(store, book["name"], after, request.limit + 1)
    for sheet in store.meta["sheetDetails"]:
        if sheet["name"].casefold() == wanted:
            return store.formulas_reading_sheet(sheet["name"], after, request.limit + 1)
    raise QueryError(
        request.op,
        Code.USAGE,
        f"{request.source!r} is neither a sheet nor a workbook this one links to.",
        "request",
        retry=request.instead("links"),
        snapshot=index.snapshot,
    )


# Calculations ---------------------------------------------------------------


def _books(names: list[str]) -> list[str]:
    """The first of the workbooks, and how many more there are."""
    more = len(names) - MAX_LISTED_BOOKS
    return names[:MAX_LISTED_BOOKS] + ([f"{more} more"] if more > 0 else [])


def _relabelled(index: Index, note: str) -> str:
    """``external:…: why``, where the evaluator names a node of the index."""
    node = next((n for n in _prefixes(note) if n in index.store), None)
    return _label(index, node) + note[len(node) :] if node else note


def _prefixes(note: str) -> Iterator[str]:
    """What comes before each ``: `` of a note."""
    at = note.find(": ")
    while at > 0:
        yield note[:at]
        at = note.find(": ", at + 1)


def _uncalculated(
    request: Request, index: Index, item: dict[str, Any], notes: list[str]
) -> QueryError:
    """Why a cell has no result, with its formula and its saved value.

    The error is bounded like a reply: what is known gives way first.
    """
    unique = []
    for note in dict.fromkeys(notes):
        unique.append(short(_relabelled(index, note)))
    error = QueryError(
        request.op,
        Code.UNSUPPORTED,
        f"{item['id']} cannot be calculated. {' '.join(unique[:MAX_NOTES])}"
        + (f" And {len(unique) - MAX_NOTES} more." if unique[MAX_NOTES:] else ""),
        "calculation",
        snapshot=index.snapshot,
        known=_projected(item, _shown(request)),
    )
    if len(encode(error.to_dict())) > request.max_bytes:
        error.known = _projected(item, ())
    return error


# Requests -------------------------------------------------------------------


def check_limits(request: Request) -> Request:
    """Refuse a limit out of its bounds, with the command that has it at one."""
    for name, unit, least, most in (
        ("limit", "items", 1, MAX_ITEMS),
        ("max_bytes", "bytes", 1, MAX_BYTES),
        ("depth", "cells", 1, MAX_NODES),
        ("nodes", "nodes", 1, MAX_NODES),
        ("seconds", "s", 0, MAX_TASK_SECONDS),
        ("memory_mb", "MiB", MIN_MEMORY_MB, physical_memory_mb()),
        ("storage_mb", "MiB", 1, None),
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
            Advice(
                f"{OPTIONS[name]} {value:g} is out of bounds: from {least:g}"
                + (f" to {most:g} {unit}." if most else f" {unit}.")
            ),
            "request",
            limit=OPTIONS[name],
            value=bound,
            unit=unit,
            retry=replace(request, **{name: bound}) if bound else None,
        )
    return request


def _checked(request: Request) -> Request:
    """Refuse what cannot work, before anything is read or built."""
    if request.op not in OPERATIONS:
        raise _usage(request, f"Unknown command {request.op!r}.")
    check_limits(request)
    operation = OPERATIONS[request.op]
    if request.kind is not None:
        unknown = [name for name in request.kind if name not in operation.kinds]
        if unknown or not request.kind:
            raise _usage(
                request,
                f"Unknown kind {', '.join(unknown)!r}. "
                f"{request.op} has: {', '.join(operation.kinds)}.",
                replace(request, kind=None, cursor=None),
            )
        request = replace(
            request, kind=tuple(n for n in operation.kinds if n in request.kind)
        )
    if request.fields is not None:
        known = operation.shown + operation.others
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


def _one_reference(request: Request) -> Rect:
    if len(request.refs) != 1:
        raise _usage(request, "Name one cell, as in Sheet1!B2.")
    return _reference(request, request.refs[0])


def _located(files: FileIndexes, index: Index, rect: Rect) -> tuple[int, Rect]:
    """The place of a reference's sheet in the workbook, and its own spelling."""
    request, wanted = files.request, (rect.sheet or "").casefold()
    for number, sheet in enumerate(index.store.meta["sheetDetails"]):
        if sheet["name"].casefold() == wanted:
            if sheet["status"] == "not_imported" and index.stopped:
                raise files.incomplete(index)
            return number, replace(rect, sheet=sheet["name"])
    raise QueryError(
        request.op,
        Code.UNKNOWN_SHEET,
        f"No sheet is named {rect.sheet!r}.",
        "request",
        retry=request.instead("sheets"),
        snapshot=index.snapshot,
    )


@contextmanager
def _deadline(files: FileIndexes, index: Index, phase: str) -> Generator[None]:
    """Interrupt the scans of an index when the time of the command is out."""
    db = index.store.db
    cancelled = files.request.cancelled
    db.set_progress_handler(
        lambda: cancelled.is_set() or time.monotonic() >= files.deadline, 10_000
    )
    try:
        yield
    except sqlite3.OperationalError as exc:
        if "interrupt" not in str(exc):
            raise
        files.request.check_cancelled()
        raise files.out_of_time(phase, index.snapshot) from None
    finally:
        db.set_progress_handler(None, 0)


def _usage(request: Request, message: str, instead: Request | None = None):
    return QueryError(
        request.op,
        Code.USAGE,
        message,
        "request",
        retry=instead,
    )


# Replies --------------------------------------------------------------------


def _shown(request: Request) -> frozenset[str]:
    chosen = OPERATIONS[request.op].shown if request.fields is None else request.fields
    return frozenset(chosen)


_IDENTITY = frozenset({"kind", "id", "risk", "change", "type"})


def _projected(item: dict[str, Any], fields: Iterable[str]) -> dict[str, Any]:
    """What was asked for, and always what the item is."""
    return {k: v for k, v in item.items() if k in _IDENTITY or k in fields}


def _after(
    after: tuple[int, ...] | None, items: list[dict[str, Any]], request: Request
) -> Iterator[Row]:
    fields = _shown(request)
    first = after[0] + 1 if after else 0
    for number, item in enumerate(items[first:], first):
        yield (number,), _projected(item, fields)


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
        first = short(str(meta["diagnostics"][0].get("message", "")))
        reasons.append(f"{len(meta['diagnostics'])} remarks of the import: {first}")
    warnings = ()
    if index.stopped:
        option, at = index.stopped.option, index.stopped.at
        warnings = (Advice(f"The import stopped at its limit: {option} was {at:g}."),)
    return Draft(
        cursors, index.snapshot, Coverage(not reasons, scope, tuple(reasons)), warnings
    )
