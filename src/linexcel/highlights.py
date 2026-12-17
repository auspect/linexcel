"""The cells a reader opens first: those with a problem, and labelled results.

Both lists are facts read from a disk index, never a guess about meaning:

* a *problem* is a formula whose recalculation differs from its saved value,
  whose saved value is an Excel error, which reads a reference that was not
  resolved, or which has no saved value;
* a *labelled result* is a labelled formula of an output sheet, that is a sheet that
  reads other sheets at least as often as they read it. Its saved value is a
  number, or absent.

Every scan is bounded. ``partial`` says that a bound was reached, or that the
import left cells out of the index, so that the totals are lower bounds.
"""

from __future__ import annotations

import sqlite3
import threading
from collections.abc import Callable, Iterable
from pathlib import Path

from linexcel.lazy_store import ReadStoppedError, WorkbookIndex
from linexcel.refs import quote_sheet

#: Items of each list the index is read for; a request shows a part of them.
MAX_ITEMS = 200
#: Rows of the index read at most for each list, all sheets together.
MAX_SCANNED = 100_000
#: A formula stretched further than this is a column of detail, listed last.
DETAIL_MEMBERS = 12

ERROR_VALUES = (
    "#DIV/0!",
    "#N/A",
    "#NAME?",
    "#NULL!",
    "#NUM!",
    "#REF!",
    "#VALUE!",
    "#SPILL!",
    "#CALC!",
    "#FIELD!",
    "#BLOCKED!",
    "#CONNECT!",
    "#UNKNOWN!",
    "#BUSY!",
    "#PYTHON!",
    "#GETTING_DATA",
)
REASONS = ("mismatch", "error", "unresolved", "missing")


def cell_label(store: WorkbookIndex, sheet: str, row: int, column: int) -> str:
    """The text a person reads beside the cell: its row, else its column."""
    labels = store.cell_labels(sheet, row, column)
    for role in ("row", "column"):
        for label in labels:
            if label["role"] == role:
                return label["text"].strip()
    return ""


def _problems(
    store: WorkbookIndex, order: dict, check: Callable[[], None]
) -> tuple[list[tuple], int, bool]:
    """``(reason, sheet rank, row, column, id, sheet, value)``, worst first."""
    unresolved = store.formulas_with_unresolved_source(MAX_SCANNED)
    scanned, found = 0, []
    errors = frozenset(ERROR_VALUES)
    for node_id, sheet, row, column, value, _ in store.formula_cells(
        limit=MAX_SCANNED + 1
    ):
        scanned += 1
        if scanned > MAX_SCANNED:
            break
        if not scanned & 1023:
            check()
        if value in errors:
            reason = "error"
        elif node_id in unresolved:
            reason = "unresolved"
        elif value is None:
            reason = "missing"
        else:
            continue
        found.append(
            (
                REASONS.index(reason),
                order.get(sheet, len(order)),
                row or 0,
                column or 0,
                node_id,
                sheet,
                value,
            )
        )
    found.sort(key=lambda item: item[:5])
    partial = scanned > MAX_SCANNED or len(unresolved) >= MAX_SCANNED
    return found[:MAX_ITEMS], len(found), partial


def _is_output(store: WorkbookIndex, sheet: str, left: int) -> tuple[bool | None, int]:
    """Whether a sheet reads the others at least as often as they read it.

    A strict rule, a sheet that no other reads, loses the summary of every
    workbook with a sheet of checks on it. The ids of a sheet's cells and
    ranges start with its name, so both ends of an edge are found from the
    indexes of ``edges``, and no other sheet is scanned. None past ``left``
    rows; with the rows read.
    """
    prefix = quote_sheet(sheet) + "!"
    bounds = (prefix, prefix[:-1] + chr(ord("!") + 1))
    crossing, read = [], 0
    for near, far in (("target", "source"), ("source", "target")):
        scanned, crosses = store.db.execute(
            f"SELECT count(*),coalesce(sum(NOT ({far}>=? AND {far}<?)),0) FROM "
            f"(SELECT {far} FROM edges WHERE {near}>=? AND {near}<? LIMIT ?)",
            (*bounds, *bounds, left - read + 1),
        ).fetchone()
        read += scanned
        if read > left:
            return None, read
        crossing.append(crosses)
    reads, is_read = crossing
    return reads >= is_read, read


def _results(
    store: WorkbookIndex, sheets: list[str], check: Callable[[], None]
) -> tuple[list[dict], int, bool]:
    partial = False
    candidates = []
    formulas = {
        detail.get("name"): detail.get("formulas") or 0
        for detail in store.meta.get("sheetDetails") or []
    }
    # A sheet known to have no formula has no result to list.
    queue = [item for item in enumerate(sheets) if formulas.get(item[1]) != 0]
    # The short sheets first: a ledger must not use up what a summary needs.
    queue.sort(key=lambda item: (formulas.get(item[1], 0), item[0]))
    left = MAX_SCANNED
    for place, (rank, sheet) in enumerate(queue, 1):
        check()
        # Nor must the many links of a few rates: half is kept for the sheets
        # that come after, if any.
        share = left if place == len(queue) else left // 2
        output, read = _is_output(store, sheet, share)
        left -= min(read, left)
        if output:
            rows = store.formula_cells(sheet=sheet, limit=left + 1).fetchall()
            partial = partial or len(rows) > left
            rows = rows[:left]
            left -= len(rows)
            candidates += [
                (members > DETAIL_MEMBERS, rank, row, column, node_id, sheet, value)
                for node_id, _, row, column, value, members in rows
                if row is not None and (value is None or _is_number(value))
            ]
        partial = partial or output is None
    candidates.sort(key=lambda item: item[:4])
    found: list[dict] = []
    named = set()
    # One line of a sheet is one result: its first column stands for the rest.
    for _, _, row, column, node_id, sheet, value in candidates[: MAX_ITEMS * 2]:
        check()
        if (
            not (label := cell_label(store, sheet, row, column))
            or (sheet, label) in named
        ):
            continue
        named.add((sheet, label))
        found.append({"id": node_id, "sheet": sheet, "label": label, "value": value})
    partial = partial or len(candidates) > MAX_ITEMS * 2
    return found[:MAX_ITEMS], len(found), partial


def _is_number(value: str) -> bool:
    try:
        float(value)
    except ValueError:
        return False
    return True


#: What the last workbooks read say, by index path and revision.
_surveys: dict[tuple, dict] = {}
_surveys_lock = threading.Lock()


def _survey(index_path: Path, check: Callable[[], None], stopped) -> dict:
    """Everything the index alone says; kept for the few workbooks in use."""
    stat = index_path.stat()
    key = (str(index_path), stat.st_mtime_ns, stat.st_ctime_ns, stat.st_size)
    with _surveys_lock:
        if found := _surveys.get(key):
            return found
    found = _read_survey(index_path, check, stopped)
    with _surveys_lock:
        _surveys[key] = found
        while len(_surveys) > 4:
            del _surveys[next(iter(_surveys))]
    return found


def _read_survey(index_path: Path, check: Callable[[], None], stopped) -> dict:
    with WorkbookIndex(index_path) as store:
        if stopped is not None:
            store.db.set_progress_handler(stopped, 10_000)
        sheets = [s for s in store.meta.get("sheets") or [] if isinstance(s, str)]
        order = {sheet: rank for rank, sheet in enumerate(sheets)}
        cut = store.meta.get("status") == "partial"
        problems, total, partial = _problems(store, order, check)
        results, result_total, results_partial = _results(store, sheets, check)
        return {
            "problems": [
                {
                    "id": node_id,
                    "sheet": sheet,
                    "label": cell_label(store, sheet, row, column) if sheet else "",
                    "reason": REASONS[reason],
                    "value": value,
                }
                for reason, _, row, column, node_id, sheet, value in problems
            ],
            "total": total,
            "partial": partial or cut,
            "results": results,
            "resultTotal": result_total,
            "resultsPartial": results_partial or cut,
        }


def workbook_highlights(
    index_path: Path,
    *,
    mismatches: Iterable[str] = (),
    limit: int = 8,
    stopped: Callable[[], bool] | None = None,
) -> dict:
    """The first problems and labelled results of an index, with their totals.

    ``mismatches`` are the cells whose last recalculation differs from the
    saved value: the index does not know them. They come first, and are
    counted once even when the index lists them for another reason.
    ``stopped`` ends the read with ``ReadStoppedError``, as for ``graph_page``.
    """

    def check() -> None:
        if stopped is not None and stopped():
            raise ReadStoppedError

    limit = max(1, min(MAX_ITEMS, int(limit)))
    try:
        survey = _survey(index_path, check, stopped)
    except sqlite3.OperationalError as error:
        if stopped is not None and stopped() and "interrupt" in str(error):
            raise ReadStoppedError from None
        raise
    differing = []
    already = 0
    ids = list(dict.fromkeys(mismatches))
    if ids:
        with WorkbookIndex(index_path) as store:
            for node_id in ids[:MAX_ITEMS]:
                node = store.node(node_id)
                if node is None or not node.get("sheet") or not node.get("row"):
                    continue
                sheet, line, column = node["sheet"], node["row"], node["column"]
                value = None if node.get("value") is None else str(node["value"])
                if value is None or value in ERROR_VALUES:
                    already += 1
                differing.append(
                    {
                        "id": node_id,
                        "sheet": sheet,
                        "label": cell_label(store, sheet, line, column),
                        "reason": "mismatch",
                        "value": value,
                    }
                )
    known = {item["id"] for item in differing}
    rest = [item for item in survey["problems"] if item["id"] not in known]
    listed = len(survey["problems"]) - len(rest)
    # A cut scan may have missed the cells that differ: they count all the same.
    counted = survey["total"] + len(differing) - max(listed, already)
    return {
        "problems": {
            "items": (differing + rest)[:limit],
            "total": max(counted, len(differing) + len(rest)),
            "partial": survey["partial"] or len(ids) > MAX_ITEMS,
        },
        "results": {
            "items": survey["results"][:limit],
            "total": survey["resultTotal"],
            "partial": survey["resultsPartial"],
        },
        "maxItems": MAX_ITEMS,
    }
