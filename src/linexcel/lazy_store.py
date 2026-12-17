"""Disk-backed, sparse OOXML index for the interactive lazy viewer.

ZIP inflation and XML parsing use the standard library's native zlib/Expat
implementations; SQLite owns the indexes and the bounded page cache. Only one
stored cell is decoded at a time. In particular shared strings, copied formula
members and worksheet row objects never accumulate in Python memory.
"""

from __future__ import annotations

import base64
import hashlib
import heapq
import json
import math
import os
import posixpath
import re
import sqlite3
import tempfile
import zipfile
import zlib
from collections.abc import Callable, Mapping
from dataclasses import replace
from functools import lru_cache, partial
from pathlib import Path, PureWindowsPath
from typing import Any
from urllib.parse import quote, unquote
from xml.etree import ElementTree as ET

from openpyxl.formula.translate import Translator
from openpyxl.styles.numbers import BUILTIN_FORMATS, is_date_format, is_timedelta_format
from openpyxl.utils.cell import coordinate_to_tuple

from linexcel.cell_grid import (
    GRID_COLUMNS,
    GRID_SCHEMA,
    GridReader,
    GridWriter,
    cell_id,
    sqlite_real,
)
from linexcel.cell_reader import (
    FormulaStage,
    SheetCells,
    SourceCells,
    raise_storage_failure,
)
from linexcel.formula_scope import local_tokens
from linexcel.formula_source import cell_source_fields, decode_xstring
from linexcel.refs import (
    MAX_COL,
    MAX_ROW,
    a1,
    parse_ref,
    quote_sheet,
    split_sheet_prefix,
)
from linexcel.structured_refs import formula_tokens

#: Schema 6 rebuilds dependency edges with lexical LET and LAMBDA bindings.
SCHEMA_VERSION = 6
#: Distinct file names also keep older versions from reading a newer index.
INDEX_FILENAME = "index-v6.sqlite"
#: Index files of earlier schemas, left in place until the project is
#: reimported.
LEGACY_INDEX_FILENAMES = ("index.sqlite", "index-v5.sqlite")
MAX_PAGE_SIZE = 200
#: The node kinds that stand for one worksheet cell.
_CELL_KINDS = "kind IN ('cell','input','array_result')"
_CELL_KIND_SET = frozenset({"cell", "input", "array_result"})
_VALUE_TYPES = {
    "n": "number",
    "s": "text",
    "str": "text",
    "inlineStr": "text",
    "b": "boolean",
    "e": "error",
    "d": "date",
}
_STORED_AS = {"n": "number", "d": "number", "b": "boolean", "e": "error"}
_STORAGE_KEY = b'"storageType":"'
#: Positions after a sheet's cells: a cell's opaque position in one sheet is
#: ``row * _COLUMN_SPAN + col``; nodes added after the import come later.
_COLUMN_SPAN = 16385
_LATE = 1 << 50
MAX_NEIGHBORHOOD_DEPTH = 20
_NODE_KEYS = (
    "id",
    "kind",
    "sheet",
    "cell",
    "row",
    "column",
    "formula",
    "numberFormat",
    "sourceDataType",
    "context",
    "value",
    "cached_value",
    "cachedValueKind",
    "cached_comparison_value",
    "cache_status",
    "provenance",
    "dependencies",
    "diagnostics",
    "reference_bindings",
    "volatile",
    "sourceFormula",
    "canonicalFormula",
    "formulaProvenance",
    "sourceValueProvenance",
)
_SHORT_KEYS = {key: chr(65 + i) for i, key in enumerate(_NODE_KEYS)}
_LONG_KEYS = {short: key for key, short in _SHORT_KEYS.items()}


def _dump(value):
    return json.dumps(value, ensure_ascii=False, separators=(",", ":"), allow_nan=False)


def packed_fields(node):
    # Per-cell native compression and short field names avoid writing several
    # gigabytes of repeated schema, aliases and saved values for a large sheet.
    packed = {}
    for key, value in node.items():
        if key in {
            "label",
            "cachedValue",
            "valueSource",
            "formulaTokens",
            "patternId",
            "patternMemberCount",
        }:
            continue
        if (
            key in {"cached_value", "cached_comparison_value"}
            and value == node.get("value")
            and type(value) is type(node.get("value"))
        ):
            continue
        packed[_SHORT_KEYS.get(key, key)] = value
    return packed


def _pack(node):
    return zlib.compress(_dump(packed_fields(node)).encode(), level=1)


def _unpack(data):
    packed = json.loads(zlib.decompress(data))
    node = {_LONG_KEYS.get(key, key): value for key, value in packed.items()}
    if "value" in node:
        node.setdefault("cached_value", node["value"])
        node.setdefault("cached_comparison_value", node["value"])
    if node.get("kind") == "array_result" and node.get("arrayAnchor"):
        # Members have no <f> of their own, but their stored values are array
        # caches, not literal inputs. Normalize older indexes on read as well.
        if node.get("provenance") == "saved_input":
            node["provenance"] = "saved_cache"
        if provenance := node.get("sourceValueProvenance"):
            provenance.update(role="formula_cache", arrayAnchor=node["arrayAnchor"])
    return node


def _stored_value(text, data):
    """``(type, value)`` a node holds, read without decoding its record.

    The type is the only fact that the columns do not tell. Its key cannot be
    met inside a text of the workbook, where JSON escapes the quotes.
    """
    record = zlib.decompress(data)
    if text is None:
        unreadable = b'"status":"unreadable"' in record
        return ("unreadable", None) if unreadable else None
    at = record.find(_STORAGE_KEY)
    start = at + len(_STORAGE_KEY)
    storage = record[start : record.find(b'"', start)].decode() if at >= 0 else ""
    kind = _STORED_AS.get(storage, "text")
    if kind == "number":
        try:
            return kind, float(text)
        except ValueError:  # A date or a time, which compares by its serial.
            return kind, _unpack(data).get("cached_comparison_value")
    return kind, text == "True" if kind == "boolean" else text


class IndexSchemaError(ValueError):
    """The index was written by another linexcel version: reimport the workbook."""

    def __init__(self, found):
        self.found = found
        super().__init__(
            f"Index schema {found or 'unknown'} is not {SCHEMA_VERSION}: "
            "reimport the workbook."
        )


class ImportBudget:
    """When the import stops reading sheets, within a task's budgets (F21).

    The reader checks it before each sheet and every 10,000 cells. A sheet it
    stops in is rolled back; that sheet and the following ones are published
    as not imported, with the reason. ``max_bytes`` bounds the index file
    while sheets are read.

    ``deadline`` is ``FINAL_SECONDS`` before the end of the task. The
    import's own work ends earlier still when it read many formulas: the
    final margin, kept for links, VBA, counts and publication, is
    ``final_seconds()``, at least ``FINAL_SECONDS`` and growing with the
    formulas read. The time left must cover the analysis at
    its fastest (``reserve``, no margin) of the formulas of the sheets read
    whole: a sheet
    is not started when it does not, and a sheet being read stops when it no
    longer does. The formulas of the sheet being read are not counted: it
    is read while the sheets before it stay protected, and the analysis then
    covers its formulas as far as time allows, marking the rest not
    analyzed rather than rolling back a sheet that could be read.
    """

    #: Share of the storage left at a task's start that reading may use.
    READ_STORAGE_SHARE = 0.5
    #: The server's bound on a task's time budget.
    MAX_SECONDS = 3600
    #: Margin over predicted or measured phase times in the proposed budget
    #: and in the decision to describe regions, which nothing interrupts.
    ESTIMATE_MARGIN = 1.25
    #: Reading reserve: a lower bound of the analysis time of one formula,
    #: the fastest rate measured, with no margin. Reading stops only when
    #: the formulas already read could not be analyzed even at that rate.
    #: A reserve too cautious protects nothing, since the analysis has a
    #: safety net, and leaves the budget unused: at 0.81 ms (1.25 x 0.65)
    #: the energy model stopped reading with 29 to 40 % of its budget left.
    #: Measured on 17 December 2026: 34 to 40 µs for copies of one formula on
    #: generated workbooks of 10,000 to a million formulas.
    READ_RESERVE_FORMULA_SECONDS = 0.035e-3
    #: Time to write the node of a formula that is not analyzed, and the room
    #: it takes in the index, which the formulas read still have to find: 26
    #: to 36 µs and 1,100 to 1,280 bytes were measured. The margin for a slower
    #: machine is in ``FINAL_SECONDS_PER_FORMULA``, kept for the same formulas.
    WRITE_FORMULA_SECONDS = 0.035e-3
    UNWRITTEN_FORMULA_BYTES = 1_200
    #: Cautious analysis time of one formula, for a proposed budget that
    #: could not measure the import's own rate: 1.5 times about 0.16 ms,
    #: measured on a public model of 163,000 formulas and on formulas that
    #: all differ.
    FORMULA_SECONDS = 0.25e-3
    #: Cautious description time of one saved value, for the decision to
    #: describe regions and for proposals: 1.5 times about 3.6 µs, measured
    #: on the public election table (64 s).
    VALUE_SECONDS = 5.5e-6
    #: Kept at the end of a task for links, VBA, counts and publication,
    #: which nothing interrupts: at least this, more for many formulas (see
    #: ``FINAL_SECONDS_PER_FORMULA``). Measured on the corpus: 0.07 to 0.40 s
    #: after the last phase, 1.2 to 2.2 s with the worker's start and exit.
    FINAL_SECONDS = 5.0
    #: The end of an import grows with its formulas: the indexes of their
    #: nodes, links, the region decision, counts and the copy to the disk take
    #: 12 to 14 µs a formula on generated workbooks, 26 on a public model whose
    #: formulas read many ranges. The final margin keeps this when it exceeds
    #: ``FINAL_SECONDS``. At 30 µs, 700,000 copies were refused in 50 seconds
    #: and took 32; at 15, half a core overran its time.
    FINAL_SECONDS_PER_FORMULA = 20e-6
    #: Fewest formulas analyzed, and saved values described in regions, for
    #: a proposal to use the rate measured on the import itself.
    MIN_MEASURED_FORMULAS = 2_000
    MIN_MEASURED_VALUES = 10_000

    def __init__(
        self,
        *,
        deadline=None,
        max_bytes=None,
        clock=None,
        seconds=None,
        formula_seconds=None,
        reserve_seconds=None,
    ):
        import time

        self.deadline = deadline
        self.max_bytes = max_bytes
        self.clock = clock or time.time
        #: The task's time budget, from which ``deadline`` was set.
        self.seconds = seconds
        self.formula_seconds = (
            self.FORMULA_SECONDS if formula_seconds is None else formula_seconds
        )
        self.reserve_seconds = (
            self.READ_RESERVE_FORMULA_SECONDS
            if reserve_seconds is None
            else reserve_seconds
        )
        self.started = self.stopped = self.analysis_stopped = None
        #: The task's start, from which ``deadline`` counts, when known.
        self.task_started = None
        self.final_seconds_per_formula = self.FINAL_SECONDS_PER_FORMULA
        #: Formulas read so far, set by the reader: the final margin grows
        #: with them.
        self.formulas_seen = 0
        #: Formulas read whose nodes are not written yet. An analysis that
        #: stops still writes them, with their values: the time for it is kept.
        self.unwritten = 0

    def final_margin(self, formulas: float) -> float:
        """Seconds kept at the end of a task that read ``formulas``."""
        return max(self.FINAL_SECONDS, self.final_seconds_per_formula * formulas)

    def final_seconds(self) -> float:
        """The final margin for the formulas read so far."""
        return self.final_margin(self.formulas_seen)

    def _end(self) -> float | None:
        """``deadline``, earlier by the final margin beyond ``FINAL_SECONDS``."""
        if self.deadline is None:
            return None
        return self.deadline - (self.final_seconds() - self.FINAL_SECONDS)

    @classmethod
    def for_task(cls, started_at, seconds, storage_bytes=None):
        budget = cls(
            deadline=started_at + seconds - cls.FINAL_SECONDS,
            max_bytes=None
            if storage_bytes is None
            else int(cls.READ_STORAGE_SHARE * storage_bytes),
            seconds=seconds,
        )
        budget.task_started = started_at
        return budget

    def reserve(self, formulas: int) -> float:
        """Seconds kept after reading for the analysis of ``formulas``: the
        analysis at its fastest, so that only an analysis that cannot fit
        at all stops the reading; the safety net covers a slower one."""
        return self.reserve_seconds * formulas

    def writing(self) -> float:
        """Seconds to write the formulas read, should none be analyzed."""
        return self.WRITE_FORMULA_SECONDS * self.unwritten

    def start_reading(self) -> None:
        self.started = self.clock()

    def proposal(self, timings: dict) -> dict | None:
        """The time budget that imports the whole workbook.

        ``timings`` holds this import's phase times and counts
        (``importTimings``). When reading stopped, its time and the formulas
        and values it found are extrapolated from the share of worksheet XML
        read. Analysis and regions use the rates measured on this import
        when they were measured on enough work (``MIN_MEASURED_FORMULAS``
        formulas analyzed; regions described), else the cautious rates
        above. The budget is the predicted time with the margin, plus the
        final time, and never less than what the reimport's own reading
        check needs to read every sheet (``readingBound``: the time before
        reading, the whole reading and the reserve of every formula, plus
        the final time), rounded up to the minute, at least a minute more than
        the task's; above the server's bound it says so. ``uncertain`` says
        that less than 20 % of the workbook was read, or that a rate not
        measured weighs more than a quarter of the prediction.
        """
        total, read = timings["bytesTotal"], timings["bytesRead"]
        if total <= 0 or read <= 0:
            return None
        stopped = timings["readStopped"]
        if stopped and self.started is not None and self.stopped is not None:
            reading = self.stopped - self.started
        else:
            reading = timings["reading"]
        scale = total / read if stopped else 1.0
        formulas = timings["formulasRead"] * scale
        values = timings["valuesRead"] * scale
        analyzed = timings["formulasAnalyzed"]
        formula_measured = analyzed >= self.MIN_MEASURED_FORMULAS
        formula_rate = (
            timings["dependencies"] / analyzed
            if formula_measured
            else self.formula_seconds
        )
        described = timings["regionValues"]
        value_measured = described >= self.MIN_MEASURED_VALUES
        value_rate = (
            timings["regions"] / described if value_measured else self.VALUE_SECONDS
        )
        phases = {
            "reading": reading * scale,
            "analysis": formula_rate * formulas,
            "regions": value_rate * values,
            "rest": timings["rest"],
        }
        predicted = sum(phases.values())
        final = self.final_margin(formulas)
        needed = self.ESTIMATE_MARGIN * predicted + final
        # The reimport must pass its own reading check for the whole
        # workbook: less the final time, the budget covers the time before
        # reading, the whole reading and the reserve of every formula.
        startup = (
            max(0.0, self.started - self.task_started)
            if self.started is not None and self.task_started is not None
            else 0.0
        )
        kept = max(self.reserve(formulas), self.WRITE_FORMULA_SECONDS * formulas)
        reading_bound = startup + phases["reading"] + kept + final
        seconds = math.ceil(max(needed, reading_bound) / 60) * 60
        if self.seconds:
            seconds = max(seconds, math.ceil(self.seconds) + 60)
        # The smallest share of the work this import measured its rates on.
        processed = read / total if stopped else 1.0
        if formulas and not formula_measured:
            processed = min(processed, analyzed / formulas)
        uncertain = (
            read / total < 0.2
            or (not formula_measured and phases["analysis"] > 0.25 * predicted)
            or (not value_measured and phases["regions"] > 0.25 * predicted)
        )
        return {
            "readSeconds": round(reading, 1),
            "bytesRead": read,
            "bytesTotal": total,
            "budgetSeconds": self.seconds,
            "seconds": min(seconds, self.MAX_SECONDS),
            "beyondMaximum": seconds > self.MAX_SECONDS,
            "phases": {name: round(value, 1) for name, value in phases.items()},
            # What the reimport's reading check needs for the whole workbook.
            "readingBound": round(reading_bound, 1),
            "formulasAnalyzed": analyzed,
            "formulasPredicted": round(formulas),
            "formulaSeconds": formula_rate,
            "formulaRateMeasured": formula_measured,
            "valueSeconds": value_rate,
            "valueRateMeasured": value_measured,
            "processedShare": round(processed, 4),
            "uncertain": uncertain,
        }

    def exhausted(self, index_path, formulas: int = 0) -> str | None:
        """``"time_budget"``, ``"storage_budget"`` or ``None``.

        ``formulas`` are those of the sheets read whole so far: reading stops
        when the time left no longer covers their analysis.
        """
        end = self._end()
        if end is not None:
            now = self.clock()
            if now + max(self.reserve(formulas), self.writing()) >= end:
                if self.stopped is None:
                    self.stopped = now
                return "time_budget"
        if self.max_bytes is not None:
            size = self.UNWRITTEN_FORMULA_BYTES * self.unwritten
            for suffix in ("", "-journal"):
                try:
                    size += os.stat(str(index_path) + suffix).st_size
                except OSError:
                    pass
            if size >= self.max_bytes:
                return "storage_budget"
        return None

    def analysis_exhausted(self) -> bool:
        """Whether the dependency analysis must stop: the deadline is past."""
        end = self._end()
        if end is None:
            return False
        now = self.clock()
        if now + self.writing() < end:
            return False
        if self.analysis_stopped is None:
            self.analysis_stopped = now
        return True

    def regions_fit(self, values: int) -> bool:
        """Whether describing the regions of ``values`` saved values ends,
        as predicted with the margin, before the deadline.

        Unlike the reading reserve, this stays cautious (``VALUE_SECONDS``
        and ``ESTIMATE_MARGIN``): a sheet's description cannot be stopped
        once started, and running past the end of the task publishes
        nothing. On the election table it predicted 124.6 s for the 64 s
        measured, and skipped the regions with 73 s left."""
        end = self._end()
        if end is None:
            return True
        predicted = self.ESTIMATE_MARGIN * self.VALUE_SECONDS * values
        return self.clock() + predicted < end


class _ImportStopError(Exception):
    def __init__(self, reason, position=0):
        super().__init__(reason)
        self.reason = reason
        #: Bytes of the sheet's XML read when the import stopped.
        self.position = position


_NOT_IMPORTED = {
    "time_budget": (
        "Sheet not imported: the import's time budget ran out before it was "
        "read. Its cells are unknown, never blank; reimport with a larger time "
        "budget."
    ),
    "storage_budget": (
        "Sheet not imported: the server's storage quota would be exceeded. Its "
        "cells are unknown, never blank; free storage or raise the quota, then "
        "reimport."
    ),
}


#: Written by the reader in every formula and defined-name node, removed by
#: the dependency analysis from each node it analyses. A node the analysis
#: did not reach keeps it: every reader of the node sees it, and a
#: calculation reaching the node is refused.
NOT_ANALYZED = (
    "Formula not analyzed within the import's time budget: its sources are "
    "unknown, so a calculation reading it is refused. Its saved value, when "
    "the file holds one, is still shown. Reimport with a larger time budget."
)


#: What starts the diagnostic of a formula whose sources cannot be read.
UNPARSED = "Formula tokenization failed"
#: Why a formula cannot use a sheet that the import did not read, or not whole.
SHEET_NOT_IMPORTED = (
    "Source worksheet was not imported within the import's budget; its cells "
    "are unknown, never blank."
)
SHEET_INCOMPLETE = (
    "Source worksheet is incomplete; missing cells cannot be treated as blank."
)


def only_import_incomplete(diagnostics) -> bool:
    """Whether a complete import would remove every one of these diagnostics.

    The evaluator puts the node first, as in ``S!A1: …``.
    """
    causes = (NOT_ANALYZED, SHEET_NOT_IMPORTED, SHEET_INCOMPLETE)
    return bool(diagnostics) and all(d.endswith(causes) for d in diagnostics)


def _without_not_analyzed(diagnostics):
    return [d for d in diagnostics if d != NOT_ANALYZED]


def _not_analyzed(store, metadata, after):
    """Mark the sheets whose formulas the analysis did not reach.

    ``after`` is the last ``seq`` analyzed: every formula or name node past
    it still carries ``NOT_ANALYZED``. Their sheets become ``partial`` for
    the time budget; values and analyzed formulas are all kept.
    """
    counts = dict(
        store.db.execute(
            "SELECT sheet,count(*) FROM nodes WHERE kind IN ('cell','name') "
            "AND seq>? GROUP BY sheet",
            (after,),
        ).fetchall()
    )
    details = {sheet["name"]: sheet for sheet in metadata["sheetDetails"]}
    diagnostics = metadata["diagnostics"]
    for name, count in sorted(counts.items(), key=lambda item: str(item[0])):
        sheet = details.get(name)
        if sheet is not None:
            message = (
                f"{count} formula(s) not analyzed: the import's time budget ran "
                "out during the dependency analysis. Their saved values, when "
                "the file holds them, are still shown; their sources are "
                "unknown and a calculation reading one "
                "is refused. The cells they read do not list them among their "
                "uses."
            )
            if sheet["status"] == "complete":
                sheet["status"] = "partial"
            sheet.setdefault("reason", "time_budget")
            sheet["unanalyzedFormulas"] = count
            sheet["diagnostics"].append(message)
        else:
            scope = "defined names" if name is None else name
            message = (
                f"{count} formula(s) of {scope} not analyzed: the import's time "
                "budget ran out during the dependency analysis."
            )
        diagnostics.append(
            {
                "sheet": name,
                "code": "formulas_not_analyzed",
                "reason": "time_budget",
                "count": count,
                "message": message,
            }
        )


def _not_imported(sheet, reason, diagnostics):
    message = _NOT_IMPORTED[reason]
    sheet.update(status="not_imported", reason=reason, formulas=0, inputs=0)
    sheet["diagnostics"].append(message)
    diagnostics.append(
        {
            "sheet": sheet["name"],
            "code": "not_imported",
            "reason": reason,
            "message": message,
        }
    )


def _ascii_lower(text: str) -> str:
    # SQLite's LIKE folds ASCII letters only. On ASCII text, str.lower does
    # the same, faster than translate.
    return text.lower() if text.isascii() else text.translate(_ASCII_LOWER)


_ASCII_LOWER = {c: c + 32 for c in range(65, 91)}


#: The characters of a cell address past its sheet prefix, lower-cased.
_ADDRESS = frozenset("abcdefghijklmnopqrstuvwxyz0123456789")


def _like_search(query: str):
    """``x LIKE '%query%'`` as SQLite evaluates it, for one Python string."""
    needle = _ascii_lower(query)
    return lambda text: text is not None and needle in _ascii_lower(text)


def _numeric_search_value(text: str) -> bool:
    # search_value GLOB '*[0-9]*' AND NOT GLOB '*[^0-9.eE+-]*'
    return any(c.isdigit() and c.isascii() for c in text) and all(
        c in "0123456789.eE+-" for c in text
    )


def _unknown_array_owner(node, *, persisted=False):
    # Keep the saved scalar/provenance, while refusing any chosen array owner.
    # Persist as an array result so source-cell readers still retain the value.
    node.update(
        kind="array_result" if persisted else "unresolved",
        reference=node["id"],
        dependencies=[],
        arrayOwnershipUnknown=True,
    )
    node.pop("arrayAnchor", None)
    if node.get("provenance") == "saved_input":
        node["provenance"] = "saved_cache"
    if provenance := node.get("sourceValueProvenance"):
        provenance.pop("arrayAnchor", None)
        provenance["role"] = "formula_cache"
    diagnostic = "Overlapping declared arrays have unknown member ownership."
    if diagnostic not in node.setdefault("diagnostics", []):
        node["diagnostics"].append(diagnostic)
    return node


def file_sha256(path: Path) -> str:
    with path.open("rb") as source:
        return hashlib.file_digest(source, "sha256").hexdigest()


def _part(part: str, target: str) -> str:
    return posixpath.normpath(
        target.lstrip("/")
        if target.startswith("/")
        else posixpath.join(posixpath.dirname(part), target)
    )


def _relationships(archive, part):
    name = posixpath.join(
        posixpath.dirname(part), "_rels", posixpath.basename(part) + ".rels"
    )
    if name not in archive.namelist():
        return {}
    return {
        r.get("Id"): (r.get("Type", ""), r.get("Target", ""), r.get("TargetMode"))
        for r in ET.fromstring(archive.read(name))
    }


def _rid(element):
    return next(
        (v for k, v in element.attrib.items() if k.rsplit("}", 1)[-1] == "id"), None
    )


def _stream_elements(archive, member: str, tag: str):
    """Yield complete records and detach them, including empty worksheet rows."""
    with archive.open(member) as source:
        stack = []
        for event, element in ET.iterparse(source, events=("start", "end")):
            if event == "start":
                stack.append(element)
                continue
            local = element.tag.rsplit("}", 1)[-1]
            if local == tag:
                yield element
                if len(stack) > 1:
                    stack[-2].remove(element)
                element.clear()
            elif local == "row":
                if len(stack) > 1:
                    stack[-2].remove(element)
                element.clear()
            stack.pop()


def _number_formats(archive, member: str) -> list[str]:
    """The number format of each cell style, in order.

    Read in passing: the styles of a worked-over file are megabytes of XML, and
    some forty times that once parsed, which nothing else needs.
    """
    custom: dict[int, str] = {}
    styles: list[int] = []
    with archive.open(member) as source:
        stack = []
        for event, element in ET.iterparse(source, events=("start", "end")):
            if event == "start":
                stack.append(element)
                continue
            stack.pop()
            if len(stack) < 2:
                continue
            place = [parent.tag.rsplit("}", 1)[-1] for parent in stack[1:]]
            place.append(element.tag.rsplit("}", 1)[-1])
            if place == ["numFmts", "numFmt"]:
                code = element.get("formatCode", "General")
                custom[int(element.attrib["numFmtId"])] = code
            elif place == ["cellXfs", "xf"]:
                styles.append(int(element.get("numFmtId", "0")))
            stack[-1].remove(element)
    return [
        custom.get(number, BUILTIN_FORMATS.get(number, "General")) for number in styles
    ]


#: SQL: a blank kept because a formula names it; takes where the import ended.
_REFERENCED_BLANK = "kind='input' AND search_value IS NULL AND seq>?"


def _stands_for_cells(column):
    """SQL: a name or a span of sheets, which leads its readers to its cells."""
    return (
        f"({column}>='name:' AND {column}<'name;' "
        f"OR {column}>='sheet-span:' AND {column}<'sheet-span;')"
    )


#: The edges that leave one sheet, directly or through names. The identifier of
#: a cell starts with its sheet, so a sheet is one stretch of the primary key.
_SHEET_READERS = f"""
    WITH RECURSIVE through(id) AS (
        SELECT target FROM edges WHERE source>=:low AND source<:high
            AND {_stands_for_cells("target")}
        UNION SELECT e.target FROM through JOIN edges e ON e.source=through.id
            WHERE {_stands_for_cells("e.target")}),
    reads(target) AS (
        SELECT target FROM edges WHERE source>=:low AND source<:high
            AND NOT (target>=:low AND target<:high)
        UNION ALL
        SELECT e.target FROM through JOIN edges e ON e.source=through.id)
"""
#: ``[`` is in no name of a sheet: those of supplied workbooks hold one.
_FROM_OTHER_SHEETS = (
    "FROM reads JOIN nodes n ON n.id=reads.target WHERE n.kind='cell' "
    "AND n.sheet<>:sheet AND instr(n.sheet,'[')=0"
)


def _sheet_stretch(sheet):
    start = quote_sheet(sheet)
    return {"low": start + "!", "high": start + chr(ord("!") + 1), "sheet": sheet}


class WorkbookIndex(Mapping):
    """A read-through node mapping; iteration streams rows, never a workbook."""

    def __init__(self, path: Path, *, writable=False, check_schema=True, use_grid=True):
        self.path = Path(path)
        uri_path = str(Path(path).resolve())
        if os.name == "nt":
            if not uri_path.startswith("\\\\?\\"):
                uri_path = (
                    "\\\\?\\UNC\\" + uri_path[2:]
                    if uri_path.startswith("\\\\")
                    else "\\\\?\\" + uri_path
                )
            # Path.as_uri interprets \\?\ as a host. Encode the original Windows
            # pathname instead: SQLite needs its extended prefix past MAX_PATH.
            readonly_uri = "file:" + quote(uri_path, safe="/:") + "?mode=ro"
        else:
            readonly_uri = Path(uri_path).as_uri() + "?mode=ro"
        self.db = sqlite3.connect(
            uri_path if writable else readonly_uri,
            uri=not writable,
        )
        try:
            self.db.execute("PRAGMA cache_size=-8192")
            self.db.execute("PRAGMA temp_store=FILE")
        except sqlite3.DatabaseError:
            # Windows replaces no file that a connection still holds.
            self.db.close()
            raise
        if not writable:
            # One read transaction for the reader's lifetime: every statement
            # reads the same snapshot, and the file lock is taken once. In
            # autocommit each SELECT takes and releases it, about 270 µs a
            # lookup on Windows against 8 µs here (critical review F24).
            self.db.execute("BEGIN")
        if not writable and check_schema:
            try:
                found = self.db.execute(
                    "SELECT value FROM metadata WHERE key='schemaVersion'"
                ).fetchone()
            except sqlite3.DatabaseError:
                found = None
            if found is None or found[0] != str(SCHEMA_VERSION):
                self.db.close()
                raise IndexSchemaError(found[0] if found else None)
        self._meta: dict[str, Any] | None = None
        self._writer: GridWriter | None = None
        #: Formulas read and not yet analyzed, during an import.
        self.stage: FormulaStage | None = None
        self._last_seq: int | None = None
        self._grid: GridReader | None = None
        self._layout: tuple[int, list[str]] | None = None
        self._selected_rects: dict[str, list[tuple[int, int, int, int]]] = {}
        #: False keeps every cell a node, as the temporary index of a supplied
        #: external workbook does: its cells are copied as nodes, with their
        #: XML spelling.
        self.use_grid = use_grid

    def __enter__(self):
        return self

    def __exit__(self, *_):
        self.close()

    def close(self):
        if hasattr(self, "_label_index"):
            self._label_index.close()
        self.db.close()

    def _ensure_label_index(self):
        from linexcel.cell_labels import NON_TEXT_CELL, CellLabelIndex

        if not hasattr(self, "_label_index"):
            # Neighbouring cells look for their labels in the same places: a
            # search reads each of them about eight times. Kept short, since a
            # cell may hold 32,767 characters and reads stay close together.
            @lru_cache(maxsize=2048)
            def literal(s, r, c):
                hit = self.db.execute(
                    "SELECT CASE WHEN kind='input' OR formula IS NULL THEN data END "
                    "FROM nodes WHERE sheet=? AND row=? AND col=? "
                    "AND kind IN ('input','cell','array_result') LIMIT 1",
                    (s, r, c),
                ).fetchone()
                if hit is None:
                    raw = self.grid.raw(s, r, c)
                    if raw is None:
                        return None
                    text = self.grid.formats[raw[1]][0] in _TEXT_STORAGE_TYPES
                    return raw[0] if text else NON_TEXT_CELL
                if hit[0] is None:
                    return NON_TEXT_CELL  # A formula: no need to decode it.
                node = _unpack(hit[0])
                if node:
                    if node["kind"] == "array_result":
                        return NON_TEXT_CELL
                    if not node.get("formula") and node.get("sourceDataType") in {
                        "s",
                        "str",
                        "inlineStr",
                    }:
                        return node.get("value")
                    if node.get("formula") or node.get("value") is not None:
                        return NON_TEXT_CELL
                return None

            names = []
            for (blob,) in self.db.execute("SELECT data FROM nodes WHERE kind='name'"):
                node = _unpack(blob)
                names.append(
                    dict(
                        name=node.get("name"),
                        expression=node.get("formula"),
                        scope="sheet" if node.get("sheet") else "workbook",
                        scope_sheet=node.get("sheet"),
                    )
                )
            self._label_index = CellLabelIndex(
                literal,
                tables=(
                    json.loads(r[0])
                    for r in self.db.execute("SELECT data FROM table_definitions")
                ),
                merges=(
                    (
                        (s, (r1, c1, r2, c2))
                        for s, r1, c1, r2, c2 in self.db.execute(
                            "SELECT * FROM merge_definitions"
                        )
                    )
                    if self.db.execute(
                        "SELECT 1 FROM sqlite_master WHERE type='table' "
                        "AND name='merge_definitions'"
                    ).fetchone()
                    else ()
                ),
                names=names,
            )
        return self._label_index

    def cell_labels(self, sheet, row, column):
        return self._ensure_label_index().labels(sheet, row, column)

    @property
    def meta(self) -> dict[str, Any]:
        if self._meta is None:
            row = self.db.execute(
                "SELECT value FROM metadata WHERE key='meta'"
            ).fetchone()
            self._meta = json.loads(row[0]) if row else {}
        return self._meta

    # Grid cells (index schema 5). A literal input cell is either a node or a
    # grid cell, never both; every read below merges the two.

    @property
    def grid(self) -> GridReader:
        if self._grid is None:
            self._grid = GridReader(
                self.db, self._metadata_value("gridEpoch1904") == "1"
            )
        return self._grid

    def _metadata_value(self, key):
        row = self.db.execute(
            "SELECT value FROM metadata WHERE key=?", (key,)
        ).fetchone()
        return row[0] if row else None

    def note(self, key: str) -> str | None:
        """What ``set_note`` wrote beside the index, for whoever keeps it."""
        return self._metadata_value(key)

    def set_note(self, key: str, value: str) -> None:
        self.db.execute("INSERT OR REPLACE INTO metadata VALUES (?,?)", (key, value))
        self.db.commit()

    def _grid_cell(self, key):
        """``(sheet, row, col, raw)`` when ``key`` is a grid cell's id."""
        located = self.grid.locate(key)
        if located is None:
            return None
        raw = self.grid.raw(*located)
        return None if raw is None else (*located, raw)

    def _layout_info(self):
        """``(last seq stored by the import's reader, sheets in reading order)``."""
        if self._layout is None:
            end = self._metadata_value("gridImportEnd")
            order = json.loads(self._metadata_value("gridSheetOrder") or "[]")
            if end is None:
                end = self.db.execute("SELECT max(seq) FROM nodes").fetchone()[0]
            end = int(end or 0)
            known = set(order)
            # The import names every sheet it read a cell of. Reading them all
            # again costs a second for a million nodes: only for a sheet that
            # it did not name.
            if any(
                sheet not in known
                and self.db.execute(
                    f"SELECT 1 FROM nodes WHERE sheet=? AND {_CELL_KINDS} "
                    "AND seq<=? LIMIT 1",
                    (sheet, end),
                ).fetchone()
                for sheet in self._distinct("sheet")
            ):
                for (sheet,) in self.db.execute(
                    f"SELECT DISTINCT sheet FROM nodes WHERE {_CELL_KINDS} "
                    "AND seq<=? AND sheet IS NOT NULL",
                    (end,),
                ).fetchall():
                    if sheet not in known:
                        order.append(sheet)
                        known.add(sheet)
            for sheet in self.grid.sheets:
                if sheet not in known:
                    order.append(sheet)
                    known.add(sheet)
            self._layout = end, order
        return self._layout

    def _distinct(self, column):
        """The values of a column of ``nodes`` that starts an index.

        SQLite reads every row for a DISTINCT; this looks each value up.
        """
        value = None
        while True:
            value = self.db.execute(
                f"SELECT min({column}) FROM nodes"
                + ("" if value is None else f" WHERE {column}>?"),
                () if value is None else (value,),
            ).fetchone()[0]
            if value is None:
                return
            yield value

    def _import_order(
        self, *, data=False, sheet=None, where="", args=(), grid=True, accept=None
    ):
        """Every node and grid cell in import order.

        Yields ``("node", row)``, ``row`` being ``(seq, id, kind, sheet, row,
        col[, data, pattern_id])``, or ``("grid", sheet, row, col, raw)``. The
        order is the import's: what the reader stored before the sheets
        (defined names), each sheet's cells row by row, then the nodes added
        afterwards (ranges, referenced blanks, external and VBA nodes). For
        worksheet XML that lists its cells in row order, as Excel writes it,
        this is the order the nodes were stored in. ``where``/``args`` filter
        node rows in SQL; ``grid`` says whether grid cells can match at all,
        and ``accept(sheet, row, col, raw)`` filters them.
        """
        columns = "seq,id,kind,sheet,row,col" + (",data,pattern_id" if data else "")
        end, order = self._layout_info()
        by_sheet, sheet_args = ("AND sheet IS ? ", (sheet,)) if sheet else ("", ())
        extra = f"AND ({where}) " if where else ""
        others = [kind for kind in self._distinct("kind") if kind not in _CELL_KIND_SET]
        marks = ",".join("?" * len(others))
        for row in self.db.execute(
            f"SELECT {columns} FROM nodes WHERE kind IN ({marks}) AND seq<=? "
            f"{by_sheet}{extra}ORDER BY seq",
            (*others, end, *sheet_args, *args),
        ):
            yield "node", row
        for name in order:
            if sheet and name != sheet:
                continue
            nodes = (
                (row[4] or 0, row[5] or 0, 0, row)
                for row in self.db.execute(
                    f"SELECT {columns} FROM nodes WHERE sheet=? AND seq<=? "
                    f"AND {_CELL_KINDS} {extra}ORDER BY row,col,seq",
                    (name, end, *args),
                )
            )
            if not grid or name not in self.grid.sheets:
                for *_, row in nodes:
                    yield "node", row
                continue
            cells = (
                (r, c, 1, (name, r, c, raw))
                for r, c, *raw in self.grid.scan(name)
                if accept is None or accept(name, r, c, raw)
            )
            for *_, source, item in heapq.merge(nodes, cells, key=_merge_key):
                if source:
                    yield "grid", *item
                else:
                    yield "node", item
        for row in self.db.execute(
            f"SELECT {columns} FROM nodes WHERE seq>? {by_sheet}{extra}ORDER BY seq",
            (end, *sheet_args, *args),
        ):
            yield "node", row

    def _sheet_merge(self, sheet, bounds, node_sql, node_args, *, accept=None):
        """One sheet's node rows and grid cells, by row and column.

        ``node_sql`` selects ``row, col`` first and orders by them. Yields
        ``(row, col, node_row, None)`` or ``(row, col, None, raw)``.
        """
        nodes = (
            (r[0] or 0, r[1] or 0, 0, r, None)
            for r in self.db.execute(node_sql, node_args)
        )
        if sheet not in self.grid.sheets:
            for row, col, _, record, _ in nodes:
                yield row, col, record, None
            return
        cells = (
            (r, c, 1, None, raw)
            for r, c, *raw in self.grid.scan(sheet, bounds)
            if accept is None or accept(r, c)
        )
        for row, col, _, record, raw in heapq.merge(nodes, cells, key=_merge_key):
            yield row, col, record, raw

    def _grid_node(self, sheet, row, col, raw):
        return self.grid.node(sheet, row, col, *raw)

    def __len__(self):
        return (
            self.db.execute("SELECT count(*) FROM nodes").fetchone()[0]
            + self.grid.total
        )

    def __iter__(self):
        for source, *item in self._import_order():
            yield item[0][1] if source == "node" else cell_id(*item[:3])

    def __contains__(self, key):
        return (
            self.has_node(key)
            or (self.stage is not None and self.stage.get(key) is not None)
            or self._grid_cell(key) is not None
        )

    def __getitem__(self, key):
        if self.stage is not None and key in self.stage.unsent:
            self.stage.flush()
        row = self.db.execute(
            "SELECT data,pattern_id FROM nodes WHERE id=?", (key,)
        ).fetchone()
        if row is not None:
            return self._decode(row)
        if self.stage is not None and (node := self.stage.get(key)) is not None:
            return self._finish(node, None)
        found = self._grid_cell(key)
        if found is None:
            raise KeyError(key)
        return self._finish(self._grid_node(*found), None)

    def array_anchors(self, sheet, bounds, *, limit):
        """Bounded array-group provenance, without enumerating output cells."""
        if not self.db.execute(
            "SELECT 1 FROM sqlite_master WHERE name='array_definitions'"
        ).fetchone():
            return []
        r1, c1, r2, c2 = bounds
        return [
            f"{quote_sheet(sheet)}!{anchor}"
            for (anchor,) in self.db.execute(
                "SELECT anchor FROM array_definitions WHERE sheet=? "
                "AND r1<=? AND r2>=? AND c1<=? AND c2>=? ORDER BY anchor LIMIT ?",
                (sheet, r2, r1, c2, c1, limit),
            )
        ]

    def implicit_array_member(self, key):
        if not isinstance(key, str):
            return None
        rect = parse_ref(key)
        if not rect or not rect.sheet or rect.ncells != 1 or rect.to_a1() != key:
            return None
        anchors = self.array_anchors(
            rect.sheet, (rect.r1, rect.c1, rect.r2, rect.c2), limit=2
        )
        if not anchors or (len(anchors) == 1 and key in anchors):
            return None
        node = {
            "id": key,
            "kind": "array_result",
            "sheet": rect.sheet,
            "cell": a1(rect.r1, rect.c1),
            "row": rect.r1,
            "column": rect.c1,
            "formula": None,
            "value": None,
            "cache_status": "blank",
            "provenance": "saved_blank",
            "dependencies": anchors,
            "diagnostics": [],
        }
        if len(anchors) == 1:
            node["arrayAnchor"] = anchors[0]
        else:
            _unknown_array_owner(node)
        return node

    def resolve_array_ownership(self, node):
        if node.get("arrayOwnershipUnknown"):
            return _unknown_array_owner(node)
        blank = node.get("kind") == "input" and node.get("provenance") == "saved_blank"
        if blank or node.get("kind") == "array_result" or node.get("arrayBounds"):
            member = self.implicit_array_member(node["id"])
            if member and member.get("arrayOwnershipUnknown"):
                return _unknown_array_owner(node)
            if blank and member:
                node.update(member)
        return node

    def _decode(self, row, *, context=False):
        return self._finish(_unpack(row[0]), row[1], context=context)

    def _finish(self, node, pattern_id, *, context=False):
        node = self.resolve_array_ownership(node)
        node["label"] = (
            node.get("name") or node.get("cell") or node.get("reference") or node["id"]
        )
        node["cachedValue"] = node.get("cached_value")
        node["valueSource"] = node.get("provenance", "unknown")
        if pattern_id:
            node["patternId"] = pattern_id
            count = self.db.execute(
                "SELECT member_count FROM patterns WHERE id=?", (pattern_id,)
            ).fetchone()
            if count:
                node["patternMemberCount"] = count[0]
        if context and node.get("cell") and not node.get("external"):
            node["cellLabels"] = self.cell_labels(
                node["sheet"], node["row"], node["column"]
            )
            nearby = [
                dict(
                    cell=label["cell"],
                    text=label["text"],
                    position="left" if label["method"] == "left_text" else "above",
                    truncated=label["truncated"],
                )
                for label in node["cellLabels"]
                if label["method"] in {"left_text", "above_text"}
            ]
            node.setdefault("context", {})["nearbyLabels"] = nearby
        if context and node.get("formula"):
            try:
                tokens = formula_tokens(node["formula"])
                if len(tokens) <= 512:
                    node["formulaTokens"] = [
                        {"value": t.value, "type": t.type, "subtype": t.subtype}
                        for t in tokens
                    ]
            except Exception:
                pass  # The import diagnostics already describe the failure.
        return node

    def values(self, *, context=False):
        """Every node in import order; ``context`` adds labels and tokens."""
        for source, *item in self._import_order(data=True):
            if source == "node":
                yield self._decode(item[0][6:], context=context)
            else:
                yield self._finish(self._grid_node(*item), None, context=context)

    def items(self):
        for node in self.values():
            yield node["id"], node

    # Import -------------------------------------------------------------

    def begin_grid(self, *, epoch1904):
        """Keep the literal cells the reader stores next in per-sheet grids."""
        if not self.use_grid:
            return
        self._writer = GridWriter(self.db, epoch1904=epoch1904, demote=self._store)
        self.db.execute(
            "INSERT OR REPLACE INTO metadata VALUES ('gridEpoch1904',?)",
            ("1" if epoch1904 else "0",),
        )

    def note_array(self, sheet, r1, c1, r2, c2):
        """A declared array or data table, whose cells are never grid cells."""
        if self._writer is not None:
            self._writer.note_array(sheet, r1, c1, r2, c2)

    def discard_grid_sheet(self, sheet):
        """Forget the grid cells of a sheet the import did not finish."""
        if self._writer is not None:
            self._writer.discard(sheet)

    @property
    def grid_writer(self) -> GridWriter:
        assert self._writer is not None
        return self._writer

    def begin_stage(self, cells):
        """Keep plain formulas aside until their sources are known."""
        if self._writer is not None:
            self.stage = FormulaStage(self, cells)

    def finish_stage(self):
        stage, self.stage = self.stage, None
        if stage is not None:
            stage.close()

    def has_node(self, node_id) -> bool:
        """Whether a node of its own has this id; a grid cell has none."""
        return (
            self.db.execute("SELECT 1 FROM nodes WHERE id=?", (node_id,)).fetchone()
            is not None
        )

    def add_formulas(self, rows) -> None:
        """Write the nodes of staged formulas, under the numbers they took."""
        self.db.executemany(
            "INSERT INTO nodes(seq,id,kind,sheet,row,col,data,pattern_id,formula,"
            "search_value) VALUES (?,?,?,?,?,?,?,?,?,?)",
            rows,
        )

    @property
    def unwritten(self) -> int:
        """The formulas read whose nodes are still to write."""
        return self.stage.waiting if self.stage is not None else 0

    # Nodes are numbered in reading order, staged formulas included: their
    # numbers are taken before their nodes are written.

    @property
    def last_seq(self) -> int:
        if self._last_seq is None:
            self._last_seq = self.db.execute(
                "SELECT coalesce(max(seq),0) FROM nodes"
            ).fetchone()[0]
        return self._last_seq

    def take_seq(self) -> int:
        self._last_seq = self.last_seq + 1
        return self._last_seq

    def discard_after(self, seq):
        """Forget every node and formula numbered after ``seq``."""
        if self.stage is not None:
            self.stage.discard(seq)
        self.db.execute("DELETE FROM nodes WHERE seq>?", (seq,))
        self._last_seq = seq

    def finish_grid(self):
        """Write the grids and record where the reader's nodes end."""
        writer, self._writer = self._writer, None
        if writer is None:
            return
        writer.close()
        self.db.executemany(
            "INSERT OR REPLACE INTO metadata VALUES (?,?)",
            [
                ("gridImportEnd", str(self.last_seq)),
                ("gridSheetOrder", json.dumps(writer.order)),
            ],
        )
        self._grid = None
        self._layout = None

    def put(self, node, *, only_if_absent=False):
        writer = self._writer
        if writer is not None:
            if not only_if_absent and writer.offer(node):
                return
            if (
                self.stage is not None
                and node.get("kind") in _CELL_KIND_SET
                and type(node.get("row")) is int
                and type(node.get("column")) is int
            ):
                self.stage.release(node)
        elif (
            node.get("kind") in {"input", "array_result"}
            and node.get("sheet") in self.grid.sheets
            and type(node.get("row")) is int
            and type(node.get("column")) is int
        ):
            sheet, row, col = node["sheet"], node["row"], node["column"]
            raw = self.grid.raw(sheet, row, col)
            if raw is not None:
                if only_if_absent:
                    return
                self._demote_grid_cell(sheet, row, col, raw)
        self._store(node, only_if_absent=only_if_absent)

    def _demote_grid_cell(self, sheet, row, col, raw):
        """Turn a grid cell into a node, before a later writer replaces it."""
        node = self._grid_node(sheet, row, col, raw)
        info = self.grid.sheets[sheet]
        if col > GRID_COLUMNS:
            self.db.execute(
                "DELETE FROM grid_wide WHERE sheet_no=? AND row=? AND col=?",
                (info.no, row, col),
            )
        else:
            self.db.execute(
                f'UPDATE "{info.table}" SET c{col}=NULL WHERE row=?', (row,)
            )
        self.db.execute("UPDATE grid_sheets SET cells=cells-1 WHERE no=?", (info.no,))
        info.cells -= 1
        self._store(node)

    def _store(self, node, *, only_if_absent=False):
        sql = "INSERT OR IGNORE" if only_if_absent else "INSERT"
        suffix = (
            ""
            if only_if_absent
            else (
                " ON CONFLICT(id) DO UPDATE SET "
                "data=excluded.data,pattern_id=excluded.pattern_id,kind=excluded.kind"
            )
        )
        seq = self.last_seq + 1
        known = self.has_node(node["id"])
        self.db.execute(
            sql
            + (
                " INTO nodes(seq,id,kind,sheet,row,col,data,pattern_id,formula,"
                "search_value) VALUES (?,?,?,?,?,?,?,?,?,?)"
            )
            + suffix,
            (
                seq,
                node["id"],
                node["kind"],
                node.get("sheet"),
                node.get("row"),
                node.get("column"),
                _pack(node),
                node.get("patternId"),
                node.get("formula"),
                str(node["value"]) if node.get("value") is not None else None,
            ),
        )
        if not known:  # Else it was ignored, or an update.
            self._last_seq = seq

    def range_members(self, sheet, bounds, *, kind=None):
        r1, c1, r2, c2 = bounds
        if kind in {None, "input"}:
            clause = "kind='input'" if kind else _CELL_KINDS
            for row, col, record, _ in self._sheet_merge(
                sheet,
                (r1, c1, r2, c2),
                "SELECT row,col,id FROM nodes WHERE sheet=? AND row BETWEEN ? AND ? "
                f"AND col BETWEEN ? AND ? AND {clause} ORDER BY row,col",
                (sheet, r1, r2, c1, c2),
            ):
                yield record[2] if record else cell_id(sheet, row, col)
            return
        clause = (
            "kind IN ('cell','array_result')"
            if kind == "calculated"
            else "kind=?"
            if kind
            else "kind IN ('cell','input','array_result')"
        )
        arguments = (sheet, r1, r2, c1, c2) + (
            (kind,) if kind and kind != "calculated" else ()
        )
        for row in self.db.execute(
            "SELECT id FROM nodes WHERE sheet=? AND row BETWEEN ? AND ? "
            f"AND col BETWEEN ? AND ? AND {clause} ORDER BY row,col",
            arguments,
        ):
            yield row[0]

    # Reads for other modules. Callers outside this module never query the
    # ``nodes`` table themselves, so how cells are stored can change here alone.

    def cell_ids(self):
        """Every cell (formula, literal, array member) id, in import order."""
        for source, *item in self._import_order(where=_CELL_KINDS):
            yield item[0][1] if source == "node" else cell_id(*item[:3])

    def sheet_cell_ids(self, sheet):
        """The cell ids of one sheet, row by row."""
        for row, col, record, _ in self._sheet_merge(
            sheet,
            None,
            f"SELECT row,col,id FROM nodes WHERE sheet=? AND {_CELL_KINDS} "
            "ORDER BY row,col",
            (sheet,),
        ):
            yield record[2] if record else cell_id(sheet, row, col)

    def node_id_at(self, sheet, row, col):
        """The id of a node stored at one position, or ``None``."""
        hit = self.db.execute(
            "SELECT id FROM nodes WHERE sheet=? AND row=? AND col=?",
            (sheet, row, col),
        ).fetchone()
        if hit:
            return hit[0]
        if self.grid.raw(sheet, row, col) is not None:
            return cell_id(sheet, row, col)
        return None

    def count_cells(self, sheet, bounds):
        """How many cells are stored in a rectangle ``(r1, c1, r2, c2)``."""
        r1, c1, r2, c2 = bounds
        return self.db.execute(
            f"SELECT count(*) FROM nodes WHERE sheet=? AND row BETWEEN ? AND ? "
            f"AND col BETWEEN ? AND ? AND {_CELL_KINDS}",
            (sheet, r1, r2, c1, c2),
        ).fetchone()[0] + self.grid.count(sheet, (r1, c1, r2, c2))

    def count_file_cells(self, sheet, bounds):
        """``count_cells`` without the blanks that only a formula names.

        Those are added once the sheets are read; a cell the reader moved out
        of a grid is later too, but holds a value.
        """
        r1, c1, r2, c2 = bounds
        return (
            self.count_cells(sheet, bounds)
            - self.db.execute(
                "SELECT count(*) FROM nodes WHERE sheet=? AND row BETWEEN ? AND ? "
                f"AND col BETWEEN ? AND ? AND {_REFERENCED_BLANK}",
                (sheet, r1, r2, c1, c2, self._layout_info()[0]),
            ).fetchone()[0]
        )

    def file_members(self, sheet, bounds):
        """The cells ``count_file_cells`` counts, row by row."""
        r1, c1, r2, c2 = bounds
        for row, col, record, _ in self._sheet_merge(
            sheet,
            bounds,
            "SELECT row,col,id FROM nodes WHERE sheet=? AND row BETWEEN ? AND ? "
            f"AND col BETWEEN ? AND ? AND {_CELL_KINDS} AND NOT ({_REFERENCED_BLANK}) "
            "ORDER BY row,col",
            (sheet, r1, r2, c1, c2, self._layout_info()[0]),
        ):
            yield record[2] if record else cell_id(sheet, row, col)

    def sheet_cells_after(self, sheet, after, limit):
        """``(position, id, row, col, decode)`` of one sheet's cells.

        In import order, from just after the opaque ``position`` a previous
        record gave (0 to start), at most ``limit`` records. ``decode()``
        returns the stored node.
        """
        end, _ = self._layout_info()
        produced = 0
        if after < _LATE:
            top, left = divmod(after, _COLUMN_SPAN)
            for row, col, record, raw in self._sheet_merge(
                sheet,
                (max(top, 1), 1, 1 << 31, 1 << 31),
                "SELECT row,col,id,data FROM nodes WHERE sheet IS ? AND seq<=? "
                f"AND {_CELL_KINDS} AND (row>? OR (row=? AND col>?)) "
                "ORDER BY row,col,seq",
                (sheet, end, top, top, left),
                accept=lambda r, c: (r, c) > (top, left),
            ):
                if produced >= limit:
                    return
                produced += 1
                position = row * _COLUMN_SPAN + col
                if record:
                    yield position, record[2], row, col, partial(_unpack, record[3])
                else:
                    yield (
                        position,
                        cell_id(sheet, row, col),
                        row,
                        col,
                        partial(self._grid_node, sheet, row, col, raw),
                    )
            after = _LATE
        for seq, node_id, row, col, data in self.db.execute(
            "SELECT seq,id,row,col,data FROM nodes NOT INDEXED "
            f"WHERE sheet IS ? AND seq>? AND {_CELL_KINDS} ORDER BY seq LIMIT ?",
            (sheet, max(end, after - _LATE), limit - produced),
        ):
            yield _LATE + seq, node_id, row, col, partial(_unpack, data)

    def row_nodes(self, sheet, row, columns):
        """``{column: node}`` for the nodes stored in some columns of a row."""
        found = {
            col: _unpack(data)
            for col, data in self.db.execute(
                "SELECT col,data FROM nodes WHERE sheet IS ? AND row=? "
                "AND col IN (" + ",".join("?" for _ in columns) + ")",
                (sheet, row, *columns),
            )
        }
        if sheet in self.grid.sheets:
            for col in columns:
                if col not in found:
                    node = self.grid.get(sheet, row, col)
                    if node is not None:
                        found[col] = node
        return found

    def numeric_value_ids(self, ranges, limit):
        """Ids of cells whose saved value is a number in one of ``ranges``.

        ``ranges`` are ``(low, high)`` pairs. Only values spelled with digits
        and number punctuation count: a text such as "12 rue" casts to 12 and
        must not be read as a number. Import order, at most ``limit`` ids.
        """
        clause = " OR ".join(
            "CAST(search_value AS REAL) BETWEEN ? AND ?" for _ in ranges
        )
        formats = self.grid.formats

        def accept(_sheet, _row, _col, raw):
            # The text form a node's search_value would hold, filtered as the
            # SQL above filters it: str(value), never a date's ISO text.
            value, fmt, _ = raw
            kind, _, date_kind, _ = formats[fmt]
            if kind == "b" or date_kind:
                return False
            if kind == "n":
                number = float(value)
            elif _numeric_search_value(value):
                number = sqlite_real(value)
            else:
                return False
            return any(low <= number <= high for low, high in ranges)

        ids = []
        if limit <= 0:
            return ids
        for source, *item in self._import_order(
            where=f"{_CELL_KINDS} AND search_value GLOB '*[0-9]*' "
            "AND search_value NOT GLOB '*[^0-9.eE+-]*' "
            f"AND ({clause})",
            args=[bound for pair in ranges for bound in pair],
            accept=accept,
        ):
            ids.append(item[0][1] if source == "node" else cell_id(*item[:3]))
            if len(ids) >= limit:
                break
        return ids

    def nodes_by_sheet_and_pattern(self):
        """``(position, id, kind, sheet, pattern)`` of every node.

        Grouped by sheet, then by formula pattern (``''`` for none, and for
        a node without a sheet), in import order inside each group. A
        position is a unique integer; a grid cell's is negative.
        """
        sheets = {
            sheet for (sheet,) in self.db.execute("SELECT DISTINCT sheet FROM nodes")
        }
        for name in sorted(sheets | set(self.grid.sheets), key=lambda n: n or ""):
            yield from self._unpatterned(name)
            yield from self.db.execute(
                "SELECT seq,id,kind,coalesce(sheet,''),pattern_id FROM nodes "
                "WHERE sheet IS ? AND pattern_id IS NOT NULL ORDER BY pattern_id,seq",
                (name,),
            )

    def _unpatterned(self, sheet):
        """Nodes of one sheet without a formula pattern, and its grid cells."""
        info = self.grid.sheets.get(sheet)
        if info is None:
            yield from self.db.execute(
                "SELECT seq,id,kind,coalesce(sheet,''),'' FROM nodes "
                "WHERE sheet IS ? AND pattern_id IS NULL ORDER BY seq",
                (sheet,),
            )
            return
        end, _ = self._layout_info()
        yield from self.db.execute(
            "SELECT seq,id,kind,sheet,'' FROM nodes WHERE sheet=? AND seq<=? "
            f"AND pattern_id IS NULL AND NOT {_CELL_KINDS} ORDER BY seq",
            (sheet, end),
        )
        for row, col, record, _ in self._sheet_merge(
            sheet,
            None,
            "SELECT row,col,seq,id,kind FROM nodes WHERE sheet=? AND seq<=? "
            f"AND pattern_id IS NULL AND {_CELL_KINDS} ORDER BY row,col,seq",
            (sheet, end),
        ):
            if record:
                yield record[2], record[3], record[4], sheet, ""
            else:
                position = -((info.no << 34) | (row << 14) | col)
                yield position, cell_id(sheet, row, col), "input", sheet, ""
        yield from self.db.execute(
            "SELECT seq,id,kind,sheet,'' FROM nodes WHERE sheet=? AND seq>? "
            "AND pattern_id IS NULL ORDER BY seq",
            (sheet, end),
        )

    # A derived database that attaches this index under ``schema`` aggregates
    # it in SQLite, without moving millions of rows through Python; these
    # return the SQL that reads the index's own tables for such a query.

    def attached_pattern_sizes_sql(self, schema):
        """SQL of ``(sheet, pattern_id, size)``, ``''`` for none, per group."""
        return (
            "SELECT sheet,pattern_id,sum(size) size FROM ("
            "SELECT coalesce(sheet,'') sheet,coalesce(pattern_id,'') pattern_id,"
            f"count(*) size FROM {schema}.nodes "
            "GROUP BY coalesce(sheet,''),coalesce(pattern_id,'') "
            f"UNION ALL SELECT name,'',cells FROM {schema}.grid_sheets "
            "WHERE cells>0) GROUP BY sheet,pattern_id"
        )

    def attached_edges_sql(self, schema):
        """SQL of ``(source, target)`` for every edge a lineage view keeps.

        Edges to an array member whose owner was chosen among overlapping
        declared arrays by an older import are left out
        (``_array_edge_filter``).
        """
        return (
            f"SELECT e.source source,e.target target FROM {schema}.edges e "
            f"JOIN {schema}.nodes t ON t.id=e.target "
            f"WHERE {_array_edge_filter(self, schema=schema)}"
        )

    def formula_cells(self, *, sheet=None, limit):
        """``(id, sheet, row, column, saved value, cells of its pattern)``.

        Formulas are always nodes, never grid cells. Those of one sheet come row
        by row, all of them in index order; the saved value is text, or None.
        """
        where, args = (" AND n.sheet=?", (sheet,)) if sheet is not None else ("", ())
        return self.db.execute(
            "SELECT n.id,n.sheet,n.row,n.col,n.search_value,coalesce(p.member_count,1) "
            "FROM nodes n LEFT JOIN patterns p ON p.id=n.pattern_id "
            "WHERE n.kind IN ('cell','array_result')"
            + where
            + (" ORDER BY n.row,n.col" if where else "")
            + " LIMIT ?",
            (*args, limit),
        )

    def formulas_with_unresolved_source(self, limit):
        """Ids of the formulas that read a reference the import left unresolved."""
        return {
            row[0]
            for row in self.db.execute(
                "SELECT DISTINCT t.id FROM nodes s JOIN edges e ON e.source=s.id "
                "JOIN nodes t ON t.id=e.target AND t.kind IN ('cell','array_result') "
                "WHERE s.kind='unresolved' LIMIT ?",
                (limit,),
            )
        }

    def bracketed_formula_nodes(self):
        """``(id, node)`` of nodes whose formula holds a ``[``, in table order.

        External references (``[1]Sheet!A1``) are among them; structured
        references are too, so a caller still checks each formula.
        """
        for node_id, data in self.db.execute(
            "SELECT id,data FROM nodes WHERE formula IS NOT NULL "
            "AND instr(formula,'[')>0"
        ):
            yield node_id, _unpack(data)

    def kept_cells(self, place, bounds):
        """The values this file keeps of a place in a workbook not supplied."""
        r1, c1, r2, c2 = bounds
        for row, column, kind, value in self.db.execute(
            "SELECT row,col,type,value FROM link_cells WHERE place=? "
            "AND row BETWEEN ? AND ? AND col BETWEEN ? AND ?",
            (place, r1, r2, c1, c2),
        ):
            yield {
                "row": row,
                "column": column,
                "cached_comparison_value": bool(value) if kind == "b" else value,
                "sourceDataType": kind,
            }

    def stored_inputs(self):
        """The literal cells kept as nodes: those with more to say than a value."""
        for (data,) in self.db.execute("SELECT data FROM nodes WHERE kind='input'"):
            yield _unpack(data)

    def range_nodes(self):
        """``(id, node)`` of every range node, in table order."""
        for node_id, data in self.db.execute(
            "SELECT id,data FROM nodes WHERE kind='range'"
        ):
            yield node_id, _unpack(data)

    def workbook_readers(self):
        """``(filename, path, formulas, unresolved, first)`` of each linked book.

        ``unresolved`` counts the formulas with any source there that no
        supplied file gives.
        """
        for *found, _ in self.db.execute(
            "SELECT json_extract(f.data,'$.filename') name,"
            "json_extract(f.data,'$.relationshipPath'),count(DISTINCT n.id),"
            "count(DISTINCT CASE WHEN coalesce(json_extract(f.data,"
            "'$.placeholder'),'') NOT LIKE 'external:%' THEN n.id END),"
            "n.id,min(n.seq) "
            "FROM external_facts f JOIN nodes n ON n.id=f.node GROUP BY name"
        ):
            yield found

    def formulas_reading_workbook(self, filename, after, limit):
        """``(position, id, formula)`` past a position, in import order."""
        return self.db.execute(
            "SELECT DISTINCT n.seq,n.id,n.formula FROM external_facts f "
            "JOIN nodes n ON n.id=f.node WHERE json_extract(f.data,'$.filename')=? "
            "AND n.seq>? ORDER BY n.seq LIMIT ?",
            (filename, after, limit),
        ).fetchall()

    def sheets_reading(self, sheet):
        """``(sheet, formulas, first)`` of the others whose formulas read it."""
        for *found, _ in self.db.execute(
            f"{_SHEET_READERS} SELECT n.sheet,count(DISTINCT n.id),n.id,min(n.seq) "
            f"{_FROM_OTHER_SHEETS} GROUP BY n.sheet",
            _sheet_stretch(sheet),
        ):
            yield found

    def formulas_reading_sheet(self, sheet, after, limit):
        """``(position, id, formula, sources)`` of other sheets' formulas.

        Past a position, in import order. A source is a cell or a range of this
        sheet, or a name that leads to one.
        """
        stretch = _sheet_stretch(sheet)
        through = {
            node
            for (node,) in self.db.execute(
                f"{_SHEET_READERS} SELECT id FROM through", stretch
            )
        }
        for position, node, formula in self.db.execute(
            f"{_SHEET_READERS} SELECT DISTINCT n.seq,n.id,n.formula "
            f"{_FROM_OTHER_SHEETS} AND n.seq>:after ORDER BY n.seq LIMIT :limit",
            {**stretch, "after": after, "limit": limit},
        ).fetchall():
            sources = [
                source
                for (source,) in self.db.execute(
                    "SELECT source FROM edges WHERE target=? ORDER BY source", (node,)
                )
                if source in through or stretch["low"] <= source < stretch["high"]
            ]
            yield position, node, formula, sources

    def sheet_cells(self, sheet):
        """The stored nodes of one sheet's cells, row by row, as stored.

        Unlike ``self[id]`` the nodes are not resolved for array ownership.
        """
        for row, col, record, raw in self._sheet_merge(
            sheet,
            None,
            f"SELECT row,col,data FROM nodes WHERE sheet=? AND {_CELL_KINDS} "
            "ORDER BY row,col",
            (sheet,),
        ):
            yield (
                _unpack(record[2]) if record else self._grid_node(sheet, row, col, raw)
            )

    def cell_records(self, sheet, *, exclude=(), limit):
        """``(row, col, decode)`` of one sheet's cells, row by row.

        Cells inside any ``exclude`` rectangle ``(r1, c1, r2, c2)`` are left
        out; at most ``limit`` records. ``decode()`` returns the stored node.
        """
        clauses, args = ["sheet=?", "row IS NOT NULL", "col IS NOT NULL"], [sheet]
        for r1, c1, r2, c2 in exclude:
            clauses.append("NOT (row BETWEEN ? AND ? AND col BETWEEN ? AND ?)")
            args.extend((r1, r2, c1, c2))
        produced = 0
        for row, col, record, raw in self._sheet_merge(
            sheet,
            None,
            "SELECT row,col,data FROM nodes WHERE "
            + " AND ".join(clauses)
            + f" AND {_CELL_KINDS} ORDER BY row,col LIMIT ?",
            (*args, limit),
            accept=lambda r, c: (
                not any(r1 <= r <= r2 and c1 <= c <= c2 for r1, c1, r2, c2 in exclude)
            ),
        ):
            if produced >= limit:
                return
            produced += 1
            if record:
                yield row, col, partial(_unpack, record[2])
            else:
                yield row, col, partial(self._grid_node, sheet, row, col, raw)

    def window_records(self, sheet, bounds, max_record_bytes):
        """The stored records of a rectangle's cells, for a bounded reader.

        Yields each record as stored (zlib-compressed JSON, see ``_pack``) so
        the caller can bound its inflation before decoding it, which protects
        against a hostile file. A record over ``max_record_bytes`` is yielded
        as ``None`` without being read.
        """
        r1, c1, r2, c2 = bounds
        for row, col, record, raw in self._sheet_merge(
            sheet,
            (r1, c1, r2, c2),
            "SELECT row,col,CASE WHEN length(data)<=? THEN data END "
            "FROM nodes WHERE sheet=? AND row BETWEEN ? AND ? "
            f"AND col BETWEEN ? AND ? AND {_CELL_KINDS} ORDER BY row,col",
            (max_record_bytes, sheet, r1, r2, c1, c2),
        ):
            if record:
                yield record[2]
            else:
                # Packed like a stored record, for the same bounded decoder.
                packed = _pack(self._grid_node(sheet, row, col, raw))
                yield packed if len(packed) <= max_record_bytes else None

    def node_inventory(self):
        """``(sheet, kind, count)`` for every sheet (``None`` for names)."""
        counts = {
            (sheet, kind): count
            for sheet, kind, count in self.db.execute(
                "SELECT sheet,kind,count(*) FROM nodes GROUP BY sheet,kind"
            )
        }
        for name, info in self.grid.sheets.items():
            if info.cells:
                counts[name, "input"] = counts.get((name, "input"), 0) + info.cells
        return sorted(
            ((sheet, kind, count) for (sheet, kind), count in counts.items()),
            key=lambda item: (item[0] is not None, item[0] or "", item[1]),
        )

    def name_records(self):
        """``(id, sheet, node)`` of every defined name, in import order."""
        for node_id, sheet, data in self.db.execute(
            "SELECT id,sheet,data FROM nodes WHERE kind='name' ORDER BY seq"
        ):
            yield node_id, sheet, _unpack(data)

    def sheet_records(self, sheet):
        """``(id, kind, row, col, decode)`` of one sheet's nodes, row by row.

        Names excluded. ``decode()`` returns the stored node; a caller that
        skips a record never pays for decoding it.
        """
        for row, col, record, raw in self._sheet_merge(
            sheet,
            None,
            "SELECT row,col,id,kind,data FROM nodes WHERE sheet IS ? "
            "AND kind!='name' ORDER BY row,col,seq",
            (sheet,),
        ):
            if record:
                yield (
                    record[2],
                    record[3],
                    record[0],
                    record[1],
                    partial(_unpack, record[4]),
                )
            else:
                yield (
                    cell_id(sheet, row, col),
                    "input",
                    row,
                    col,
                    partial(self._grid_node, sheet, row, col, raw),
                )

    # Findings (``file_risks``) read formulas by group and inputs by reader.

    def last_row(self, sheet):
        """The last row of a sheet that holds a cell, 0 when it is empty."""
        last = self.db.execute(
            f"SELECT row FROM nodes WHERE sheet=? AND {_CELL_KINDS} "
            "ORDER BY row DESC LIMIT 1",
            (sheet,),
        ).fetchone()
        info = self.grid.sheets.get(sheet)
        rows = [last[0] or 0] if last else [0]
        if info is not None and info.cells:
            rows += self.db.execute(
                f'SELECT coalesce(max(row),0) FROM "{info.table}"'
            ).fetchone()
        return max(rows)

    def first_formulas(self, sheet, top, bottom, words=None):
        """``(row, column, node)`` of the first cell of each copied formula.

        ``words`` keeps the formulas that hold one of them, in upper case.
        """
        clause = ""
        if words is not None:
            clause = " OR ".join("instr(upper(n.formula),?)" for _ in words)
            clause = f"AND ({clause}) "
        for row, col, data in self.db.execute(
            "SELECT n.row,n.col,n.data FROM nodes n WHERE n.sheet=? "
            f"AND n.row BETWEEN ? AND ? AND n.kind='cell' {clause}"
            "AND NOT EXISTS(SELECT 1 FROM nodes m WHERE m.pattern_id=n.pattern_id "
            "AND (m.row,m.col)<(n.row,n.col)) ORDER BY n.row,n.col",
            (sheet, top, bottom, *(words or ())),
        ):
            yield row, col, _unpack(data)

    def formula_patterns(self, sheet, top, bottom):
        """``(row, column, pattern)`` of the formulas of some rows, in order."""
        return self.db.execute(
            "SELECT row,col,pattern_id FROM nodes WHERE sheet=? "
            "AND row BETWEEN ? AND ? AND kind='cell' AND pattern_id IS NOT NULL "
            "ORDER BY row,col",
            (sheet, top, bottom),
        )

    def calculated_cells(self, sheet):
        """``(row, column, pattern)`` of formulas and array members, in order."""
        return self.db.execute(
            "SELECT row,col,pattern_id FROM nodes WHERE sheet=? "
            "AND kind IN ('cell','array_result') ORDER BY row,col",
            (sheet,),
        )

    def compared_cells(self, sheet, top, bottom):
        """The cells of some rows, as ``file_diff`` compares them.

        ``(row, column, formula, value, pattern, array member, decode)`` in
        order. ``value`` is equal for two cells that hold the same value of the
        same type, whatever their format; ``decode()`` gives the node. A blank
        the file does not hold is left out, an empty text is not.
        """
        formats = self.grid.formats
        for row, col, record, raw in self._sheet_merge(
            sheet,
            (top, 1, bottom, 1 << 31),
            "SELECT row,col,formula,search_value,data,pattern_id,kind FROM nodes "
            f"WHERE sheet=? AND row BETWEEN ? AND ? AND {_CELL_KINDS} "
            "ORDER BY row,col",
            (sheet, top, bottom),
        ):
            if record is None:
                value, fmt, _ = raw
                kind = _STORED_AS.get(formats[fmt][0], "text")
                decode = partial(self._grid_node, sheet, row, col, raw)
                yield row, col, None, (kind, value), None, False, decode
                continue
            _, _, formula, text, data, pattern, kind = record
            value = _stored_value(text, data)
            if value is None and formula is None:
                continue
            decode = partial(_unpack, data)
            yield row, col, formula, value, pattern, kind == "array_result", decode

    def names_in_order(self, scopes):
        """``((name, scope), id)`` of the defined names, both in lower case.

        ``scopes`` gives the new name of a sheet, by its own in lower case.
        """
        found = []
        for node_id, sheet in self.db.execute(
            "SELECT id,sheet FROM nodes WHERE kind='name'"
        ):
            prefix = f"name:{sheet or '*'}:"
            if node_id.startswith(prefix) and not str(sheet).startswith("["):
                scope = (sheet or "").casefold()
                scope = scopes.get(scope, scope).casefold()
                found.append(((node_id[len(prefix) :].casefold(), scope), node_id))
        yield from sorted(found)

    def pattern_at(self, sheet, row, col):
        found = self.db.execute(
            "SELECT pattern_id FROM nodes WHERE sheet=? AND row=? AND col=? "
            "AND kind='cell'",
            (sheet, row, col),
        ).fetchone()
        return found[0] if found else None

    # Reads for a report, where the copies of a formula are one thing.

    def source_of(self, node_id):
        """``(kind, id, pattern)`` of a node; a grid cell has only its id."""
        found = self.db.execute(
            "SELECT kind,id,pattern_id FROM nodes WHERE id=?", (node_id,)
        ).fetchone()
        return found or (None, node_id, None)

    def copies(self, pattern_id):
        """``(row, column)`` of the cells that hold a copied formula, in order."""
        return self.db.execute(
            "SELECT row,col FROM nodes WHERE pattern_id=? ORDER BY row,col",
            (pattern_id,),
        )

    def copy_at(self, pattern_id, position):
        """``(row, column)`` of one of them, from 0."""
        return self.db.execute(
            "SELECT row,col FROM nodes WHERE pattern_id=? ORDER BY row,col "
            "LIMIT 1 OFFSET ?",
            (pattern_id, position),
        ).fetchone()

    def copies_bounds(self, pattern_id):
        """The rectangle around them."""
        return self.db.execute(
            "SELECT min(row),min(col),max(row),max(col) FROM nodes WHERE pattern_id=?",
            (pattern_id,),
        ).fetchone()

    def copies_sources(self, pattern_id):
        """What all of them read, as ``source_of`` gives it, once each.

        A copied formula among their sources is given once, not cell by cell.
        """
        joined = (
            "FROM nodes n JOIN edges e ON e.target=n.id "
            "LEFT JOIN nodes s ON s.id=e.source WHERE n.pattern_id=? "
        )
        yield from self.db.execute(
            f"SELECT s.kind,min(e.source),s.pattern_id {joined}"
            "AND s.kind='cell' GROUP BY s.pattern_id",
            (pattern_id,),
        )
        yield from self.db.execute(
            f"SELECT DISTINCT s.kind,e.source,NULL {joined}"
            "AND (s.kind IS NULL OR s.kind<>'cell')",
            (pattern_id,),
        )

    def sources(self, node_id):
        """What one node reads, as ``source_of`` gives it."""
        return self.db.execute(
            "SELECT s.kind,e.source,s.pattern_id FROM edges e "
            "LEFT JOIN nodes s ON s.id=e.source WHERE e.target=?",
            (node_id,),
        )

    def patterns_in(self, sheet, bounds):
        """``(pattern, cells)`` of the formulas that a rectangle holds."""
        r1, c1, r2, c2 = bounds
        return self.db.execute(
            "SELECT pattern_id,count(*) FROM nodes WHERE sheet=? AND row BETWEEN ? "
            "AND ? AND col BETWEEN ? AND ? AND kind='cell' GROUP BY pattern_id",
            (sheet, r1, r2, c1, c2),
        )

    def formula_pattern(self, node_id):
        """``(sheet, row, column, pattern, its data)`` of a formula, or ``None``."""
        return self.db.execute(
            "SELECT n.sheet,n.row,n.col,n.pattern_id,p.data FROM nodes n "
            "JOIN patterns p ON p.id=n.pattern_id WHERE n.id=?",
            (node_id,),
        ).fetchone()

    def last_column(self, sheet):
        """The last column of a sheet that holds a cell, 0 when it is empty."""
        found = self.db.execute(
            "SELECT coalesce(max(col),0) FROM nodes WHERE sheet=?", (sheet,)
        ).fetchone()[0]
        return max(found, self.grid.last_column(sheet))

    def defined_names(self):
        """The ids of the names of the workbook, then of those of its sheets.

        The ones Excel keeps for itself, such as a print area, are left out.
        """
        for node_id, sheet in self.db.execute(
            "SELECT id,sheet FROM nodes WHERE kind='name' "
            "ORDER BY sheet IS NOT NULL,seq"
        ):
            if not (sheet or "").startswith("[") and ":_xlnm." not in node_id:
                yield node_id

    def macro_ids(self):
        """The ids of the procedures and of the references written in them."""
        for (node_id,) in self.db.execute(
            "SELECT id FROM nodes WHERE kind='vba' "
            "OR (kind='opaque' AND id LIKE 'vba-ref:%') ORDER BY seq"
        ):
            yield node_id

    def first_id(self, prefix):
        """The first node id that begins with a prefix ending in ``:``."""
        found = self.db.execute(
            "SELECT id FROM nodes WHERE id>? AND id<? ORDER BY id LIMIT 1",
            (prefix, prefix[:-1] + ";"),
        ).fetchone()
        return found[0] if found else None

    def formula_group(self, node_id):
        """``(cells, id of the last)`` of a formula copied from cell to cell."""
        return self.db.execute(
            "SELECT p.member_count,(SELECT id FROM nodes WHERE pattern_id=p.id "
            "ORDER BY row DESC,col DESC LIMIT 1) "
            "FROM nodes n JOIN patterns p ON p.id=n.pattern_id WHERE n.id=?",
            (node_id,),
        ).fetchone()

    def saved_as(self, sheet, top, bottom, texts):
        """``(row, column, id, pattern, text)`` of results that read like a text.

        Formulas and array members, in order. A text can be spelt like an
        error: the node says which it is.
        """
        return self.db.execute(
            "SELECT row,col,id,pattern_id,search_value FROM nodes WHERE sheet=? "
            "AND row BETWEEN ? AND ? AND kind IN ('cell','array_result') "
            f"AND search_value IN ({','.join('?' * len(texts))}) ORDER BY row,col",
            (sheet, top, bottom, *texts),
        )

    def group_errors(self, pattern_id, error):
        """``(cells, first id, last id)`` of a copied formula that gave an error."""
        cells, first, last = 0, None, None
        for node_id, data in self.db.execute(
            "SELECT id,data FROM nodes WHERE pattern_id=? AND search_value=? "
            "ORDER BY row,col",
            (pattern_id, error),
        ):
            if _unpack(data).get("cachedValueKind") == "error":
                cells, first, last = cells + 1, first or node_id, node_id
        return cells, first, last

    def linked_workbooks(self, node_id):
        """The other workbooks a formula or a name reads, by file name."""
        return [
            name
            for (name,) in self.db.execute(
                "SELECT DISTINCT json_extract(data,'$.filename') FROM external_facts "
                "WHERE node=? ORDER BY ordinal",
                (node_id,),
            )
        ]

    def unused_names(self):
        """The defined names that no formula reads."""
        return frozenset(
            name
            for (name,) in self.db.execute(
                "SELECT id FROM nodes WHERE kind='name' "
                "AND NOT EXISTS(SELECT 1 FROM edges WHERE source=nodes.id)"
            )
        )

    def read_ranges(self, sheet, unused):
        """Bounds of the ranges of a sheet that are read, by first row.

        One read only by the names in ``unused`` is not.
        """
        clause, args = "", [sheet.lower()]
        if unused:
            clause = (
                "AND EXISTS(SELECT 1 FROM edges e WHERE e.source=r.node "
                "AND e.target NOT IN (SELECT value FROM json_each(?))) "
            )
            args.append(json.dumps(sorted(unused)))
        return self.db.execute(
            f"SELECT r1,c1,r2,c2 FROM lineage_ranges r WHERE sheet=? {clause}"
            "ORDER BY r1",
            args,
        )

    def readers_of(self, node_id):
        """The ids of the nodes that read one node by its own address."""
        for (target,) in self.db.execute(
            "SELECT target FROM edges WHERE source=?", (node_id,)
        ):
            yield target

    # Region detection (``data_regions``) reads cells by kind.

    def import_sheets(self):
        """The sheets the import read cells from, in reading order."""
        return list(self._layout_info()[1])

    def literal_spans(self, sheet):
        """``{col: (first row, last row)}`` of the literal cells read at import."""
        end, _ = self._layout_info()
        spans = {
            col: (first, last)
            for col, first, last in self.db.execute(
                "SELECT col,min(row),max(row) FROM nodes WHERE sheet=? "
                "AND kind='input' AND seq<=? AND row IS NOT NULL GROUP BY col",
                (sheet, end),
            )
        }
        info = self.grid.sheets.get(sheet)
        if info is not None and info.cells:
            for col, first, last in self.db.execute(
                "SELECT col,min(r1),max(r2) FROM grid_runs WHERE sheet_no=? "
                "GROUP BY col",
                (info.no,),
            ):
                known = spans.get(col)
                spans[col] = (
                    (first, last)
                    if known is None
                    else (min(first, known[0]), max(last, known[1]))
                )
        return spans

    def formula_positions(self, sheet, bounds=None):
        """``(row, col)`` of formula cells and array results, row by row."""
        sql = (
            "SELECT row,col FROM nodes WHERE sheet=? "
            "AND kind IN ('cell','array_result') AND row IS NOT NULL"
        )
        args = [sheet]
        if bounds is not None:
            r1, c1, r2, c2 = bounds
            sql += " AND row BETWEEN ? AND ? AND col BETWEEN ? AND ?"
            args += [r1, r2, c1, c2]
        return self.db.execute(sql + " ORDER BY row,col", args)

    def literal_values(self, sheet, bounds, *, rows=None):
        """``(row, col, saved value, type)`` of the literal cells in bounds.

        Row by row; ``type`` is ``number``, ``date``, ``text``, ``boolean``,
        ``error`` or ``unreadable``. A date gives its serial. ``rows`` stops
        after that many rows holding values.
        """
        r1, c1, r2, c2 = bounds
        formats = self.grid.formats
        seen, last = 0, None
        for row, col, record, raw in self._sheet_merge(
            sheet,
            (r1, c1, r2, c2),
            "SELECT row,col,data FROM nodes WHERE sheet=? AND row BETWEEN ? AND ? "
            "AND col BETWEEN ? AND ? AND kind='input' ORDER BY row,col",
            (sheet, r1, r2, c1, c2),
        ):
            node = _unpack(record[2]) if record else None
            if node is not None and node.get("provenance") == "saved_blank":
                continue  # a referenced blank, not a saved value
            if row != last:
                seen += 1
                last = row
                if rows is not None and seen > rows:
                    return
            if node is not None:
                kind = node.get("sourceDataType")
                value = node.get("cached_comparison_value", node.get("value"))
                if node.get("diagnostics"):
                    label = "unreadable"
                elif kind == "d" or (
                    kind == "n"
                    and node.get("value") != node.get("cached_comparison_value")
                ):
                    label = "date"
                else:
                    label = _VALUE_TYPES.get(kind, "text")
                yield row, col, value, label
            else:
                value, fmt, _ = raw
                kind, _, date_kind, _ = formats[fmt]
                yield (
                    row,
                    col,
                    bool(value) if kind == "b" else value,
                    "date" if date_kind else _VALUE_TYPES[kind],
                )

    def prepare_input_selection(self):
        # The selection is keyed by position, so it is read back in sheet order
        # by walking its own rows. Joining a bare id list to ``nodes`` in that
        # order made SQLite walk the whole position index instead: 1.6 s per
        # read for 75 inputs of a 2.7-million-node index (critical review F26).
        self.db.execute(
            "CREATE TEMP TABLE IF NOT EXISTS selected_inputs "
            "(sheet TEXT NOT NULL, row INTEGER NOT NULL, col INTEGER NOT NULL, "
            "id TEXT NOT NULL, PRIMARY KEY (sheet, row, col, id)) WITHOUT ROWID"
        )
        self.db.execute("DELETE FROM selected_inputs")
        # Grid cells of selected ranges stay rectangles: a range of a million
        # literals is never copied cell by cell. Rectangles are kept disjoint.
        self._selected_rects: dict[str, list[tuple[int, int, int, int]]] = {}

    def select_input(self, node_id):
        found = self._grid_cell(node_id)
        if found is not None:
            self.db.execute(
                "INSERT OR IGNORE INTO selected_inputs VALUES (?,?,?,?)",
                (*found[:3], node_id),
            )
            return
        self.db.execute(
            "INSERT OR IGNORE INTO selected_inputs SELECT coalesce(sheet,''),"
            "coalesce(row,0),coalesce(col,0),id FROM nodes WHERE id=?",
            (node_id,),
        )

    def select_range_inputs(self, sheet, bounds):
        r1, c1, r2, c2 = bounds
        self.db.execute(
            "INSERT OR IGNORE INTO selected_inputs SELECT sheet,row,col,id "
            "FROM nodes WHERE sheet=? AND row BETWEEN ? AND ? "
            "AND col BETWEEN ? AND ? AND kind='input'",
            (sheet, r1, r2, c1, c2),
        )
        if sheet in self.grid.sheets:
            rects = self._selected_rects.setdefault(sheet, [])
            pieces = [(r1, c1, r2, c2)]
            for existing in rects:
                pieces = [
                    part for piece in pieces for part in _subtract(piece, existing)
                ]
            rects.extend(pieces)

    def _selection(self):
        """``(sheet, row, col, node data | None, raw | None)``, in sheet order.

        Selected nodes and grid cells, each position once, ordered by sheet,
        row and column like the selection table.
        """
        table = (
            (sheet, row, col, 0, data, node_id)
            for sheet, row, col, node_id, data in self.db.execute(
                "SELECT s.sheet,s.row,s.col,s.id,n.data FROM selected_inputs s "
                "LEFT JOIN nodes n ON n.id=s.id ORDER BY s.sheet,s.row,s.col,s.id"
            )
        )
        ranges = [
            heapq.merge(
                *(
                    _labelled(sheet, self.grid.scan(sheet, rect))
                    for rect in self._selected_rects[sheet]
                ),
                key=_merge_key4,
            )
            for sheet in sorted(self._selected_rects)
        ]
        previous = None
        for sheet, row, col, _, data, extra in heapq.merge(
            table, *ranges, key=_merge_key4
        ):
            position = (sheet, row, col)
            if position == previous and data is None:
                continue  # a grid cell selected alone and by a range
            previous = position
            if data is not None:
                yield sheet, row, col, data, None
            elif isinstance(extra, str):
                found = self._grid_cell(extra)
                if found is not None:
                    yield sheet, row, col, None, found[3]
            else:
                yield sheet, row, col, None, extra

    def selected_inputs(self):
        """Selected literal inputs as stored nodes, by sheet, row and column."""
        for sheet, row, col, data, raw in self._selection():
            yield (
                _unpack(data)
                if data is not None
                else self._grid_node(sheet, row, col, raw)
            )

    def selected_stored_inputs(self):
        """The selected inputs stored as nodes; grid cells never have diagnostics."""
        for (data,) in self.db.execute(
            "SELECT n.data FROM selected_inputs s CROSS JOIN nodes n ON n.id=s.id "
            "ORDER BY s.sheet,s.row,s.col,s.id"
        ):
            yield _unpack(data)

    def selected_input_cells(self):
        """What the engine needs of each selected input, in sheet order.

        A stored node as such; for a grid cell only its position, saved
        value (a date's serial) and storage type, without building a node.
        """
        formats = self.grid.formats
        for sheet, row, col, data, raw in self._selection():
            if data is not None:
                yield _unpack(data)
                continue
            value, fmt, _ = raw
            kind = formats[fmt][0]
            yield {
                "sheet": sheet,
                "row": row,
                "column": col,
                "cached_comparison_value": bool(value) if kind == "b" else value,
                "sourceDataType": kind,
            }

    def selected_input_count(self):
        total = self.db.execute("SELECT count(*) FROM selected_inputs").fetchone()[0]
        for sheet, rects in self._selected_rects.items():
            total += sum(self.grid.count(sheet, rect) for rect in rects)
            for row, col in self.db.execute(
                "SELECT row,col FROM selected_inputs s WHERE sheet=? "
                "AND NOT EXISTS (SELECT 1 FROM nodes n WHERE n.id=s.id)",
                (sheet,),
            ):
                if any(r1 <= row <= r2 and c1 <= col <= c2 for r1, c1, r2, c2 in rects):
                    total -= 1
        return total

    def selected_input_sample(self, limit):
        """The first ``limit`` selected input ids in text order."""
        found = [
            r[0]
            for r in self.db.execute(
                "SELECT id FROM selected_inputs ORDER BY id LIMIT ?", (limit,)
            )
        ]
        for sheet, rects in self._selected_rects.items():
            found.extend(self._first_grid_ids(sheet, rects, limit))
        return sorted(set(found))[:limit]

    def _first_grid_ids(self, sheet, rects, limit):
        """The ``limit`` smallest ids, as text, of grid cells in ``rects``.

        Ids of one sheet compare by column letters, then by row digits as
        text; every id of column ``A`` sorts before any of ``AA``, then ``B``.
        """
        from linexcel.refs import num_to_col

        info = self.grid.sheets[sheet]
        columns = sorted(
            {
                c
                for _, c1, _, c2 in rects
                for c in self.grid.columns_with_runs(info, c1, c2)
            },
            key=num_to_col,
        )
        found: list[str] = []
        for col in columns:
            if len(found) >= limit:
                break
            rows = []
            for r1, c1, r2, c2 in rects:
                if not c1 <= col <= c2:
                    continue
                if col > GRID_COLUMNS:
                    rows.extend(
                        r
                        for (r,) in self.db.execute(
                            "SELECT row FROM grid_wide WHERE sheet_no=? AND col=? "
                            "AND row BETWEEN ? AND ? AND value IS NOT NULL",
                            (info.no, col, r1, r2),
                        )
                    )
                elif col <= info.width:
                    rows.extend(
                        r
                        for (r,) in self.db.execute(
                            f'SELECT row FROM "{info.table}" WHERE row BETWEEN ? '
                            f"AND ? AND c{col} IS NOT NULL",
                            (r1, r2),
                        )
                    )
            letters = num_to_col(col)
            for row in heapq.nsmallest(limit - len(found), rows, key=str):
                found.append(f"{quote_sheet(sheet)}!{letters}{row}")
        return found

    def node(self, node_id):
        row = self.db.execute(
            "SELECT data,pattern_id FROM nodes WHERE id=?", (node_id,)
        ).fetchone()
        if row:
            return self._decode(row, context=True)
        found = self._grid_cell(node_id)
        if found is not None:
            return self._finish(self._grid_node(*found), None, context=True)
        member = self.implicit_array_member(node_id)
        return self._decode((_pack(member), None), context=True) if member else None


def _merge_key(item):
    return item[0], item[1], item[2]


def _labelled(sheet, cells):
    """Grid cells of one sheet as selection rows ``(sheet, row, col, 1, ...)``."""
    for row, col, *raw in cells:
        yield sheet, row, col, 1, None, raw


def _merge_key4(item):
    return item[0], item[1], item[2], item[3]


def _subtract(rect, other):
    """``rect`` minus ``other``, as at most four disjoint rectangles."""
    r1, c1, r2, c2 = rect
    o1, d1, o2, d2 = other
    if o1 > r2 or o2 < r1 or d1 > c2 or d2 < c1:
        return [rect]
    pieces = []
    if r1 < o1:
        pieces.append((r1, c1, o1 - 1, c2))
    if o2 < r2:
        pieces.append((o2 + 1, c1, r2, c2))
    top, bottom = max(r1, o1), min(r2, o2)
    if c1 < d1:
        pieces.append((top, c1, bottom, d1 - 1))
    if d2 < c2:
        pieces.append((top, d2 + 1, bottom, c2))
    return pieces


def _schema(db):
    """The tables of an index being built, in a file that a failure discards.

    Nothing is ever rolled back to, so no journal is kept, and nobody else
    opens the file, so it is locked once instead of at each statement.
    """
    db.executescript("""
        PRAGMA journal_mode=OFF;
        PRAGMA synchronous=OFF;
        PRAGMA locking_mode=EXCLUSIVE;
    """)
    db.executescript(GRID_SCHEMA)
    db.executescript("""
        CREATE TABLE metadata(key TEXT PRIMARY KEY,value TEXT NOT NULL);
        CREATE TABLE nodes(seq INTEGER PRIMARY KEY,id TEXT UNIQUE NOT NULL,
            kind TEXT NOT NULL,sheet TEXT,row INTEGER,col INTEGER,
            data BLOB NOT NULL,pattern_id TEXT,formula TEXT,search_value TEXT);
        CREATE TABLE edges(source TEXT NOT NULL,target TEXT NOT NULL,
            PRIMARY KEY(source,target)) WITHOUT ROWID;
        CREATE TABLE patterns(id TEXT PRIMARY KEY,sheet TEXT NOT NULL,
            member_count INTEGER NOT NULL,data TEXT NOT NULL);
        CREATE TABLE strings(id INTEGER PRIMARY KEY,value TEXT NOT NULL);
        CREATE TABLE shared(sheet TEXT NOT NULL,id TEXT NOT NULL,
            origin TEXT NOT NULL,formula TEXT NOT NULL,
            PRIMARY KEY(sheet,id)) WITHOUT ROWID;
        CREATE TABLE arrays(sheet TEXT NOT NULL,r1 INTEGER,c1 INTEGER,
            r2 INTEGER,c2 INTEGER);
        CREATE TABLE array_definitions(sheet TEXT NOT NULL,anchor TEXT NOT NULL,
            r1 INTEGER,c1 INTEGER,r2 INTEGER,c2 INTEGER,kind TEXT NOT NULL,
            PRIMARY KEY(sheet,anchor)) WITHOUT ROWID;
        CREATE TABLE table_definitions(name_key TEXT NOT NULL,sheet TEXT NOT NULL,
            r1 INTEGER,c1 INTEGER,r2 INTEGER,c2 INTEGER,
            part TEXT NOT NULL,data TEXT NOT NULL);
        CREATE INDEX tables_name ON table_definitions(name_key);
        CREATE INDEX tables_position ON table_definitions(sheet,r1,r2);
        CREATE TABLE merge_definitions(sheet TEXT NOT NULL,r1 INTEGER,c1 INTEGER,
            r2 INTEGER,c2 INTEGER);
    """)


def _index_rows(db) -> None:
    """Build the indexes of ``nodes`` and ``edges``, once their rows are there.

    Sorted at once, they cost a fraction of what keeping them while a million
    rows arrive does. An import looks a node up by its id before that, which
    the table's own constraint serves.
    """
    # A sort fills as much memory as the page cache may hold, beside it.
    db.executescript("""
        PRAGMA cache_size=-2048;
        PRAGMA shrink_memory;
        CREATE INDEX nodes_position ON nodes(sheet,row,col);
        CREATE INDEX nodes_kind ON nodes(kind,seq);
        CREATE INDEX nodes_pattern ON nodes(pattern_id,row,col);
        CREATE INDEX edges_target ON edges(target);
        PRAGMA cache_size=-8192;
    """)


def _read_in_transaction(db) -> None:
    """Commit what the import has read so far and read on inside a transaction.

    Outside a transaction every statement takes and releases the database
    file lock: about 200 µs a statement on Windows against about 1 µs inside
    one, as for readers (critical review F24). Grid storage writes literal
    cells in batches, so nothing else keeps a transaction open between two
    commits, and the per-cell shared-string lookups would each pay it.
    """
    if db.in_transaction:
        db.commit()
    db.execute("BEGIN")


def _read_source(path, store, budget=None):
    """Index literals and formula text in one forward XML pass per sheet."""
    from linexcel.lazy import _id, _name_literal

    db = store.db
    source_digest = file_sha256(path)
    names = {}
    links = {}
    diagnostics = []
    with zipfile.ZipFile(path) as archive:
        workbook = ET.fromstring(archive.read("xl/workbook.xml"))
        from linexcel.calculation_context import iteration_settings

        calculation_settings = iteration_settings(workbook.find("{*}calcPr"))
        rels = _relationships(archive, "xl/workbook.xml")
        prop = workbook.find("{*}workbookPr")
        epoch1904 = prop is not None and prop.get("date1904", "0") in {"1", "true"}
        store.begin_grid(epoch1904=epoch1904)
        formats = ["General"]
        style_part = next(
            (
                _part("xl/workbook.xml", v[1])
                for v in rels.values()
                if v[0].endswith("/styles")
            ),
            "xl/styles.xml",
        )
        if style_part in archive.namelist():
            try:
                formats = _number_formats(archive, style_part) or formats
            except (
                ET.ParseError,
                ValueError,
                KeyError,
                zipfile.BadZipFile,
                OSError,
            ) as exc:
                # Only the default style stays known. A cell with any other
                # style index keeps an unknown value (see the per-cell check
                # below) instead of a guessed number, date or duration.
                formats = ["General"]
                diagnostics.append(
                    {
                        "part": style_part,
                        "message": "Styles part unreadable: number formats are "
                        "unknown, so saved values of styled cells are unknown. "
                        f"{type(exc).__name__}: {exc}",
                    }
                )
        elif any(v[0].endswith("/styles") for v in rels.values()):
            # Declared but absent: the same unknown values as an unreadable
            # part, and the workbook must say so (critical review F17).
            diagnostics.append(
                {
                    "part": style_part,
                    "message": "Styles part declared by the workbook is missing: "
                    "number formats are unknown, so saved values of styled cells "
                    "are unknown.",
                }
            )
        # Elapsed-format detection does not strip literals itself. A quoted
        # "[h]" label on a date must not turn its cache into a timedelta.
        format_kinds = [
            (is_date_format(f), is_timedelta_format(re.sub(r'"[^"]*"|\\.', "", f)))
            for f in formats
        ]
        string_part = next(
            (
                _part("xl/workbook.xml", v[1])
                for v in rels.values()
                if v[0].endswith("/sharedStrings")
            ),
            "xl/sharedStrings.xml",
        )
        strings_declared = any(v[0].endswith("/sharedStrings") for v in rels.values())
        strings_present = string_part in archive.namelist()
        if strings_present:
            try:
                for index, element in enumerate(
                    _stream_elements(archive, string_part, "si")
                ):
                    # Phonetic guides are not displayed cell text.
                    value = "".join(
                        e.text or ""
                        for e in element.findall("{*}t") + element.findall("{*}r/{*}t")
                    )
                    try:
                        value = decode_xstring(value)
                    except UnicodeError as exc:
                        diagnostics.append(
                            {
                                "part": string_part,
                                "message": "Invalid Unicode shared string "
                                f"{index}: {exc}",
                            }
                        )
                        continue
                    db.execute("INSERT INTO strings VALUES (?,?)", (index, value))
                    if index % 10000 == 0:
                        db.commit()
            except (ET.ParseError, zipfile.BadZipFile, OSError) as exc:
                diagnostics.append(
                    {
                        "part": string_part,
                        "message": "Shared-string table is incomplete; missing strings "
                        "are unavailable, never empty values: "
                        f"{type(exc).__name__}: {exc}",
                    }
                )
        sheets: list[dict[str, Any]] = []
        for item in workbook.findall("{*}sheets/{*}sheet"):
            relation = rels.get(_rid(item))
            sheets.append(
                {
                    "name": item.get("name"),
                    "state": item.get("state", "visible"),
                    "part": _part("xl/workbook.xml", relation[1]) if relation else None,
                    "formulas": 0,
                    "inputs": 0,
                    "status": "complete",
                    "activeFilters": False,
                    "hiddenRows": [],
                    "diagnostics": [],
                }
            )
        for index, link in enumerate(
            workbook.findall("{*}externalReferences/{*}externalReference"), 1
        ):
            relation = rels.get(_rid(link))
            if relation:
                part = _part("xl/workbook.xml", relation[1])
                target = next(
                    (
                        v[1]
                        for v in _relationships(archive, part).values()
                        if v[0].endswith("/externalLinkPath")
                    ),
                    None,
                )
                if target:
                    links[str(index)] = PureWindowsPath(unquote(target)).name
        for definition in workbook.findall("{*}definedNames/{*}definedName"):
            local = definition.get("localSheetId")
            name = definition.get("name", "")
            if not name:
                diagnostics.append({"message": "Unnamed defined-name entry skipped."})
                continue
            scope = None
            if local is not None:
                position = int(local) if re.fullmatch(r"\d+", local.strip()) else -1
                if not 0 <= position < len(sheets):
                    # An unknown scope could bind the wrong name. Skip it so that
                    # formulas reading it stay unresolved and refused.
                    diagnostics.append(
                        {
                            "part": "xl/workbook.xml",
                            "message": f"Defined name {name!r} skipped: invalid "
                            f"localSheetId {local!r}. Formulas that use it are "
                            "not resolved.",
                        }
                    )
                    continue
                scope = sheets[position]["name"]
            nid = f"name:{scope or '*'}:{name}"
            names[(scope, name.casefold())] = nid
            node = {
                "id": nid,
                "kind": "name",
                "name": name,
                "sheet": scope,
                "formula": "=" + (definition.text or "").lstrip("="),
                "value": None,
                "cached_value": None,
                "cache_status": "unknown",
                "dependencies": [],
                "diagnostics": [NOT_ANALYZED],
            }
            literal = _name_literal(node)
            if literal is not None:
                _, value, kind = literal
                node.update(value=value, valueKind=kind, provenance="defined_constant")
            store.put(node)
        # Worksheet XML sizes, for the reading rate of a time stop.
        members = set(archive.namelist())
        sizes = [
            archive.getinfo(s["part"]).file_size if s["part"] in members else 0
            for s in sheets
        ]
        # Bytes of worksheet XML read when time stopped the reading, if it did.
        bytes_read, formulas_read, stopped_at = 0, 0, None
        rolled_back = (0, 0)
        cells = SourceCells(
            store,
            sha256=source_digest,
            epoch1904=epoch1904,
            formats=formats,
            format_kinds=format_kinds,
            strings_present=strings_present,
        )
        store.begin_stage(cells)
        read: set[str] = set()
        local_names: dict[str, str] = {}

        def count(sheet, taken, source):
            """One more cell of ``sheet``; every 10,000, see whether to go on."""
            sheet[taken] += 1
            if (sheet["formulas"] + sheet["inputs"]) % 10000:
                return
            _read_in_transaction(db)
            # The reserve protects the sheets read whole; this sheet's own
            # formulas are analyzed as far as time allows. The final margin
            # counts them all.
            if budget:
                budget.formulas_seen = formulas_read + sheet["formulas"]
                budget.unwritten = store.unwritten
                if stop := budget.exhausted(store.path, formulas_read):
                    raise _ImportStopError(stop, source.tell())

        if budget:
            budget.start_reading()
        for sheet, size in zip(sheets, sizes):
            row_number = 0
            column_number = 0
            previous_address = None
            row_hidden = False
            if budget:
                # The final margin grows with the formulas read.
                budget.formulas_seen = formulas_read
                budget.unwritten = store.unwritten
            stop = budget.exhausted(store.path, formulas_read) if budget else None
            if stop:
                if stop == "time_budget" and stopped_at is None:
                    stopped_at = bytes_read
                _not_imported(sheet, stop, diagnostics)
                sheet.pop("part", None)
                continue
            _read_in_transaction(db)
            first_seq = store.last_seq
            # A name given to two sheets makes their cells replace each other.
            plain = store.stage is not None and sheet["name"] not in read
            read.add(sheet["name"])
            if store.stage is not None:
                shape = store.stage.open_sheet(
                    sheet["name"], sheet["part"], sheet["state"]
                )
            else:
                shape = SheetCells(0, sheet["name"], sheet["part"], sheet["state"])
            cells.enter(shape)
            try:
                if not sheet["part"]:
                    raise ValueError("Worksheet relationship is missing")
                sheet_relationships = _relationships(archive, sheet["part"])
                with archive.open(sheet["part"]) as source:
                    stack = []
                    for event, element in ET.iterparse(source, events=("start", "end")):
                        tag = local_names.get(element.tag)
                        if tag is None:
                            tag = element.tag.rsplit("}", 1)[-1]
                            local_names[element.tag] = tag
                        if event == "start":
                            stack.append(element)
                            if tag == "filterColumn":
                                sheet["activeFilters"] = True
                            elif tag == "row":
                                try:
                                    row_number = int(element.get("r", row_number + 1))
                                except (ValueError, TypeError):
                                    row_number += 1
                                    sheet["status"] = "partial"
                                    message = (
                                        "Invalid row coordinate; omitted cell "
                                        "coordinates may be ambiguous."
                                    )
                                    sheet["diagnostics"].append(message)
                                    diagnostics.append(
                                        {"sheet": sheet["name"], "message": message}
                                    )
                                column_number = 0
                                previous_address = None
                                row_hidden = element.get("hidden", "0") in {"1", "true"}
                                if row_hidden:
                                    sheet["hiddenRows"].append(row_number)
                            elif tag == "col" and element.get("hidden", "0") in {
                                "1",
                                "true",
                            }:
                                try:
                                    shape.hide_columns(
                                        int(element.get("min")),
                                        int(element.get("max")),
                                    )
                                except (ValueError, TypeError):
                                    diagnostics.append(
                                        {
                                            "sheet": sheet["name"],
                                            "message": "Invalid hidden-column "
                                            "metadata; visibility is unavailable "
                                            "for that interval.",
                                        }
                                    )
                            continue
                        if tag == "c":
                            address = element.get("r")
                            try:
                                if address is None:
                                    previous_column = (
                                        coordinate_to_tuple(previous_address)[1]
                                        if previous_address
                                        else 0
                                    )
                                    address = a1(row_number, previous_column + 1)
                                previous_address = address
                            except (ValueError, TypeError, KeyError):
                                address = None
                            taken = (
                                cells.take(element, row_number, row_hidden)
                                if plain
                                else None
                            )
                            if taken is not None:
                                count(sheet, taken, source)
                                stack[-2].remove(element)
                                element.clear()
                                stack.pop()
                                continue
                            # Excel often persists millions of formatting-only
                            # cells. They are absent inputs, so detach immediately
                            # without coordinate/style/date allocation or SQL.
                            if len(element) == 0 and element.get("t", "n") == "n":
                                stack[-2].remove(element)
                                element.clear()
                                stack.pop()
                                continue
                            try:
                                if not isinstance(address, str):
                                    raise ValueError("Cell coordinate is unavailable")
                                row, column_number = coordinate_to_tuple(address)
                                if not (
                                    1 <= row <= 1048576 and 1 <= column_number <= 16384
                                ):
                                    raise ValueError(
                                        "Cell coordinate is outside Excel bounds"
                                    )
                                style = int(element.get("s", "0"))
                                if not 0 <= style < len(formats):
                                    raise ValueError("Cell style is missing or invalid")
                            except (ValueError, TypeError, KeyError) as exc:
                                message = (
                                    f"Cell metadata unreadable at {address}: {exc}"
                                )
                                try:
                                    if not isinstance(address, str):
                                        raise ValueError(
                                            "Cell coordinate is unavailable"
                                        )
                                    row, column_number = coordinate_to_tuple(address)
                                    if not (
                                        1 <= row <= 1048576
                                        and 1 <= column_number <= 16384
                                    ):
                                        raise ValueError("Invalid coordinate")
                                except (ValueError, TypeError, KeyError):
                                    sheet["status"] = "partial"
                                    sheet["diagnostics"].append(message)
                                    diagnostics.append(
                                        {"sheet": sheet["name"], "message": message}
                                    )
                                else:
                                    assert isinstance(address, str)
                                    formula_element = element.find("{*}f")
                                    formula = (
                                        "=" + (formula_element.text or "")
                                        if formula_element is not None
                                        else None
                                    )
                                    store.put(
                                        {
                                            "id": _id(sheet["name"], address),
                                            "kind": "cell"
                                            if formula is not None
                                            else "input",
                                            "sheet": sheet["name"],
                                            "cell": address,
                                            "row": row,
                                            "column": column_number,
                                            "formula": formula,
                                            **cell_source_fields(
                                                element,
                                                workbook_sha256=source_digest,
                                                worksheet_part=sheet["part"],
                                                sheet=sheet["name"],
                                                cell=address,
                                                canonical_formula=formula,
                                                canonical_origin="unresolved",
                                                unreadable_value=True,
                                            ),
                                            "value": None,
                                            "cache_status": "unknown",
                                            "dependencies": [],
                                            "diagnostics": [message],
                                        }
                                    )
                                    sheet[
                                        "formulas" if formula is not None else "inputs"
                                    ] += 1
                                stack[-2].remove(element)
                                element.clear()
                                stack.pop()
                                continue
                            assert isinstance(address, str)
                            formula_element = element.find("{*}f")
                            formula = None
                            problems = []
                            shared_master = None
                            translation_status = None
                            translated_formula = None
                            canonical_origin = "xml"
                            if formula_element is not None:
                                formula = "=" + (formula_element.text or "")
                                form_type = formula_element.get("t")
                                if form_type == "shared":
                                    shared_id = formula_element.get("si", "")
                                    if formula_element.text:
                                        db.execute(
                                            "INSERT OR REPLACE INTO shared "
                                            "VALUES (?,?,?,?)",
                                            (
                                                sheet["name"],
                                                shared_id,
                                                address,
                                                formula,
                                            ),
                                        )
                                        cells.new_master(shared_id)
                                    else:
                                        shared = db.execute(
                                            "SELECT origin,formula FROM shared "
                                            "WHERE sheet=? AND id=?",
                                            (sheet["name"], shared_id),
                                        ).fetchone()
                                        if shared:
                                            shared_master = (shared[0], shared[1][1:])
                                            try:
                                                formula = Translator(
                                                    shared[1], origin=shared[0]
                                                ).translate_formula(address)
                                                translated_formula = formula
                                                translation_status = "translated"
                                                canonical_origin = "shared_translation"
                                            except Exception as exc:
                                                translation_status = "failed"
                                                canonical_origin = "unresolved"
                                                problems.append(
                                                    "Shared formula translation "
                                                    f"failed: {exc}"
                                                )
                                        else:
                                            translation_status = "missing_master"
                                            canonical_origin = "unresolved"
                                            problems.append(
                                                "Shared formula anchor is missing "
                                                "or occurs after this cell."
                                            )
                                elif form_type in {"array", "dataTable"}:
                                    rect = parse_ref(
                                        formula_element.get("ref", ""), sheet["name"]
                                    )
                                    if rect:
                                        db.execute(
                                            "INSERT INTO arrays VALUES (?,?,?,?,?)",
                                            (
                                                sheet["name"],
                                                rect.r1,
                                                rect.c1,
                                                rect.r2,
                                                rect.c2,
                                            ),
                                        )
                                        store.note_array(
                                            sheet["name"],
                                            rect.r1,
                                            rect.c1,
                                            rect.r2,
                                            rect.c2,
                                        )
                                        if (
                                            form_type == "array"
                                            and formula_element.text
                                            and (rect.r1, rect.c1)
                                            == (row, column_number)
                                        ):
                                            db.execute(
                                                "INSERT INTO array_definitions "
                                                "VALUES (?,?,?,?,?,?,?)",
                                                (
                                                    sheet["name"],
                                                    address,
                                                    rect.r1,
                                                    rect.c1,
                                                    rect.r2,
                                                    rect.c2,
                                                    "array",
                                                ),
                                            )
                                        else:
                                            problems.append(
                                                "Unsupported array/data-table metadata."
                                            )
                                    else:
                                        problems.append(
                                            "Array/data-table rectangle is unavailable."
                                        )
                                    if not formula_element.text:
                                        formula = "=<array/data-table>"
                                        canonical_origin = "unresolved"
                            node = cells.node(
                                element,
                                address,
                                row,
                                column_number,
                                formula,
                                problems,
                                row_hidden=row_hidden,
                                canonical_origin=canonical_origin,
                                shared_master=shared_master,
                                translation_status=translation_status,
                                translated_formula=translated_formula,
                            )
                            if node is not None:
                                if formula is not None:
                                    node["diagnostics"].append(NOT_ANALYZED)
                                store.put(node)
                                taken = "formulas" if formula is not None else "inputs"
                            if taken is not None:
                                count(sheet, taken, source)
                            stack[-2].remove(element)
                            element.clear()
                        elif tag == "mergeCell":
                            rect = parse_ref(element.get("ref", ""))
                            if rect:
                                db.execute(
                                    "INSERT INTO merge_definitions VALUES (?,?,?,?,?)",
                                    (sheet["name"], rect.r1, rect.c1, rect.r2, rect.c2),
                                )
                            stack[-2].remove(element)
                            element.clear()
                        elif tag == "tablePart":
                            from linexcel.structured_refs import read_table

                            part = None
                            try:
                                relation = sheet_relationships.get(_rid(element))
                                if (
                                    not relation
                                    or not relation[0].endswith("/table")
                                    or relation[2] == "External"
                                ):
                                    raise ValueError(
                                        "Table relationship is missing or external."
                                    )
                                part = _part(sheet["part"], relation[1])
                                table = read_table(
                                    archive, part, sheet["name"], source_digest
                                )
                                db.execute(
                                    "INSERT INTO table_definitions "
                                    "VALUES (?,?,?,?,?,?,?,?)",
                                    (
                                        table["name"].casefold(),
                                        sheet["name"],
                                        *table["bounds"],
                                        part,
                                        _dump(table),
                                    ),
                                )
                            except (
                                ValueError,
                                KeyError,
                                ET.ParseError,
                                OSError,
                                zipfile.BadZipFile,
                            ) as exc:
                                diagnostics.append(
                                    {
                                        "sheet": sheet["name"],
                                        "part": part,
                                        "feature": "structured_tables",
                                        "code": getattr(
                                            exc, "code", "table_metadata_invalid"
                                        ),
                                        "message": f"Table metadata unavailable: {exc}",
                                    }
                                )
                            stack[-2].remove(element)
                            element.clear()
                        elif tag == "row":
                            stack[-2].remove(element)
                            element.clear()
                        stack.pop()
            except _ImportStopError as stopped:
                # Only a budget check raises it: ``budget`` is set here.
                if stopped.reason == "time_budget" and stopped_at is None:
                    stopped_at = bytes_read + stopped.position
                    # What the rolled-back part held, for the reading rate.
                    rolled_back = (sheet["formulas"], sheet["inputs"])
                # Roll the sheet back: nothing of it is published, so no cell
                # of it can be mistaken for the whole sheet.
                name = sheet["name"]
                store.discard_grid_sheet(name)
                store.discard_after(first_seq)
                for table in (
                    "shared",
                    "arrays",
                    "array_definitions",
                    "merge_definitions",
                    "table_definitions",
                ):
                    db.execute(f"DELETE FROM {table} WHERE sheet=?", (name,))
                _not_imported(sheet, stopped.reason, diagnostics)
            except (
                ET.ParseError,
                ValueError,
                KeyError,
                zipfile.BadZipFile,
                OSError,
            ) as exc:
                message = f"Worksheet import incomplete: {type(exc).__name__}: {exc}"
                sheet["status"] = "partial"
                sheet["diagnostics"].append(message)
                diagnostics.append({"sheet": sheet["name"], "message": message})
            if sheet["status"] != "not_imported":
                bytes_read += size
                formulas_read += sheet["formulas"]
            if budget:
                budget.formulas_seen = formulas_read
                budget.unwritten = store.unwritten
            sheet.pop("part", None)
            db.commit()
        if not strings_present and (strings_declared or cells.missing_strings):
            # Without the part every text cell is unreadable, never empty. A
            # cell says so; the workbook must too, or the index reads as
            # complete (critical review F17).
            declared = " declared by the workbook" if strings_declared else ""
            diagnostics.append(
                {
                    "part": string_part,
                    "message": f"Shared-string part{declared} is missing: "
                    f"{cells.missing_strings} text cell(s) are unreadable, never empty "
                    "values.",
                }
            )
    store.finish_grid()
    db.commit()
    return (
        {
            "sheets": [s["name"] for s in sheets],
            "sheetDetails": sheets,
            "dateSystem": "1904" if epoch1904 else "1900",
            "calculationSettings": calculation_settings,
            "diagnostics": diagnostics,
            # Completed into the index's importTimings by build_index.
            "importTimings": {
                "bytesRead": bytes_read if stopped_at is None else stopped_at,
                "bytesTotal": sum(sizes),
                "readStopped": stopped_at is not None,
                "formulasRead": formulas_read + rolled_back[0],
                "valuesRead": sum(s["inputs"] for s in sheets) + rolled_back[1],
            },
        },
        names,
        links,
    )


def _reference_feature(reference: str) -> str:
    """Capability registry feature for one reference that failed to resolve."""
    if reference.endswith("#"):
        return "arrays_and_spills"
    qualifier, _ = split_sheet_prefix(reference)
    if qualifier and "[" in qualifier:
        return "external_references"
    if qualifier and ":" in qualifier:
        return "three_dimensional_references"
    return "references"


def _index_local_tokens(tokens, node):
    """Keep the other sources visible even if scope prevents calculation."""
    try:
        return local_tokens(tokens)
    except Exception as exc:
        node["diagnostics"].append(f"Local names could not be resolved: {exc}")
        return set()


def _computed_range_end(token) -> str | None:
    """What is written before the ``:`` of a range whose end is a function.

    The tokenizer keeps ``A1:INDEX(`` as the opening of one function, and the
    second one of ``INDEX(…):INDEX(…)`` as ``:INDEX(``.
    """
    if token.type != "FUNC" or token.subtype != "OPEN":
        return None
    sheet, mark, written = token.value.rpartition("!")
    end, colon, _ = written.rpartition(":")
    return f"{sheet}{mark}{end}" if colon else None


def _reads_unknown(node) -> bool:
    """Whether a formula reads something its index cannot name.

    Any cell can be what it reads: an answer about the formulas that depend on
    a cell is open while one of these exists. A name or a sheet that does not
    exist reads nothing; a range built from a local name, ``x:A3``, does.
    """
    unresolved = (
        dep.split(":", 2)[2]
        for dep in node["dependencies"]
        if dep.startswith("unresolved:")
    )
    return (
        bool(node.get("capabilityDiagnostics"))
        or any(UNPARSED in diagnostic for diagnostic in node["diagnostics"])
        or any(":" in reference and "!" not in reference for reference in unresolved)
    )


def _array_cells(db):
    """Whether a cell can be in a declared array or data table, at little cost.

    ``True`` still has to be checked; ``False`` is certain.
    """
    areas = {
        sheet: db.execute(
            "SELECT r1,c1,r2,c2 FROM arrays WHERE sheet=?", (sheet,)
        ).fetchall()
        if count <= 64
        else [(1, 1, MAX_ROW, MAX_COL)]
        for sheet, count in db.execute(
            "SELECT sheet,count(*) FROM arrays GROUP BY sheet"
        ).fetchall()
    }

    def inside(sheet, row, col):
        return any(
            r1 <= row <= r2 and c1 <= col <= c2
            for r1, c1, r2, c2 in areas.get(sheet, ())
        )

    return inside


def _unanalyzed(db, stage, after):
    """The next ``(seq, record, staged formula)`` to analyze, in reading order.

    Names, and the cells that could not be staged, have a record; every plain
    formula is staged. The formulas of supplied workbooks come after them all.
    """
    staged = stage.after(after)
    records = db.execute(
        "SELECT seq,data FROM nodes WHERE seq>? AND seq<=? "
        "AND kind IN ('cell','name') ORDER BY seq LIMIT ?",
        (after, staged[-1].seq if staged else _LATE, stage.BATCH),
    ).fetchall()
    if len(records) == stage.BATCH:
        staged = [item for item in staged if item.seq < records[-1][0]]
    return sorted(
        [
            *((seq, data, None) for seq, data in records),
            *((item.seq, None, item) for item in staged),
        ],
        key=lambda item: item[0],
    )


def _index_dependencies(path, store, metadata, names, links, refs_dir, budget=None):
    """Extract each formula's sources, in reading order, within ``budget``.

    At the budget's deadline the analysis stops after the node in hand: the
    nodes it did not reach keep ``NOT_ANALYZED`` and their sheets are marked
    partial; every value read stays published.
    """
    from linexcel.lazy import _DYNAMIC, VOLATILE_FUNCTIONS, _id, _pattern_signature

    db = store.db
    sheets = metadata["sheets"]
    lookup = {sheet.casefold(): sheet for sheet in sheets}
    partial = {s["name"] for s in metadata["sheetDetails"] if s["status"] != "complete"}
    not_imported = {
        s["name"] for s in metadata["sheetDetails"] if s["status"] == "not_imported"
    }
    from linexcel.external_index import ExternalSources

    unknown: dict[str, Any] = {"formulas": 0, "first": []}
    metadata["unknownReads"] = unknown
    stage = store.stage
    stage.seal()
    in_array = _array_cells(db)
    tables = [
        n for (n,) in db.execute("SELECT DISTINCT name_key FROM table_definitions")
    ]
    # A name or a table spelt like a cell would make two copies of a formula
    # read different things: no formula is then taken for a copy.
    copied = not any(parse_ref(name) for name in (*(n for _, n in names), *tables))
    with tempfile.TemporaryDirectory(
        prefix="linexcel-refs-", dir=store.path.parent
    ) as temporary:
        external_sources = ExternalSources(
            path, store, refs_dir, temporary, links, metadata["dateSystem"]
        )

        def dependency(text, sheet, source_node):
            if text.endswith("#"):
                anchor = parse_ref(text[:-1], default_sheet=sheet)
                declared = (
                    db.execute(
                        "SELECT sheet,r1,c1,r2,c2 FROM array_definitions "
                        "WHERE sheet=? AND anchor=?",
                        (
                            lookup.get((anchor.sheet or "").casefold()),
                            a1(anchor.r1, anchor.c1),
                        ),
                    ).fetchone()
                    if anchor is not None and anchor.ncells == 1
                    else None
                )
                if not declared:
                    raise ValueError(
                        "Spill reference requires a declared array anchor: " + text
                    )
                dep = dependency(text[:-1], sheet, source_node)
                from linexcel.refs import Rect

                # The source extent is verified against the native spill before
                # returning any result; this also works on engines without #.
                source_node.setdefault("resolvedReferences", {})[text] = Rect(
                    *declared
                ).to_a1()
                return dep
            external = external_sources.explicit(text, source_node)
            if external is not None:
                return external
            if source_node.get("external"):
                return external_sources.local(text, source_node)
            prefix, body = split_sheet_prefix(text)
            scope = lookup.get(prefix.casefold()) if prefix is not None else sheet
            name_id = None
            if prefix is None or scope is not None:
                name_id = names.get((scope, body.casefold())) or names.get(
                    (None, body.casefold())
                )
            if name_id:
                return name_id
            from linexcel.static_refs import sheet_span

            span = sheet_span(text, sheets)
            if span is not None:
                if text not in source_node.get("threeDimensionalArguments", []):
                    raise ValueError(
                        "3D references require a direct argument of a supported "
                        "aggregate function: " + text
                    )
                nid = f"sheet-span:{text}"
                members = [
                    dependency(rect.to_a1(), sheet, source_node) for rect in span
                ]
                source_node.setdefault("resolvedReferences", {})[text] = ",".join(
                    rect.to_a1() for rect in span
                )
                store.put(
                    {
                        "id": nid,
                        "kind": "sheet_span",
                        "sheet": None,
                        "reference": text,
                        "sheets": [rect.sheet for rect in span],
                        "cell_count": sum(rect.ncells for rect in span),
                        "dependencies": members,
                        "diagnostics": [],
                    },
                    only_if_absent=True,
                )
                for member in members:
                    stage.edge(member, nid)
                return nid
            from linexcel.structured_refs import resolve_table_reference

            table_selection = (
                resolve_table_reference(
                    store,
                    text,
                    sheet,
                    source_node.get("row"),
                    source_node.get("column"),
                )
                if tables or "[" in text
                else None
            )
            if table_selection is not None:
                table = table_selection.table
                source_node.setdefault("resolvedReferences", {})[text] = (
                    table_selection.rectangle.to_a1()
                )
                required = source_node.setdefault("nativeTables", [])
                if table["sourcePart"] not in required:
                    required.append(table["sourcePart"])
                rect = table_selection.rectangle
            else:
                rect = parse_ref(text, default_sheet=sheet)
            if rect and rect.sheet:
                rect = replace(rect, sheet=lookup.get(rect.sheet.casefold()))
            if (
                rect
                and rect.sheet in sheets
                and (table_selection is not None or "[" not in text)
            ):
                nid = rect.to_a1()
                if (
                    stage.holds(rect.sheet, rect.r1, rect.c1)
                    if rect.ncells == 1
                    else nid in store
                ):
                    return nid
                if rect.ncells == 1:
                    node = {
                        "id": nid,
                        "kind": "input",
                        "sheet": rect.sheet,
                        "cell": a1(rect.r1, rect.c1),
                        "row": rect.r1,
                        "column": rect.c1,
                        "formula": None,
                        "value": None,
                        "cached_value": None,
                        "cache_status": "blank",
                        "provenance": "saved_blank",
                        "dependencies": [],
                        "diagnostics": [],
                    }
                else:
                    assert rect.sheet is not None
                    array_anchors = [
                        _id(rect.sheet, row[0])
                        for row in db.execute(
                            "SELECT anchor FROM array_definitions WHERE sheet=? "
                            "AND r1<=? AND r2>=? AND c1<=? AND c2>=?",
                            (rect.sheet, rect.r2, rect.r1, rect.c2, rect.c1),
                        )
                    ]
                    node = {
                        "id": nid,
                        "kind": "range",
                        "sheet": rect.sheet,
                        "reference": text,
                        "bounds": [rect.r1, rect.c1, rect.r2, rect.c2],
                        "cell_count": rect.ncells,
                        "dependencies": array_anchors,
                        "diagnostics": [],
                    }
                if rect.sheet in not_imported:
                    node["diagnostics"].append(SHEET_NOT_IMPORTED)
                elif rect.sheet in partial:
                    node["diagnostics"].append(SHEET_INCOMPLETE)
                store.put(node, only_if_absent=True)
                for member in node["dependencies"]:
                    stage.edge(member, nid)
                return nid
            nid = f"unresolved:{sheet or '*'}:{text}"
            store.put(
                {
                    "id": nid,
                    "kind": "unresolved",
                    "sheet": sheet,
                    "reference": text,
                    "dependencies": [],
                    "diagnostics": [f"Unresolved dependency: {text}"],
                },
                only_if_absent=True,
            )
            return nid

        def bind(text, sheet):
            dependency(text, sheet, {})

        try:
            # New blank/range nodes have no formulas. A keyset cursor stays bounded
            # and remains valid across commits and node updates.
            last = batches = 0
            stopped = False
            while not stopped:
                batch = _unanalyzed(db, stage, last)
                if not batch:
                    break
                for seq, data, staged in batch:
                    if budget is not None:
                        budget.unwritten = stage.waiting
                        if budget.analysis_exhausted():
                            stopped = True
                            break
                    last = seq
                    parsed, local = [], None
                    if staged is None:
                        node = _unpack(data)
                    else:
                        stage.waiting -= 1
                        if (
                            copied
                            and not in_array(
                                stage.sheets[staged.sheet].name, staged.row, staged.col
                            )
                            and stage.write_copy(staged, bind)
                        ):
                            continue
                        node = stage.node(staged)
                    node["diagnostics"] = _without_not_analyzed(node["diagnostics"])
                    if node["kind"] == "cell" and in_array(
                        node["sheet"], node["row"], node["column"]
                    ):
                        region = db.execute(
                            (
                                "SELECT 1 FROM arrays WHERE sheet=? "
                                "AND ? BETWEEN r1 AND r2 AND ? "
                                "BETWEEN c1 AND c2 LIMIT 1"
                            ),
                            (node["sheet"], node["row"], node["column"]),
                        ).fetchone()
                        declared = db.execute(
                            "SELECT r1,c1,r2,c2 FROM array_definitions "
                            "WHERE sheet=? AND anchor=?",
                            (node["sheet"], node["cell"]),
                        ).fetchone()
                        if declared:
                            node["arrayBounds"] = list(declared)
                        elif region:
                            node["diagnostics"].append(
                                "Cell belongs to an unsupported array/data-table "
                                "result region."
                            )
                    try:
                        parsed = formula_tokens(node["formula"])
                        tokens = list(parsed)
                        local = _index_local_tokens(tokens, node)
                        if any(
                            t.type == "FUNC"
                            and t.subtype == "OPEN"
                            and t.value[:-1].upper().removeprefix("_XLFN.")
                            in {"INDIRECT", "OFFSET"}
                            for t in tokens
                        ):
                            from linexcel.dynamic_refs import rewrite_dynamic_formula
                            from linexcel.lazy import _binding_expression

                            def resolve_dynamic(reference, current_sheet):
                                member = dependency(reference, current_sheet, node)
                                resolved = store[member]
                                # A formula the analysis has not reached yet
                                # carries NOT_ANALYZED until it does: its
                                # source text is read as it was before.
                                resolved["diagnostics"] = _without_not_analyzed(
                                    resolved.get("diagnostics", [])
                                )
                                expression = _binding_expression(resolved)
                                problems = resolved.get("diagnostics", [])
                                if expression is None or problems:
                                    message = (
                                        "Unresolved dynamic source reference: "
                                        + reference
                                    )
                                    if only_import_incomplete(problems):
                                        message += f". {problems[0]}"
                                    raise ValueError(message)
                                if member not in node["dependencies"]:
                                    node["dependencies"].append(member)
                                stage.edge(member, node["id"])
                                return resolved, expression

                            try:
                                if node.get("external") or node["kind"] == "name":
                                    raise ValueError(
                                        "Dynamic references in external sources or "
                                        "defined names require additional "
                                        "binding context."
                                    )
                                plan = rewrite_dynamic_formula(
                                    node["formula"],
                                    node["sheet"],
                                    node["row"],
                                    node["column"],
                                    resolve_dynamic,
                                )
                                node["evaluationFormula"] = plan.formula
                                node["dynamicReferences"] = plan.evidence
                                node["volatile"] = True
                                rewritten = formula_tokens(plan.formula)
                                local.update(_index_local_tokens(rewritten, node))
                                tokens += rewritten
                            except ValueError as exc:
                                node["diagnostics"].append(str(exc))
                                node.setdefault("capabilityDiagnostics", []).append(
                                    {
                                        "feature": "dynamic_references",
                                        "code": "dynamic_reference_unresolved",
                                        "message": str(exc),
                                    }
                                )
                        from linexcel.static_refs import aggregate_arguments

                        eligible = aggregate_arguments(tokens)
                        spans = {}
                        for position, token in enumerate(tokens):
                            if token.type == "OPERAND" and token.subtype == "RANGE":
                                qualifier, _ = split_sheet_prefix(token.value)
                                if (
                                    qualifier
                                    and ":" in qualifier
                                    and "[" not in qualifier
                                ):
                                    spans[token.value] = (
                                        spans.get(token.value, True)
                                        and position in eligible
                                    )
                        if spans:
                            node["threeDimensionalArguments"] = [
                                value for value, valid in spans.items() if valid
                            ]
                        for token in tokens:
                            if token in local:
                                continue
                            if token.type == "FUNC" and token.subtype == "OPEN":
                                function = (
                                    token.value[:-1].upper().removeprefix("_XLFN.")
                                )
                                if function in VOLATILE_FUNCTIONS:
                                    node["volatile"] = True
                                if function in _DYNAMIC:
                                    node["diagnostics"].append(
                                        "Dynamic/workbook-sensitive dependency: "
                                        f"{function}"
                                    )
                            end = _computed_range_end(token)
                            if end is not None:
                                # ``INDEX(A:A,1):INDEX(C:C,9)`` reads column B,
                                # which neither end names.
                                function = token.value.rpartition(":")[2]
                                written = f"{end or '…'}:{function}…)"
                                message = (
                                    "Reads all between two references, one of which "
                                    f"is computed: {written}"
                                )
                                node["diagnostics"].append(message)
                                node.setdefault("capabilityDiagnostics", []).append(
                                    {
                                        "code": "reference_unresolved",
                                        "feature": "computed_ranges",
                                        "reference": written,
                                        "message": message,
                                    }
                                )
                            reference = end or token.value
                            if end or (
                                token.type == "OPERAND" and token.subtype == "RANGE"
                            ):
                                try:
                                    dep = dependency(reference, node.get("sheet"), node)
                                except Exception as exc:
                                    raise_storage_failure(exc)
                                    # Each reference is extracted on its own: a
                                    # failure names that reference and keeps the
                                    # later ones. The diagnostic still refuses
                                    # calculation of this formula.
                                    from linexcel.structured_refs import (
                                        TableReferenceError,
                                    )

                                    if isinstance(exc, TableReferenceError):
                                        code, feature = exc.code, "structured_tables"
                                        message = str(exc)
                                    else:
                                        code = "reference_unresolved"
                                        feature = _reference_feature(reference)
                                        message = (
                                            f"Reference {reference} could not be "
                                            f"resolved: {exc}"
                                        )
                                    node.setdefault("capabilityDiagnostics", []).append(
                                        {
                                            "code": code,
                                            "feature": feature,
                                            "reference": reference,
                                            "message": message,
                                        }
                                    )
                                    node["diagnostics"].append(message)
                                    continue
                                node.setdefault("reference_bindings", {})[reference] = (
                                    dep
                                )
                                if dep not in node["dependencies"]:
                                    node["dependencies"].append(dep)
                                stage.edge(dep, node["id"])
                    except Exception as exc:
                        raise_storage_failure(exc)
                        node["diagnostics"].append(f"{UNPARSED}: {exc}")
                    if node["kind"] == "cell":
                        signature, spelling, reason = _pattern_signature(
                            node, store, parsed, local or set()
                        )
                        identity = ["copied-r1c1-v1", node["sheet"], spelling]
                        if reason:
                            identity += ["isolated", node["id"], node["formula"]]
                        key = (
                            "formula-sha256:"
                            + hashlib.sha256(_dump(identity).encode()).hexdigest()
                        )
                        node["patternId"] = key
                        group = {
                            "id": key,
                            "sheet": node["sheet"],
                            "signature": signature,
                            "status": "isolated" if reason else "canonical",
                            "diagnostics": [reason] if reason else [],
                            "representativeId": node["id"],
                            "representativeFormula": node["formula"],
                        }
                        stage.count_member(group)
                    if _reads_unknown(node) and not node.get("external"):
                        unknown["formulas"] += 1
                        if len(unknown["first"]) < 3:
                            unknown["first"].append(node["id"])
                    if staged is None:
                        store.put(node)
                    else:
                        stage.write(staged, node, group, parsed, local)
                stage.flush()
                batches += 1
                if batches % 8 == 0:
                    _read_in_transaction(db)
            if stopped:
                # Their values stay, and say that their sources are unknown.
                written_to = last
                while left := stage.after(written_to):
                    for staged in left:
                        stage.waiting -= 1
                        stage.write_unanalyzed(staged)
                    stage.flush()
                    _read_in_transaction(db)
                    written_to = left[-1].seq
                _not_analyzed(store, metadata, last)
            store.finish_stage()
            db.commit()
            _index_rows(db)
            # Arrays can include saved literal-looking cells. Mark them in the
            # index so target closures refuse cached array results consistently.
            for sheet, r1, c1, r2, c2 in db.execute("SELECT * FROM arrays"):
                for row in db.execute(
                    (
                        "SELECT data,pattern_id FROM nodes WHERE sheet=? "
                        "AND row BETWEEN ? "
                        "AND ? AND col BETWEEN ? AND ? AND kind='input'"
                    ),
                    (sheet, r1, r2, c1, c2),
                ):
                    node = store._decode(row)
                    definition = db.execute(
                        "SELECT anchor FROM array_definitions WHERE sheet=? "
                        "AND r1=? AND c1=? AND r2=? AND c2=?",
                        (sheet, r1, c1, r2, c2),
                    ).fetchone()
                    member = store.implicit_array_member(node["id"])
                    if member and member.get("arrayOwnershipUnknown"):
                        _unknown_array_owner(node, persisted=True)
                    elif definition:
                        anchor_id = _id(sheet, definition[0])
                        node.update(
                            kind="array_result",
                            arrayAnchor=anchor_id,
                            dependencies=[anchor_id],
                        )
                        db.execute(
                            "INSERT OR IGNORE INTO edges VALUES (?,?)",
                            (anchor_id, node["id"]),
                        )
                    else:
                        node["diagnostics"].append(
                            "Cell belongs to an unsupported array/data-table "
                            "result region."
                        )
                    store.put(node)
            db.commit()
        finally:
            external_sources.close()


def build_index(
    path: Path,
    index_path: Path,
    refs_dir: Path | None = None,
    *,
    filename: str | None = None,
    budget: ImportBudget | None = None,
) -> dict:
    """Publish a disk index atomically; preserve any previous index on failure.

    With a ``budget``, sheets the import cannot read within it are published
    as not imported, with their reason, instead of failing the whole import.
    """
    path, index_path = Path(path), Path(index_path)
    index_path.parent.mkdir(parents=True, exist_ok=True)
    handle, temporary = tempfile.mkstemp(
        prefix=index_path.name + ".", suffix=".building", dir=index_path.parent
    )
    os.close(handle)
    temp_path = Path(temporary)
    try:
        with WorkbookIndex(temp_path, writable=True) as store:
            _schema(store.db)
            from linexcel.macros import OLE_MAGIC, index_vba

            with path.open("rb") as source:
                macro_only = source.read(8).startswith(OLE_MAGIC) or (
                    (filename or path.name).lower().endswith(".xlam")
                )
            import time

            started = time.perf_counter()
            marks = {}

            def mark(phase, since):
                now = time.perf_counter()
                marks[phase] = now - since
                return now

            if macro_only:
                metadata: dict[str, Any] = {
                    "sheets": [],
                    "sheetDetails": [],
                    "diagnostics": [],
                    "macroOnly": True,
                }
                _index_rows(store.db)
                timings: dict[str, Any] = {
                    "bytesRead": 0,
                    "bytesTotal": 0,
                    "readStopped": False,
                    "formulasRead": 0,
                    "valuesRead": 0,
                }
                now = mark("reading", started)
                now = mark("dependencies", now)
            else:
                metadata, names, links = _read_source(path, store, budget)
                timings = metadata.pop("importTimings")
                now = mark("reading", started)
                _index_dependencies(
                    path, store, metadata, names, links, refs_dir, budget
                )
                now = mark("dependencies", now)
            from linexcel.link_facts import index_facts

            index_facts(path, store, metadata)
            now = mark("facts", now)
            metadata["vba"] = index_vba(store, path, refs_dir, filename=filename)
            now = mark("vba", now)
            from linexcel.data_regions import REGION_MIN_CELLS, index_regions

            values = {s["name"]: s["inputs"] for s in metadata["sheetDetails"]}
            fits = None if budget is None else budget.regions_fit

            def describe(sheet):
                # A sheet too small for a region costs nothing to look at.
                count = values.get(sheet, 0)
                return count < REGION_MIN_CELLS or fits is None or fits(count)

            metadata["dataRegions"] = index_regions(
                store, None if budget is None else describe
            )
            now = mark("regions", now)
            skipped = set(metadata["dataRegions"].get("skipped", {}).get("sheets", []))
            unanalyzed = sum(
                s.get("unanalyzedFormulas", 0) for s in metadata["sheetDetails"]
            )
            timings.update(
                {phase: round(seconds, 3) for phase, seconds in marks.items()},
                rest=round(marks["facts"] + marks["vba"], 3),
                formulasAnalyzed=max(0, timings["formulasRead"] - unanalyzed),
                formulasNotAnalyzed=unanalyzed,
                regionValues=sum(
                    count for sheet, count in values.items() if sheet not in skipped
                ),
                regionSheetsSkipped=len(skipped),
            )
            metadata["importTimings"] = timings
            if budget is not None and (timings["readStopped"] or unanalyzed or skipped):
                proposal = budget.proposal(timings)
                if proposal is not None:
                    proposal["cause"] = [
                        cause
                        for cause, applies in (
                            ("reading", timings["readStopped"]),
                            ("analysis", unanalyzed > 0),
                            ("regions", bool(skipped)),
                        )
                        if applies
                    ]
                    metadata["importEstimate"] = proposal
            metadata["diagnostics"].extend(
                {"phase": "VBA", "message": warning}
                for warning in metadata["vba"]["warnings"]
            )
            inventory = store.node_inventory()
            counts: dict[str, int] = {}
            for _, kind, count in sorted(inventory, key=lambda item: item[1]):
                counts[kind] = counts.get(kind, 0) + count
            per_sheet = {}
            for sheet, kind, count in inventory:
                per_sheet.setdefault(sheet or "defined names", {})[kind] = count
            pattern_count, copied, copied_cells = store.db.execute(
                "SELECT count(*),coalesce(sum(member_count>1),0),coalesce(sum(CASE "
                "WHEN member_count>1 THEN member_count ELSE 0 END),0) FROM patterns"
            ).fetchone()
            metadata.update(
                schemaVersion=SCHEMA_VERSION,
                mode="structural",
                evaluated=False,
                lazy=True,
                storage="sqlite",
                filename=filename or path.name,
                sha256=file_sha256(path),
                nodeCount=sum(counts.values()),
                nodeCounts=counts,
                perSheetCounts=per_sheet,
                sheetNodeCounts={s: sum(c.values()) for s, c in per_sheet.items()},
                formulaCount=counts.get("cell", 0),
                inputCount=counts.get("input", 0),
                patternCount=pattern_count,
                formulaPatternCount=pattern_count,
                copiedPatternCount=copied,
                copiedFormulaCells=copied_cells,
                edgeCount=store.db.execute("SELECT count(*) FROM edges").fetchone()[0],
                status="partial" if metadata["diagnostics"] else "complete",
                reference_files=sorted(
                    p.name for p in refs_dir.iterdir() if p.is_file()
                )
                if refs_dir and refs_dir.is_dir()
                else [],
                patternSemantics=(
                    "Sheet-local copied-formula signatures: A1 references "
                    "become relative "
                    "R1C1 offsets with absolute/mixed anchors preserved. Names retain "
                    "their scope, strings and operators retain their tokens. Formulas "
                    "with structural diagnostics or ambiguous references "
                    "remain isolated. Groups describe matching templates, "
                    "not equal values or proof of a "
                    "historical copy action. Member ranges tile actual cells without "
                    "filling gaps. No formula evaluation at import."
                ),
                contextSemantics=(
                    "Literal nearby text snippets, not inferred labels. "
                    "At most one text "
                    "cell within four cells left/above, each capped at 240 characters. "
                    "Formula and calculation inputs are never truncated by this "
                    "presentation limit."
                ),
                limits=[
                    *(
                        [
                            "Add-in source report: worksheet cells, values and formula "
                            "evaluation are not analyzed."
                        ]
                        if macro_only
                        else []
                    ),
                    "VBA relations are static source heuristics; "
                    "macros are never executed.",
                    (
                        "Local declared table references resolve to exact source "
                        "regions. Supplied external files support bounded source "
                        "formula/range/name closures. Dynamic references require "
                        "established source address expressions; unresolved "
                        "contexts are refused. See the versioned capability registry."
                    ),
                    (
                        "Range members are expanded sparsely only for "
                        "requested calculations."
                    ),
                    "A missing saved formula value is unknown, never zero.",
                    (
                        "Browser pages and graphs are bounded views "
                        "of the complete disk "
                        "index."
                    ),
                ],
            )
            from linexcel.capabilities import capability_registry

            metadata["capabilities"] = capability_registry()
            metadata["tableCount"] = store.db.execute(
                "SELECT count(*) FROM table_definitions"
            ).fetchone()[0]
            # Up to the metadata; the commit and the publication follow.
            timings["total"] = round(time.perf_counter() - started, 3)
            store.db.execute(
                "INSERT INTO metadata VALUES ('meta',?)", (_dump(metadata),)
            )
            store.db.execute(
                "INSERT OR REPLACE INTO metadata VALUES ('schemaVersion',?)",
                (str(SCHEMA_VERSION),),
            )
            store.db.commit()
        # Nothing is synchronized while the file is built, since a failure
        # discards it: it must be on the disk before it replaces another.
        with temp_path.open("r+b") as built:
            os.fsync(built.fileno())
        os.replace(temp_path, index_path)
    finally:
        temp_path.unlink(missing_ok=True)
    return graph_page(index_path)


def get_node(index_path: Path, node_id: str) -> dict | None:
    with WorkbookIndex(index_path) as store:
        return store.node(node_id)


#: An address as it is being typed: nothing yet, ``$``, ``B``, ``$B$``,
#: ``B15``, ``B15:``, ``$B$15:$C$2``. A row alone is not one. ASCII digits
#: only, as the ``\d`` of the page's own reader.
_TYPED_ADDRESS = re.compile(
    r"\$?(?:[A-Za-z]{1,3}\$?[0-9]*)?(?::\$?(?:[A-Za-z]{1,3}\$?[0-9]*)?)?"
)


def _search_reference(query: str, sheets) -> str | None:
    """The node id, or start of one, that a search names; None if it names none.

    A person types a reference the way they read it: without the quotes its
    sheet needs, with the ``$`` of a formula, in lower case, or only its
    beginning. The sheet must be one of ``sheets``, compared without case.
    ``app.html`` reads a query the same way (``referenceQuery``).

    >>> sheets = ["Cross Refs", "O'Brien's Café", "Data"]
    >>> _search_reference("Cross Refs!B15", sheets)
    "'Cross Refs'!B15"
    >>> _search_reference("cross refs!$b$15", sheets)
    "'Cross Refs'!B15"
    >>> _search_reference("Cross Refs!B", sheets)
    "'Cross Refs'!B"
    >>> _search_reference("Cross Refs!", sheets)
    "'Cross Refs'!"
    >>> _search_reference("O'Brien's Café!B3", sheets)
    "'O''Brien''s Café'!B3"
    >>> _search_reference("'O''Brien''s Café'!$B$3", sheets)
    "'O''Brien''s Café'!B3"
    >>> _search_reference("'Data'!a1:$B$2", sheets)
    'Data!A1:B2'
    >>> [_search_reference(q, sheets) for q in ("Data!12", "Dat!A1", "=Data!A1*2")]
    [None, None, None]
    """
    from linexcel.refs import quote_sheet

    name, bang, address = query.rpartition("!")
    if not bang or not name or not _TYPED_ADDRESS.fullmatch(address):
        return None
    # A sheet name never starts or ends with an apostrophe: these quote it.
    if len(name) > 1 and name[0] == name[-1] == "'":
        name = name[1:-1].replace("''", "'")
    folded = name.lower()
    sheet = next((s for s in sheets if s.lower() == folded), None)
    if sheet is None:
        return None
    return quote_sheet(sheet) + "!" + address.replace("$", "").upper()


def _like_pattern(text: str) -> str:
    """``%text%`` for ``LIKE … ESCAPE '\\'``, its metacharacters escaped."""
    return (
        "%" + text.replace("\\", "\\\\").replace("%", "\\%").replace("_", "\\_") + "%"
    )


class InvalidCursorError(ValueError):
    """Raised when a pagination cursor is malformed or belongs to another query."""


class StaleCursorError(ValueError):
    """Raised when the workbook index changed after a pagination cursor was issued."""


class ReadStoppedError(Exception):
    """Raised when the caller of ``graph_page`` no longer wants its answer."""


_CURRENCY_SYMBOLS = frozenset("€$£¥")
_DIGIT_SIGN = re.compile(r"[0-9][+-]")
_NUM_TEXT_CHARS = frozenset("0123456789.+-e")
_TEXT_STORAGE_TYPES = frozenset({"s", "str", "inlineStr"})
_FORMULA_KINDS = frozenset({"cell", "array_result"})
MAX_LABEL_SOURCES = 2000
MAX_TABLE_LABEL_CELLS = 500
#: Cells whose labels one search reads, over all the labels, tables and names
#: it matches: about a second of work, however large the workbook is.
MAX_LABEL_CANDIDATES = 10_000
MAX_CURSOR_CHARS = 512


def _cursor_digest(*parts) -> str:
    return hashlib.sha256(
        json.dumps(parts, ensure_ascii=False, separators=(",", ":")).encode()
    ).hexdigest()[:16]


def _encode_page_cursor(query_digest: str, revision_digest: str, offset: int) -> str:
    seal = _cursor_digest(query_digest, revision_digest, offset)
    raw = json.dumps(
        [query_digest, revision_digest, offset, seal], separators=(",", ":")
    )
    return "s1." + base64.urlsafe_b64encode(raw.encode()).decode().rstrip("=")


def _decode_page_cursor(
    cursor: str, expected_query: str, expected_revision: str
) -> int:
    if (
        not isinstance(cursor, str)
        or len(cursor) > MAX_CURSOR_CHARS
        or not cursor.startswith("s1.")
    ):
        raise InvalidCursorError("Curseur de pagination invalide")
    text = cursor[3:]
    try:
        padded = text + "=" * (-len(text) % 4)
        payload = json.loads(base64.urlsafe_b64decode(padded))
        if not isinstance(payload, list) or len(payload) != 4:
            raise ValueError
        q_dig, r_dig, offset, seal = payload
        if (
            not isinstance(q_dig, str)
            or not isinstance(r_dig, str)
            or not isinstance(offset, int)
            or isinstance(offset, bool)
            or offset < 0
            or seal != _cursor_digest(q_dig, r_dig, offset)
        ):
            raise ValueError
    except (ValueError, TypeError, RecursionError):
        raise InvalidCursorError("Curseur de pagination invalide") from None
    if q_dig != expected_query:
        raise InvalidCursorError("Ce curseur correspond à une autre recherche")
    if r_dig != expected_revision:
        raise StaleCursorError(
            "L’index a changé depuis l’émission de ce curseur ; "
            "relancez la recherche depuis la première page"
        )
    return offset


def _search_numeric_ranges(query: str) -> list[tuple[float, float]]:
    """Numeric value bounds for workspace search, with optional currency symbols."""
    from linexcel.catalog_query import displayed_numbers

    text = query.strip()
    if not text:
        return []
    ranges = displayed_numbers(text)
    if ranges:
        return ranges
    stripped = text
    if stripped and stripped[0] in _CURRENCY_SYMBOLS:
        stripped = stripped[1:].lstrip()
    if stripped and stripped[-1] in _CURRENCY_SYMBOLS:
        stripped = stripped[:-1].rstrip()
    if stripped and stripped != text:
        return displayed_numbers(stripped)
    return []


def _node_numeric_value(search_value: str | None) -> float | None:
    """Parse ``nodes.search_value`` as a finite float, rejecting dates and text."""
    if (
        not search_value
        or not _numeric_search_value(search_value)
        or _DIGIT_SIGN.search(search_value)
    ):
        return None
    try:
        value = float(search_value)
    except ValueError:
        return None
    return value if math.isfinite(value) else None


class _WorstFirst:
    """Heap element ordering the worst rank key at index 0 for bounded top-k."""

    __slots__ = ("rank", "node_id", "loader", "stale")

    def __init__(self, rank: tuple, node_id: str, loader):
        self.rank = rank
        self.node_id = node_id
        self.loader = loader
        self.stale = False

    def __lt__(self, other: _WorstFirst) -> bool:
        return self.rank > other.rank


class _BoundedTopK:
    """Keep at most ``limit`` best-ranked unique node ids in O(limit) memory.

    A better rank for an id already kept adds an entry and marks the former
    one stale; a stale entry leaves when it reaches the top. The top is never
    stale between two calls, so it is the worst rank kept.
    """

    def __init__(self, limit: int):
        self.limit = max(0, limit)
        self._heap: list[_WorstFirst] = []
        self._by_id: dict[str, _WorstFirst] = {}

    def offer(self, rank: tuple, node_id: str, loader) -> None:
        if self.limit <= 0:
            return
        existing = self._by_id.get(node_id)
        if existing is not None:
            if rank >= existing.rank:
                return
            existing.stale = True
        elif len(self._by_id) >= self.limit:
            if rank >= self._heap[0].rank:
                return
            del self._by_id[heapq.heappop(self._heap).node_id]
        entry = self._by_id[node_id] = _WorstFirst(rank, node_id, loader)
        heapq.heappush(self._heap, entry)
        while self._heap[0].stale:
            heapq.heappop(self._heap)

    def would_reject_row(self, tier: int, sub: int, s_ord: int, row: int) -> bool:
        if self.limit <= 0:
            return True
        if len(self._by_id) < self.limit:
            return False
        return (tier, sub, s_ord, row) > self._heap[0].rank[:4]

    def sorted_entries(self) -> list[_WorstFirst]:
        return sorted(self._by_id.values(), key=lambda item: item.rank)


def _filters(sheet=None, query=None, kind=None, reference=None, num_ranges=None):
    """``WHERE`` clause and values of a node search.

    ``reference`` is what ``_search_reference`` read in ``query``: ids and
    formulas are searched for it as well, the text typed stays searched for
    in formulas and values. ``num_ranges`` adds numeric bounds over saved
    values so formatted or rounded numbers match their cells.
    """
    conditions, values = [], []
    if sheet:
        conditions.append("sheet=?")
        values.append(sheet)
    if kind:
        conditions.append("kind=?")
        values.append(kind)
    if query:
        # Literal substring search, with SQL metacharacters escaped.
        searched = ("id", "formula", "search_value")
        if reference and reference != query:
            searched = (("id", reference), ("formula", reference)) + tuple(
                (column, query) for column in searched[1:]
            )
        else:
            searched = tuple((column, query) for column in searched)
        clauses = [f"{column} LIKE ? ESCAPE '\\'" for column, _ in searched]
        values += [_like_pattern(text) for _, text in searched]
        if num_ranges:
            num_clause = " OR ".join(
                "CAST(search_value AS REAL) BETWEEN ? AND ?" for _ in num_ranges
            )
            clauses.append(
                "(search_value GLOB '*[0-9]*' "
                "AND search_value NOT GLOB '*[^0-9.eE+-]*' "
                "AND search_value NOT GLOB '*[0-9][+-]*' "
                f"AND ({num_clause}))"
            )
            values += [bound for pair in num_ranges for bound in pair]
        conditions.append("(" + " OR ".join(clauses) + ")")
    return " WHERE " + " AND ".join(conditions) if conditions else "", values


def _array_edge_filter(store, *, schema="main"):
    """Reject old chosen-owner edges using coordinates, never decoded cells.

    Ordinary formula targets skip the lookup. Array-result targets stop at the
    second containing declaration; the sheet key bounds the declaration scan.
    """
    if not store.db.execute(
        "SELECT 1 FROM sqlite_master WHERE name='array_definitions'"
    ).fetchone():
        return "1"
    return (
        "(t.kind<>'array_result' OR NOT EXISTS ("
        f"SELECT 1 FROM {schema}.array_definitions a WHERE a.sheet=t.sheet "
        "AND a.r1<=t.row AND a.r2>=t.row AND a.c1<=t.col AND a.c2>=t.col "
        "LIMIT 1 OFFSET 1))"
    )


def _edge_count(store):
    total = store.db.execute("SELECT count(*) FROM edges").fetchone()[0]
    condition = _array_edge_filter(store)
    if condition != "1":
        # Keep the ordinary-workbook count fast: only array-result targets use
        # the geometry check, via nodes_kind and edges_target, without blobs.
        total -= store.db.execute(
            "SELECT count(*) FROM nodes t JOIN edges e ON e.target=t.id "
            f"WHERE t.kind='array_result' AND NOT {condition}"
        ).fetchone()[0]
    return total


def _with_source_kinds(store, rows):
    """Edge rows ``(source, target, source kind, target kind)``.

    The source kind comes from a ``LEFT JOIN`` on ``nodes``: an input source
    that is a grid cell has none there. An edge whose source is neither a
    node nor a grid cell is left out, as an inner join left it out before.
    """
    for source, target, source_kind, target_kind in rows:
        if source_kind is None:
            if store._grid_cell(source) is None:
                continue
            source_kind = "input"
        yield source, target, source_kind, target_kind


def _edges_for_nodes(store, ids):
    from linexcel.macros import static_edge_record

    if not ids:
        return []
    placeholders = ",".join("?" for _ in ids)
    rows = store.db.execute(
        "SELECT e.source,e.target,s.kind,t.kind FROM edges e "
        "LEFT JOIN nodes s ON s.id=e.source JOIN nodes t ON t.id=e.target "
        f"WHERE e.target IN ({placeholders}) "
        f"AND e.source IN ({placeholders}) AND {_array_edge_filter(store)} "
        "ORDER BY e.source,e.target",
        ids + ids,
    )
    return [
        static_edge_record(s, t, sk, tk)
        for s, t, sk, tk in _with_source_kinds(store, rows)
    ]


def _pattern(store, row, member_limit=MAX_PAGE_SIZE):
    from linexcel.lazy import _member_ranges

    data, count = row
    group = json.loads(data)
    members = [
        {"id": n, "row": r, "column": c}
        for n, r, c in store.db.execute(
            "SELECT id,row,col FROM nodes WHERE pattern_id=? ORDER BY row,col LIMIT ?",
            (group["id"], member_limit),
        )
    ]
    group.update(
        memberCount=count,
        memberIds=[n["id"] for n in members],
        ranges=_member_ranges(members) if members else [],
        membersTruncated=count > len(members),
    )
    return group


def _search_ranked(
    store: WorkbookIndex,
    *,
    query: str,
    reference: str | None,
    sheet: str | None,
    kind: str | None,
    offset: int,
    limit: int,
    check: Callable[[], None],
) -> tuple[list[dict], int, bool]:
    """Bounded, ranked workspace search over ids, formulas, values and nearbyLabels.

    Reads each grid cell at most once, keeps at most ``offset + limit`` ranked
    items in memory, expands exact-text labels ahead of substring labels, and
    reports ``partial=True`` whenever a label or table expansion cap is reached.
    """
    from linexcel.cell_labels import MAX_BLANK_RUN, SCAN_DISTANCE
    from linexcel.cell_labels import _text as _label_text
    from linexcel.refs import num_to_col

    num_ranges = _search_numeric_ranges(query)
    exact_targets = [(lo + hi) / 2.0 for lo, hi in num_ranges]
    like = _like_search(query)
    like_id = _like_search(reference or query)
    needle = _ascii_lower(query)
    stripped_needle = _ascii_lower(query.strip())
    id_needle = _ascii_lower(reference or query)
    digits = any(c.isdigit() for c in id_needle)

    _, layout_sheets = store._layout_info()
    sheet_order: dict[str | None, int] = {}
    for name in (*(store.meta.get("sheets") or []), *layout_sheets):
        if name not in sheet_order:
            sheet_order[name] = len(sheet_order)
    fallback_sheet_ord = len(sheet_order)

    def _is_exact_num(val: float | None) -> bool:
        return val is not None and any(
            abs(val - target) <= max(1e-9, abs(target) * 1e-12)
            for target in exact_targets
        )

    def _in_num_ranges(val: float | None) -> bool:
        return val is not None and any(lo <= val <= hi for lo, hi in num_ranges)

    def _rank_key(
        *,
        node_id: str,
        node_kind: str,
        node_sheet: str | None,
        row: int | None,
        col: int | None,
        source_flag: int,
        seq: int,
        is_text_input: bool,
        is_exact_text: bool = False,
        is_exact_label: bool = False,
        is_row_or_name_label: bool = False,
        is_label_match: bool = False,
        is_exact_num: bool = False,
        is_num_match: bool = False,
    ) -> tuple:
        if reference is not None and node_id == reference:
            tier, sub = 0, 0
        elif reference is not None and node_id.startswith(reference):
            tier, sub = 0, 1
        elif node_kind in _FORMULA_KINDS:
            tier = 1
            if is_exact_label and is_row_or_name_label:
                sub = 0
            elif is_exact_label:
                sub = 1
            elif is_exact_num:
                sub = 2
            elif is_label_match and is_row_or_name_label:
                sub = 3
            elif is_num_match:
                sub = 4
            else:
                sub = 5
        elif node_kind == "input" and is_text_input:
            tier = 3
            sub = 0 if is_exact_text else 1
        else:
            tier = 2
            if (node_kind == "name" and is_exact_text) or (
                is_exact_label and is_row_or_name_label
            ):
                sub = 0
            elif is_exact_num:
                sub = 1
            elif is_label_match or is_num_match:
                sub = 2
            else:
                sub = 3
        s_ord = sheet_order.get(node_sheet, fallback_sheet_ord)
        return (tier, sub, s_ord, row or 0, col or 0, source_flag, seq, node_id)

    def _node_loader(nid: str):
        def load():
            row = store.db.execute(
                "SELECT data,pattern_id FROM nodes WHERE id=?", (nid,)
            ).fetchone()
            return store._decode(row, context=True)

        return load

    def _grid_loader(s: str, r: int, c: int, raw: tuple):
        return lambda: store._finish(store._grid_node(s, r, c, raw), None, context=True)

    topk = _BoundedTopK(offset + limit)
    total = 0
    exact_sources: list[tuple[str, int, int]] = []
    sub_sources: list[tuple[str, int, int]] = []
    label_source_seen: set[tuple[str, int, int]] = set()
    label_cap_hit = False
    table_cap_hit = False
    candidates = 0
    candidate_cap_hit = False

    def _record_label_source(
        s: str | None, r: int | None, c: int | None, exact: bool = False
    ) -> None:
        nonlocal label_cap_hit
        if s is None or r is None or c is None:
            return
        key = (s, r, c)
        if key in label_source_seen:
            return
        bucket = exact_sources if exact else sub_sources
        if len(bucket) >= MAX_LABEL_SOURCES:
            label_cap_hit = True
            return
        label_source_seen.add(key)
        bucket.append(key)

    # Pass 1: Direct matches from the ``nodes`` table.
    where, args = _filters(sheet, query, kind, reference, num_ranges=num_ranges)
    for (
        seq,
        nid,
        nkind,
        nsheet,
        nrow,
        ncol,
        formula,
        search_value,
        input_blob,
    ) in _checked(
        store.db.execute(
            "SELECT seq,id,kind,sheet,row,col,formula,search_value,"
            "CASE WHEN kind='input' THEN data ELSE NULL END "
            "FROM nodes" + where,
            args,
        ),
        check,
    ):
        is_text_input = False
        is_exact_text = False
        if nkind == "input" and input_blob is not None:
            unpacked = _unpack(input_blob)
            raw_val = unpacked.get("value")
            if (
                not unpacked.get("formula")
                and unpacked.get("sourceDataType") in _TEXT_STORAGE_TYPES
                and isinstance(raw_val, str)
            ):
                is_text_input = True
                if needle in _ascii_lower(raw_val):
                    is_exact_text = _ascii_lower(raw_val.strip()) == stripped_needle
                    if _label_text(raw_val) is not None:
                        _record_label_source(nsheet, nrow, ncol, is_exact_text)
        elif nkind == "name":
            short = nid.rsplit(":", 1)[-1]
            is_exact_text = _ascii_lower(short) == stripped_needle

        num_val = (
            None
            if is_text_input or not num_ranges
            else _node_numeric_value(search_value)
        )
        is_num_match = _in_num_ranges(num_val)
        if num_ranges and not (
            like_id(nid)
            or (
                formula is not None
                and (like(formula) or (reference is not None and like_id(formula)))
            )
            or (search_value is not None and like(search_value))
            or is_num_match
        ):
            continue
        is_exact_num = is_num_match and _is_exact_num(num_val)
        total += 1
        rank = _rank_key(
            node_id=nid,
            node_kind=nkind,
            node_sheet=nsheet,
            row=nrow,
            col=ncol,
            source_flag=0,
            seq=seq,
            is_text_input=is_text_input,
            is_exact_text=is_exact_text,
            is_exact_num=is_exact_num,
            is_num_match=is_num_match,
        )
        topk.offer(rank, nid, _node_loader(nid))

    # When filtering out ``input`` nodes (e.g. kind="cell"), still gather any
    # literal text inputs stored in ``nodes`` (e.g. commented labels) as label sources.
    if kind in _FORMULA_KINDS:
        l_where = " WHERE kind='input' AND search_value LIKE ? ESCAPE '\\'"
        l_args: list[Any] = [_like_pattern(query)]
        if sheet:
            l_where += " AND sheet=?"
            l_args.append(sheet)
        for nsheet, nrow, ncol, blob in store.db.execute(
            "SELECT sheet,row,col,data FROM nodes" + l_where,
            l_args,
        ):
            unpacked = _unpack(blob)
            raw_val = unpacked.get("value")
            if (
                not unpacked.get("formula")
                and unpacked.get("sourceDataType") in _TEXT_STORAGE_TYPES
                and isinstance(raw_val, str)
                and _label_text(raw_val) is not None
            ):
                _record_label_source(
                    nsheet,
                    nrow,
                    ncol,
                    _ascii_lower(raw_val.strip()) == stripped_needle,
                )

    # Pass 2: Single pass over grid sheets for direct matches and text label sources.
    include_grid_matches = kind in {None, "input"}
    scan_grid_for_labels = kind in {None, "cell", "input", "array_result"}
    prefixes: dict[str, tuple[str, bool, bool]] = {}
    letters: dict[int, str] = {}
    columns: dict[tuple[str, int], bool] = {}

    def _sheet_prefix(name: str) -> tuple[str, bool, bool]:
        prefix = prefixes.get(name)
        if prefix is None:
            text = quote_sheet(name) + "!"
            lower = _ascii_lower(text)
            possible = any(
                lower.endswith(id_needle[:cut]) and set(id_needle[cut:]) <= _ADDRESS
                for cut in range(len(id_needle) + 1)
            )
            prefix = prefixes[name] = (text, like_id(text), possible)
        return prefix

    def _grid_id_matches(name: str, row: int, col: int) -> bool:
        prefix = _sheet_prefix(name)
        if prefix[1]:
            return True
        if not prefix[2]:
            return False
        if not digits:
            hit = columns.get((name, col))
            if hit is None:
                hit = columns[(name, col)] = like_id(prefix[0] + num_to_col(col))
            return hit
        column = letters.get(col)
        if column is None:
            column = letters[col] = num_to_col(col)
        return like_id(prefix[0] + column + str(row))

    if include_grid_matches or scan_grid_for_labels:
        formats = store.grid.formats
        search_text = store.grid.search_text
        num_text_possible = set(needle) <= _NUM_TEXT_CHARS
        for name in layout_sheets:
            if (sheet and name != sheet) or name not in store.grid.sheets:
                continue
            s_ord = sheet_order.get(name, fallback_sheet_ord)
            for r, c, *raw_list in _checked(store.grid.scan(name), check):
                raw = tuple(raw_list)
                value, fmt, _ = raw
                fmt_kind, _, date_kind, _ = formats[fmt]
                is_text = fmt_kind in _TEXT_STORAGE_TYPES and type(value) is str
                text_matched = is_text and (needle in _ascii_lower(value))
                is_exact_text = False
                if text_matched:
                    is_exact_text = _ascii_lower(value.strip()) == stripped_needle
                    if _label_text(value) is not None:
                        _record_label_source(name, r, c, is_exact_text)
                if not include_grid_matches:
                    continue
                id_matched = _grid_id_matches(name, r, c)
                if is_text:
                    val_matched = text_matched
                elif fmt_kind == "n" and not date_kind and not num_text_possible:
                    val_matched = False
                else:
                    val_matched = like(search_text(raw))
                num_val = (
                    float(value)
                    if num_ranges and fmt_kind == "n" and not date_kind
                    else None
                )
                num_matched = _in_num_ranges(num_val)
                if not (id_matched or val_matched or num_matched):
                    continue
                total += 1
                is_exact_num = num_matched and _is_exact_num(num_val)
                if reference is None:
                    tier = 3 if is_text else 2
                    sub = (
                        (0 if is_exact_text else 1)
                        if is_text
                        else (1 if is_exact_num else (2 if num_matched else 3))
                    )
                    if topk.would_reject_row(tier, sub, s_ord, r):
                        continue
                nid = cell_id(name, r, c)
                rank = _rank_key(
                    node_id=nid,
                    node_kind="input",
                    node_sheet=name,
                    row=r,
                    col=c,
                    source_flag=1,
                    seq=0,
                    is_text_input=is_text,
                    is_exact_text=is_exact_text,
                    is_exact_num=is_exact_num,
                    is_num_match=num_matched,
                )
                topk.offer(rank, nid, _grid_loader(name, r, c, raw))

    # Pass 3: Bounded reverse expansion from matching labels (nearbyLabels,
    # table column headers and single-cell defined names) onto data/formula cells.
    if kind in {None, "cell", "input", "array_result"}:
        formats = store.grid.formats
        search_text = store.grid.search_text
        probed_ids: set[str] = set()
        probed_coords: set[tuple[str, int, int]] = set()
        sheet_has_nodes_cache: dict[str, bool] = {}

        def _sheet_has_node_cells(s: str) -> bool:
            cached = sheet_has_nodes_cache.get(s)
            if cached is None:
                cached = sheet_has_nodes_cache[s] = (
                    store.db.execute(
                        f"SELECT 1 FROM nodes WHERE sheet=? AND {_CELL_KINDS} LIMIT 1",
                        (s,),
                    ).fetchone()
                    is not None
                )
            return cached

        def _node_matched_directly(
            nid: str,
            nkind: str,
            nsheet: str | None,
            nrow: int | None,
            ncol: int | None,
            formula: str | None,
            search_value: str | None,
        ) -> bool:
            if kind and nkind != kind:
                return False
            if nsheet and nrow and ncol:
                id_hit = _grid_id_matches(nsheet, nrow, ncol)
            else:
                id_hit = like_id(nid)
            if id_hit:
                return True
            if formula is not None and (
                like(formula) or (reference is not None and like_id(formula))
            ):
                return True
            if search_value is not None and like(search_value):
                return True
            if num_ranges and _in_num_ranges(_node_numeric_value(search_value)):
                return True
            return False

        def _grid_matched_directly(s: str, r: int, c: int, raw: tuple) -> bool:
            if not include_grid_matches:
                return False
            if _grid_id_matches(s, r, c):
                return True
            value, fmt, _ = raw
            fmt_kind, _, date_kind, _ = formats[fmt]
            if fmt_kind in _TEXT_STORAGE_TYPES and type(value) is str:
                return needle in _ascii_lower(value)
            if like(search_text(raw)):
                return True
            return bool(
                num_ranges
                and fmt_kind == "n"
                and not date_kind
                and _in_num_ranges(float(value))
            )

        def _consider_label_candidate(
            *,
            nid: str,
            nkind: str,
            nsheet: str,
            nrow: int,
            ncol: int,
            source_flag: int,
            seq: int,
            loader,
            already_direct: bool,
            num_val: float | None,
        ) -> None:
            nonlocal total, candidates, candidate_cap_hit
            if nid in probed_ids:
                return
            probed_ids.add(nid)
            if kind and nkind != kind:
                return
            check()
            if candidates >= MAX_LABEL_CANDIDATES:
                candidate_cap_hit = True
                return
            candidates += 1
            labels = store.cell_labels(nsheet, nrow, ncol)
            matched = [lbl for lbl in labels if like(lbl["text"])]
            if not matched:
                return
            exact_hits = [
                lbl
                for lbl in matched
                if _ascii_lower(lbl["text"].strip()) == stripped_needle
            ]
            is_exact_label = bool(exact_hits)
            pool = exact_hits if is_exact_label else matched
            is_row_or_name_label = any(
                lbl.get("role") in {"row", "name"} for lbl in pool
            )
            is_num_match = _in_num_ranges(num_val)
            is_exact_num = is_num_match and _is_exact_num(num_val)
            if not already_direct:
                total += 1
            rank = _rank_key(
                node_id=nid,
                node_kind=nkind,
                node_sheet=nsheet,
                row=nrow,
                col=ncol,
                source_flag=source_flag,
                seq=seq,
                is_text_input=False,
                is_exact_label=is_exact_label,
                is_row_or_name_label=is_row_or_name_label,
                is_label_match=True,
                is_exact_num=is_exact_num,
                is_num_match=is_num_match,
            )
            topk.offer(rank, nid, loader)

        def _probe_rect(
            s: str,
            r1: int,
            c1: int,
            r2: int,
            c2: int,
            *,
            cell_budget: int | None = None,
        ) -> None:
            """Consider the cells of a small rectangle, or of one table column.

            ``cell_budget`` goes with a table column (``c1 == c2``).
            """
            nonlocal table_cap_hit
            if r1 > r2 or c1 > c2:
                return
            seen_coords: set[tuple[int, int]] = set()
            added = 0
            if _sheet_has_node_cells(s):
                sql = (
                    "SELECT seq,id,kind,row,col,formula,search_value,"
                    "CASE WHEN kind='input' THEN data ELSE NULL END "
                    f"FROM nodes WHERE sheet=? AND row BETWEEN ? AND ? "
                    f"AND col BETWEEN ? AND ? AND {_CELL_KINDS}"
                )
                q_args: list[Any] = [s, r1, r2, c1, c2]
                if cell_budget is not None:
                    sql += " LIMIT ?"
                    q_args.append(cell_budget + 1)
                rows_fetched = 0
                for (
                    seq,
                    nid,
                    nkind,
                    nrow,
                    ncol,
                    formula,
                    search_value,
                    input_blob,
                ) in store.db.execute(sql, q_args):
                    rows_fetched += 1
                    seen_coords.add((nrow, ncol))
                    if nkind == "input" and input_blob is not None:
                        unpacked = _unpack(input_blob)
                        if (
                            not unpacked.get("formula")
                            and unpacked.get("sourceDataType") in _TEXT_STORAGE_TYPES
                        ):
                            continue
                    if cell_budget is not None and added >= cell_budget:
                        table_cap_hit = True
                        return
                    if (s, nrow, ncol) not in probed_coords:
                        probed_coords.add((s, nrow, ncol))
                        num_val = (
                            _node_numeric_value(search_value) if num_ranges else None
                        )
                        _consider_label_candidate(
                            nid=nid,
                            nkind=nkind,
                            nsheet=s,
                            nrow=nrow,
                            ncol=ncol,
                            source_flag=0,
                            seq=seq,
                            loader=_node_loader(nid),
                            already_direct=_node_matched_directly(
                                nid, nkind, s, nrow, ncol, formula, search_value
                            ),
                            num_val=num_val,
                        )
                    added += 1
                if cell_budget is not None and rows_fetched > cell_budget:
                    table_cap_hit = True
                    return
            if include_grid_matches and s in store.grid.sheets:
                # A table may be declared down to the last row of the sheet:
                # its column is read by the cells it holds, not row by row.
                rows = (
                    range(r1, r2 + 1)
                    if cell_budget is None
                    else store.grid.value_rows(s, c1, r1, r2)
                )
                for rr in rows:
                    for cc in range(c1, c2 + 1):
                        if (rr, cc) in seen_coords:
                            continue
                        raw = store.grid.raw(s, rr, cc)
                        if raw is None:
                            continue
                        value, fmt, _ = raw
                        fmt_kind, _, date_kind, _ = formats[fmt]
                        if fmt_kind in _TEXT_STORAGE_TYPES:
                            continue
                        if cell_budget is not None and added >= cell_budget:
                            table_cap_hit = True
                            return
                        if (s, rr, cc) not in probed_coords:
                            probed_coords.add((s, rr, cc))
                            nid = cell_id(s, rr, cc)
                            num_val = (
                                float(value)
                                if num_ranges and fmt_kind == "n" and not date_kind
                                else None
                            )
                            _consider_label_candidate(
                                nid=nid,
                                nkind="input",
                                nsheet=s,
                                nrow=rr,
                                ncol=cc,
                                source_flag=1,
                                seq=0,
                                loader=_grid_loader(s, rr, cc, raw),
                                already_direct=_grid_matched_directly(s, rr, cc, raw),
                                num_val=num_val,
                            )
                        added += 1

        def _walk_unmerged_axis(s: str, r: int, c: int, dr: int, dc: int) -> None:
            """Walk one axis from an unmerged label, stopping at barriers/blanks."""
            has_grid = s in store.grid.sheets
            has_nodes = _sheet_has_node_cells(s)
            blank_run = 0
            for dist in range(1, SCAN_DISTANCE + 1):
                nr, nc = r + dr * dist, c + dc * dist
                raw = store.grid.raw(s, nr, nc) if has_grid else None
                if raw is not None:
                    value, fmt, _ = raw
                    fmt_kind, _, date_kind, _ = formats[fmt]
                    if fmt_kind in _TEXT_STORAGE_TYPES and type(value) is str:
                        if _label_text(value) is not None:
                            break
                        if not value.strip():
                            blank_run += 1
                            if blank_run > MAX_BLANK_RUN:
                                break
                        else:
                            blank_run = 0
                        continue
                    blank_run = 0
                    if include_grid_matches and (s, nr, nc) not in probed_coords:
                        probed_coords.add((s, nr, nc))
                        nid = cell_id(s, nr, nc)
                        num_val = (
                            float(value)
                            if num_ranges and fmt_kind == "n" and not date_kind
                            else None
                        )
                        _consider_label_candidate(
                            nid=nid,
                            nkind="input",
                            nsheet=s,
                            nrow=nr,
                            ncol=nc,
                            source_flag=1,
                            seq=0,
                            loader=_grid_loader(s, nr, nc, raw),
                            already_direct=_grid_matched_directly(s, nr, nc, raw),
                            num_val=num_val,
                        )
                    continue
                node_row = (
                    store.db.execute(
                        "SELECT seq,id,kind,formula,search_value,"
                        "CASE WHEN kind='input' THEN data ELSE NULL END "
                        f"FROM nodes WHERE sheet=? AND row=? AND col=? "
                        f"AND {_CELL_KINDS} LIMIT 1",
                        (s, nr, nc),
                    ).fetchone()
                    if has_nodes
                    else None
                )
                if node_row is None:
                    blank_run += 1
                    if blank_run > MAX_BLANK_RUN:
                        break
                    continue
                seq, nid, nkind, formula, search_value, input_blob = node_row
                if nkind == "input" and input_blob is not None:
                    unpacked = _unpack(input_blob)
                    raw_val = unpacked.get("value")
                    if (
                        not unpacked.get("formula")
                        and unpacked.get("sourceDataType") in _TEXT_STORAGE_TYPES
                        and isinstance(raw_val, str)
                    ):
                        if _label_text(raw_val) is not None:
                            break
                        if not raw_val.strip():
                            blank_run += 1
                            if blank_run > MAX_BLANK_RUN:
                                break
                        else:
                            blank_run = 0
                        continue
                blank_run = 0
                if (s, nr, nc) not in probed_coords:
                    probed_coords.add((s, nr, nc))
                    num_val = _node_numeric_value(search_value) if num_ranges else None
                    _consider_label_candidate(
                        nid=nid,
                        nkind=nkind,
                        nsheet=s,
                        nrow=nr,
                        ncol=nc,
                        source_flag=0,
                        seq=seq,
                        loader=_node_loader(nid),
                        already_direct=_node_matched_directly(
                            nid, nkind, s, nr, nc, formula, search_value
                        ),
                        num_val=num_val,
                    )

        def _expand_labels(sources: list[tuple[str, int, int]]) -> None:
            if not sources:
                return
            label_idx = store._ensure_label_index()
            for s, r, c in sources:
                check()
                if candidate_cap_hit:
                    return
                if not label_idx.has_merges(s):
                    _walk_unmerged_axis(s, r, c, 0, 1)
                    _walk_unmerged_axis(s, r, c, 1, 0)
                else:
                    bounds = label_idx.merge_bounds(s, r, c) or (r, c, r, c)
                    r1, c1, r2, c2 = bounds
                    # A label reaches cells at most SCAN_DISTANCE from its
                    # anchor, however far its merged block extends.
                    last_r, last_c = r1 + SCAN_DISTANCE, c1 + SCAN_DISTANCE
                    # Right of label (left_text / merged_heading)
                    _probe_rect(s, r1, c2 + 1, min(r2, last_r), last_c)
                    # Below label (above_text / merged_heading)
                    _probe_rect(s, r2 + 1, c1, last_r, min(c2, last_c))

        # The caps leave out the least precise matches: a name stands for one
        # cell, then come the labels that say exactly what was typed.
        # Single-cell defined names matching query.
        for (blob,) in store.db.execute(
            "SELECT data FROM nodes WHERE kind='name' AND id LIKE ? ESCAPE '\\'",
            (_like_pattern(query),),
        ):
            name_node = _unpack(blob)
            expr = name_node.get("formula")
            if not isinstance(expr, str):
                continue
            rect = parse_ref(expr.removeprefix("="))
            if rect is None or (rect.r1, rect.c1) != (rect.r2, rect.c2):
                continue
            target_sheet = rect.sheet or name_node.get("sheet")
            if not target_sheet or (sheet and target_sheet != sheet):
                continue
            _probe_rect(target_sheet, rect.r1, rect.c1, rect.r1, rect.c1)

        if len(exact_sources) + len(sub_sources) > MAX_LABEL_SOURCES:
            label_cap_hit = True
        _expand_labels(exact_sources)

        # Table column headers matching query.
        t_sql = "SELECT data FROM table_definitions"
        t_args: tuple[Any, ...] = ()
        if sheet:
            t_sql += " WHERE sheet=?"
            t_args = (sheet,)
        for (blob,) in store.db.execute(t_sql, t_args):
            if candidate_cap_hit:
                break
            table = json.loads(blob)
            if table.get("headerRows") != 1:
                continue
            tr1, tc1, tr2, _ = table["bounds"]
            tsheet = table["sheet"]
            for i, header in enumerate(table.get("headers", [])):
                if isinstance(header, str) and like(header):
                    col = tc1 + i
                    _probe_rect(
                        tsheet,
                        tr1 + 1,
                        col,
                        tr2,
                        col,
                        cell_budget=MAX_TABLE_LABEL_CELLS,
                    )

        _expand_labels(sub_sources[: MAX_LABEL_SOURCES - len(exact_sources)])

    ranked = topk.sorted_entries()
    nodes = [entry.loader() for entry in ranked[offset : offset + limit]]
    return nodes, total, (label_cap_hit or table_cap_hit or candidate_cap_hit)


def graph_page(
    index_path: Path,
    *,
    offset=0,
    limit=200,
    sheet=None,
    query=None,
    kind=None,
    cursor=None,
    stopped: Callable[[], bool] | None = None,
) -> dict:
    """One page of nodes, all of them or those a search finds.

    ``stopped`` is asked now and then whether the caller still wants the page;
    once it says so, ``ReadStoppedError`` is raised and the index is closed.
    """
    if stopped is None:
        return _graph_page(index_path, offset, limit, sheet, query, kind, cursor)
    try:
        return _graph_page(
            index_path, offset, limit, sheet, query, kind, cursor, stopped
        )
    except sqlite3.OperationalError as error:
        if stopped() and "interrupt" in str(error):
            raise ReadStoppedError from None
        raise


def _checked(rows, check):
    """``rows``, with ``check`` called every thousand of them."""
    for number, row in enumerate(rows):
        if not number & 1023:
            check()
        yield row


def _graph_page(
    index_path, offset, limit, sheet, query, kind, cursor, stopped=None
) -> dict:
    from itertools import islice

    def check() -> None:
        if stopped is not None and stopped():
            raise ReadStoppedError

    limit = max(1, min(MAX_PAGE_SIZE, int(limit)))
    stat = index_path.stat()
    revision = f"{stat.st_mtime_ns}:{stat.st_ctime_ns}:{stat.st_size}"
    q_digest = _cursor_digest("nodes", query or "", sheet or "", kind or "")
    r_digest = _cursor_digest(revision)
    if cursor is not None:
        offset = _decode_page_cursor(cursor, q_digest, r_digest)
    else:
        offset = max(0, int(offset))
    with WorkbookIndex(index_path) as store:
        if stopped is not None:
            # A statement that returns no row is stopped by SQLite itself.
            store.db.set_progress_handler(stopped, 10_000)
        # An exact Excel reference uses the unique id index, or the grid.
        # Substring/label/numeric search remains available when no exact node matches.
        exact = None
        # ``Cross Refs!$B$15`` names the id ``'Cross Refs'!B15``, and
        # ``Cross Refs!B`` the start of such ids. Typed as its id, a reference
        # answers alone, from the index; typed otherwise, the cell it names
        # comes first, then whatever the search finds: a formula that writes
        # ``$B$15``, a value that holds the text typed.
        reference = (
            _search_reference(query, store.meta.get("sheets") or []) if query else None
        )
        if query:
            wanted = reference or query
            hit = store.db.execute(
                "SELECT data,pattern_id,kind,sheet FROM nodes WHERE id=?"
                + (" AND sheet=?" if sheet else ""),
                [wanted, sheet] if sheet else [wanted],
            ).fetchone()
            if hit is not None:
                exact = (hit[2], lambda: store._decode(hit[:2], context=True))
            else:
                found = store._grid_cell(wanted)
                if found is not None and (not sheet or found[0] == sheet):
                    exact = (
                        "input",
                        lambda: store._finish(
                            store._grid_node(*found), None, context=True
                        ),
                    )
        partial = False
        if exact is not None and reference in (None, query):
            matches = [exact[1]] if not kind or exact[0] == kind else []
            total = len(matches)
            nodes = [make() for make in matches[offset : offset + limit]]
        elif query:
            nodes, total, partial = _search_ranked(
                store,
                query=query,
                reference=reference,
                sheet=sheet,
                kind=kind,
                offset=offset,
                limit=limit,
                check=check,
            )
        else:
            where, args = _filters(sheet, None, kind, None)
            total = store.db.execute("SELECT count(*) FROM nodes" + where, args)
            total = total.fetchone()[0]
            where, args = _filters(None, None, kind, None)
            condition = where.removeprefix(" WHERE ")
            grid = kind in {None, "input"}
            if grid:
                names = [sheet] if sheet else list(store.grid.sheets)
                total += sum(store.grid.count(name) for name in names)
            listed = [
                (
                    (
                        item[0][1],
                        lambda row=item[0]: store._decode(row[6:], context=True),
                    )
                    if source == "node"
                    else (
                        cell_id(*item[:3]),
                        lambda item=item: store._finish(
                            store._grid_node(*item), None, context=True
                        ),
                    )
                )
                for source, *item in islice(
                    _checked(
                        store._import_order(
                            data=True,
                            sheet=sheet,
                            where=condition,
                            args=args,
                            grid=grid,
                        ),
                        check,
                    ),
                    offset + limit,
                )
            ]
            nodes = [make() for _, make in listed[offset : offset + limit]]
        patterns = []
        for key in dict.fromkeys(n["patternId"] for n in nodes if n.get("patternId")):
            row = store.db.execute(
                "SELECT data,member_count FROM patterns WHERE id=?", (key,)
            ).fetchone()
            patterns.append(_pattern(store, row, member_limit=20))
        has_more = offset + len(nodes) < total
        next_cursor = (
            _encode_page_cursor(q_digest, r_digest, offset + len(nodes))
            if has_more
            else None
        )
        return {
            "lazy": True,
            "nodes": nodes,
            "edges": _edges_for_nodes(store, [n["id"] for n in nodes]),
            "formulaPatterns": patterns,
            "meta": store.meta,
            "pagination": {
                "offset": offset,
                "limit": limit,
                "total": total,
                "hasMore": has_more,
                "cursor": next_cursor,
                "partial": partial,
            },
        }


def structure_page(index_path: Path, *, part="nodes", offset=0, limit=200) -> dict:
    """Page the complete topology without decoding cells or starting an engine.

    Edges are paged independently: induced node-page edges would silently lose
    dependencies whose endpoints are on different pages. Ranges remain grouped
    as structural nodes; this does not expand their implicit cell membership.
    """
    if part not in {"nodes", "edges"}:
        raise ValueError("Unknown structure part")
    offset, limit = max(0, int(offset)), max(1, min(MAX_PAGE_SIZE, int(limit)))
    with WorkbookIndex(index_path) as store:
        total = len(store) if part == "nodes" else _edge_count(store)
        if part == "nodes":
            from itertools import islice

            items = []
            for source, *item in islice(store._import_order(), offset, offset + limit):
                if source == "node":
                    nid, kind, sheet = item[0][1:4]
                    items.append({"id": nid, "kind": kind, "sheet": sheet})
                else:
                    items.append(
                        {"id": cell_id(*item[:3]), "kind": "input", "sheet": item[0]}
                    )
        else:
            from linexcel.macros import static_edge_record

            items = [
                static_edge_record(source, target, sk, tk)
                for source, target, sk, tk in _with_source_kinds(
                    store,
                    store.db.execute(
                        "SELECT e.source,e.target,s.kind,t.kind FROM edges e "
                        "LEFT JOIN nodes s ON s.id=e.source "
                        "JOIN nodes t ON t.id=e.target "
                        f"WHERE {_array_edge_filter(store)} "
                        "ORDER BY e.source,e.target LIMIT ? OFFSET ?",
                        (limit, offset),
                    ),
                )
            ]
        return {
            part: items,
            "pagination": {
                "offset": offset,
                "total": total,
                "hasMore": offset + len(items) < total,
            },
        }


def patterns_page(index_path: Path, *, offset=0, limit=200, sheet=None) -> dict:
    offset, limit = max(0, int(offset)), max(1, min(MAX_PAGE_SIZE, int(limit)))
    with WorkbookIndex(index_path) as store:
        where, args = (" WHERE sheet=?", [sheet]) if sheet else ("", [])
        total = store.db.execute(
            "SELECT count(*) FROM patterns" + where, args
        ).fetchone()[0]
        groups = [
            _pattern(store, row, member_limit=20)
            for row in store.db.execute(
                "SELECT data,member_count FROM patterns"
                + where
                + (
                    " ORDER BY sheet,json_extract(data,'$.representativeId') LIMIT ? "
                    "OFFSET ?"
                ),
                args + [limit, offset],
            )
        ]
        return {
            "formulaPatterns": groups,
            "pagination": {
                "offset": offset,
                "limit": limit,
                "total": total,
                "hasMore": offset + len(groups) < total,
            },
        }


_MEMBER_KINDS = ("cell", "input", "array_result")


class _RangeMembership:
    """Range membership from indexed coordinates, without decoding cell blobs.

    A range node has no edge from its member cells in the ``edges`` table, so a
    cell read only through ``SUM(C2:C11)`` would otherwise look unused.
    ``lineage_ranges`` (written by ``link_facts.index_facts``) holds the local
    range bounds; an older index without it decodes its range nodes instead.
    """

    def __init__(self, store):
        self.store = store
        self.indexed = bool(
            store.db.execute(
                "SELECT 1 FROM sqlite_master WHERE name='lineage_ranges'"
            ).fetchone()
        )

    def _fallback_ranges(self, sheet):
        for nid, data in self.store.db.execute(
            "SELECT id,data FROM nodes WHERE kind='range' AND sheet=?", (sheet,)
        ):
            node = _unpack(data)
            if not node.get("external") and node.get("bounds"):
                yield nid, node["bounds"]

    def bounds(self, node_id, sheet):
        if self.indexed:
            row = self.store.db.execute(
                "SELECT r1,c1,r2,c2 FROM lineage_ranges WHERE node=?", (node_id,)
            ).fetchone()
            return list(row) if row else None
        return next(
            (b for nid, b in self._fallback_ranges(sheet) if nid == node_id), None
        )

    def containing(self, sheet, row, col, limit):
        """Local ranges that contain one cell, at most ``limit``."""
        if self.indexed:
            return [
                r[0]
                for r in self.store.db.execute(
                    "SELECT node FROM lineage_ranges WHERE sheet=? "
                    "AND ? BETWEEN r1 AND r2 AND ? BETWEEN c1 AND c2 "
                    "ORDER BY node LIMIT ?",
                    (sheet.lower(), row, col, limit),
                )
            ]
        return sorted(
            nid
            for nid, (r1, c1, r2, c2) in self._fallback_ranges(sheet)
            if r1 <= row <= r2 and c1 <= col <= c2
        )[:limit]

    def members(self, sheet, bounds, limit):
        """Indexed cells inside a range, in sheet order, at most ``limit``."""
        from itertools import islice

        return list(islice(self.store.range_members(sheet, bounds), limit))

    def edges(self, ids):
        """Membership relations (member -> range) among already selected nodes."""
        if not ids:
            return []
        marks = ",".join("?" for _ in ids)
        rows = self.store.db.execute(
            f"SELECT id,kind,sheet,row,col FROM nodes WHERE id IN ({marks})", ids
        ).fetchall()
        stored = {row[0] for row in rows}
        for nid in ids:
            if nid not in stored and (found := self.store._grid_cell(nid)):
                rows.append((nid, "input", *found[:3]))
        ranges = [
            (nid, sheet, b)
            for nid, kind, sheet, _, _ in rows
            if kind == "range" and (b := self.bounds(nid, sheet))
        ]
        cells = [r for r in rows if r[1] in _MEMBER_KINDS and r[3] is not None]
        return [
            {"source": cell, "target": rid, "kind": "range"}
            for rid, rsheet, (r1, c1, r2, c2) in ranges
            for cell, _, sheet, row, col in cells
            if sheet.lower() == rsheet.lower() and r1 <= row <= r2 and c1 <= col <= c2
        ]


def _adjacent(store, membership, node_id, condition, limit):
    """Direct sources and usages of one node, including range membership.

    One bounded query per relation family; each family returns at most
    ``limit`` rows, which keeps the caller's ``truncated`` flag exact.
    """
    found = {
        row[0]
        for row in store.db.execute(
            (
                "SELECT e.source AS neighbor FROM edges e "
                "JOIN nodes t ON t.id=e.target "
                f"WHERE e.target=? AND {condition} "
                "UNION SELECT e.target FROM edges e "
                "JOIN nodes t ON t.id=e.target "
                f"WHERE e.source=? AND {condition} "
                "ORDER BY neighbor LIMIT ?"
            ),
            (node_id, node_id, limit),
        )
    }
    position = store.db.execute(
        "SELECT kind,sheet,row,col FROM nodes WHERE id=?", (node_id,)
    ).fetchone()
    if position is None and (cell := store._grid_cell(node_id)):
        position = ("input", *cell[:3])
    if position:
        kind, sheet, row, col = position
        if kind == "range" and sheet:
            bounds = membership.bounds(node_id, sheet)
            if bounds:
                found.update(membership.members(sheet, bounds, limit))
        elif kind in _MEMBER_KINDS and sheet and row is not None:
            found.update(membership.containing(sheet, row, col, limit))
    return sorted(found)


def graph_neighborhood(index_path: Path, node_id: str, limit=200, depth=1) -> dict:
    """Read an undirected neighborhood with independent depth and node budgets.

    A deeper traversal never expands the HTTP node budget. ``truncated`` means
    an eligible node within the requested depth was omitted by that budget;
    neighbors beyond the requested depth are intentionally outside the view.
    Range membership counts as a relation: a cell read through a range reaches
    that range, and a range reaches its indexed member cells.
    """
    limit = max(1, min(MAX_PAGE_SIZE, int(limit)))
    depth = max(0, min(MAX_NEIGHBORHOOD_DEPTH, int(depth)))
    with WorkbookIndex(index_path) as store:
        if node_id not in store:
            raise ValueError(f"Unknown node: {node_id}")
        ids = {node_id: None}
        frontier = [node_id]
        truncated = False
        condition = _array_edge_filter(store)
        membership = _RangeMembership(store)
        for _ in range(depth):
            if not frontier:
                break
            following = []
            for current in frontier:
                rows = [
                    (neighbor,)
                    for neighbor in _adjacent(
                        store, membership, current, condition, limit + 1
                    )
                ]
                for row in rows:
                    if row[0] in ids:
                        continue
                    if len(ids) >= limit:
                        truncated = True
                        break
                    ids[row[0]] = None
                    following.append(row[0])
                if truncated:
                    break
            if truncated:
                break
            frontier = following
        nodes = [store.node(nid) for nid in ids]
        edges = sorted(
            _edges_for_nodes(store, list(ids)) + membership.edges(list(ids)),
            key=lambda e: (e["source"], e["target"], e["kind"]),
        )
        return {
            "lazy": True,
            "nodes": nodes,
            "edges": edges,
            "formulaPatterns": [
                _pattern(
                    store,
                    store.db.execute(
                        "SELECT data,member_count FROM patterns WHERE id=?", (key,)
                    ).fetchone(),
                    member_limit=20,
                )
                for key in dict.fromkeys(
                    n["patternId"] for n in nodes if n.get("patternId")
                )
            ],
            "meta": store.meta,
            "pagination": {
                "limit": limit,
                "returned": len(nodes),
                "truncated": truncated,
                "total": store.meta["nodeCount"],
            },
            "nodeId": node_id,
            "depth": depth,
        }


def evidence_graph(index_path: Path, node_id: str | None = None) -> dict:
    """Small deterministic evidence sample, with exact workbook-level counts."""
    from itertools import islice

    if node_id:
        with WorkbookIndex(index_path) as store:
            node = store.node(node_id)
            if node is None:
                raise ValueError(f"Unknown node: {node_id}")
            ids = list(dict.fromkeys([node_id, *node.get("dependencies", [])[:12]]))
            groups = []
            if node.get("patternId"):
                row = store.db.execute(
                    "SELECT data,member_count FROM patterns WHERE id=?",
                    (node["patternId"],),
                ).fetchone()
                if row:
                    groups.append(_pattern(store, row, member_limit=20))
            return {
                "lazy": True,
                "nodes": [store.node(nid) for nid in ids],
                "edges": _edges_for_nodes(store, ids),
                "formulaPatterns": groups,
                "meta": store.meta,
                "pagination": {
                    "returned": len(ids),
                    "total": len(set([node_id, *node.get("dependencies", [])])),
                    "truncated": len(node.get("dependencies", [])) > 12,
                },
            }
    with WorkbookIndex(index_path) as store:
        ids = []
        sheets = store.meta["sheets"]
        # Spread the bounded sample across the workbook, including the last sheet.
        selected = (
            [
                sheets[round(i * (len(sheets) - 1) / min(17, len(sheets) - 1))]
                for i in range(min(18, len(sheets)))
            ]
            if len(sheets) > 1
            else sheets
        )

        def import_ids(**selection):
            for source, *item in store._import_order(**selection):
                yield item[0][1] if source == "node" else cell_id(*item[:3])

        # Formulas first, in import order; then any other node.
        for sheet in selected:
            row = store.db.execute(
                "SELECT id FROM nodes WHERE sheet=? AND kind='cell' ORDER BY seq "
                "LIMIT 1",
                (sheet,),
            ).fetchone()
            first = row[0] if row else next(import_ids(sheet=sheet), None)
            if first:
                ids.append(first)
        cells = [
            row[0]
            for row in store.db.execute(
                "SELECT id FROM nodes WHERE kind='cell' ORDER BY seq LIMIT 36"
            )
        ]
        others = import_ids(where="kind!='cell'")
        for nid in [*cells, *islice(others, 36 - len(cells))]:
            if len(ids) >= 18:
                break
            if nid not in ids:
                ids.append(nid)
        return {
            "lazy": True,
            "nodes": [store.node(nid) for nid in ids],
            "edges": _edges_for_nodes(store, ids),
            "formulaPatterns": [],
            "meta": store.meta,
            "pagination": {
                "returned": len(ids),
                "total": store.meta["nodeCount"],
                "truncated": len(ids) < store.meta["nodeCount"],
            },
        }


def export_structure(index_path: Path) -> dict:
    """Explicit compatibility export. The web API must use bounded pages instead."""
    from linexcel.macros import static_edge_record

    with WorkbookIndex(index_path) as store:
        nodes = list(store.values(context=True))
        patterns = [
            _pattern(store, row, member_limit=row[1])
            for row in store.db.execute(
                "SELECT data,member_count FROM patterns ORDER BY "
                "sheet,json_extract(data,'$.representativeId')"
            )
        ]
        edges = [
            static_edge_record(s, t, sk, tk)
            for s, t, sk, tk in _with_source_kinds(
                store,
                store.db.execute(
                    "SELECT e.source,e.target,s.kind,t.kind FROM edges e "
                    "LEFT JOIN nodes s ON s.id=e.source JOIN nodes t ON t.id=e.target "
                    f"WHERE {_array_edge_filter(store)} "
                    "ORDER BY e.source,e.target"
                ),
            )
        ]
        return {
            "nodes": nodes,
            "formulaPatterns": patterns,
            "edges": edges,
            "meta": store.meta,
        }
