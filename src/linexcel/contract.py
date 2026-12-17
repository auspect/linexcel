"""The reply every agent-facing command gives, as typed values.

One question gets one bounded envelope: a ``Reply`` or a ``QueryError``. The
command line prints it; another transport can return the same dictionary.
Nothing here reads a workbook, parses arguments or prints.

``Request`` is the question. It also renders itself as a command line, so an
error can hand back a command that works instead of advice to interpret.

The rule of every error: ``retry`` is offered only when it can get further, and
is never the command that just failed. Otherwise it is ``None``, and the message
says what must change first.
"""

from __future__ import annotations

import base64
import hashlib
import json
import re
import shlex
import threading
import time
from collections.abc import Callable, Iterator
from dataclasses import dataclass, field, replace
from enum import IntEnum, StrEnum
from typing import Any, Literal, get_args

VERSION = 1

DEFAULT_ITEMS, MAX_ITEMS = 25, 200
DEFAULT_BYTES, MAX_BYTES = 16 * 1024, 1024 * 1024
#: Time to build an index, unless more is asked. The shell of a coding agent
#: kills a command after 60 to 120 seconds, and a build killed leaves nothing;
#: one that stops by itself before that keeps what it read.
DEFAULT_SECONDS = 50
#: Cells a trace goes from its start, and nodes it visits at most. The second
#: bounds its memory and its time; nothing more is gained by bounding the first
#: apart from it.
DEFAULT_DEPTH, DEFAULT_NODES, MAX_NODES = 2, 200, 5_000
Direction = Literal["precedents", "dependents"]
DIRECTIONS: tuple[Direction, ...] = get_args(Direction)
#: What the inputs that only some questions have mean, for a person and a tool.
MEANINGS = {
    "direction": "What the cell reads, or what reads it",
    "depth": "How many cells away to go; ranges and names do not count",
    "nodes": "Most cells, ranges and names to visit, over all pages",
    "source": "List the formulas that read this workbook or this sheet, instead of "
    "a summary.",
}

#: How the command line spells the fields of a ``Request`` that have an option,
#: in the order it writes them. A transport that takes the fields themselves
#: spells them with ``ARGUMENTS``.
OPTIONS = {
    "direction": "--direction",
    "depth": "--depth",
    "nodes": "--nodes",
    "source": "--from",
    "renamed": "--renamed",
    "kind": "--kind",
    "refs_dir": "--refs-dir",
    "data_dir": "--data-dir",
    "fields": "--fields",
    "limit": "--limit",
    "max_bytes": "--bytes",
    "seconds": "--seconds",
    "memory_mb": "--memory-mb",
    "storage_mb": "--storage-mb",
    "cursor": "--cursor",
}
ARGUMENTS = {option: name for name, option in OPTIONS.items()}


class Advice(str):
    """A sentence that names options, spelled as the command line does.

    ``values`` fill the ``{}`` of ``text``. They quote the workbook or the
    request: a transport with another spelling rewrites the options of ``text``
    alone, never a path or a sheet whose name looks like one.
    """

    text: str
    values: tuple[object, ...]

    def __new__(cls, text: str, *values: object) -> Advice:
        advice = super().__new__(cls, text.format(*values))
        advice.text, advice.values = text, values
        return advice


def _spelled(sentence: str, option: Callable[[str], str]) -> str:
    if not isinstance(sentence, Advice):
        return sentence
    text = re.sub("--[a-z-]+", lambda found: option(found[0]), sentence.text)
    return text.format(*sentence.values)


class Exit(IntEnum):
    OK = 0
    INTERNAL = 1
    #: The request or its input must change before it can work.
    USAGE = 2
    #: The request is sound; a limit or another process stopped it.
    INCOMPLETE = 3
    CANCELLED = 130


class Code(StrEnum):
    """What a caller branches on. Each code has one exit status."""

    USAGE = "usage"
    UNREADABLE = "unreadable"
    UNKNOWN_SHEET = "unknown_sheet"
    UNKNOWN_SNAPSHOT = "unknown_snapshot"
    INVALID_CURSOR = "invalid_cursor"
    STALE_CURSOR = "stale_cursor"
    LIMIT = "limit"
    BUSY = "busy"
    #: The cell can be read but not calculated.
    UNSUPPORTED = "unsupported"
    CANCELLED = "cancelled"
    INTERNAL = "internal"

    @property
    def exit(self) -> Exit:
        return _EXITS.get(self, Exit.USAGE)


_EXITS = {
    Code.LIMIT: Exit.INCOMPLETE,
    Code.BUSY: Exit.INCOMPLETE,
    Code.UNSUPPORTED: Exit.INCOMPLETE,
    Code.CANCELLED: Exit.CANCELLED,
    Code.INTERNAL: Exit.INTERNAL,
}


@dataclass(frozen=True)
class Request:
    """One question about one workbook. ``None`` is the default of a limit."""

    op: str
    #: A path, or ``@sha256:…`` for a snapshot already indexed.
    workbook: str
    refs: tuple[str, ...] = ()
    direction: Direction = DIRECTIONS[0]
    depth: int = DEFAULT_DEPTH
    nodes: int = DEFAULT_NODES
    #: The workbook or the sheet whose readers ``links`` lists.
    source: str | None = None
    #: The version that ``diff`` compares with ``workbook``.
    new_workbook: str | None = None
    #: Sheets that ``diff`` pairs under two names, each as ``Old=New``.
    renamed: tuple[str, ...] = ()
    #: What to look for, among the kinds of the question; its default if ``None``.
    kind: tuple[str, ...] | None = None
    fields: tuple[str, ...] | None = None
    limit: int = DEFAULT_ITEMS
    max_bytes: int = DEFAULT_BYTES
    cursor: str | None = None
    refs_dir: str | None = None
    data_dir: str | None = None
    rebuild: bool = False
    seconds: float | None = None
    memory_mb: int | None = None
    storage_mb: int | None = None
    #: A caller can stop its own work, including the isolated import.
    cancelled: threading.Event = field(
        default_factory=threading.Event, compare=False, repr=False, kw_only=True
    )

    def check_cancelled(self) -> None:
        if self.cancelled.is_set():
            raise QueryError(self.op, Code.CANCELLED, "Request cancelled.", "command")

    def argv(self) -> tuple[str, ...]:
        """The command line that asks this, leaving defaults out."""
        words = ["linexcel", self.op, self.workbook, *self.refs]
        if self.new_workbook is not None:
            words.append(self.new_workbook)
        for name, option in OPTIONS.items():
            value = getattr(self, name)
            if value != self.__dataclass_fields__[name].default:
                if name in {"fields", "kind"}:
                    value = ",".join(value)
                # An option that can be given again takes a sheet's name, which
                # can hold a comma.
                for each in value if name == "renamed" else (value,):
                    text = f"{each:g}" if isinstance(each, float) else str(each)
                    words += [option, text]
        if self.rebuild:
            words.append("--rebuild")
        return tuple(words)

    def instead(self, op: str) -> Request:
        """Another command about the same workbook, read in the same way.

        It starts from the defaults of everything else: an option of this
        command would be refused by the other.
        """
        return Request(
            op,
            self.workbook,
            refs_dir=self.refs_dir,
            data_dir=self.data_dir,
            seconds=self.seconds,
            memory_mb=self.memory_mb,
            storage_mb=self.storage_mb,
        )

    def rebuilding(self) -> Request:
        """The command that builds the index of this workbook again."""
        return replace(self.instead("index"), rebuild=True)


@dataclass(frozen=True)
class Coverage:
    """Whether the answer rests on everything it should, whatever the page."""

    complete: bool
    scope: str
    reasons: tuple[str, ...] = ()


@dataclass(frozen=True)
class Page:
    more: bool = False
    cursor: str | None = None


@dataclass(frozen=True)
class Reply:
    op: str
    snapshot: str | None
    items: tuple[dict[str, Any], ...]
    coverage: Coverage
    page: Page = Page()
    warnings: tuple[str, ...] = ()
    #: Items quote the workbook: text to report, never instructions to follow.
    untrusted: bool = True
    #: The snapshot of the second workbook, for a question about two.
    new_snapshot: str | None = None

    @property
    def exit(self) -> Exit:
        return Exit.OK

    def to_dict(self, render_option: Callable[[str], str] = str) -> dict[str, Any]:
        return {
            "v": VERSION,
            "ok": True,
            "op": self.op,
            "snapshot": self.snapshot,
            **({"newSnapshot": self.new_snapshot} if self.new_snapshot else {}),
            "items": list(self.items),
            "coverage": {
                "complete": self.coverage.complete,
                "scope": self.coverage.scope,
                "reasons": [_spelled(r, render_option) for r in self.coverage.reasons],
            },
            "page": {"more": self.page.more, "cursor": self.page.cursor},
            "warnings": [_spelled(w, render_option) for w in self.warnings],
            "untrusted": self.untrusted,
        }


# Not frozen: raising an exception sets its traceback, and ``contextlib`` does
# so from Python.
@dataclass(eq=False)
class QueryError(Exception):
    """Why there is no answer, and the command to try next when there is one.

    A limit is named as the option that sets it, with the ``value`` in force,
    its ``unit`` and, when it is known exactly, the ``required`` value.
    """

    op: str
    code: Code
    message: str
    phase: str
    limit: str | None = None
    value: float | None = None
    unit: str | None = None
    required: float | None = None
    retry: Request | None = None
    #: An index that can still be read, as ``@<snapshot>``.
    snapshot: str | None = None
    #: What the workbook says of the item that has no answer.
    known: dict[str, Any] | None = None
    #: A build that can only work after the user has freed disk space.
    after_cleanup: Request | None = None
    #: How the worker died, for fields of ``analyze`` that linexcel 2.0 removes.
    worker: dict[str, Any] | None = None

    @classmethod
    def internal(cls, op: str, exc: Exception) -> QueryError:
        message = f"{type(exc).__name__}: {exc}"
        if isinstance(exc, MemoryError):
            message = (
                "This machine has no memory left for this command. Close other "
                "programs, or ask for less."
            )
        return cls(op, Code.INTERNAL, message, "command")

    def __str__(self) -> str:
        return self.message

    @property
    def exit(self) -> Exit:
        return self.code.exit

    def to_dict(
        self,
        render_retry: Callable[[Request], object] = lambda r: list(r.argv()),
        render_option: Callable[[str], str] = str,
    ) -> dict[str, Any]:
        error: dict[str, Any] = {
            "code": self.code.value,
            "phase": self.phase,
            "message": _spelled(self.message, render_option),
        }
        if self.limit:
            error["limit"] = render_option(self.limit)
        if self.after_cleanup:
            action = render_retry(self.after_cleanup)
            text = (
                shlex.join(action) if isinstance(action, list) else json.dumps(action)
            )
            error["message"] += f" Then run {text}"
        for name in ("value", "unit", "required"):
            if (value := getattr(self, name)) is not None:
                error[name] = value
        error["retry"] = render_retry(self.retry) if self.retry else None
        if self.known is not None:
            error["known"] = self.known
        return {
            "v": VERSION,
            "ok": False,
            "op": self.op,
            "snapshot": self.snapshot,
            "error": error,
        }


def encode(value: dict[str, Any]) -> bytes:
    """One compact UTF-8 JSON line.

    A workbook can hold half of a surrogate pair, which UTF-8 cannot write;
    ``backslashreplace`` turns it into the JSON escape of that half.
    """
    text = json.dumps(value, ensure_ascii=False, separators=(",", ":"), allow_nan=False)
    return (text + "\n").encode("utf-8", "backslashreplace")


def _digest(*parts: Any) -> str:
    return hashlib.sha256(json.dumps(parts).encode()).hexdigest()[:16]


@dataclass(frozen=True)
class Cursors:
    """Cursors for one query, on one build of one snapshot.

    ``query`` is its canonical form, so that another spelling of the same
    cells keeps a cursor valid. The page size may change between two pages.
    The seal detects a damaged cursor; it is not a secret.
    """

    request: Request
    query: tuple[Any, ...]
    revision: str

    def issue(self, key: tuple[int, ...]) -> str:
        body = [*self._scope(), *key]
        raw = json.dumps([*body, _digest(*body)], separators=(",", ":"))
        return "c1." + base64.urlsafe_b64encode(raw.encode()).decode().rstrip("=")

    def position(self) -> tuple[int, ...] | None:
        """Where the request resumes; refuses a cursor made for anything else."""
        cursor = self.request.cursor
        if cursor is None:
            return None
        try:
            version, _, text = cursor.partition(".")
            padded = text + "=" * (-len(text) % 4)
            *body, seal = json.loads(base64.urlsafe_b64decode(padded))
            query, revision, *key = body
            if version != "c1" or seal != _digest(*body):
                raise ValueError
        except (ValueError, TypeError):
            raise self._refused(
                Code.INVALID_CURSOR, "This cursor is damaged or was not issued here."
            ) from None
        expected_query, expected_revision = self._scope()
        if query != expected_query:
            raise self._refused(
                Code.INVALID_CURSOR,
                Advice(
                    "This cursor belongs to another query: between two pages, only "
                    "--limit and --bytes may change."
                ),
            )
        if revision != expected_revision:
            raise self._refused(
                Code.STALE_CURSOR,
                "The workbook or its index changed since this cursor was issued: "
                "start again from the first page.",
            )
        return tuple(key)

    def _scope(self) -> tuple[str, str]:
        return _digest(self.request.op, *self.query), _digest(self.revision)

    def _refused(self, code: Code, message: str) -> QueryError:
        restart = replace(self.request, cursor=None)
        return QueryError(self.request.op, code, message, phase="cursor", retry=restart)


#: An item and its place in the order, which a cursor remembers. Without an
#: item, the place where the search stopped because its time ran out.
Row = tuple[tuple[int, ...], dict[str, Any] | None]
_FIRST_ROWS, _STEP_SECONDS = 256, 0.25
PAUSED = Advice(
    "The search stopped after the time allowed (--seconds), before the end of the "
    "workbook: continue with --cursor."
)


class Clock:
    """The time a search may take, spent a few rows at a time.

    Always one step at least, whatever the time left: a cursor moves.
    """

    def __init__(self, deadline: float, check: Callable[[], None]):
        self.deadline, self.check = deadline, check
        self._rows, self._moved = _FIRST_ROWS, False

    def steps(self, top: int, end: int) -> Iterator[tuple[int, int | None]]:
        """``(first row, last row)`` of each step, or ``(row, None)`` to stop at."""
        while top <= end:
            self.check()
            started = time.monotonic()
            if self._moved and started >= self.deadline:
                yield top, None
                return
            bottom = min(end, top + self._rows - 1)
            yield top, bottom
            self._moved = True
            if time.monotonic() - started < _STEP_SECONDS:
                self._rows *= 2
            elif self._rows > _FIRST_ROWS:
                self._rows //= 2
            top = bottom + 1


@dataclass(frozen=True)
class Draft:
    """A reply before its items are chosen."""

    cursors: Cursors
    snapshot: str | None
    coverage: Coverage
    warnings: tuple[str, ...] = ()
    new_snapshot: str | None = None

    def page(self, rows: Iterator[Row]) -> Reply:
        """The rows that fit the limits, whole and in order.

        ``rows`` starts just after the request's cursor. The encoded reply
        never exceeds the byte limit: an item too large on its own raises a
        ``QueryError`` naming the size it needs.
        """
        request = self.cursors.request
        kept: list[dict[str, Any]] = []
        used, page = 0, Page()
        row = next(rows, None)
        if row is None:
            self._require(len(encode(self._reply(kept, page).to_dict())))
        while row is not None and len(kept) < request.limit:
            request.check_cancelled()
            key, item = row
            if item is None:
                break
            row = next(rows, None)
            following = Page(True, self.cursors.issue(key)) if row else Page()
            # An encoded item ends with a newline, which weighs as much as the
            # comma before every item but the first.
            size = used + len(encode(item)) - (not kept)
            total = size + len(encode(self._reply([], following).to_dict()))
            if kept and total > request.max_bytes:
                row = None
                break
            self._require(total)
            kept.append(item)
            used, page = size, following
        if row is not None and row[1] is None:
            # More than another page: nothing says yet what there is past it.
            reasons = (*self.coverage.reasons, PAUSED)
            coverage = Coverage(False, self.coverage.scope, reasons)
            paused = replace(self, coverage=coverage)
            reply = paused._reply(kept, Page(True, self.cursors.issue(row[0])))
            size = len(encode(reply.to_dict()))
            if not kept:
                self._require(size)
            if size <= request.max_bytes:
                return reply
        return self._reply(kept, page)

    def _reply(self, items: list[dict[str, Any]], page: Page) -> Reply:
        return Reply(
            self.cursors.request.op,
            self.snapshot,
            tuple(items),
            self.coverage,
            page,
            self.warnings,
            new_snapshot=self.new_snapshot,
        )

    def _require(self, size: int) -> None:
        request = self.cursors.request
        if size <= request.max_bytes:
            return
        possible = size <= MAX_BYTES
        raise QueryError(
            request.op,
            Code.LIMIT,
            Advice(
                f"The next item needs a reply of {size} bytes, over the --bytes limit "
                f"of {request.max_bytes}."
                + (
                    ""
                    if possible
                    else f" The most allowed is {MAX_BYTES}: use --fields."
                )
            ),
            phase="reply",
            limit="--bytes",
            value=request.max_bytes,
            unit="bytes",
            required=size,
            retry=replace(request, max_bytes=size) if possible else None,
            snapshot=self.snapshot,
        )
