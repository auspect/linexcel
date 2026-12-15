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
import shlex
import threading
from collections.abc import Callable, Iterator
from dataclasses import dataclass, field, replace
from enum import IntEnum, StrEnum
from typing import Any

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
DIRECTIONS = ("precedents", "dependents")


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
    direction: str = DIRECTIONS[0]
    depth: int = DEFAULT_DEPTH
    nodes: int = DEFAULT_NODES
    #: The workbook or the sheet whose readers ``links`` lists.
    source: str | None = None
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
        for option, value, default in (
            ("--direction", self.direction, DIRECTIONS[0]),
            ("--depth", self.depth, DEFAULT_DEPTH),
            ("--nodes", self.nodes, DEFAULT_NODES),
            ("--from", self.source, None),
            ("--refs-dir", self.refs_dir, None),
            ("--data-dir", self.data_dir, None),
            ("--fields", ",".join(self.fields or ()) or None, None),
            ("--limit", self.limit, DEFAULT_ITEMS),
            ("--bytes", self.max_bytes, DEFAULT_BYTES),
            ("--seconds", self.seconds, None),
            ("--memory-mb", self.memory_mb, None),
            ("--storage-mb", self.storage_mb, None),
            ("--cursor", self.cursor, None),
        ):
            if value != default:
                text = f"{value:g}" if isinstance(value, float) else str(value)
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

    @property
    def exit(self) -> Exit:
        return Exit.OK

    def to_dict(self) -> dict[str, Any]:
        return {
            "v": VERSION,
            "ok": True,
            "op": self.op,
            "snapshot": self.snapshot,
            "items": list(self.items),
            "coverage": {
                "complete": self.coverage.complete,
                "scope": self.coverage.scope,
                "reasons": list(self.coverage.reasons),
            },
            "page": {"more": self.page.more, "cursor": self.page.cursor},
            "warnings": list(self.warnings),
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

    @classmethod
    def internal(cls, op: str, exc: Exception) -> QueryError:
        return cls(op, Code.INTERNAL, f"{type(exc).__name__}: {exc}", "command")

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
            "message": self.message,
        }
        if self.limit:
            # Only limit messages contain options. Never rewrite a path, cell
            # value or sheet name that happens to look like one.
            error["limit"] = render_option(self.limit)
            error["message"] = self.message.replace(self.limit, error["limit"]).replace(
                "--fields", render_option("--fields")
            )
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
                "This cursor belongs to another query: between two pages, only "
                "--limit and --bytes may change.",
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


#: An item and its place in the order, which a cursor remembers.
Row = tuple[tuple[int, ...], dict[str, Any]]


@dataclass(frozen=True)
class Draft:
    """A reply before its items are chosen."""

    cursors: Cursors
    snapshot: str | None
    coverage: Coverage
    warnings: tuple[str, ...] = ()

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
            row = next(rows, None)
            following = Page(True, self.cursors.issue(key)) if row else Page()
            # An encoded item ends with a newline, which weighs as much as the
            # comma before every item but the first.
            size = used + len(encode(item)) - (not kept)
            total = size + len(encode(self._reply([], following).to_dict()))
            if kept and total > request.max_bytes:
                break
            self._require(total)
            kept.append(item)
            used, page = size, following
        return self._reply(kept, page)

    def _reply(self, items: list[dict[str, Any]], page: Page) -> Reply:
        return Reply(
            self.cursors.request.op,
            self.snapshot,
            tuple(items),
            self.coverage,
            page,
            self.warnings,
        )

    def _require(self, size: int) -> None:
        request = self.cursors.request
        if size <= request.max_bytes:
            return
        possible = size <= MAX_BYTES
        raise QueryError(
            request.op,
            Code.LIMIT,
            f"The next item needs a reply of {size} bytes, over the --bytes limit of "
            f"{request.max_bytes}."
            + ("" if possible else f" The most allowed is {MAX_BYTES}: use --fields."),
            phase="reply",
            limit="--bytes",
            value=request.max_bytes,
            unit="bytes",
            required=size,
            retry=replace(request, max_bytes=size) if possible else None,
            snapshot=self.snapshot,
        )
