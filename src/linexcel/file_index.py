"""Indexes of the workbooks of this machine: built once, read by every command.

A path is hashed at each command. The same bytes, with the same reference
files, find the index already built; other bytes get a new one. The import is
the one of ``linexcel serve``, in the same isolated worker and within the same
limits; only a finished index is published, in one move.

Under the data directory, beside the workspaces of ``serve``::

    cli/indexes/<key>/                  one index for each snapshot
    cli/paths/<key>.json                the snapshot last read for each path
    cli/builds/any.lock                 one worker at a time in this directory
    cli/builds/<key>.lock, <key>.*/     the build running for a path

An index lives as long as one path still names its snapshot.
"""

from __future__ import annotations

import hashlib
import json
import math
import os
import secrets
import sqlite3
import tempfile
import time
from collections.abc import Callable, Generator
from contextlib import contextmanager, suppress
from dataclasses import dataclass, replace
from pathlib import Path
from typing import Any

from linexcel._files import delete_released, long_path, once_released, try_lock
from linexcel._process_budget import WorkerRun, supervise, wall_clock
from linexcel.contract import DEFAULT_SECONDS, Advice, Code, QueryError, Request
from linexcel.lazy_store import INDEX_FILENAME, SCHEMA_VERSION, WorkbookIndex
from linexcel.macros import valid_excel_header
from linexcel.web_limits import (
    DEFAULT_WORKERS,
    MAX_TASK_SECONDS,
    MiB,
    TaskDefaults,
    directory_bytes,
    launcher_limits,
    launcher_memory_mb,
    physical_memory_mb,
)

DEFAULT_DATA_DIR = Path.home() / ".linexcel"
WORKBOOK_SUFFIXES = frozenset({".xlsx", ".xlsm", ".xlam", ".xla"})
#: A result the worker wrote is an error, a few lines, or a success, which can
#: be megabytes that nothing here needs.
_MAX_ERROR_BYTES = MiB
#: What an import raises on a package it cannot read; ``error`` is zlib's.
_INPUT_ERRORS = frozenset(
    {
        "BadZipFile",
        "KeyError",
        "NotImplementedError",
        "ParseError",
        "ValueError",
        "error",
    }
)
#: The option that sets the limit a worker was stopped for.
_LIMIT_OPTIONS = {
    "timeout": "--seconds",
    "memory_limit": "--memory-mb",
    "storage_limit": "--storage-mb",
}
#: Raised when the questions need more of an index than its schema says. An
#: index built with another one is built again, and never read.
_CONTENT = 5
#: The part of the time of a report that building its index may take. For a
#: million formulas the index takes three times as long as the report.
_INDEX_SHARE = 0.8
_BUILD_NOTE = "fileBuild"
#: The phase of a command that a build or a calculation keeps waiting.
_WAITING = "waiting"
#: The lock of whoever runs a worker: its memory is then the memory of all.
_ONE_WORKER = "any.lock"
#: Beside a partial index: the limits of a later build that held no more.
_ATTEMPT = "attempt.json"


@dataclass(frozen=True)
class Limits:
    """The limits in force for one build."""

    seconds: float
    memory_mb: int
    storage_mb: int
    storage_used: int

    @classmethod
    def of(cls, request: Request) -> Limits:
        """The request's limits, else those of ``linexcel serve`` but the time."""
        machine = launcher_limits(data_dir(request), None, request.storage_mb)
        task = TaskDefaults.for_server(machine.memory_mb, DEFAULT_WORKERS)
        return cls(
            DEFAULT_SECONDS if request.seconds is None else request.seconds,
            task.memory_mb if request.memory_mb is None else request.memory_mb,
            machine.storage_mb,
            machine.storage_used_bytes,
        )

    def room(self, replaced: int = 0) -> int:
        """MiB the data directory can still take, but for an index to replace."""
        return self.storage_mb - max(0, self.storage_used - replaced) // MiB


@dataclass(frozen=True)
class Stop:
    """What ended a build early: the option of the limit, and its value."""

    option: str
    at: float
    #: ``Limits.room`` of that build, and the bytes of the index it replaced.
    room: int = 0
    replaced: int = 0


def gets_further(request: Request, stop: Stop) -> bool:
    """Whether a build for ``request`` may hold more than the one stopped.

    The one rule for both questions: is another build worth its time, and is
    this command worth offering after an error.
    """
    limits = Limits.of(request)
    if stop.option == "--seconds":
        return limits.seconds > stop.at
    if stop.option == "--memory-mb":
        return limits.memory_mb > stop.at
    # Compare the room, not the quota, which can stay the same while what else
    # it covers goes. The default quota follows the free space of the disk,
    # which other programs move all the time: there, an index is only worth
    # building again for a real gain.
    noise = 0 if request.storage_mb or not stop.replaced else stop.room // 10
    return limits.room(stop.replaced) > stop.room + max(0, noise)


@dataclass(frozen=True)
class Source:
    """The bytes a question is about."""

    path: Path
    sha256: str
    size: int
    #: ``(name, SHA-256)`` of each supplied reference workbook, by name.
    references: tuple[tuple[str, str], ...]

    @property
    def snapshot(self) -> str:
        """Everything that decides what the index holds, and no path."""
        from importlib.metadata import version

        from linexcel import __version__

        identity = [
            __version__,
            version("formualizer"),
            SCHEMA_VERSION,
            _CONTENT,
            self.path.suffix.lower(),
            self.sha256,
            self.references,
        ]
        return "sha256:" + hashlib.sha256(json.dumps(identity).encode()).hexdigest()


@dataclass
class Index:
    """An open index; ``with`` closes it."""

    snapshot: str
    store: WorkbookIndex
    reused: bool
    #: What ended the last build tried for this snapshot, if it is partial.
    stopped: Stop | None

    def __enter__(self) -> Index:
        return self

    def __exit__(self, *_: object) -> None:
        self.store.close()

    @property
    def revision(self) -> str:
        """This build of the snapshot: a rebuild can hold more of it."""
        from linexcel.graph_store import generation

        return f"{self.snapshot} {generation(self.store.path)}"

    @property
    def bytes(self) -> int:
        return self.store.path.stat().st_size


def data_dir(request: Request) -> Path:
    return Path(request.data_dir) if request.data_dir else DEFAULT_DATA_DIR


def _key(text: str) -> str:
    return hashlib.sha256(text.encode("utf-8", "surrogatepass")).hexdigest()[:32]


def _hashed(request: Request, path: Path, copy_to: Path | None) -> tuple[str, int]:
    """SHA-256 and size of a file, copied on the way when asked."""
    digest, size = hashlib.sha256(), 0
    with path.open("rb") as source:
        with copy_to.open("xb") if copy_to else open(os.devnull, "wb") as target:
            while chunk := source.read(MiB):
                request.check_cancelled()
                digest.update(chunk)
                target.write(chunk)
                size += len(chunk)
    return digest.hexdigest(), size


def _stopped(meta: dict[str, Any]) -> str | None:
    """The option of the limit that kept the import from finishing, if one did."""
    reasons = {sheet.get("reason") for sheet in meta.get("sheetDetails", [])}
    if "storage_budget" in reasons:
        return "--storage-mb"
    unfinished = any(
        entry.get("reason") == "time_budget" for entry in meta.get("diagnostics", [])
    )
    return "--seconds" if unfinished or "time_budget" in reasons else None


def _note(stop: Stop | None) -> dict[str, Any]:
    if stop is None:
        return {"stopped": None}
    return {"stopped": stop.option, "stoppedAt": stop.at, "room": stop.room}


def _cells(meta: dict[str, Any]) -> int:
    return meta["formulaCount"] + meta["inputCount"]


class FileIndexes:
    """Finds or builds the index that answers one request."""

    def __init__(self, request: Request):
        self.request = request
        #: The workbook of the request, or the second of two.
        self.workbook = request.workbook
        #: The request with the limits of this build: the second of two has the
        #: time that the first left.
        self.allowed = request
        #: Of the time of the request, what its build has.
        self.share = 1.0
        #: The index of the first of two, closed while the second waits its turn.
        self.held: Index | None = None
        # One for the whole command, whatever it has to build first.
        seconds = DEFAULT_SECONDS if request.seconds is None else request.seconds
        self.seconds, self.deadline = seconds, time.monotonic() + seconds
        #: What the workers were measured to use, the most of all.
        self.evidence: dict[str, Any] = {}
        # What it may wait for others, all told, besides that time.
        self.patience = seconds
        self.data_dir = long_path(data_dir(request))
        self.root = self.data_dir / "cli"

    # Reading ---------------------------------------------------------------

    def source(self) -> Source:
        """The request's workbook and references, read and hashed."""
        path = Path(self.workbook)
        return self._read(path, self._references())

    def indexed(self, source: Source) -> bool:
        index = self._open(source.snapshot)
        if index is None:
            return False
        with index:
            return True

    def open(self) -> Index:
        """The index of the request's workbook, built if there is none yet."""
        if self.workbook.startswith("@"):
            snapshot = self.workbook[1:]
            index = self._open(snapshot)
            if index is None:
                raise self._error(
                    Code.UNKNOWN_SNAPSHOT,
                    "No index is kept for this snapshot: its workbook changed, was "
                    "never indexed here, or was by another version of linexcel. Give "
                    "the path of the workbook.",
                    "index",
                )
            return index
        try:
            source = self.source()
            index = None if self.request.rebuild else self._sufficient(source.snapshot)
            if index is None:
                index = self._build(source)
        except QueryError as error:
            error.snapshot = error.snapshot or self._previous()
            raise
        self._remember(index.snapshot)
        return index

    def open_for_report(self) -> Index:
        """The index, built in a part of the time: a report takes the rest."""
        seconds = max(1, math.floor(self.seconds * _INDEX_SHARE))
        if seconds < self.seconds:
            self.allowed = replace(self.request, seconds=seconds)
            self.share = _INDEX_SHARE
        return self.open()

    @property
    def memory_mb(self) -> int:
        return Limits.of(self.request).memory_mb

    def _measured(self, run: WorkerRun) -> None:
        peaks = [
            found["memoryPeakMiB"]
            for found in (self.evidence, run.evidence)
            if found.get("memoryPeakMiB") is not None
        ]
        self.evidence = {
            **run.evidence,
            **({"memoryPeakMiB": max(peaks)} if peaks else {}),
        }

    def _references(self) -> list[Path]:
        if self.request.refs_dir is None:
            return []
        try:
            return sorted(
                path
                for path in Path(self.request.refs_dir).iterdir()
                if path.suffix.lower() in WORKBOOK_SUFFIXES
                # Excel's lock file of an open workbook.
                and not path.name.startswith("~$")
                and path.is_file()
            )
        except OSError as exc:
            raise self._unreadable(self.request.refs_dir, exc) from None

    def _read(
        self, path: Path, references: list[Path], copy_to: Path | None = None
    ) -> Source:
        """Hash the files, and copy them as a ``serve`` project when asked."""
        if path.suffix.lower() not in WORKBOOK_SUFFIXES:
            raise self._error(
                Code.UNREADABLE,
                f"{path} is not an .xlsx, .xlsm, .xlam or .xla file.",
                "source",
            )
        current = path
        try:
            with path.open("rb") as stream:
                if not valid_excel_header(stream.read(8), path.name):
                    raise self._error(
                        Code.UNREADABLE, f"{path} is not an Excel workbook.", "source"
                    )
            digest, size = _hashed(
                self.request, path, copy_to and copy_to / "workbook.xlsx"
            )
            hashes = []
            for current in references:
                target = copy_to and copy_to / "references" / current.name
                hashes.append((current.name, _hashed(self.request, current, target)[0]))
        except OSError as exc:
            raise self._unreadable(current, exc) from None
        return Source(path, digest, size, tuple(hashes))

    def _index_path(self, snapshot: str) -> Path:
        return self.root / "indexes" / _key(snapshot) / INDEX_FILENAME

    def _open(self, snapshot: str) -> Index | None:
        path = self._index_path(snapshot)
        if not path.is_file():
            return None
        store, note = None, {}
        # Deleted since, or damaged: as if it was never built.
        with suppress(sqlite3.DatabaseError, ValueError):
            store = WorkbookIndex(path)
            note = json.loads(store.note(_BUILD_NOTE) or "{}")
        built = note.get("snapshot"), note.get("content")
        if store is None or built != (snapshot, _CONTENT):
            if store is not None:
                store.close()
            return None
        index = Index(snapshot, store, True, None)
        if note["stopped"]:
            with suppress(OSError, ValueError):
                note.update(json.loads((path.parent / _ATTEMPT).read_text("utf-8")))
            index.stopped = Stop(
                note["stopped"], note["stoppedAt"], note.get("room", 0), index.bytes
            )
        return index

    def _sufficient(self, snapshot: str) -> Index | None:
        """The index, unless this request allows more than what stopped it."""
        index = self._open(snapshot)
        if index and index.stopped and gets_further(self.allowed, index.stopped):
            index.store.close()
            return None
        return index

    @contextmanager
    def beside(
        self, index: Index, workbook: str
    ) -> Generator[tuple[FileIndexes, Index]]:
        """The index of a second workbook, within the time of the first."""
        other = FileIndexes(self.request)
        other.workbook, other.held = workbook, index
        other.deadline, other.patience = self.deadline, self.patience
        # In whole seconds: a tenth more than what stopped an import the last
        # time is no reason to try again.
        left = max(1, math.ceil(self.deadline - time.monotonic()))
        other.allowed = replace(self.request, seconds=min(left, self.seconds))
        with other.open() as second:
            yield other, second

    # Building --------------------------------------------------------------

    def _build(self, source: Source) -> Index:
        limits = Limits.of(self.allowed)
        self.root.mkdir(mode=0o700, parents=True, exist_ok=True)
        key = self._record().stem
        # The path lock protects staging from cleanup and coalesces rebuilds.
        # The directory lock keeps the worker memory budget shared across
        # workbooks, even across CLI processes and MCP sessions.
        with (
            self._locked(f"{key}.lock", self.held) as waited,
            self._locked(_ONE_WORKER, self.held) as queued,
        ):
            if waited or not self.request.rebuild:
                if index := self._sufficient(source.snapshot):
                    return index
            if waited or queued:
                limits = Limits.of(self.allowed)
            if limits.storage_used + source.size > limits.storage_mb * MiB:
                stop = Stop("--storage-mb", limits.storage_mb, limits.room())
                raise self.limit(stop, "storage")
            # Measured at once, as ``gets_further`` will compare it.
            replaced = 0
            if existing := self._open(source.snapshot):
                with existing:
                    replaced = existing.bytes
            stops = {
                "--seconds": Stop("--seconds", limits.seconds),
                "--memory-mb": Stop("--memory-mb", limits.memory_mb),
                "--storage-mb": Stop(
                    "--storage-mb", limits.storage_mb, limits.room(replaced), replaced
                ),
            }
            staging = self.root / "builds" / f"{key}.{secrets.token_hex(4)}"
            try:
                return self._import(source, staging, limits, stops)
            finally:
                delete_released([staging], 10)

    @contextmanager
    def _locked(self, name: str, index: Index | None = None) -> Generator[bool]:
        """Hold a lock of the data directory; say whether another held it first.

        Waiting may last as long as a build, and takes nothing from the time
        of what follows. An ``index`` open here is closed meanwhile, for the
        one awaited may have to replace it, and opened again.
        """
        builds = self.root / "builds"
        builds.mkdir(parents=True, exist_ok=True)
        with (builds / name).open("a+b") as stream:
            asked, waited = time.monotonic(), False
            while not try_lock(stream):
                if index and not waited:
                    index.store.close()
                waited = True
                left = asked + self.patience - time.monotonic()
                if left <= 0:
                    snapshot = index.snapshot if index else None
                    raise self.out_of_time(_WAITING, snapshot)
                self.request.cancelled.wait(min(0.05, left))
                self.request.check_cancelled()
            spent = time.monotonic() - asked
            self.patience -= spent
            self.deadline += spent
            if index and waited:
                again = self._open(index.snapshot)
                if again is None:
                    raise self._replaced("calculation")
                index.store, index.stopped = again.store, again.stopped
            yield waited

    def _import(
        self, source: Source, staging: Path, limits: Limits, stops: dict[str, Stop]
    ) -> Index:
        """Import a copy of the source in the isolated worker, then publish it.

        The worker reads exactly the bytes that were hashed: a workbook saved
        meanwhile cannot give the index of one version to the hash of another.
        """
        task = staging / "tasks" / "build"
        task.mkdir(parents=True)
        (staging / "references").mkdir()
        source = self._read(source.path, self._references(), staging)
        quota = limits.storage_mb * MiB
        _write_json(staging / "project.json", {"filename": source.path.name})
        _write_json(
            task / "request.json",
            {
                "operation": "import",
                "seconds": limits.seconds,
                "storageBytes": max(0, quota - directory_bytes(self.data_dir)),
                "startedAt": wall_clock(),
            },
        )
        run = supervise(
            "linexcel.web_worker",
            task,
            seconds=limits.seconds,
            memory_mb=limits.memory_mb,
            over_storage=lambda: directory_bytes(self.data_dir) > quota,
            cancelled=self.request.cancelled,
        )
        self._measured(run)
        self.request.check_cancelled()
        failure = run.failure(task)
        if failure is None:
            result = task / "result.json"
            if result.stat().st_size <= _MAX_ERROR_BYTES:
                failure = _read_result(run, result)[1]
        if failure is not None:
            stop = stops.get(_LIMIT_OPTIONS.get(failure["kind"], ""))
            if stop is None:
                raise self._failed(failure, "import")
            if stop.option == "--storage-mb":
                if index := self._no_better(source.snapshot, stop):
                    return index
            raise self.limit(stop, "import")
        return self._publish(source.snapshot, task / INDEX_FILENAME, stops)

    def calculate(self, index: Index, node_id: str) -> dict[str, Any]:
        """One cell, calculated in the isolated worker of ``linexcel serve``."""
        with self._locked(_ONE_WORKER, index):
            question = {"operation": "evaluate", "nodeId": node_id}
            return self._calculated(index, question)

    def compare_results(
        self, index: Index, start: tuple[int, ...], limit: int, share: float
    ) -> dict[str, Any]:
        """The saved results that a calculation does not give, in that worker.

        It stops by itself within its ``share`` of the time left, and says how
        far it went: see ``file_results.stale_results``.
        """
        with self._locked(_ONE_WORKER, index):
            left = max(0, self.deadline - time.monotonic())
            question = {"operation": "compare_results", "start": start, "limit": limit}
            # What it found is lost if it is killed: it needs a moment to write it.
            until = wall_clock() + left * share - min(2, left / 10)
            return self._calculated(index, {**question, "until": until})

    def report(self, index: Index, question: dict[str, Any]) -> dict[str, Any]:
        """The graph of ``report_graph``, built in that worker.

        Its results take most of the time left, the steps of its formulas a
        part of the rest: what is missing then is said in the graph.
        """
        with self._locked(_ONE_WORKER, index):
            left = max(0, self.deadline - time.monotonic())
            now = wall_clock()
            steps = min(left * 0.8, left * 0.6 + (question["stepSeconds"] or 0))
            if question["stepSeconds"] is None:
                steps = left * 0.8
            return self._calculated(
                index,
                {
                    "operation": "report_graph",
                    **question,
                    "until": now + left * 0.6,
                    "stepsUntil": now + steps,
                },
            )

    def _calculated(self, index: Index, question: dict[str, Any]) -> dict[str, Any]:
        """What the worker answers, with the index open here: nothing replaces it
        under the worker. What the worker writes leaves with its folder.
        """
        memory_mb = Limits.of(self.request).memory_mb
        if time.monotonic() >= self.deadline:
            raise self.out_of_time("calculation", index.snapshot)
        with tempfile.TemporaryDirectory(
            prefix="linexcel-calc-", ignore_cleanup_errors=True
        ) as folder:
            task = Path(folder) / "tasks" / "calc"
            task.mkdir(parents=True)
            _write_json(Path(folder) / "project.json", {})
            path = str(index.store.path.resolve())
            _write_json(task / "request.json", {**question, "index": path})
            run = supervise(
                "linexcel.web_worker",
                task,
                seconds=self.deadline - time.monotonic(),
                memory_mb=memory_mb,
                over_storage=lambda: False,
                cancelled=self.request.cancelled,
            )
            self._measured(run)
            self.request.check_cancelled()
            result, failure = None, run.failure(task)
            if failure is None:
                result, failure = _read_result(run, task / "result.json")
        if result is not None:
            return result
        assert failure is not None
        if failure["kind"] == "timeout":
            raise self.out_of_time("calculation", index.snapshot)
        if failure["kind"] == "memory_limit":
            stop = Stop("--memory-mb", memory_mb)
            raise self.limit(stop, "calculation", index.snapshot)
        raise self._failed(failure, "calculation")

    def _no_better(self, snapshot: str, stop: Stop, cells: int = 0) -> Index | None:
        """The partial index there is, when a new build holds no more cells.

        It stays as it is, and its cursors with it. The limits that got no
        further are written beside it, so that they are not tried again.
        """
        index = self._open(snapshot)
        if index is None:
            return None
        if index.stopped is None or _cells(index.store.meta) < cells:
            index.store.close()
            return None
        _write_json(index.store.path.parent / _ATTEMPT, _note(stop))
        return replace(index, stopped=stop)

    def _publish(self, snapshot: str, built: Path, stops: dict[str, Stop]) -> Index:
        with WorkbookIndex(built, writable=True) as store:
            stop, cells = stops.get(_stopped(store.meta) or ""), _cells(store.meta)
            note = {"snapshot": snapshot, "content": _CONTENT, **_note(stop)}
            store.set_note(_BUILD_NOTE, json.dumps(note))
        if stop and (existing := self._open(snapshot)):
            with existing:
                if existing.stopped is None:
                    raise self.limit(stop, "import", snapshot)
            # As many cells, with more of their sources known, is better.
            least = cells if stop.option == "--storage-mb" else cells + 1
            if index := self._no_better(snapshot, stop, least):
                return index
        # Named first, so that no other command takes it for an orphan.
        self._remember(snapshot, prune=False)
        path = self._index_path(snapshot)
        path.parent.mkdir(parents=True, exist_ok=True)
        try:
            delete_released([path.parent / _ATTEMPT])
            once_released(lambda: built.replace(path), 10)
        except PermissionError:
            raise self._error(
                Code.BUSY,
                "Another command is reading the index of this workbook, which "
                "stays as it was. Run this one again once the other has ended.",
                "publish",
                snapshot=snapshot,
            ) from None
        self._prune()
        index = self._open(snapshot)
        if index is None:
            raise self._replaced("publish")
        return replace(index, reused=False)

    # Which path holds which snapshot ----------------------------------------

    def _record(self) -> Path:
        parts = [self.workbook, self.request.refs_dir]
        resolved = [str(Path(part).resolve()) if part else "" for part in parts]
        return self.root / "paths" / (_key("\0".join(resolved)) + ".json")

    def _previous(self) -> str | None:
        """The snapshot last read for this path, if its index is still there."""
        with suppress(OSError, ValueError, KeyError):
            snapshot = json.loads(self._record().read_text("utf-8"))["snapshot"]
            index = self._open(snapshot)
            if index is not None:
                index.store.close()
                return snapshot
        return None

    def _remember(self, snapshot: str, *, prune: bool = True) -> None:
        record = self._record()
        value = {
            "path": str(Path(self.workbook).resolve()),
            "snapshot": snapshot,
        }
        with suppress(OSError, ValueError):
            if json.loads(record.read_text("utf-8")) == value:
                return
        record.parent.mkdir(parents=True, exist_ok=True)
        _write_json(record, value)
        if prune:
            self._prune()

    def _prune(self) -> None:
        """Delete what no existing workbook needs any more.

        That is the indexes no path names, and what a killed command left of
        its build. A workbook whose folder is missing too can be on a drive
        that is not plugged in: it keeps its index. While one record cannot
        be read, nothing says which index it names, and none is deleted.
        """
        # Publication writes the path record before creating its index folder.
        # Only consider folders already present when we start reading records.
        folders = list((self.root / "indexes").glob("*"))
        # A workbook asked for by its snapshot: its own path can hold other bytes.
        asked = (self.request.workbook, self.request.new_workbook)
        named = {_key(book[1:]) for book in asked if book and book.startswith("@")}
        for record in (self.root / "paths").glob("*.json"):
            try:
                text = once_released(lambda record=record: record.read_bytes(), 0.5)
            except FileNotFoundError:
                continue
            except OSError:
                return
            with suppress(ValueError, KeyError):
                value = json.loads(text)
                path = Path(value["path"])
                if path.parent.is_dir() and not path.exists():
                    with suppress(OSError):
                        record.unlink()
                        (self.root / "builds" / f"{record.stem}.lock").unlink()
                else:
                    named.add(_key(value["snapshot"]))
        for folder in folders:
            if folder.name not in named:
                # One still being read goes the next time.
                with suppress(OSError):
                    delete_released([folder], 0)
        for folder in (self.root / "builds").glob("*.*"):
            if folder.suffix != ".lock":
                with suppress(OSError):
                    with folder.with_suffix(".lock").open("a+b") as stream:
                        if try_lock(stream):
                            delete_released([folder], 0)

    def kept(
        self, index: Index, key: Any, compute: Callable[[Any], Any], least: float = 1
    ) -> None:
        """Give ``compute`` what it returned for this key before, or ``None``.

        What took more than ``least`` seconds is written beside the index, and
        goes with it: each page of an answer would otherwise find it again.
        """
        name = _key(json.dumps([index.revision, key]))
        path = index.store.path.parent / f"kept-{name}.json"
        known = None
        with suppress(OSError, ValueError):
            known = json.loads(path.read_text("utf-8"))
        started = time.monotonic()
        value = compute(known)
        if known is None and time.monotonic() - started > least:
            with suppress(OSError):
                _write_json(path, value)

    # Errors ----------------------------------------------------------------

    def _error(self, code: Code, message: str, phase: str, **details) -> QueryError:
        return QueryError(self.request.op, code, message, phase, **details)

    def _replaced(self, phase: str) -> QueryError:
        return self._error(
            Code.BUSY,
            "Another command has just replaced the index. Run this one again.",
            phase,
        )

    def rebuilding(self) -> Request:
        return replace(self.request.rebuilding(), workbook=self.workbook)

    def damaged(self, exc: Exception) -> QueryError:
        """The index cannot be read: opening one checks its first page only.

        Only what SQLite calls damage is: another build would not help a disk
        that is full or fails.
        """
        name = getattr(exc, "sqlite_errorname", None) or "SQLITE_CORRUPT"
        if name == "SQLITE_FULL":
            return self._error(
                Code.INTERNAL,
                f"No space is left to sort what is read of {self.workbook}: {exc}. "
                f"Free some on the disks of {tempfile.gettempdir()} and "
                f"{self.data_dir}, then run this again.",
                "index",
            )
        if not name.startswith(("SQLITE_CORRUPT", "SQLITE_NOTADB", "SQLITE_ERROR")):
            return self._error(
                Code.INTERNAL,
                f"The index of {self.workbook} cannot be read: {exc} ({name}). Check "
                f"the disk of {self.data_dir}, or give another --data-dir, and run "
                "this again.",
                "index",
            )
        rebuild = self.rebuilding()
        useless = self.workbook.startswith("@") or rebuild == self.request
        return self._error(
            Code.INTERNAL,
            f"The index of {self.workbook} is damaged: {exc}. Build it again.",
            "index",
            retry=None if useless else rebuild,
        )

    def _unreadable(self, path: object, exc: OSError) -> QueryError:
        reason = exc.strerror or type(exc).__name__
        return self._error(
            Code.UNREADABLE, f"{path} cannot be read: {reason}.", "source"
        )

    def _failed(self, failure: dict[str, Any], phase: str) -> QueryError:
        message = f"The {phase} failed: {failure['kind']}: {failure['message']}"
        # zipfile raises a bare RuntimeError on an encrypted part; any other one
        # is not about the file.
        encrypted = failure["kind"] == "RuntimeError" and "encrypted" in message
        if phase == "import" and (encrypted or failure["kind"] in _INPUT_ERRORS):
            return self._error(Code.UNREADABLE, message, phase)
        if diagnostic := failure.get("diagnostic", "").strip():
            message += "\n" + diagnostic[-1_000:]
        return self._error(Code.INTERNAL, message, phase, worker=failure)

    def out_of_time(self, phase: str, snapshot: str | None) -> QueryError:
        """The command ran out of time, other than in a build."""
        return self.limit(Stop("--seconds", self.seconds), phase, snapshot)

    def incomplete(self, index: Index) -> QueryError:
        """Why this index misses what the request needs, and how to get it."""
        assert index.stopped is not None
        more = ""
        if index.stopped.option == "--seconds":
            estimate = index.store.meta.get("importEstimate")
            # A report gives a build only a part of its time.
            needed = math.ceil(estimate["seconds"] / self.share) if estimate else 0
            if estimate is None:
                time_needed = f"it can take up to {MAX_TASK_SECONDS} s"
            elif estimate["beyondMaximum"] or needed > MAX_TASK_SECONDS:
                time_needed = (
                    f"the whole workbook needs more than {MAX_TASK_SECONDS} s, the "
                    "longest allowed, which reads as much of it as possible"
                )
            else:
                time_needed = f"allow it about {needed} s"
            more = (
                " What was read is kept, but a build starts from the beginning: "
                f"{time_needed}, with a tool that waits as long or in the background."
            )
        return self.limit(index.stopped, "import", index.snapshot, more)

    def limit(
        self, stop: Stop, phase: str, snapshot: str | None = None, more: str = ""
    ) -> QueryError:
        """What a limit stopped, and the same command with more when there is more.

        ``more`` says what that command takes.
        """
        request, unit = self.request, "MiB"
        after_cleanup, whose = None, ""
        if stop.option == "--seconds":
            unit, message = "s", "The time allowed ran out"
            if self.allowed != request and stop.at < self.seconds:
                whose = (
                    f"The second workbook had {stop.at:g} s left. "
                    if request.new_workbook
                    else f"The index had {stop.at:g} s of it. "
                )
                stop = replace(stop, at=self.seconds)
            larger = [replace(request, seconds=MAX_TASK_SECONDS)]
            otherwise = "This is the longest allowed."
            if phase == _WAITING:
                message = (
                    "Another build or calculation holds the data directory, and the "
                    "time allowed to wait for it ran out"
                )
                otherwise += " Run this one again once the other has ended."
        elif stop.option == "--memory-mb":
            message = f"The {phase} needed more memory than allowed"
            ceiling = launcher_memory_mb(physical_memory_mb())
            larger = [
                replace(request, memory_mb=None),
                replace(request, memory_mb=ceiling),
            ]
            otherwise = "This is half of this machine's memory."
        else:
            message = "The data directory would hold more than allowed"
            larger = [replace(request, storage_mb=None)]
            after_cleanup = replace(self.rebuilding(), storage_mb=None)
            otherwise = "Free some space on its disk first."
        if phase == "import" and self.workbook.startswith("@"):
            larger = []
            after_cleanup = None
            otherwise = "Give the path of the workbook to index it again."
        ask = next(
            (r for r in larger if r != request and gets_further(r, stop)),
            None,
        )
        return self._error(
            Code.LIMIT,
            Advice(
                f"{whose}{message}: {stop.option} is {stop.at:g} {unit}."
                + (more if ask else f" {otherwise}")
            ),
            phase,
            limit=stop.option,
            value=stop.at,
            unit=unit,
            retry=ask,
            snapshot=snapshot,
            after_cleanup=None if ask else after_cleanup,
        )


def _read_result(run: WorkerRun, path: Path) -> tuple[Any, dict[str, Any] | None]:
    """What a worker wrote: its result, or its error with the limit behind it."""
    written = json.loads(path.read_text("utf-8"))
    if error := written.get("error"):
        return None, run.classified(error)
    return written["result"], None


def _write_json(path: Path, value: dict[str, Any]) -> None:
    temporary = path.with_name(f"{path.name}.{secrets.token_hex(4)}.tmp")
    temporary.write_text(json.dumps(value), "utf-8")
    once_released(lambda: temporary.replace(path))
