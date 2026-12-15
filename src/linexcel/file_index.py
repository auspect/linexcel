"""Indexes of the workbooks of this machine: built once, read by every command.

A path is hashed at each command. The same bytes, with the same reference
files, find the index already built; other bytes get a new one. The import is
the one of ``linexcel serve``, in the same isolated worker and within the same
limits; only a finished index is published, in one move.

Under the data directory, beside the workspaces of ``serve``::

    cli/indexes/<key>/                  one index for each snapshot
    cli/paths/<key>.json                the snapshot last read for each path
    cli/builds/<key>.lock, <key>.*/     the build running for a path

An index lives as long as one path still names its snapshot.
"""

from __future__ import annotations

import hashlib
import json
import os
import secrets
import sqlite3
import threading
import time
from collections.abc import Generator
from contextlib import contextmanager, suppress
from dataclasses import dataclass, replace
from pathlib import Path
from typing import Any

from linexcel._files import delete_released, long_path, once_released, try_lock
from linexcel._process_budget import supervise, wall_clock
from linexcel.contract import DEFAULT_SECONDS, Code, QueryError, Request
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
_BUILD_NOTE = "fileBuild"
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

    def room(self, index: Index | None = None) -> int:
        """MiB the data directory can still take, once ``index`` is replaced."""
        used = max(0, self.storage_used - (index.bytes if index else 0))
        return self.storage_mb - used // MiB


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
    #: The option whose limit ended the import early, and its value.
    stopped: str | None
    stopped_at: float | None
    #: ``Limits.room`` of the last build tried for this snapshot.
    room: int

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


def _hashed(path: Path, copy_to: Path | None = None) -> tuple[str, int]:
    """SHA-256 and size of a file, copied on the way when asked."""
    digest, size = hashlib.sha256(), 0
    with path.open("rb") as source:
        with copy_to.open("xb") if copy_to else open(os.devnull, "wb") as target:
            while chunk := source.read(MiB):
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


def _note(stopped: str | None, limits: Limits, room: int) -> dict[str, Any]:
    at = limits.seconds if stopped == "--seconds" else limits.storage_mb
    return {"stopped": stopped, "stoppedAt": at if stopped else None, "room": room}


def _cells(meta: dict[str, Any]) -> int:
    return meta["formulaCount"] + meta["inputCount"]


class FileIndexes:
    """Finds or builds the index that answers one request."""

    def __init__(self, request: Request):
        self.request = request
        self.data_dir = long_path(data_dir(request))
        self.root = self.data_dir / "cli"

    # Reading ---------------------------------------------------------------

    def source(self) -> Source:
        """The request's workbook and references, read and hashed."""
        path = Path(self.request.workbook)
        return self._read(path, self._references())

    def indexed(self, source: Source) -> bool:
        index = self._open(source.snapshot)
        if index is None:
            return False
        with index:
            return True

    def open(self) -> Index:
        """The index of the request's workbook, built if there is none yet."""
        if self.request.workbook.startswith("@"):
            snapshot = self.request.workbook[1:]
            index = self._open(snapshot)
            if index is None:
                raise self._error(
                    Code.UNKNOWN_SNAPSHOT,
                    "No index is kept for this snapshot: its workbook changed or "
                    "was never indexed here. Give the path of the workbook.",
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
            digest, size = _hashed(path, copy_to and copy_to / "workbook.xlsx")
            hashes = []
            for current in references:
                target = copy_to and copy_to / "references" / current.name
                hashes.append((current.name, _hashed(current, target)[0]))
        except OSError as exc:
            raise self._unreadable(current, exc) from None
        return Source(path, digest, size, tuple(hashes))

    def _index_path(self, snapshot: str) -> Path:
        return self.root / "indexes" / _key(snapshot) / INDEX_FILENAME

    def _open(self, snapshot: str) -> Index | None:
        path = self._index_path(snapshot)
        if not path.is_file():
            return None
        try:
            store = WorkbookIndex(path)
        except (sqlite3.DatabaseError, ValueError):
            return None  # Deleted since, or damaged: as if it was never built.
        note = json.loads(store.note(_BUILD_NOTE) or "{}")
        if note.get("snapshot") != snapshot:
            store.close()
            return None
        if note["stopped"]:
            with suppress(OSError, ValueError):
                note.update(json.loads((path.parent / _ATTEMPT).read_text("utf-8")))
        return Index(
            snapshot,
            store,
            True,
            note["stopped"],
            note["stoppedAt"],
            note.get("room", 0),
        )

    def _sufficient(self, snapshot: str) -> Index | None:
        """The index, unless this request allows more than what stopped it."""
        index = self._open(snapshot)
        if index is None or index.stopped is None:
            return index
        limits = Limits.of(self.request)
        if index.stopped == "--seconds":
            more = limits.seconds > (index.stopped_at or 0)
        else:
            # A quota can stay the same while what else it covers goes. The
            # default one follows the free space of the disk, which other
            # programs move all the time: only a real gain is worth a build.
            least = 0 if self.request.storage_mb else index.room // 10
            more = limits.room(index) > index.room + least
        if not more:
            return index
        index.store.close()
        return None

    # Building --------------------------------------------------------------

    def _build(self, source: Source) -> Index:
        limits = Limits.of(self.request)
        if limits.storage_used + source.size > limits.storage_mb * MiB:
            raise self.limit("--storage-mb", limits, "storage")
        builds = self.root / "builds"
        self.root.mkdir(mode=0o700, parents=True, exist_ok=True)
        builds.mkdir(exist_ok=True)
        key = self._record().stem
        with self._locked(builds / f"{key}.lock", limits) as waited:
            if waited:
                # Whoever held the lock has just built what this request wants,
                # or at least changed what the data directory holds.
                if index := self._sufficient(source.snapshot):
                    return index
                limits = Limits.of(self.request)
            # Measured at once, as ``_sufficient`` will compare it.
            if existing := self._open(source.snapshot):
                existing.store.close()
            room = limits.room(existing)
            staging = builds / f"{key}.{secrets.token_hex(4)}"
            try:
                return self._import(source, staging, limits, room)
            finally:
                delete_released([staging], 10)

    @contextmanager
    def _locked(self, path: Path, limits: Limits) -> Generator[bool]:
        """Hold the build for one path; says whether another held it first.

        Waiting may last as long as a build, and takes nothing from the next.
        """
        waited, deadline = False, time.monotonic() + limits.seconds
        with path.open("a+b") as stream:
            while not try_lock(stream):
                waited = True
                if time.monotonic() >= deadline:
                    raise self.limit("--seconds", limits, "waiting for another build")
                time.sleep(0.05)
            yield waited

    def _import(
        self, source: Source, staging: Path, limits: Limits, room: int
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
            cancelled=threading.Event(),
        )
        failure = run.failure(task)
        if failure is None:
            result = task / "result.json"
            if result.stat().st_size <= _MAX_ERROR_BYTES:
                error = json.loads(result.read_text("utf-8")).get("error")
                failure = run.classified(error) if error else None
        if failure is not None:
            if failure["kind"] == "storage_limit":
                note = _note("--storage-mb", limits, room)
                if index := self._no_better(source.snapshot, note):
                    return index
            raise self._failed(failure, limits)
        return self._publish(source.snapshot, task / INDEX_FILENAME, limits, room)

    def _no_better(
        self, snapshot: str, note: dict[str, Any], cells: int = 0
    ) -> Index | None:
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
        _write_json(index.store.path.parent / _ATTEMPT, note)
        return replace(
            index,
            stopped=note["stopped"],
            stopped_at=note["stoppedAt"],
            room=note["room"],
        )

    def _publish(self, snapshot: str, built: Path, limits: Limits, room: int) -> Index:
        with WorkbookIndex(built, writable=True) as store:
            stopped, cells = _stopped(store.meta), _cells(store.meta)
            note = _note(stopped, limits, room)
            store.set_note(_BUILD_NOTE, json.dumps({"snapshot": snapshot, **note}))
        if stopped and (existing := self._open(snapshot)):
            with existing:
                if existing.stopped is None:
                    raise self.limit(stopped, limits, "import", snapshot)
            # As many cells, with more of their sources known, is better.
            least = cells if stopped == "--storage-mb" else cells + 1
            if index := self._no_better(snapshot, note, least):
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
                "stays as it was.",
                "publish",
                retry=self.request.argv(),
                snapshot=snapshot,
            ) from None
        self._prune()
        index = self._open(snapshot)
        if index is None:
            raise self._error(
                Code.BUSY,
                "The index was replaced by another command as soon as it was built.",
                "publish",
                retry=self.request.argv(),
            )
        return replace(index, reused=False)

    # Which path holds which snapshot ----------------------------------------

    def _record(self) -> Path:
        parts = [self.request.workbook, self.request.refs_dir]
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
            "path": str(Path(self.request.workbook).resolve()),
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
        named = set()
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
        for folder in (self.root / "indexes").glob("*"):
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

    # Errors ----------------------------------------------------------------

    def _error(self, code: Code, message: str, phase: str, **details) -> QueryError:
        return QueryError(self.request.op, code, message, phase, **details)

    def _unreadable(self, path: object, exc: OSError) -> QueryError:
        reason = exc.strerror or type(exc).__name__
        return self._error(
            Code.UNREADABLE, f"{path} cannot be read: {reason}.", "source"
        )

    def _failed(self, failure: dict[str, Any], limits: Limits) -> QueryError:
        option = {
            "timeout": "--seconds",
            "memory_limit": "--memory-mb",
            "storage_limit": "--storage-mb",
        }.get(failure["kind"])
        if option:
            return self.limit(option, limits, "import")
        message = f"The import failed: {failure['kind']}: {failure['message']}"
        # zipfile raises a bare RuntimeError on an encrypted part; any other one
        # is not about the file.
        encrypted = failure["kind"] == "RuntimeError" and "encrypted" in message
        if encrypted or failure["kind"] in _INPUT_ERRORS:
            return self._error(Code.UNREADABLE, message, "import")
        if diagnostic := failure.get("diagnostic", "").strip():
            message += "\n" + diagnostic[-1_000:]
        return self._error(Code.INTERNAL, message, "import")

    def incomplete(self, index: Index) -> QueryError:
        """Why this index misses what the request needs, and how to get it."""
        assert index.stopped is not None and index.stopped_at is not None
        limits = Limits.of(self.request)
        if index.stopped == "--seconds":
            limits = replace(limits, seconds=index.stopped_at)
        else:
            limits = replace(limits, storage_mb=int(index.stopped_at))
        error = self.limit(index.stopped, limits, "import", index.snapshot)
        if error.retry and index.stopped == "--seconds":
            estimate = index.store.meta.get("importEstimate")
            if estimate is None:
                time_needed = f"it can take up to {MAX_TASK_SECONDS} s"
            elif estimate["beyondMaximum"]:
                time_needed = (
                    f"the whole workbook needs more than {MAX_TASK_SECONDS} s, the "
                    "longest allowed, which reads as much of it as possible"
                )
            else:
                time_needed = f"allow it about {estimate['seconds']} s"
            error.message += (
                " What was read is kept, but a build starts from the beginning: "
                f"{time_needed}, with a tool that waits as long or in the background."
            )
        return error

    def limit(
        self, option: str, limits: Limits, phase: str, snapshot: str | None = None
    ) -> QueryError:
        """What a limit stopped, and the same command with more when there is more."""
        request = self.request
        defaults = replace(request, seconds=None, memory_mb=None, storage_mb=None)
        more = Limits.of(defaults)
        if option == "--seconds":
            value, unit, message = limits.seconds, "s", "The time allowed ran out"
            ask = (
                replace(request, seconds=MAX_TASK_SECONDS)
                if value < MAX_TASK_SECONDS
                else None
            )
            most = "This is the longest allowed."
        elif option == "--memory-mb":
            value, unit = limits.memory_mb, "MiB"
            message = "The import needed more memory than allowed"
            ceiling = launcher_memory_mb(physical_memory_mb())
            ask = (
                replace(request, memory_mb=None)
                if value < more.memory_mb
                else replace(request, memory_mb=ceiling)
                if value < ceiling
                else None
            )
            most = "This is half of this machine's memory."
        else:
            value, unit = limits.storage_mb, "MiB"
            message = "The data directory would hold more than allowed"
            ask = replace(request, storage_mb=None) if value < more.storage_mb else None
            most = "Free some space on its disk, then run linexcel index --rebuild."
        if request.workbook.startswith("@"):
            ask, most = None, "Give the path of the workbook to index it again."
        return self._error(
            Code.LIMIT,
            f"{message}: {option} is {value:g} {unit}." + ("" if ask else f" {most}"),
            phase,
            limit=option,
            value=value,
            unit=unit,
            retry=ask and ask.argv(),
            snapshot=snapshot,
        )


def _write_json(path: Path, value: dict[str, Any]) -> None:
    temporary = path.with_name(f"{path.name}.{secrets.token_hex(4)}.tmp")
    temporary.write_text(json.dumps(value), "utf-8")
    once_released(lambda: temporary.replace(path))
