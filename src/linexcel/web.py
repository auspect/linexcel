"""Embeddable, deterministic lazy application and persistent task coordinator.

One coordinator owns a data directory. Host applications authenticate requests
with ``resolve_user(environ)``; the standalone loopback server uses a private
browser cookie. No request can select another user's on-disk directory.
"""

from __future__ import annotations

import base64
import hashlib
import json
import logging
import math
import os
import re
import secrets
import shutil
import sys
import threading
import time
import uuid
from collections.abc import Callable
from concurrent.futures import ThreadPoolExecutor
from contextlib import nullcontext
from dataclasses import dataclass, field
from functools import lru_cache
from http.cookies import SimpleCookie
from pathlib import Path
from typing import Any
from urllib.parse import parse_qs, urlsplit

from linexcel._files import delete_released, long_path, try_lock
from linexcel.ask import AskLimits
from linexcel.catalog import CatalogLimits
from linexcel.lazy_store import INDEX_FILENAME, LEGACY_INDEX_FILENAMES
from linexcel.web_limits import (
    DEFAULT_WORKERS,
    LIMIT_KINDS,
    MAX_TASK_SECONDS,
    STORAGE_REFUSED,
    MiB,
    TaskDefaults,
    directory_bytes,
    import_timeout_remedy,
    limit_message,
    storage_quota_message,
    upload_limit_message,
)

TERMINAL = {"succeeded", "failed", "cancelled"}
OPERATIONS = {
    "import",
    "build_graph",
    "build_data",
    "evaluate",
    "capture",
    "document",
    "describe_capture",
    "export_html",
    "ask",
}
AI_OPERATIONS = {"document", "describe_capture"}
MAX_RESULT_BYTES = 16 * 1024 * 1024
MAX_PREVIEW_STEPS = 200
WORKBOOK_EXTENSIONS = {"xlsx", "xlsm", "xlam", "xla"}
# Separators, drive colons and control characters: no server can write them.
# A one-character class is scanned once, never backtracked.
_FILENAME_FORBIDDEN = re.compile(r"[/\\:\x00-\x1f]")
# The other characters Windows refuses in a file name, and DEL. A name that
# arrives now is refused for them too, with a 400 rather than a 500 from the
# write, so that any server can write what one accepted. A name a server
# already kept (in a workspace, in its backups) may hold them.
_NOT_PORTABLE = re.compile(r'[<>"|?*\x7f]')
# Windows opens a device, not a file, for these names, whatever follows the
# first dot and with or without spaces before it.
_WINDOWS_DEVICE_NAMES = {
    "CON",
    "PRN",
    "AUX",
    "NUL",
    "CONIN$",
    "CONOUT$",
    *(f"{port}{digit}" for port in ("COM", "LPT") for digit in "0123456789¹²³"),
}


@lru_cache(maxsize=4)
def _bundle_version(name: str, modified_ns: int, size: int) -> tuple[bytes, str]:
    content = (Path(__file__).parent / "assets" / name).read_bytes()
    return content, f'"{hashlib.sha256(content).hexdigest()[:32]}"'


def _bundle(name: str) -> tuple[bytes, str]:
    """A file of the graph bundle and the validator a browser sends back for it.

    Read again when the file on disk changes, so that a rebuilt bundle is
    served without restarting the server.
    """
    stat = (Path(__file__).parent / "assets" / name).stat()
    return _bundle_version(name, stat.st_mtime_ns, stat.st_size)


def _validator_sent(etag: str, if_none_match: str) -> bool:
    """Whether the request already holds the representation named by `etag`."""
    return any(
        candidate.strip().removeprefix("W/") in {etag, "*"}
        for candidate in if_none_match.split(",")
    )


def _write(path: Path, value: Any) -> None:
    temp = path.with_suffix(".tmp")
    temp.write_text(json.dumps(value, ensure_ascii=False, allow_nan=False), "utf-8")
    temp.replace(path)


def _read(path: Path) -> Any:
    return json.loads(path.read_text("utf-8"))


def inside(base: Path, name: str) -> Path:
    """`base` joined with `name`, refused unless the result stays below `base`.

    A path built from a value of the request goes through here. Identifiers
    are already matched against a fixed pattern where they enter; this states
    the same promise on the path itself, for every caller at once. What is
    refused does not exist for the person asking: the answer is a 404.
    """
    root = os.path.normpath(base)
    target = os.path.normpath(os.path.join(root, name))
    if not target.startswith(os.path.join(root, "")):
        raise APIError(404, "Ressource introuvable")
    return Path(target)


@dataclass(frozen=True)
class WebConfig:
    data_dir: Path
    mount_path: str = ""
    max_workers: int = DEFAULT_WORKERS
    total_memory_mb: int = 2048
    max_upload_mb: int = 256
    max_storage_mb: int = 2048
    #: Default time budget of a long operation (import, graph construction,
    #: captures, report) when the request names none; each operation may
    #: still choose its own.
    import_seconds: int = MAX_TASK_SECONDS
    retention_days: int | None = 7
    max_pending_tasks: int = 32
    ai_enabled: bool = False
    ai_base_url: str = field(default="http://localhost:11434/v1", repr=False)
    ai_api_key: str | None = field(default=None, repr=False)
    ai_model: str = "qwen3.8"
    ai_vision_model: str | None = None
    ai_token_budget: int = 16000
    ai_max_tokens: int = 12000
    ai_stream: bool = False
    ai_reasoning_split: bool = False
    ai_thinking: str | None = None
    ai_chat_template_thinking: str | None = None
    ai_reasoning_effort: str | None = None
    allow_local_import: bool = False
    local_profile: bool = False
    catalog_limits: CatalogLimits = field(default_factory=CatalogLimits)
    ask_limits: AskLimits = field(default_factory=AskLimits)

    def __post_init__(self):
        for key in (
            "max_workers",
            "total_memory_mb",
            "max_upload_mb",
            "max_storage_mb",
            "max_pending_tasks",
            "ai_token_budget",
            "ai_max_tokens",
        ):
            value = getattr(self, key)
            if isinstance(value, bool) or not isinstance(value, int) or value <= 0:
                raise ValueError(f"{key} must be a positive integer")
        if (
            isinstance(self.import_seconds, bool)
            or not isinstance(self.import_seconds, int)
            or not 1 <= self.import_seconds <= MAX_TASK_SECONDS
        ):
            raise ValueError(
                f"import_seconds must be an integer from 1 to {MAX_TASK_SECONDS}"
            )
        if any(
            not isinstance(value, bool)
            for value in (
                self.ai_enabled,
                self.allow_local_import,
                self.ai_stream,
                self.ai_reasoning_split,
                self.local_profile,
            )
        ):
            raise ValueError("AI flags and allow_local_import must be boolean")
        if self.retention_days is not None and (
            isinstance(self.retention_days, bool)
            or not isinstance(self.retention_days, int)
            or self.retention_days <= 0
        ):
            raise ValueError("retention_days must be a positive integer or None")
        if self.ai_thinking not in (None, "disabled", "adaptive"):
            raise ValueError("ai_thinking must be disabled, adaptive or None")
        if self.ai_chat_template_thinking not in (None, "enabled", "disabled"):
            raise ValueError(
                "ai_chat_template_thinking must be enabled, disabled or None"
            )
        if self.ai_reasoning_effort not in (
            None,
            "none",
            "minimal",
            "low",
            "medium",
            "high",
        ):
            raise ValueError("Invalid ai_reasoning_effort")
        if self.ai_enabled:
            endpoint = urlsplit(self.ai_base_url)
            if (
                endpoint.scheme not in {"http", "https"}
                or not endpoint.netloc
                or endpoint.username
                or endpoint.password
                or endpoint.query
                or endpoint.fragment
            ):
                raise ValueError(
                    "AI endpoint must be HTTP(S) without URL credentials, "
                    "query or fragment"
                )
            if not self.ai_model or len(self.ai_model) > 200:
                raise ValueError(
                    "An AI model name is required (at most 200 characters)"
                )
            if self.ai_vision_model is not None and (
                not self.ai_vision_model or len(self.ai_vision_model) > 200
            ):
                raise ValueError("Invalid vision model name")
        if self.mount_path and not re.fullmatch(
            r"(?:/[A-Za-z0-9_-]+)+", self.mount_path
        ):
            raise ValueError(
                "mount_path must be empty or /path without a trailing slash"
            )

    @property
    def task_defaults(self) -> TaskDefaults:
        return TaskDefaults.for_server(
            self.total_memory_mb, self.max_workers, self.import_seconds
        )


NO_INDEX_MESSAGE = (
    "Aucun index publié : le dernier import n’a pas abouti. "
    "Consultez Opérations pour la raison."
)
OUTDATED_INDEX_MESSAGE = (
    "Index créé par une version précédente de linexcel : réimportez le "
    "classeur (le fichier est conservé)."
)
#: Files derived from an index, rebuilt from the new one after a reimport.
_INDEX_DERIVED = ("hierarchy.sqlite", "source-data.sqlite")


def outdated_index(path: Path) -> bool:
    """An earlier schema's index is on disk and the current one is not.

    The old file stays, unused, until the user reimports the project.
    """
    return not (path / INDEX_FILENAME).is_file() and any(
        (path / name).is_file() for name in LEGACY_INDEX_FILENAMES
    )


def remove_outdated_index(path: Path) -> None:
    """Delete an earlier schema's index and the files derived from it."""
    if not outdated_index(path):
        return
    for name in (*LEGACY_INDEX_FILENAMES, *_INDEX_DERIVED):
        for suffix in ("", "-journal", "-wal", "-shm"):
            (path / (name + suffix)).unlink(missing_ok=True)


class APIError(Exception):
    def __init__(self, status: int, message: str):
        self.status = status
        super().__init__(message)


class IndexReaders:
    """Who reads an index without holding the store lock.

    Windows refuses to replace or delete a file that is open. Whoever is about
    to do so calls ``release`` with the store lock held: it stops the readers
    of that index and waits for them to close it. A reader registers under the
    same lock, so none can start meanwhile, and ends without it.
    """

    def __init__(self):
        self._ended = threading.Condition()
        self._stops: dict[Path, set[threading.Event]] = {}

    def begin(self, index: Path) -> threading.Event:
        """Register a reader, the store lock held; the event says to stop."""
        stop = threading.Event()
        with self._ended:
            self._stops.setdefault(index, set()).add(stop)
        return stop

    def end(self, index: Path, stop: threading.Event) -> None:
        with self._ended:
            readers = self._stops[index]
            readers.discard(stop)
            if not readers:
                del self._stops[index]
            self._ended.notify_all()

    def release(self, index: Path | None = None) -> None:
        """Stop the readers of one index, or of all, and wait for their end."""
        with self._ended:
            for path, readers in self._stops.items():
                if index in {None, path}:
                    for stop in readers:
                        stop.set()
            self._ended.wait_for(
                lambda: not self._stops if index is None else index not in self._stops
            )


class TaskStore:
    """A single process owns scheduling; task results survive browser reconnects."""

    def __init__(self, config: WebConfig):
        self.config = config
        # User/project/task IDs can exceed legacy MAX_PATH in a nested host
        # data directory.
        self.root = long_path(Path(config.data_dir))
        self.root.mkdir(parents=True, exist_ok=True)
        self._lock_file = (self.root / "coordinator.lock").open("a+b")
        if not try_lock(self._lock_file):
            self._lock_file.close()
            raise RuntimeError("This data directory already has a coordinator")
        self.lock = threading.RLock()
        self.capacity = threading.Condition(self.lock)
        self.used_memory = 0
        self.index_readers = IndexReaders()
        # Searches take turns: each keeps one processor busy, and several at
        # once would slow every other request without ending any sooner.
        self._search_turn = threading.Lock()
        # Storage in use as the page shows it: (bytes, monotonic time until
        # which it is reused). Limits never read it; they measure.
        self._storage_shown: tuple[int, float] | None = None
        self.closed = False
        self.events: dict[str, threading.Event] = {}
        self.tasks: dict[str, dict] = {}
        self._project_exports: dict[tuple[str, str], int] = {}
        self._revisions: dict[str, tuple[tuple, str]] = {}
        self.recovery_issues: list[dict] = []
        self.unreadable_projects: set[tuple[str, str]] = set()
        from importlib.metadata import version

        cache = hashlib.sha256(version("formualizer").encode())
        # New resolvers/adapters must invalidate old results too. An explicit
        # hand-maintained list silently missed newly added calculation modules.
        for source in sorted(Path(__file__).parent.glob("*.py")):
            cache.update(source.name.encode())
            cache.update(source.read_bytes())
        cache.update((Path(__file__).parent / "assets" / "report.css").read_bytes())
        for prompt in sorted(
            (Path(__file__).parent / "assets" / "prompts").glob("*/*.md")
        ):
            cache.update(prompt.read_bytes())
        self.cache_version = cache.hexdigest()
        self.executor = ThreadPoolExecutor(max_workers=config.max_workers)
        self._recover()
        from linexcel.web_upload import UploadStore

        self.uploads = UploadStore(self)
        from linexcel.web_library import Library

        self.library = Library(self)
        from linexcel.web_ask import AskService

        self.ask = AskService(self)

    def _recover(self):
        from linexcel.web_backup import clean_interrupted_archives

        clean_interrupted_archives(self.root)
        cutoff = (
            time.time() - self.config.retention_days * 86400
            if self.config.retention_days is not None
            else None
        )
        for path in self.root.glob("*/projects/*/project.json"):
            owner, project_id = path.parent.parent.parent.name, path.parent.name
            try:
                project = _read(path)
                if (
                    not isinstance(project, dict)
                    or project.get("id") != project_id
                    or not isinstance(project.get("createdAt"), (int, float))
                    or isinstance(project.get("createdAt"), bool)
                    or not math.isfinite(project["createdAt"])
                    or not isinstance(project.get("name"), str)
                    or not isinstance(project.get("filename"), str)
                    or not isinstance(project.get("revision"), str)
                    or not isinstance(project.get("references", []), list)
                ):
                    raise ValueError("Invalid project manifest")
            except (OSError, ValueError, KeyError, TypeError):
                self.unreadable_projects.add((owner, project_id))
                self.recovery_issues.append(
                    {
                        "owner": owner,
                        "projectId": project_id,
                        "kind": "project_manifest_unreadable",
                    }
                )
                continue
            if cutoff is not None and project["createdAt"] < cutoff:
                shutil.rmtree(path.parent)
                continue
            for task_path in path.parent.glob("tasks/*/task.json"):
                try:
                    task = _read(task_path)
                    if (
                        not isinstance(task, dict)
                        or task.get("id") != task_path.parent.name
                        or task.get("owner") != owner
                        or task.get("projectId") != project_id
                        or task.get("operation") not in OPERATIONS
                        or task.get("status") not in TERMINAL | {"queued", "running"}
                        or not isinstance(task.get("createdAt"), (int, float))
                        or isinstance(task.get("createdAt"), bool)
                        or not math.isfinite(task["createdAt"])
                        or not isinstance(task.get("revision"), str)
                        or "nodeId" not in task
                        or not isinstance(task.get("options", {}), dict)
                    ):
                        raise ValueError("Invalid task manifest")
                except (OSError, ValueError, KeyError, TypeError):
                    self.recovery_issues.append(
                        {
                            "owner": owner,
                            "projectId": project_id,
                            "taskId": task_path.parent.name,
                            "kind": "task_manifest_unreadable",
                        }
                    )
                    continue
                try:
                    if task["status"] not in TERMINAL:
                        for scratch in task_path.parent.glob("hierarchy.sqlite*"):
                            scratch.unlink(missing_ok=True)
                        task.update(
                            status="failed",
                            error={
                                "kind": "interrupted",
                                "message": "Serveur redémarré : opération interrompue, "
                                "à relancer.",
                            },
                        )
                        _write(task_path, task)
                    if task.get("result") is not None:
                        self._save_result(task_path.parent, task, task["result"])
                        _write(task_path, task)
                except (OSError, ValueError, TypeError):
                    self.recovery_issues.append(
                        {
                            "owner": owner,
                            "projectId": project_id,
                            "taskId": task["id"],
                            "kind": "task_recovery_failed",
                        }
                    )
                    continue
                self.tasks[task["id"]] = task

    def close(self):
        with self.capacity:
            self.closed = True
            for event in self.events.values():
                event.set()
            self.capacity.notify_all()
            self.index_readers.release()
        self.executor.shutdown(wait=True)
        self.ask.tracing.close()
        self.library.close()
        self._lock_file.close()

    def project_path(self, owner: str, project_id: str) -> Path:
        if not re.fullmatch(r"[a-f0-9]{32}", project_id):
            raise APIError(404, "Classeur introuvable")
        path = inside(self.root / owner / "projects", project_id)
        if (owner, project_id) in self.unreadable_projects:
            raise APIError(
                409, "Métadonnées illisibles ; fichiers conservés pour récupération"
            )
        if not (path / "project.json").is_file():
            raise APIError(404, "Classeur introuvable")
        return path

    def budget(self, value: Any, operation: str) -> dict:
        if not isinstance(value, dict):
            raise APIError(400, "Budget invalide")
        defaults = self.config.task_defaults
        seconds, memory = (
            value.get("seconds", defaults.seconds_for(operation)),
            value.get("memoryMb", defaults.memory_mb),
        )
        if (
            isinstance(seconds, bool)
            or not isinstance(seconds, (float, int))
            or not math.isfinite(seconds)
            or not 0 < seconds <= MAX_TASK_SECONDS
            or isinstance(memory, bool)
            or not isinstance(memory, int)
            or not 128 <= memory <= self.config.total_memory_mb
        ):
            raise APIError(
                400,
                f"Budget : 0–{MAX_TASK_SECONDS} secondes "
                "et mémoire dans la limite serveur",
            )
        tokens = value.get("tokens", self.config.ai_token_budget)
        if (
            isinstance(tokens, bool)
            or not isinstance(tokens, int)
            or not 1 <= tokens <= self.config.ai_token_budget
        ):
            raise APIError(400, "Budget de tokens hors limite serveur")
        return {"seconds": seconds, "memoryMb": memory, "tokens": tokens}

    def _has_capacity(self):
        if self.closed:
            raise APIError(503, "Serveur en cours d’arrêt")
        pending = sum(t["status"] not in TERMINAL for t in self.tasks.values())
        if pending >= self.config.max_pending_tasks:
            raise APIError(429, "File des opérations pleine ; réessayez plus tard")
        # A new task writes at least one byte: a directory at its quota is full.
        self.require_storage(self._storage_bytes() + 1)

    def require_storage(
        self, needed_bytes: int, consequence: str = STORAGE_REFUSED
    ) -> None:
        """413 naming the quota and the remedy, as a stopped operation does."""
        if needed_bytes > self.config.max_storage_mb * MiB:
            raise APIError(
                413, storage_quota_message(self.config.max_storage_mb, consequence)
            )

    def _storage_bytes(self) -> int:
        return directory_bytes(self.root)

    def storage_shown_bytes(self) -> int:
        """Storage in use, for display only.

        The page asks the configuration every two seconds to check the
        connection, and a measure walks the whole data directory. The figure is
        therefore reused until an operation ends or a workspace is deleted,
        and for at most a minute, or twenty times a measure when one is slow.
        """
        shown = self._storage_shown
        if shown is not None and time.monotonic() < shown[1]:
            return shown[0]
        started = time.monotonic()
        used = self._storage_bytes()
        took = time.monotonic() - started
        self._storage_shown = (used, time.monotonic() + max(60.0, 20 * took))
        return used

    def storage_changed(self) -> None:
        self._storage_shown = None

    @staticmethod
    def _filename(name: Any, *, kept: bool = False) -> str:
        """A workbook's name, refused with a 400 unless any server can write it.

        ``kept``: a name a workspace or a backup already holds, accepted under
        the rule of its day. Linux took ``Q1?.xlsx`` before; its workspace
        still backs up, and its backup still restores where it can be written.
        """
        text = name if isinstance(name, str) else ""
        stem, _, extension = text.rpartition(".")
        if (
            len(text) > 180
            or not stem
            or extension.lower() not in WORKBOOK_EXTENSIONS
            or _FILENAME_FORBIDDEN.search(text)
            or (not kept and _NOT_PORTABLE.search(text))
            or text.startswith(".")
            or text.rstrip(". ") != text
            or text.partition(".")[0].rstrip(" ").upper() in _WINDOWS_DEVICE_NAMES
        ):
            raise APIError(400, "Nom de fichier .xlsx/.xlsm/.xlam/.xla invalide")
        return text

    @staticmethod
    def _file(value: Any) -> tuple[str, bytes]:
        if not isinstance(value, dict):
            raise APIError(400, "Fichier invalide")
        name = TaskStore._filename(value.get("name", ""))
        try:
            data = base64.b64decode(value["data"], validate=True)
        except (KeyError, ValueError, TypeError):
            raise APIError(400, "Fichier base64 invalide") from None
        from linexcel.macros import valid_excel_header

        if not valid_excel_header(data[:8], name):
            raise APIError(
                400, "Le fichier doit être un classeur OOXML ou un add-in OLE .xla"
            )
        return name, data

    def create(self, owner: str, body: dict) -> dict:
        budget = self.budget(body.get("budget", {}), "import")
        workbook = self._file(body.get("workbook"))
        workspace_name = body.get("name") or workbook[0]
        if not isinstance(workspace_name, str) or len(workspace_name) > 200:
            raise APIError(400, "Nom de l’espace de travail invalide")
        refs = body.get("references", [])
        if not isinstance(refs, list) or len(refs) > 32:
            raise APIError(400, "Au plus 32 classeurs de référence")
        files = [workbook, *(self._file(item) for item in refs)]
        if len({name.casefold() for name, _ in files}) != len(files):
            raise APIError(400, "Les noms des fichiers doivent être uniques")
        if sum(len(data) for _, data in files) > self.config.max_upload_mb * 1048576:
            raise APIError(413, upload_limit_message(self.config.max_upload_mb))
        with self.lock:
            self._has_capacity()
            self.require_storage(
                self._storage_bytes()
                + self.uploads.remaining_bytes()
                + sum(len(d) for _, d in files)
            )
            project_id = uuid.uuid4().hex
            path = self.root / owner / "projects" / project_id
            try:
                (path / "references").mkdir(parents=True)
                (path / "workbook.xlsx").write_bytes(workbook[1])
                for name, data in files[1:]:
                    inside(path / "references", name).write_bytes(data)
                revision = self._revision(path)
                project = {
                    "id": project_id,
                    "name": workspace_name,
                    "filename": workbook[0],
                    "revision": revision,
                    "references": [name for name, _ in files[1:]],
                    "createdAt": time.time(),
                }
                from linexcel.catalog import revision as workbook_revision

                project["workbookRevision"] = workbook_revision(
                    project_id, hashlib.sha256(workbook[1]).hexdigest()
                )
                _write(path / "project.json", project)
                task = self.submit(owner, project_id, "import", None, budget)
            except BaseException:
                # Until its import is queued nothing refers to the directory:
                # a write that failed half-way leaves no workspace behind.
                if not any(t["projectId"] == project_id for t in self.tasks.values()):
                    shutil.rmtree(path, ignore_errors=True)
                raise
            return {"project": project, "task": task}

    def _revision(self, path: Path) -> str:
        files = [path / "workbook.xlsx", *sorted((path / "references").iterdir())]
        signature = tuple(
            (file.name, info.st_size, info.st_mtime_ns, info.st_ctime_ns, info.st_ino)
            for file in files
            for info in (file.stat(),)
        )
        cached = self._revisions.get(str(path))
        if cached is not None and cached[0] == signature:
            return cached[1]
        digest = hashlib.sha256()
        for file in files:
            digest.update(file.name.encode("utf-8"))
            with file.open("rb") as stream:
                while chunk := stream.read(1024 * 1024):
                    digest.update(chunk)
        revision = digest.hexdigest()
        self._revisions[str(path)] = (signature, revision)
        return revision

    def list_projects(self, owner: str) -> list:
        from linexcel.web_library import project_revision

        with self.lock:
            projects = []
            for path in (self.root / owner).glob("projects/*/project.json"):
                if (owner, path.parent.name) in self.unreadable_projects:
                    continue
                try:
                    project = _read(path)
                    if project.get("searchScopeId"):
                        continue
                    projects.append(project_revision(project, path.parent))
                except (OSError, ValueError):
                    continue
            return sorted(
                projects,
                key=lambda p: p["createdAt"],
                reverse=True,
            )

    def snapshot(self, owner: str, project_id: str) -> dict:
        from linexcel.web_library import project_revision

        with self.lock:
            path = self.project_path(owner, project_id)
            return {
                "project": project_revision(_read(path / "project.json"), path),
                "graph": self._graph(path),
                "outdatedIndex": outdated_index(path),
                "tasks": [
                    self.public(t, include_result=False)
                    for t in self.tasks.values()
                    if t["owner"] == owner and t["projectId"] == project_id
                ],
            }

    @staticmethod
    def _graph(path: Path) -> dict | None:
        if (path / INDEX_FILENAME).is_file():
            from linexcel.lazy_store import graph_page

            return graph_page(path / INDEX_FILENAME)
        return _read(path / "graph.json") if (path / "graph.json").is_file() else None

    @staticmethod
    def _node(path: Path, node_id: str) -> dict | None:
        if (path / INDEX_FILENAME).is_file():
            from linexcel.lazy_store import get_node

            return get_node(path / INDEX_FILENAME, node_id)
        graph = TaskStore._graph(path)
        return next(
            (n for n in (graph or {}).get("nodes", []) if n["id"] == node_id), None
        )

    def graph_query(self, owner: str, project_id: str, kind: str, query: dict) -> dict:
        from linexcel.web_library import project_revision

        if kind == "nodes":
            return self._nodes_page(owner, project_id, query)
        if kind == "highlights":
            return self._highlights(owner, project_id, query)
        with self.lock:
            path = self.project_path(owner, project_id)
            result = self._graph_query(owner, project_id, kind, query)
            result["workbookRevision"] = project_revision(
                _read(path / "project.json"), path
            )["workbookRevision"]
            return result

    def _read_index(
        self,
        owner: str,
        project_id: str,
        read: Callable[[Path, Callable[[], bool]], dict],
        turn=None,
    ) -> dict:
        """``read(index, stopped)`` without the store lock, one ``turn`` at a time.

        A read of the whole index takes seconds on a large one: under the lock,
        every other request would wait for it. When an import replaces the index
        meanwhile, it is read again from the new one.

        ``read`` must not take the store lock: the import that waits for the
        readers to end holds it.
        """
        from linexcel.lazy_store import ReadStoppedError
        from linexcel.web_library import project_revision

        while True:
            with turn or nullcontext():
                with self.lock:
                    if self.closed:
                        raise APIError(503, "Serveur en cours d’arrêt")
                    path = self.project_path(owner, project_id)
                    index = self._published_index(owner, project_id)
                    revision = project_revision(_read(path / "project.json"), path)
                    stop = self.index_readers.begin(index)
                try:
                    found = read(index, stop.is_set)
                except ReadStoppedError:
                    continue
                finally:
                    self.index_readers.end(index, stop)
                return {**found, "workbookRevision": revision["workbookRevision"]}

    def _highlights(self, owner: str, project_id: str, query: dict) -> dict:
        from linexcel.highlights import workbook_highlights

        _, limit, _ = self._pagination(query)

        with self.lock:
            mismatches = self._mismatches(owner, project_id)

        def read(index: Path, stopped: Callable[[], bool]) -> dict:
            return workbook_highlights(
                index, mismatches=mismatches, limit=limit, stopped=stopped
            )

        return self._read_index(owner, project_id, read, self._search_turn)

    def _nodes_page(self, owner: str, project_id: str, query: dict) -> dict:
        """A page of nodes or a search."""
        from linexcel.lazy_store import (
            InvalidCursorError,
            StaleCursorError,
            graph_page,
        )

        offset, limit, _ = self._pagination(query)
        cursor = self._parameter(query, "cursor") or None
        if cursor is not None and "offset" in query:
            raise APIError(400, "Indiquez soit cursor, soit offset")
        node_kind = self._parameter(query, "kind") or None
        if node_kind not in {
            None,
            "cell",
            "input",
            "range",
            "name",
            "unresolved",
            "vba",
            "opaque",
        }:
            raise APIError(400, "Type de nœud invalide")
        sheet = self._parameter(query, "sheet") or None
        text = self._parameter(query, "q") or None

        def read(index: Path, stopped: Callable[[], bool]) -> dict:
            return graph_page(
                index,
                offset=offset,
                limit=limit,
                sheet=sheet,
                query=text,
                kind=node_kind,
                cursor=cursor,
                stopped=stopped,
            )

        try:
            return self._read_index(
                owner, project_id, read, self._search_turn if text else None
            )
        except InvalidCursorError as exc:
            raise APIError(400, str(exc)) from None
        except StaleCursorError as exc:
            raise APIError(409, str(exc)) from None

    def _published_index(self, owner: str, project_id: str) -> Path:
        index = self.project_path(owner, project_id) / INDEX_FILENAME
        if not index.is_file():
            raise self.missing_index_error(
                owner,
                project_id,
                "Actualisez la structure pour activer l’index sur disque",
            )
        return index

    @staticmethod
    def _parameter(query: dict, name: str, default: str = "") -> str:
        values = query.get(name, [default])
        if len(values) != 1 or len(values[0]) > 1024:
            raise APIError(400, "Paramètre de recherche invalide")
        return values[0]

    @staticmethod
    def _pagination(query: dict) -> tuple[int, int, int]:
        """Offset, limit and depth of a request, each within its bounds."""
        from linexcel.lazy_store import MAX_NEIGHBORHOOD_DEPTH

        try:
            offset = int(TaskStore._parameter(query, "offset", "0"))
            limit = int(TaskStore._parameter(query, "limit", "200"))
            depth = int(TaskStore._parameter(query, "depth", "1"))
        except ValueError:
            raise APIError(400, "Pagination invalide") from None
        if (
            offset < 0
            or not 1 <= limit <= 200
            or not 1 <= depth <= MAX_NEIGHBORHOOD_DEPTH
        ):
            raise APIError(
                400,
                f"Pagination : 1–200 éléments, profondeur 1–{MAX_NEIGHBORHOOD_DEPTH}",
            )
        return offset, limit, depth

    def missing_index_error(
        self, owner: str, project_id: str, fallback: str
    ) -> APIError:
        """409 for a project without index: name a stopped import (F22).

        A refresh cannot help an import that stopped, so the message sends
        the user to the reason in Operations instead of the usual advice.
        """
        imports = sorted(
            (
                t
                for t in self.tasks.values()
                if t["owner"] == owner
                and t["projectId"] == project_id
                and t["operation"] == "import"
            ),
            key=lambda t: t["createdAt"],
        )
        if imports and imports[-1]["status"] in {"failed", "cancelled"}:
            return APIError(409, NO_INDEX_MESSAGE)
        if outdated_index(self.project_path(owner, project_id)):
            return APIError(409, OUTDATED_INDEX_MESSAGE)
        return APIError(409, fallback)

    def _graph_query(self, owner: str, project_id: str, kind: str, query: dict) -> dict:
        """Read only bounded SQL results in the HTTP coordinator."""
        from functools import partial

        from linexcel.lazy_store import (
            graph_neighborhood,
            patterns_page,
            structure_page,
        )

        value = partial(self._parameter, query)
        offset, limit, depth = self._pagination(query)
        with self.lock:
            path = self.project_path(owner, project_id)
            index = self._published_index(owner, project_id)
            if kind == "graph-view":
                from linexcel.graph_store import generation, read_view

                artifact = path / "hierarchy.sqlite"
                if not artifact.is_file():
                    raise APIError(409, "Construisez le graphe du classeur")
                try:
                    view_id = int(value("view", "0"))
                except ValueError:
                    raise APIError(400, "Vue invalide") from None
                if not -(2**63) <= view_id <= 0:
                    raise APIError(404, "Vue introuvable")
                try:
                    return read_view(
                        artifact,
                        generation(index),
                        view=view_id,
                        node_id=value("nodeId") or None,
                        sheet=value("sheet") or None,
                        index_path=index,
                    )
                except KeyError:
                    raise APIError(404, "Vue introuvable") from None
                except ValueError:
                    raise APIError(
                        409, "Index modifié ; reconstruisez le graphe"
                    ) from None
            if kind == "structure":
                part = value("part", "nodes")
                if part not in {"nodes", "edges"}:
                    raise APIError(400, "Partie du graphe invalide")
                stat = index.stat()
                snapshot = f"{stat.st_mtime_ns}:{stat.st_ctime_ns}:{stat.st_size}"
                if value("snapshot") and value("snapshot") != snapshot:
                    raise APIError(
                        409, "Structure modifiée ; relancez le graphe complet"
                    )
                return {
                    **structure_page(index, part=part, offset=offset, limit=limit),
                    "snapshot": snapshot,
                }
            if kind == "node":
                node = self._node(path, value("nodeId"))
                if node is None:
                    raise APIError(404, "Nœud introuvable")
                return {"node": node}
            if kind == "neighborhood":
                node_id = value("nodeId")
                if self._node(path, node_id) is None:
                    raise APIError(404, "Nœud introuvable")
                return graph_neighborhood(index, node_id, limit=limit, depth=depth)
            return patterns_page(
                index, offset=offset, limit=limit, sheet=value("sheet") or None
            )

    def _mismatches(self, owner: str, project_id: str) -> list[str]:
        """Cells whose last recalculation differs from the saved value."""
        revision = _read(self.project_path(owner, project_id) / "project.json")[
            "revision"
        ]
        last = {}
        for task in sorted(
            (
                t
                for t in self.tasks.values()
                if t["owner"] == owner
                and t["projectId"] == project_id
                and t["operation"] == "evaluate"
                and t["status"] == "succeeded"
                and t.get("revision") == revision
                and t.get("cacheVersion") == self.cache_version
                and not t.get("historical")
            ),
            key=lambda t: t["createdAt"],
        ):
            last[task["nodeId"]] = task.get("comparison")
        return [node_id for node_id, found in last.items() if found == "different"]

    @staticmethod
    def _save_result(root: Path, task: dict, result: dict) -> None:
        if task.get("workbookRevision") is not None and (
            "filename" in result or "filename" in (result.get("meta") or {})
        ):
            result = {**result, "workbookRevision": task["workbookRevision"]}
        _write(root / "result-data.json", result)
        preview = result.copy()
        if (
            isinstance(result.get("steps"), list)
            and len(result["steps"]) > MAX_PREVIEW_STEPS
        ):
            preview["steps"] = result["steps"][:MAX_PREVIEW_STEPS]
            preview["stepsPagination"] = {
                "offset": 0,
                "limit": MAX_PREVIEW_STEPS,
                "total": len(result["steps"]),
                "hasMore": True,
            }
        _write(root / "result-preview.json", preview)
        task.update(result=None, resultAvailable=True)
        if result.get("comparison") and not result.get("volatile"):
            task["comparison"] = result["comparison"]

    def public(self, task: dict, *, include_result: bool = True) -> dict:
        # The cache key is derived from the provider credential: it is for the
        # server's own lookup and is not handed to a client.
        public = {k: v for k, v in task.items() if k not in {"owner", "aiCacheKey"}}
        if not include_result:
            public["result"] = None
        elif public.get("resultAvailable") and public.get("result") is None:
            public["result"] = self._task_result(task)
        return public

    def _task_result(self, task: dict) -> dict | None:
        if task["operation"] == "ask":
            # Question evidence needs source reauthorization outside this lock.
            # It is available exclusively through the owner-scoped ask route.
            return None
        if task.get("result") is not None:
            return task["result"]
        if not task.get("resultAvailable"):
            return None
        path = self.project_path(task["owner"], task["projectId"])
        return _read(inside(path / "tasks", task["id"]) / "result-preview.json")

    def task_export(self, owner: str, task_id: str) -> Path:
        task = self.get_task(owner, task_id, include_result=False)
        if task["operation"] == "ask":
            raise APIError(404, "Utilisez la trace de question autorisée")
        path = self.project_path(owner, task["projectId"])
        result = inside(path / "tasks", task_id) / "result-data.json"
        if not task.get("resultAvailable") or not result.is_file():
            raise APIError(404, "Résultat indisponible")
        return result

    def task_artifact(self, owner: str, task_id: str) -> Path:
        """Serve a fixed completed report, never a result-supplied pathname."""
        with self.lock:
            task = self.get_task(owner, task_id, include_result=False)
            if (
                task["operation"] != "export_html"
                or task["status"] != "succeeded"
                or task.get("historical")
            ):
                raise APIError(404, "Rapport indisponible")
            path = self.project_path(owner, task["projectId"])
            artifact = inside(path / "tasks", task_id) / "investigation.html"
            if not artifact.is_file():
                raise APIError(404, "Rapport indisponible")
            return artifact

    def get_task(
        self, owner: str, task_id: str, *, include_result: bool = True
    ) -> dict:
        with self.lock:
            task = self.tasks.get(task_id)
            if task is None or task["owner"] != owner:
                raise APIError(404, "Opération introuvable")
            result = task.copy()
            if include_result:
                result["result"] = self._task_result(task)
            return result

    def submit(
        self,
        owner: str,
        project_id: str,
        operation: str,
        node_id: str | None,
        budget: dict,
        force: bool = False,
        options: dict | None = None,
    ) -> dict:
        if operation == "ask":
            raise APIError(
                400, "Utilisez la préparation de question et son autorisation"
            )
        budget = self.budget(budget, operation)
        options = {} if options is None else options
        if not isinstance(options, dict):
            raise APIError(400, "Options invalides")
        if operation == "export_html":
            from linexcel.web_report import normalize_options

            options = normalize_options(options)
        allowed = (
            {"language", "captureTaskId", "captureIndex"}
            if operation == "describe_capture"
            else ({"language"} if operation == "document" else set())
        )
        if operation != "export_html" and set(options) - allowed:
            raise APIError(
                400,
                "Option non autorisée ; fournisseur et modèle "
                "sont configurés côté serveur",
            )
        if operation in AI_OPERATIONS:
            from linexcel.i18n import LANGUAGES

            if not self.config.ai_enabled:
                raise APIError(409, "Aucun fournisseur IA activé côté serveur")
            language = options.get("language", "fr")
            if not isinstance(language, str) or language not in LANGUAGES:
                raise APIError(400, "Langue non prise en charge")
            options = {**options, "language": language}
        if not isinstance(force, bool):
            raise APIError(400, "force doit être booléen")
        if operation not in OPERATIONS:
            raise APIError(400, "Opération indisponible")
        with self.lock:
            path = self.project_path(owner, project_id)
            from linexcel.web_library import project_revision

            project = project_revision(_read(path / "project.json"), path)
            graph_generation = None
            if operation in {"import", "build_graph", "build_data"}:
                # Derived views read the index; an import replaces it.
                opposite = (
                    {"build_graph", "build_data"}
                    if operation == "import"
                    else {"import"}
                )
                if any(
                    t["owner"] == owner
                    and t["projectId"] == project_id
                    and t["operation"] in opposite
                    and t["status"] in {"queued", "running"}
                    for t in self.tasks.values()
                ):
                    raise APIError(
                        409,
                        "Import, construction du graphe ou préparation des "
                        "données en cours",
                    )
            if operation in {"build_graph", "build_data"}:
                from linexcel.graph_store import generation

                if not (path / INDEX_FILENAME).is_file():
                    raise self.missing_index_error(
                        owner,
                        project_id,
                        "Importez le classeur avant de construire le graphe",
                    )
                graph_generation = generation(path / INDEX_FILENAME)
            if operation == "import" and self._project_exports.get((owner, project_id)):
                raise APIError(409, "Un export est en cours ; réessayez après sa fin")
            if self._revision(path) != project["revision"]:
                raise APIError(
                    409, "Sources modifiées sur disque ; importez une nouvelle version"
                )
            if operation == "import":
                # The user reimports: an index of an earlier schema, kept
                # until now, and its derived views go, freeing their storage.
                remove_outdated_index(path)
            pattern_id = None
            if operation == "evaluate" or (
                operation == "document" and node_id is not None
            ):
                if not isinstance(node_id, str) or not any(
                    (path / name).is_file() for name in (INDEX_FILENAME, "graph.json")
                ):
                    raise self.missing_index_error(
                        owner, project_id, "Importez le graphe avant le recalcul"
                    )
                node = self._node(path, node_id)
                if node is None:
                    raise APIError(404, "Nœud introuvable")
                pattern_id = node.get("patternId")
            ai_snapshot = None
            ai_cache_key = None
            report_snapshot = None
            if operation == "export_html":
                from linexcel.web_report import prepare_report

                if any(
                    t["owner"] == owner
                    and t["projectId"] == project_id
                    and t["operation"] == "import"
                    and t["status"] not in TERMINAL
                    for t in self.tasks.values()
                ):
                    raise APIError(409, "Attendez la fin de l’import avant l’export")
                report_snapshot = prepare_report(self, owner, project_id, options)
                raw = json.dumps(
                    report_snapshot, ensure_ascii=False, allow_nan=False
                ).encode()
                if len(raw) > MAX_RESULT_BYTES:
                    raise APIError(413, "Dossier sélectionné supérieur à 16 Mio")
                ai_cache_key = hashlib.sha256(raw).hexdigest()
            if operation in AI_OPERATIONS:
                from linexcel.web_ai import capture_evidence, digest, evidence

                if operation == "document":
                    if not any(
                        (path / name).is_file()
                        for name in (INDEX_FILENAME, "graph.json")
                    ):
                        raise self.missing_index_error(
                            owner,
                            project_id,
                            "Importez le graphe avant la documentation",
                        )
                    completed = [
                        t
                        for t in self.tasks.values()
                        if t["owner"] == owner
                        and t["projectId"] == project_id
                        and t["revision"] == project["revision"]
                        and t.get("cacheVersion") == self.cache_version
                        and t["operation"] == "evaluate"
                        and (node_id is None or t["nodeId"] == node_id)
                        and t["status"] == "succeeded"
                        and (t.get("resultAvailable") or t.get("result"))
                    ]
                    completed = [
                        self.get_task(owner, t["id"])
                        for t in sorted(
                            completed, key=lambda t: t["createdAt"], reverse=True
                        )[: 1 if node_id is not None else 4]
                    ]
                    if (path / INDEX_FILENAME).is_file():
                        from linexcel.lazy_store import evidence_graph

                        graph = evidence_graph(path / INDEX_FILENAME, node_id)
                    else:
                        graph = _read(path / "graph.json")
                    ai_snapshot = evidence(
                        graph, node_id, completed, revision=project["revision"]
                    )
                else:
                    if node_id is not None:
                        raise APIError(
                            400, "La description d’image ne prend pas de nodeId"
                        )
                    capture_id, index = (
                        options.get("captureTaskId"),
                        options.get("captureIndex"),
                    )
                    if (
                        not isinstance(capture_id, str)
                        or isinstance(index, bool)
                        or not isinstance(index, int)
                    ):
                        raise APIError(400, "Capture et index requis")
                    captured = self.get_task(owner, capture_id)
                    if (
                        captured["projectId"] != project_id
                        or captured["revision"] != project["revision"]
                        or captured["operation"] != "capture"
                        or captured["status"] != "succeeded"
                    ):
                        raise APIError(
                            409,
                            "Capture réussie requise pour cette version du classeur",
                        )
                    shots = (captured.get("result") or {}).get("screenshots", [])
                    if not 0 <= index < len(shots):
                        raise APIError(400, "Index de capture invalide")
                    if "data" not in shots[index]:
                        from linexcel.web_ai import MAX_IMAGE_BYTES

                        image_path = self.capture_path(
                            owner, project_id, capture_id, index
                        )
                        with image_path.open("rb") as image:
                            image_data = image.read(MAX_IMAGE_BYTES + 1)
                        if len(image_data) > MAX_IMAGE_BYTES:
                            raise APIError(413, "Capture supérieure à 8 Mio pour l’IA")
                        selected = {
                            **shots[index],
                            "data": "data:image/png;base64,"
                            + base64.b64encode(image_data).decode(),
                        }
                        # Only the explicitly selected image enters the AI dossier.
                        captured = {
                            **captured,
                            "result": {
                                **captured["result"],
                                "screenshots": [
                                    selected if i == index else shot
                                    for i, shot in enumerate(shots)
                                ],
                            },
                        }
                    ai_snapshot = capture_evidence(captured, index)
                ai_cache_key = digest(
                    {
                        "evidence": ai_snapshot,
                        "options": options,
                        "endpoint": self.config.ai_base_url,
                        "model": self.config.ai_model,
                        "visionModel": self.config.ai_vision_model
                        or self.config.ai_model,
                        "responsePolicy": {
                            "maxTokens": self.config.ai_max_tokens,
                            "stream": self.config.ai_stream,
                            "reasoningSplit": self.config.ai_reasoning_split,
                            "reasoningEffort": self.config.ai_reasoning_effort,
                            "thinking": self.config.ai_thinking,
                            "chatTemplateThinking": (
                                self.config.ai_chat_template_thinking
                            ),
                        },
                        # Results are not shared between credentials. This
                        # digest only ever enters the cache key, which stays
                        # on the server: see `public` and the backup.
                        "credentialDigest": hashlib.sha256(
                            (self.config.ai_api_key or "").encode()
                        ).hexdigest(),
                    }
                )
            # Immutable content revisions make cached results safe to reuse.
            # Recovery enumerates UUID directories, whose filesystem order is
            # unrelated to request order. Reuse the most recent matching task.
            for task in sorted(
                self.tasks.values(),
                key=lambda item: (item["createdAt"], item["id"]),
                reverse=True,
            ):
                if (
                    task["owner"] == owner
                    and task["projectId"] == project_id
                    and task["operation"] == operation
                    and task["nodeId"] == node_id
                    and task["revision"] == project["revision"]
                    and task.get("cacheVersion") == self.cache_version
                    and task.get("aiCacheKey") == ai_cache_key
                    and task.get("graphGeneration") == graph_generation
                    and (
                        operation != "build_graph"
                        or task["status"] != "succeeded"
                        or (path / "hierarchy.sqlite").is_file()
                    )
                    and task.get("options", {}) == options
                ):
                    if operation == "evaluate":
                        # A node access may force a fresh isolated calculation,
                        # while simultaneous accesses join the same active work.
                        # Never join cancellation or silently fall back to an
                        # older value after the latest attempt failed/refused.
                        if task["status"] not in {"queued", "running", "succeeded"}:
                            break
                        if task["status"] in {"queued", "running"}:
                            if self.events[task["id"]].is_set():
                                break
                        elif force or (
                            (self._task_result(task) or {}).get("status") != "completed"
                        ):
                            # Worker transport success can carry unsupported
                            # closure diagnostics; those remain retryable.
                            break
                    elif task["status"] not in {"queued", "running", "succeeded"} or (
                        force and task["status"] == "succeeded"
                    ):
                        continue
                    return self.public(task)
            self._has_capacity()
            task_id = uuid.uuid4().hex
            task = {
                "id": task_id,
                "owner": owner,
                "projectId": project_id,
                "revision": project["revision"],
                "workbookRevision": project.get("workbookRevision"),
                "cacheVersion": self.cache_version,
                "aiCacheKey": ai_cache_key,
                "graphGeneration": graph_generation,
                "options": options,
                "operation": operation,
                "nodeId": node_id,
                "patternId": pattern_id,
                "status": "queued",
                "createdAt": time.time(),
                "progress": {"phase": "queued", "fraction": 0},
                "budget": budget,
                "error": None,
                "result": None,
            }
            task_dir = path / "tasks" / task_id
            task_dir.mkdir(parents=True)
            self.tasks[task_id] = task
            self.events[task_id] = threading.Event()
            _write(task_dir / "task.json", task)
            if ai_snapshot is not None:
                _write(task_dir / "ai_input.json", ai_snapshot)
            if report_snapshot is not None:
                _write(task_dir / "report-input.json", report_snapshot)
            self.executor.submit(self._run, task, task_dir)
            return self.public(task)

    def cancel(self, owner: str, task_id: str) -> dict:
        with self.capacity:
            task = self.get_task(owner, task_id)
            if task["status"] not in TERMINAL:
                self.events[task_id].set()
                self.capacity.notify_all()
            return self.public(task)

    def capture_path(
        self,
        owner: str,
        project_id: str,
        task_id: str,
        index: int,
        thumbnail: bool = False,
    ) -> Path:
        with self.lock:
            project = self.project_path(owner, project_id)
            task = self.get_task(owner, task_id)
            if (
                task["projectId"] != project_id
                or task["operation"] != "capture"
                or task["status"] != "succeeded"
                or not 0
                <= index
                < len((task.get("result") or {}).get("screenshots", []))
            ):
                raise APIError(404, "Capture introuvable")
            filename = f"{index}.thumb.png" if thumbnail else f"{index}.png"
            path = inside(inside(project / "captures", task_id), filename)
            path.resolve().relative_to(project.resolve())
            if not path.is_file():
                raise APIError(404, "Capture introuvable")
            return path

    def delete(self, owner: str, project_id: str):
        with self.library.mutation(owner), self.lock:
            path = self.project_path(owner, project_id)
            if self._project_exports.get((owner, project_id)):
                raise APIError(409, "Un export est en cours ; réessayez après sa fin")
            tasks = [
                t
                for t in self.tasks.values()
                if t["owner"] == owner and t["projectId"] == project_id
            ]
            active = [t for t in tasks if t["status"] not in TERMINAL]
            for task in active:
                self.cancel(owner, task["id"])
            if active:
                raise APIError(409, "Annulation demandée ; réessayez après leur arrêt")
            # path uses server-generated IDs, verified against this owner's root.
            path.resolve().relative_to(self.root / owner / "projects")
            self.index_readers.release(path / INDEX_FILENAME)
            shutil.rmtree(path)
            self.storage_changed()
            self._revisions.pop(str(path), None)
            for task in tasks:
                self.tasks.pop(task["id"], None)
                self.events.pop(task["id"], None)
            self.library.refresh(owner)

    def _run(self, task: dict, root: Path):
        event = self.events[task["id"]]
        memory = task["budget"]["memoryMb"]
        reserved = False
        terminal_status = "failed"
        try:
            with self.capacity:
                while self.used_memory + memory > self.config.total_memory_mb:
                    if event.is_set():
                        break
                    self.capacity.wait(0.1)
                if event.is_set():
                    terminal_status = "cancelled"
                    return
                self.used_memory += memory
                reserved = True
                task.update(status="running", startedAt=time.time())
                task["progress"] = {"phase": task["operation"], "fraction": None}
                _write(root / "task.json", task)
            result = self._worker(task, root, event)
            mutation = (
                self.library.mutation(task["owner"])
                if task["operation"] == "import"
                else nullcontext()
            )
            with mutation, self.lock:
                if event.is_set():
                    terminal_status = "cancelled"
                elif result.get("error"):
                    task["error"] = result["error"]
                else:
                    payload: dict[str, Any] = result["result"]
                    if (
                        task["operation"] == "capture"
                        and (root / "capture-files").is_dir()
                    ):
                        project = root.parent.parent
                        screenshots = []
                        for index, shot in enumerate(payload.get("screenshots", [])):
                            if shot.get("file") != f"{index}.png":
                                raise ValueError("Invalid capture filename")
                            image_path = root / "capture-files" / f"{index}.png"
                            with image_path.open("rb") as source:
                                if source.read(8) != b"\x89PNG\r\n\x1a\n":
                                    raise ValueError("Invalid PNG capture")
                            metadata = {
                                "sheet": shot.get("sheet", ""),
                                "name": shot.get("name", f"{index}.png"),
                                "url": f"api/projects/{task['projectId']}/captures/"
                                f"{task['id']}/{index}",
                            }
                            if shot.get("thumbnail") == f"{index}.thumb.png":
                                thumb = root / "capture-files" / shot["thumbnail"]
                                if thumb.is_file():
                                    metadata["thumbnailUrl"] = (
                                        metadata["url"] + "?thumbnail=1"
                                    )
                            screenshots.append(metadata)
                        capture_root = project / "captures"
                        capture_root.mkdir(exist_ok=True)
                        (root / "capture-files").rename(capture_root / task["id"])
                        payload = {**payload, "screenshots": screenshots}
                    if task["operation"] == "import":
                        project = root.parent.parent
                        if (root / INDEX_FILENAME).is_file():
                            self.index_readers.release(project / INDEX_FILENAME)
                            (root / INDEX_FILENAME).replace(project / INDEX_FILENAME)
                            (project / "graph.json").unlink(missing_ok=True)
                        else:
                            _write(project / "graph.json", payload)
                        (project / "hierarchy.sqlite").unlink(missing_ok=True)
                        self.library.refresh(task["owner"])
                        payload = {
                            "nodeCount": payload.get("meta", {}).get(
                                "nodeCount", len(payload.get("nodes", []))
                            ),
                            "indexStatus": payload.get("meta", {}).get(
                                "status", "complete"
                            ),
                            "diagnostics": payload.get("meta", {}).get(
                                "diagnostics", []
                            ),
                        }
                    if task["operation"] == "build_data":
                        from linexcel.graph_store import generation
                        from linexcel.web_data import publish_source_database

                        project = root.parent.parent
                        if (
                            generation(project / INDEX_FILENAME)
                            != task["graphGeneration"]
                        ):
                            raise ValueError(
                                "Index modifié pendant la préparation des données"
                            )
                        publish_source_database(
                            project, root / "source-data.sqlite", task, payload
                        )
                    if task["operation"] == "build_graph":
                        from linexcel.graph_store import generation

                        project = root.parent.parent
                        if (
                            generation(project / INDEX_FILENAME)
                            != task["graphGeneration"]
                            or payload.get("generation") != task["graphGeneration"]
                        ):
                            raise ValueError(
                                "Index modifié pendant la construction du graphe"
                            )
                        (root / "hierarchy.sqlite").replace(
                            project / "hierarchy.sqlite"
                        )
                    self._save_result(root, task, payload)
                    terminal_status = "succeeded"
        except Exception as exc:
            with self.lock:
                task.update(
                    error={"kind": type(exc).__name__, "message": str(exc)},
                )
        finally:
            with self.capacity:
                try:
                    # Publish the terminal status and its persisted metadata
                    # under one lock. A poll must not observe success between
                    # saving result data and a failing final task write.
                    task["status"] = terminal_status
                    # Server-generated task paths, never uploaded filenames.
                    root.resolve().relative_to(self.root)
                    # A stopped worker's files can stay held for a moment.
                    delete_released(
                        [
                            *(
                                root / name
                                for name in (
                                    "result.json",
                                    "request.json",
                                    "ai_input.json",
                                    "report-input.json",
                                    INDEX_FILENAME,
                                    INDEX_FILENAME + "-journal",
                                    INDEX_FILENAME + "-wal",
                                    INDEX_FILENAME + "-shm",
                                    "hierarchy.sqlite",
                                    "hierarchy.sqlite-journal",
                                    "hierarchy.sqlite-wal",
                                    "hierarchy.sqlite-shm",
                                    "source-data.sqlite",
                                    "source-data.sqlite-journal",
                                )
                            ),
                            *root.glob(INDEX_FILENAME + ".*.building*"),
                            *root.glob("data-*.building*"),
                            root / "captures",
                            root / "capture-files",
                        ]
                    )
                    log = root / "stderr.txt"
                    if task["operation"] in AI_OPERATIONS:
                        log.unlink(missing_ok=True)
                    if log.exists() and log.stat().st_size > 16384:
                        with log.open("rb") as stream:
                            head = stream.read(16384)
                        log.write_bytes(head)
                    task["finishedAt"] = time.time()
                    task["progress"] = {"phase": task["status"], "fraction": 1}
                    if task["operation"] == "ask":
                        self.ask.finalize(task)
                    _write(root / "task.json", task)
                except OSError as exc:
                    task.update(
                        status="failed",
                        error={
                            "kind": "persistence_error",
                            "message": str(exc),
                        },
                        progress={"phase": "failed", "fraction": 1},
                    )
                    logging.getLogger(__name__).exception("Task persistence failed")
                finally:
                    if reserved:
                        self.used_memory -= memory
                    self.storage_changed()
                    self.capacity.notify_all()

    def _worker(self, task: dict, root: Path, event: threading.Event) -> dict:
        if task["operation"] == "ask":
            return self.ask.run(task, event)
        request = {
            "operation": task["operation"],
            "nodeId": task["nodeId"],
            "memoryMb": task["budget"]["memoryMb"],
            "options": task.get("options", {}),
            "tokens": task["budget"].get("tokens", self.config.ai_token_budget),
        }
        if task["operation"] == "import":
            from linexcel._process_budget import wall_clock

            # The import stops each phase within these budgets, counted from
            # this start, and publishes what it could not do as such (F21).
            request.update(
                seconds=task["budget"]["seconds"],
                storageBytes=max(
                    0, self.config.max_storage_mb * 1048576 - directory_bytes(self.root)
                ),
                startedAt=wall_clock(),
            )
        _write(root / "request.json", request)
        child_env = {}
        if task["operation"] in AI_OPERATIONS:
            child_env["LINEXCEL_WEB_AI_CONFIG"] = json.dumps(
                {
                    "baseUrl": self.config.ai_base_url,
                    "apiKey": self.config.ai_api_key,
                    "model": self.config.ai_model,
                    "visionModel": self.config.ai_vision_model or self.config.ai_model,
                    "maxTokens": self.config.ai_max_tokens,
                    "stream": self.config.ai_stream,
                    "reasoningSplit": self.config.ai_reasoning_split,
                    "reasoningEffort": self.config.ai_reasoning_effort,
                    "thinking": self.config.ai_thinking,
                    "chatTemplateThinking": self.config.ai_chat_template_thinking,
                }
            )
            child_env["LINEXCEL_AI_TIMEOUT_SECONDS"] = str(task["budget"]["seconds"])
        from linexcel._process_budget import supervise

        # Disk-backed indexes may be much larger than the compressed source.
        # Enforce the explicit storage quota, never a multiple of upload size.
        quota = self.config.max_storage_mb * MiB
        run = supervise(
            "linexcel.web_worker",
            root,
            seconds=task["budget"]["seconds"],
            memory_mb=request["memoryMb"],
            over_storage=lambda: self._storage_bytes() > quota,
            cancelled=event,
            environment=child_env,
        )

        def named(error: dict) -> dict:
            if error["kind"] not in LIMIT_KINDS:
                return error
            message = limit_message(
                error["kind"],
                self.config,
                operation=task["operation"],
                seconds=task["budget"]["seconds"],
                memory_mb=task["budget"]["memoryMb"],
            )
            return {**error, "message": message}

        failure = run.failure(root)
        if failure is not None:
            if task["operation"] in AI_OPERATIONS:
                failure["diagnostic"] = ""
            kind = failure["kind"]
            error = named(failure)
            if kind == "timeout" and task["operation"] == "import":
                # An import stopped here publishes nothing: say what remains.
                previous = (root.parent.parent / INDEX_FILENAME).is_file()
                error.update(import_timeout_remedy(task["budget"]["seconds"], previous))
            return {"error": error}
        if (root / "result.json").stat().st_size > MAX_RESULT_BYTES:
            return {
                "error": {
                    "kind": "result_limit",
                    "message": "Résultat trop volumineux ; sélectionnez une cellule "
                    "avec moins de dépendances. Les autres opérations "
                    "restent disponibles.",
                }
            }
        output = _read(root / "result.json")
        error = output.get("error")
        if not isinstance(error, dict):
            return output
        return {"error": named(run.classified(error))}


class WebApp:
    def __init__(self, config: WebConfig, resolve_user: Callable | None = None):
        if config.local_profile and resolve_user is not None:
            raise ValueError("Local profiles cannot replace host authentication")
        self.config = config
        self.store = TaskStore(config)
        self.resolve_user = resolve_user
        self.local_profile = None
        if config.local_profile:
            from linexcel.web_local import LocalProfile

            try:
                self.local_profile = LocalProfile(self.store.root)
            except Exception:
                self.store.close()
                raise
        from linexcel.web_data import DataBrowser

        self.data_browser = DataBrowser(self.store)

    def close(self):
        closers = [self.data_browser.close]
        if self.local_profile is not None:
            # Withdraw our announcement while the workspace lock is still held.
            closers.append(self.local_profile.close)
        closers.append(self.store.close)
        errors = []
        for close in closers:
            try:
                close()
            except Exception as error:
                errors.append(error)
        if len(errors) == 1:
            raise errors[0]
        if errors:
            raise ExceptionGroup("Could not completely close the application", errors)

    def __call__(self, environ: dict, start_response: Callable):
        headers = [
            ("Cache-Control", "no-store"),
            ("X-Content-Type-Options", "nosniff"),
            ("Referrer-Policy", "no-referrer"),
        ]
        status = 200
        content_type = "application/json; charset=utf-8"
        try:
            path = environ.get("PATH_INFO", "/") or "/"
            mount = self.config.mount_path
            # WSGI hosts may already consume SCRIPT_NAME when mounting an app.
            if mount and environ.get("SCRIPT_NAME", "").rstrip("/") != mount:
                if path == mount:
                    path = "/"
                elif path.startswith(mount + "/"):
                    path = path[len(mount) :]
                else:
                    raise APIError(404, "Page introuvable")
            method = environ.get("REQUEST_METHOD", "GET")
            if self.local_profile is not None:
                from linexcel.web_local import loopback_request

                if not loopback_request(environ):
                    raise APIError(403, "Profil local réservé au serveur loopback")
            if self.resolve_user is not None:
                identity = self.resolve_user(environ)
                if not isinstance(identity, str) or not identity:
                    raise APIError(401, "Authentification requise")
            else:
                cookies = SimpleCookie()
                cookies.load(environ.get("HTTP_COOKIE", ""))
                cookie = cookies.get("linexcel_session")
                identity = cookie.value if cookie else ""
                if self.local_profile is not None:
                    if not re.fullmatch(
                        r"[a-f0-9]{64}", identity
                    ) or not secrets.compare_digest(
                        identity, self.local_profile.identity
                    ):
                        identity = ""
                        if path not in {
                            "/",
                            "/api/config",
                            "/api/session",
                            "/assets/app-graph.js",
                            "/assets/app-graph.css",
                        }:
                            raise APIError(
                                401,
                                "Ouvrez un lien d’accès local avec "
                                "linexcel session-link",
                            )
                elif not re.fullmatch(r"[a-f0-9]{64}", identity):
                    identity = secrets.token_hex(32)
                if identity:
                    from linexcel.web_local import COOKIE_SECONDS

                    secure = (
                        "; Secure" if environ.get("wsgi.url_scheme") == "https" else ""
                    )
                    headers.append(
                        (
                            "Set-Cookie",
                            f"linexcel_session={identity}; "
                            f"Path={mount or '/'}; HttpOnly; SameSite=Strict; "
                            f"Max-Age={COOKIE_SECONDS}{secure}",
                        )
                    )
            owner = hashlib.sha256(identity.encode()).hexdigest()
            upload_match = re.fullmatch(
                r"/api/uploads/([a-f0-9]{32})/files/([0-9]+)", path
            )
            raw_upload = method == "PUT" and upload_match is not None
            raw_restore = method == "POST" and path == "/api/projects/restore"
            if method not in {"GET", "HEAD"}:
                origin = environ.get("HTTP_ORIGIN")
                if origin and (
                    urlsplit(origin).netloc != environ.get("HTTP_HOST")
                    or urlsplit(origin).scheme != environ.get("wsgi.url_scheme")
                ):
                    raise APIError(403, "Origine refusée")
                expected_type = (
                    "application/octet-stream"
                    if raw_upload or raw_restore
                    else "application/json"
                )
                if environ.get("CONTENT_TYPE", "").split(";")[0] != expected_type:
                    raise APIError(415, f"Content-Type {expected_type} requis")
            if path == "/api/projects/local" and method == "POST":
                import ipaddress

                try:
                    local_peer = ipaddress.ip_address(
                        environ.get("REMOTE_ADDR", "")
                    ).is_loopback
                except ValueError:
                    local_peer = False
                host = urlsplit("//" + environ.get("HTTP_HOST", "")).hostname
                if (
                    not self.config.allow_local_import
                    or self.resolve_user is not None
                    or not local_peer
                    or host not in {"localhost", "127.0.0.1", "::1"}
                ):
                    raise APIError(403, "Import local réservé au serveur loopback")
            if data_match := re.fullmatch(
                r"/api/projects/([a-f0-9]{32})/datasette(?P<path>/.*)?", path
            ):
                # The same owner check applies to HTML, assets and JSON requests.
                # No cookies or host headers are forwarded to an external service.
                self.store.project_path(owner, data_match[1])
                data_host = environ.get("HTTP_HOST", "localhost")
                data_scheme = environ.get("wsgi.url_scheme", "http")
                if not re.fullmatch(
                    r"[A-Za-z0-9_.:\[\]-]+", data_host
                ) or data_scheme not in {"http", "https"}:
                    raise APIError(400, "Origine de la vue des données invalide")
                status, data_headers, payload = self.data_browser.request(
                    owner,
                    data_match[1],
                    method,
                    data_match["path"] or "",
                    environ.get("QUERY_STRING", ""),
                    origin=f"{data_scheme}://{data_host}",
                )
                headers.extend(
                    (name, value)
                    for name, value in data_headers
                    if name.lower() != "content-type"
                )
                content_type = next(
                    (
                        value
                        for name, value in data_headers
                        if name.lower() == "content-type"
                    ),
                    "text/html; charset=utf-8",
                )
                headers.append(
                    (
                        "Content-Security-Policy",
                        "default-src 'self'; script-src 'self' 'unsafe-inline'; "
                        "style-src 'self' 'unsafe-inline'; img-src 'self' data:; "
                        "frame-ancestors 'self'; object-src 'none'; base-uri 'self'",
                    )
                )
            elif path == "/" and method == "GET":
                # Ensure relative API URLs remain beneath the configured mount.
                if not environ.get("PATH_INFO", "/").endswith("/"):
                    status = 303
                    headers.append(
                        ("Location", (mount or environ.get("SCRIPT_NAME", "")) + "/")
                    )
                    payload = b""
                else:
                    content_type = "text/html; charset=utf-8"
                    payload = (
                        Path(__file__).parent / "assets" / "app.html"
                    ).read_bytes()
                    headers.append(
                        (
                            "Content-Security-Policy",
                            "default-src 'self'; "
                            "script-src 'self' 'unsafe-inline'; "
                            "style-src 'self' 'unsafe-inline'; "
                            "img-src 'self' data: blob:; object-src 'none'; "
                            "frame-ancestors 'self'; base-uri 'none'",
                        )
                    )
            elif path in {
                "/assets/app-graph.js",
                "/assets/app-graph.css",
            } and method in {"GET", "HEAD"}:
                # Fixed packaged asset only: never resolve a caller-supplied path.
                content_type = (
                    "text/css; charset=utf-8"
                    if path.endswith(".css")
                    else "text/javascript; charset=utf-8"
                )
                payload, etag = _bundle(
                    "app-graph.css" if path.endswith(".css") else "app-graph.js"
                )
                # The bundle holds nothing of a workbook: a browser may keep it,
                # and asks each time whether it changed. The page and the API
                # stay `no-store`.
                headers = [
                    *(header for header in headers if header[0] != "Cache-Control"),
                    ("Cache-Control", "no-cache"),
                    ("ETag", etag),
                ]
                if _validator_sent(etag, environ.get("HTTP_IF_NONE_MATCH", "")):
                    status, payload = 304, b""
            elif (
                backup_match := re.fullmatch(
                    r"/api/projects/([a-f0-9]{32})/backup", path
                )
            ) and method in {"GET", "HEAD"}:
                from linexcel.web_backup import PrivateDownload, backup

                archive = backup(self.store, owner, backup_match[1])
                download = PrivateDownload(archive)
                try:
                    headers.extend(
                        [
                            ("Content-Type", "application/zip"),
                            ("Content-Length", str(archive.stat().st_size)),
                            (
                                "Content-Disposition",
                                'attachment; filename="workspace.linexcel.zip"',
                            ),
                        ]
                    )
                    start_response("200 OK", headers)
                except BaseException:
                    download.close()
                    raise
                if method == "HEAD":
                    download.close()
                    return []
                return download
            elif (
                artifact_match := re.fullmatch(
                    r"/api/tasks/([a-f0-9]{32})/artifact", path
                )
            ) and method in {"GET", "HEAD"}:
                from wsgiref.util import FileWrapper

                artifact = self.store.task_artifact(owner, artifact_match[1])
                stream = artifact.open("rb")
                try:
                    headers.extend(
                        [
                            ("Content-Type", "text/html; charset=utf-8"),
                            ("Content-Length", str(os.fstat(stream.fileno()).st_size)),
                            (
                                "Content-Disposition",
                                'attachment; filename="investigation.html"',
                            ),
                            (
                                "Content-Security-Policy",
                                "default-src 'none'; img-src data:; "
                                "style-src 'unsafe-inline'; sandbox",
                            ),
                        ]
                    )
                    start_response("200 OK", headers)
                except BaseException:
                    stream.close()
                    raise
                if method == "HEAD":
                    stream.close()
                    return []
                return FileWrapper(stream, 65536)
            elif (
                project_export := re.fullmatch(
                    r"/api/projects/([a-f0-9]{32})/export", path
                )
            ) and method in {"GET", "HEAD"}:
                from linexcel.web_export import ProjectExport

                export = ProjectExport(self.store, owner, project_export[1])
                try:
                    headers.extend(
                        [
                            ("Content-Type", "application/json; charset=utf-8"),
                            (
                                "Content-Disposition",
                                f'attachment; filename="{project_export[1]}.json"',
                            ),
                        ]
                    )
                    start_response("200 OK", headers)
                except BaseException:
                    export.close()
                    raise
                if method == "HEAD":
                    export.close()
                    return []
                return export
            elif (
                export_match := re.fullmatch(r"/api/tasks/([a-f0-9]{32})/export", path)
            ) and method in {"GET", "HEAD"}:
                from wsgiref.util import FileWrapper

                result_path = self.store.task_export(owner, export_match[1])
                stream = result_path.open("rb")
                headers.extend(
                    [
                        ("Content-Type", "application/json; charset=utf-8"),
                        ("Content-Length", str(os.fstat(stream.fileno()).st_size)),
                        (
                            "Content-Disposition",
                            f'attachment; filename="{export_match[1]}.json"',
                        ),
                    ]
                )
                start_response("200 OK", headers)
                if method == "HEAD":
                    stream.close()
                    return [b""]
                return FileWrapper(stream, 65536)
            elif method in {"GET", "HEAD"} and (
                capture_match := re.fullmatch(
                    r"/api/projects/([a-f0-9]{32})/captures/([a-f0-9]{32})/([0-9]+)",
                    path,
                )
            ):
                from wsgiref.util import FileWrapper

                image_path = self.store.capture_path(
                    owner,
                    capture_match[1],
                    capture_match[2],
                    int(capture_match[3]),
                    thumbnail=parse_qs(
                        environ.get("QUERY_STRING", ""), max_num_fields=12
                    ).get("thumbnail")
                    == ["1"],
                )
                try:
                    image_stream = image_path.open("rb")
                except FileNotFoundError:
                    raise APIError(404, "Capture introuvable") from None
                headers.extend(
                    [
                        ("Content-Type", "image/png"),
                        (
                            "Content-Length",
                            str(os.fstat(image_stream.fileno()).st_size),
                        ),
                    ]
                )
                start_response("200 OK", headers)
                if method == "HEAD":
                    image_stream.close()
                    return []
                return FileWrapper(image_stream, 65536)
            elif raw_restore:
                from linexcel.web_backup import receive_restore

                try:
                    length = int(environ.get("CONTENT_LENGTH") or "")
                except ValueError:
                    raise APIError(400, "Taille de sauvegarde requise") from None
                payload = json.dumps(
                    receive_restore(self.store, owner, environ["wsgi.input"], length),
                    ensure_ascii=False,
                ).encode("utf-8")
            elif raw_upload:
                try:
                    length = int(environ.get("CONTENT_LENGTH") or "")
                    offset = int(environ.get("HTTP_X_UPLOAD_OFFSET") or "")
                except ValueError:
                    raise APIError(
                        400, "Taille et position du fragment requises"
                    ) from None
                payload = json.dumps(
                    self.store.uploads.append(
                        owner,
                        upload_match[1],
                        int(upload_match[2]),
                        offset,
                        length,
                        environ["wsgi.input"],
                    ),
                    ensure_ascii=False,
                ).encode("utf-8")
            else:
                body = {}
                if method == "POST":
                    try:
                        length = int(environ.get("CONTENT_LENGTH") or 0)
                    except ValueError:
                        raise APIError(400, "Taille de requête invalide") from None
                    # The compatibility JSON API is deliberately bounded; the UI
                    # streams workbook bytes through owner-scoped upload sessions.
                    limit = 8 * 1048576 if path == "/api/projects" else 65536
                    if not 0 <= length <= limit:
                        raise APIError(
                            413,
                            "JSON trop volumineux ; "
                            "utilisez le transfert par fragments",
                        )
                    try:
                        body = json.loads(environ["wsgi.input"].read(length) or b"{}")
                    except (ValueError, UnicodeError):
                        raise APIError(400, "JSON invalide") from None
                    if not isinstance(body, dict):
                        raise APIError(400, "Objet JSON requis")
                try:
                    query = parse_qs(environ.get("QUERY_STRING", ""), max_num_fields=12)
                except ValueError:
                    raise APIError(400, "Trop de paramètres de recherche") from None
                if path == "/api/session" and method == "POST":
                    if self.local_profile is None or not self.local_profile.consume(
                        body.get("token")
                    ):
                        raise APIError(
                            401, "Lien d’accès invalide, expiré ou déjà utilisé"
                        )
                    from linexcel.web_local import COOKIE_SECONDS

                    headers.append(
                        (
                            "Set-Cookie",
                            f"linexcel_session={self.local_profile.identity}; "
                            f"Path={mount or '/'}; HttpOnly; SameSite=Strict; "
                            f"Max-Age={COOKIE_SECONDS}",
                        )
                    )
                    value = {"authenticated": True}
                else:
                    value = self._route(
                        owner,
                        method,
                        path,
                        body,
                        query,
                    )
                payload = json.dumps(
                    value,
                    ensure_ascii=False,
                    allow_nan=False,
                    separators=(",", ":") if path.startswith("/api/library/") else None,
                ).encode("utf-8")
        except APIError as exc:
            status = exc.status
            payload = json.dumps({"error": {"message": str(exc)}}).encode()
        except Exception:
            logging.getLogger(__name__).exception("Web request failed")
            status = 500
            payload = b'{"error":{"message":"Erreur interne du serveur"}}'
        from http import HTTPStatus

        headers.extend(
            [("Content-Type", content_type), ("Content-Length", str(len(payload)))]
        )
        start_response(f"{status} {HTTPStatus(status).phrase}", headers)
        return [b"" if environ.get("REQUEST_METHOD") == "HEAD" else payload]

    def ai_config(self) -> dict:
        from importlib.util import find_spec

        from linexcel.i18n import LANGUAGES

        installed = find_spec("openai") is not None
        return {
            "available": self.config.ai_enabled and installed,
            "configured": self.config.ai_enabled,
            "dependencyInstalled": installed,
            "model": self.config.ai_model if self.config.ai_enabled else None,
            "visionModel": (self.config.ai_vision_model or self.config.ai_model)
            if self.config.ai_enabled
            else None,
            "languages": list(LANGUAGES),
            "defaultSeconds": 600,
            "tokenBudget": self.config.ai_token_budget,
            "specializedReview": True,
            "maxTokens": self.config.ai_max_tokens,
        }

    def _route(
        self,
        owner: str,
        method: str,
        path: str,
        body: dict,
        query: dict | None = None,
    ) -> Any:
        parts = path.strip("/").split("/")
        if parts[:3] == ["api", "library", "ask"]:
            if len(parts) == 4 and parts[3] == "config" and method == "GET":
                return self.store.ask.config()
            if len(parts) == 4 and parts[3] == "prepare" and method == "POST":
                return self.store.ask.prepare(owner, body)
            if len(parts) == 3 and method == "POST":
                return self.store.ask.submit(owner, body)
            if len(parts) == 4 and method == "GET":
                return self.store.ask.get(owner, parts[3])
            if len(parts) == 5 and parts[4] == "feedback" and method == "POST":
                return self.store.ask.feedback(owner, parts[3], body)
            raise APIError(404, "Question introuvable")
        if parts == ["api", "library", "attachments"] and method == "GET":
            return self.store.library.list_attachments(owner)
        if len(parts) == 3 and parts[:2] == ["api", "library"] and method == "GET":
            return self.store.library.query(owner, parts[2], query or {})
        if (
            len(parts) == 5
            and parts[:3] == ["api", "library", "attachments"]
            and parts[4] == "keep"
            and method == "POST"
        ):
            return self.store.library.keep_attachment(owner, parts[3])
        if (
            len(parts) == 4
            and parts[:3] == ["api", "library", "attachments"]
            and method == "DELETE"
        ):
            return self.store.library.discard_attachment(owner, parts[3])
        if parts == ["api", "library", "pins"] and method == "POST":
            return self.store.library.pin_link(owner, body)
        if (
            len(parts) == 4
            and parts[:3] == ["api", "library", "pins"]
            and method == "DELETE"
        ):
            scope = (query or {}).get("scope", [""])
            if len(scope) != 1:
                raise APIError(400, "Invalid library parameter")
            return self.store.library.pin_link(
                owner,
                {"linkId": parts[3]},
                remove=True,
                search_scope=scope[0] or None,
            )
        if parts == ["api", "config"] and method == "GET":
            from linexcel.web_upload import CHUNK_BYTES

            defaults = self.config.task_defaults
            return {
                "session": {
                    "localProfile": self.local_profile is not None,
                    "required": self.local_profile is not None
                    and owner != self.local_profile.owner,
                },
                "recoveryIssues": [
                    {key: value for key, value in issue.items() if key != "owner"}
                    for issue in self.store.recovery_issues
                    if issue["owner"] == owner
                ],
                "ai": self.ai_config(),
                "cacheVersion": self.store.cache_version,
                "uploads": {
                    "chunkBytes": CHUNK_BYTES,
                    "localImport": self.config.allow_local_import
                    and self.resolve_user is None,
                },
                "limits": {
                    "memoryMb": self.config.total_memory_mb,
                    "uploadMb": self.config.max_upload_mb,
                    "retentionDays": self.config.retention_days,
                    "storageMb": self.config.max_storage_mb,
                    "storageUsedMb": round(self.store.storage_shown_bytes() / MiB),
                    "maxSeconds": MAX_TASK_SECONDS,
                    "defaults": {
                        "longSeconds": defaults.long_seconds,
                        "seconds": defaults.seconds,
                        "memoryMb": defaults.memory_mb,
                    },
                },
            }
        if parts == ["api", "health"] and method == "GET":
            from linexcel.web_health import health

            return health(self.store)
        if parts[:2] == ["api", "recovery"]:
            if self.local_profile is None or owner != self.local_profile.owner:
                raise APIError(403, "Récupération réservée au profil local")
            from linexcel.web_backup import legacy_projects, recover_legacy

            if len(parts) == 2 and method == "GET":
                return {"projects": legacy_projects(self.store, owner)}
            if len(parts) == 3 and method == "POST":
                return recover_legacy(self.store, owner, parts[2])
        if parts == ["api", "uploads"] and method == "POST":
            return self.store.uploads.begin(owner, body)
        if len(parts) >= 3 and parts[:2] == ["api", "uploads"]:
            if len(parts) == 3 and method == "GET":
                return self.store.uploads.get(owner, parts[2])
            if len(parts) == 3 and method == "DELETE":
                return self.store.uploads.cancel(owner, parts[2])
            if parts[3:] == ["complete"] and method == "POST":
                return self.store.uploads.complete(owner, parts[2])
        if parts == ["api", "projects", "local"] and method == "POST":
            return self.store.uploads.local(owner, body)
        if parts == ["api", "projects"]:
            if method == "GET":
                return {"projects": self.store.list_projects(owner)}
            if method == "POST":
                return self.store.create(owner, body)
        if len(parts) >= 3 and parts[:2] == ["api", "projects"]:
            project_id = parts[2]
            if parts[3:] == ["data"] and method == "GET":
                retry = (query or {}).get("retry", ["0"]) == ["1"]
                return self.data_browser.metadata(owner, project_id, retry)
            if parts[3:] == ["data", "presentation"] and method == "GET":
                params = query or {}
                options = {}
                for name, default in (
                    ("row", 1),
                    ("column", 1),
                    ("rows", 60),
                    ("columns", 20),
                ):
                    try:
                        options[name] = int(params.get(name, [default])[0])
                    except (ValueError, TypeError, IndexError):
                        raise APIError(
                            400, "Fenêtre de présentation invalide"
                        ) from None
                return self.data_browser.presentation(
                    owner, project_id, params.get("sheet", [""])[0], **options
                )
            if (
                len(parts) == 4
                and parts[3]
                in {
                    "nodes",
                    "node",
                    "neighborhood",
                    "patterns",
                    "structure",
                    "graph-view",
                    "highlights",
                }
                and method == "GET"
            ):
                return self.store.graph_query(owner, project_id, parts[3], query or {})
            if len(parts) == 3 and method == "GET":
                return self.store.snapshot(owner, project_id)
            if len(parts) == 3 and method == "DELETE":
                self.data_browser.invalidate(owner, project_id)
                self.store.delete(owner, project_id)
                return {}
            if parts[3:] == ["export"] and method == "GET":
                return self.store.snapshot(owner, project_id)
            if parts[3:] == ["tasks"] and method == "POST":
                return {
                    "task": self.store.submit(
                        owner,
                        project_id,
                        body.get("operation", ""),
                        body.get("nodeId"),
                        body.get("budget", {}),
                        body.get("force", False),
                        body.get("options"),
                    )
                }
        if len(parts) >= 3 and parts[:2] == ["api", "tasks"]:
            if len(parts) == 3 and method == "GET":
                return {"task": self.store.public(self.store.get_task(owner, parts[2]))}
            if parts[3:] == ["cancel"] and method == "POST":
                return {"task": self.store.cancel(owner, parts[2])}
        raise APIError(404, "Ressource introuvable")


def create_app(
    data_dir: str | Path, *, resolve_user: Callable | None = None, **options: Any
) -> WebApp:
    """Create a WSGI app; host auth returns a stable, nonempty user ID or None."""
    return WebApp(WebConfig(Path(data_dir), **options), resolve_user)


def _serve_ai_key(base_url: str) -> str | None:
    """Use an explicit key, or the remote gateway key; keep it off local defaults."""
    import ipaddress

    explicit = os.getenv("LINEXCEL_AI_API_KEY")
    if explicit:
        return explicit
    host = (urlsplit(base_url).hostname or "").lower()
    local = host == "localhost" or host.endswith(".localhost")
    try:
        local = local or ipaddress.ip_address(host).is_loopback
    except ValueError:
        pass
    return None if local else os.getenv("OPENAI_API_KEY")


def serve(args) -> int:
    import errno
    import socket
    from socketserver import ThreadingMixIn
    from wsgiref.simple_server import WSGIRequestHandler, WSGIServer, make_server

    class Server(ThreadingMixIn, WSGIServer):
        daemon_threads = True

        # Windows reuse can share listeners or report WSAEACCES for a collision.
        if hasattr(socket, "SO_EXCLUSIVEADDRUSE"):
            allow_reuse_address = False
            allow_reuse_port = False

        def server_bind(self):
            if hasattr(socket, "SO_EXCLUSIVEADDRUSE"):
                self.socket.setsockopt(socket.SOL_SOCKET, socket.SO_EXCLUSIVEADDRUSE, 1)
            super().server_bind()

    class Handler(WSGIRequestHandler):
        def setup(self):
            self.request.settimeout(60)
            super().setup()

    from linexcel.web_limits import launcher_limits

    limits = launcher_limits(args.data_dir, args.memory_mb, args.max_storage_mb)
    long_seconds = getattr(args, "import_seconds", None)
    if long_seconds is None:
        long_seconds = MAX_TASK_SECONDS
    app = create_app(
        args.data_dir,
        mount_path=args.mount_path,
        max_workers=args.workers,
        total_memory_mb=limits.memory_mb,
        retention_days=args.retention_days,
        max_upload_mb=args.max_upload_mb,
        max_storage_mb=limits.storage_mb,
        import_seconds=long_seconds,
        allow_local_import=not args.no_local_import,
        local_profile=True,
        ai_enabled=args.ai,
        ai_base_url=args.ai_base_url,
        ai_model=args.ai_model,
        ai_vision_model=args.ai_vision_model,
        ai_token_budget=args.ai_token_budget,
        ask_limits=AskLimits(
            tokens=getattr(args, "ai_question_token_budget", AskLimits.tokens)
        ),
        ai_api_key=_serve_ai_key(args.ai_base_url),
        ai_max_tokens=args.ai_max_tokens,
        ai_stream=args.ai_stream,
        ai_reasoning_split=args.ai_reasoning_split,
        ai_thinking=args.ai_thinking,
        ai_chat_template_thinking=getattr(args, "ai_chat_template_thinking", None),
        ai_reasoning_effort=getattr(args, "ai_reasoning_effort", None),
    )
    try:
        try:
            # A plain function, so that code scanning sees this entry point as
            # the place where remote data comes in: it does not follow an
            # object with `__call__` handed to `make_server`.
            def application(environ, start_response):
                return app(environ, start_response)

            server = make_server(
                "127.0.0.1",
                args.port,
                application,
                server_class=Server,
                handler_class=Handler,
            )
        except OSError as exc:
            if exc.errno == errno.EADDRINUSE:
                raise ValueError(
                    f"Port {args.port} is already in use. Choose another --port "
                    "or use --port 0 to select a free port."
                ) from None
            raise
        with server:
            url = f"http://127.0.0.1:{server.server_port}{args.mount_path}/"
            from linexcel.web_local import LocalProfile

            access_url = (
                app.local_profile.publish(url)
                if isinstance(app.local_profile, LocalProfile)
                else url
            )
            print(f"Linexcel : {access_url}", flush=True)
            defaults = TaskDefaults.for_server(
                limits.memory_mb, args.workers, long_seconds
            )
            print(
                f"Limits: memory {limits.memory_mb} MiB for {args.workers} "
                f"concurrent operations, {defaults.memory_mb} MiB each "
                f"(--memory-mb); storage {limits.storage_mb} MiB, "
                f"{round(limits.storage_used_bytes / MiB)} MiB used "
                f"(--max-storage-mb); {defaults.long_seconds} s per import, "
                "graph, capture or report (--import-seconds), "
                f"{defaults.seconds} s per targeted recalculation.",
                flush=True,
            )
            if getattr(args, "open_browser", False):
                threading.Thread(
                    target=_open_serve_browser, args=(access_url,), daemon=True
                ).start()
            server.serve_forever()
    finally:
        app.close()
    return 0


def _open_serve_browser(url: str) -> None:
    import webbrowser

    try:
        opened = webbrowser.open(url)
    except (OSError, webbrowser.Error):
        opened = False
    if not opened:
        print(f"Open {url} in your browser to continue.", file=sys.stderr, flush=True)
