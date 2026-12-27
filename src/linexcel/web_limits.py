"""Resource limits of the web application: defaults and failure wording.

The launcher derives its memory and storage budgets from the machine. An
embedding host passes its own to ``create_app``; ``WebConfig`` keeps fixed
defaults for it.
"""

from __future__ import annotations

import ctypes
import os
import shutil
import sys
from contextlib import suppress
from dataclasses import dataclass
from pathlib import Path
from typing import TYPE_CHECKING

if TYPE_CHECKING:
    from linexcel.web import WebConfig

MiB = 1048576
GiB = 1024 * MiB
MAX_TASK_SECONDS = 3600
#: Operations at the same time, which share the memory budget.
DEFAULT_WORKERS = 2
# Whole-workbook work. AI documentation keeps the long class it shared with
# imports; the page sends its own AI duration anyway. The server starts
# build_data itself, with its own budget.
LONG_OPERATIONS = frozenset(
    {
        "import",
        "build_graph",
        "build_data",
        "export_html",
        "capture",
        "document",
        "describe_capture",
    }
)
LIMIT_KINDS = frozenset({"timeout", "memory_limit", "storage_limit"})


def physical_memory_mb() -> int | None:
    try:
        if sys.platform == "win32":

            class Status(ctypes.Structure):
                _fields_ = [("length", ctypes.c_uint32), ("load", ctypes.c_uint32)] + [
                    (name, ctypes.c_uint64)
                    for name in (
                        "total_physical",
                        "available_physical",
                        "total_page_file",
                        "available_page_file",
                        "total_virtual",
                        "available_virtual",
                        "available_extended_virtual",
                    )
                ]

            status = Status(length=ctypes.sizeof(Status))
            if not ctypes.WinDLL("kernel32").GlobalMemoryStatusEx(ctypes.byref(status)):
                return None
            return status.total_physical // MiB
        return os.sysconf("SC_PAGE_SIZE") * os.sysconf("SC_PHYS_PAGES") // MiB
    except (AttributeError, OSError, ValueError):
        return None


def launcher_memory_mb(physical_mb: int | None) -> int:
    """Half of the machine for workers in whole GiB, never less than 2 GiB."""
    return max(2048, (physical_mb or 0) // 2 // 1024 * 1024)


def launcher_storage_mb(used_bytes: int, free_bytes: int, total_bytes: int) -> int:
    """What the data directory holds, plus its disk's free space minus a reserve.

    The reserve is a tenth of the disk, at most 10 GiB. A nearly full disk still
    gives the former 2 GiB of room when it has that much free. The quota is
    rounded up to the MiB, never down: it must not fall under what the
    directory already holds.
    """
    reserve = min(total_bytes // 10, 10 * GiB)
    room = max(free_bytes - reserve, min(free_bytes, 2 * GiB))
    return max(1, -(-(used_bytes + room) // MiB))


def directory_bytes(root: Path) -> int:
    """What a folder holds, while other tasks write and delete in it."""
    total = 0
    # Unlike ``Path.rglob`` before Python 3.13, ``os.walk`` goes past a folder
    # deleted between the listing of its parent and its own.
    for folder, _, files in os.walk(root):
        for name in files:
            with suppress(OSError):
                total += os.stat(os.path.join(folder, name)).st_size
    return total


@dataclass(frozen=True)
class LauncherLimits:
    memory_mb: int
    storage_mb: int
    storage_used_bytes: int


def launcher_limits(
    data_dir: Path, memory_mb: int | None, storage_mb: int | None
) -> LauncherLimits:
    """Fill the limits the operator did not set from this machine."""
    if memory_mb is None:
        memory_mb = launcher_memory_mb(physical_memory_mb())
    root = Path(data_dir).resolve()
    used = directory_bytes(root) if root.is_dir() else 0
    if storage_mb is None:
        disk = root
        while not disk.exists() and disk != disk.parent:
            disk = disk.parent
        usage = shutil.disk_usage(disk)
        storage_mb = launcher_storage_mb(used, usage.free, usage.total)
    return LauncherLimits(memory_mb, storage_mb, used)


@dataclass(frozen=True)
class TaskDefaults:
    """Budget of an operation submitted without its own duration or memory."""

    memory_mb: int
    long_seconds: int = MAX_TASK_SECONDS
    seconds: int = 120

    @classmethod
    def for_server(
        cls,
        total_memory_mb: int,
        max_workers: int,
        long_seconds: int = MAX_TASK_SECONDS,
    ) -> TaskDefaults:
        """An equal share of the server, in steps of 512 MiB, at least 1 GiB."""
        share = max(1024, total_memory_mb // max_workers // 512 * 512)
        return cls(memory_mb=min(total_memory_mb, share), long_seconds=long_seconds)

    def seconds_for(self, operation: str) -> int:
        return self.long_seconds if operation in LONG_OPERATIONS else self.seconds


# Consequences of the storage quota, worded as the page shows them.
STORAGE_STOPPED = "the operation was stopped and its result was not kept."
STORAGE_REFUSED = "the operation could not start."
STORAGE_TRANSFER = "the transfer was interrupted."
STORAGE_BACKUP = "the backup or restore could not start."
STORAGE_DATA_VIEW = "the data view preparation could not start."


def storage_quota_message(max_storage_mb: int, consequence: str) -> str:
    return (
        f"Server storage quota reached ({max_storage_mb} MiB, workbooks, "
        f"indexes and views included): {consequence} Delete workbooks or "
        "restart the server with a larger --max-storage-mb value."
    )


def upload_limit_message(max_upload_mb: int) -> str:
    return (
        f"Import too large: the limit is {max_upload_mb} MiB per import, "
        "references included. Restart the server with a larger --max-upload-mb "
        "value."
    )


def import_timeout_remedy(seconds: float, previous_index: bool) -> dict:
    """Error fields of an import stopped at its budget: what remains, what to try.

    The import stops each phase it can within its budget; one that still
    runs past it (links, VBA, publication) is stopped by the coordinator,
    which does not know at which step. The larger budget is twice the one
    used, not an estimate; there is none at the longest duration.
    """
    kept = (
        "the previous index remains available."
        if previous_index
        else "this workbook has no index yet."
    )
    suggested = min(2 * seconds, MAX_TASK_SECONDS)
    if suggested <= seconds:
        return {
            "message": f"Import stopped: the {seconds:g} s budget, the longest "
            "allowed, ran out at an unknown step. No new index was published; "
            f"{kept}",
            "previousIndex": previous_index,
        }
    example = "twice as long" if suggested == 2 * seconds else "the longest allowed"
    return {
        "message": f"Import stopped: the {seconds:g} s budget ran out at an "
        f"unknown step. No new index was published; {kept} Try a larger "
        f"budget, for example {example} ({suggested:g} s): this is not an "
        "estimate. Set it with “Long operations” in Settings › Operation "
        "limits.",
        "previousIndex": previous_index,
        "suggestedSeconds": suggested,
    }


def gib_text(mib: int) -> str:
    """MiB as GB of 1024 MiB, one decimal when it has one: 4608 is 4.5."""
    return f"{round(mib / 1024, 1):g}"


def _duration_setting(operation: str | None) -> tuple[str, str, str]:
    """The field that sets an operation's duration, its section and its maximum."""
    if operation in {"document", "describe_capture"}:
        return "Maximum duration", "AI documentation", f"{MAX_TASK_SECONDS} s"
    if operation in LONG_OPERATIONS:
        return (
            "Long operations",
            "Operation limits",
            f"{MAX_TASK_SECONDS // 60} min",
        )
    return "Targeted recalculation", "Operation limits", f"{MAX_TASK_SECONDS} s"


def limit_message(
    kind: str,
    config: WebConfig,
    *,
    operation: str | None = None,
    seconds: float = 0,
    memory_mb: int = 0,
) -> str:
    """English source text naming the limit, its value and the setting that changes it.

    Settings are named by their labels on the page: Settings › section › field.
    """
    kept = "The workbook and other results remain available."
    if kind == "timeout":
        reached = f"Time limit of {seconds:g} s reached"
        if seconds >= MAX_TASK_SECONDS:
            return f"{reached}, the longest allowed. {kept}"
        field, section, most = _duration_setting(operation)
        return (
            f"{reached}. Raise “{field}” in Settings › {section} "
            f"(up to {most}), then run it again. {kept}"
        )
    if kind == "memory_limit":
        ceiling = config.total_memory_mb
        reached = f"Memory budget of {gib_text(memory_mb)} GB ({memory_mb} MiB) reached"
        restart = f"the server with a --memory-mb value larger than {ceiling}."
        if memory_mb >= ceiling:
            return f"{reached}, equal to the server ceiling. Restart {restart} {kept}"
        return (
            f"{reached}. Raise “Memory per operation” in Settings › "
            "Operation limits, up to the server ceiling of "
            f"{gib_text(ceiling)} GB, or restart {restart} {kept}"
        )
    if kind == "storage_limit":
        return storage_quota_message(config.max_storage_mb, STORAGE_STOPPED)
    raise ValueError(f"Unknown limit kind: {kind}")
