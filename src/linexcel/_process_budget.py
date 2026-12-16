"""Worker startup and platform-specific memory supervision."""

from __future__ import annotations

import ctypes
import errno
import os
import signal
import subprocess
import sys
import threading
import time
from collections.abc import Callable
from dataclasses import dataclass
from pathlib import Path


def wall_clock() -> float:
    """The wall-clock time a coordinator gives a worker as its task's start.

    Both processes read the same clock: the worker ends its own work before
    the coordinator's limit, counted from that start, expires.
    """
    return time.time()


def worker_command(module: str, root: Path, memory_mb: int) -> list[str]:
    if os.name == "nt" or sys.platform == "darwin":
        # Windows uses a Job; macOS needs parent-side RSS supervision because
        # its reserved address space can already exceed the requested budget.
        return [sys.executable, "-X", "faulthandler", "-m", module, str(root)]
    bootstrap = (
        "import resource,runpy,sys; "
        "resource.setrlimit(resource.RLIMIT_AS,"
        f"({memory_mb * 1048576},)*2); "
        f"sys.argv=[{module!r},sys.argv[1]]; "
        f"runpy.run_module({module!r},run_name='__main__')"
    )
    return [sys.executable, "-X", "faulthandler", "-c", bootstrap, str(root)]


class _RUsageInfoV0(ctypes.Structure):
    # Apple's bsd/sys/resource.h, RUSAGE_INFO_V0. Sizes are fixed on Darwin.
    _fields_ = [("uuid", ctypes.c_uint8 * 16)] + [
        (name, ctypes.c_uint64)
        for name in (
            "user_time",
            "system_time",
            "pkg_idle_wkups",
            "interrupt_wkups",
            "pageins",
            "wired_size",
            "resident_size",
            "phys_footprint",
            "proc_start_abstime",
            "proc_exit_abstime",
        )
    ]


class _DarwinGroupRSS:
    def __init__(self):
        self.lib = ctypes.CDLL("/usr/lib/libproc.dylib", use_errno=True)
        self.lib.proc_listpgrppids.argtypes = [
            ctypes.c_int,
            ctypes.c_void_p,
            ctypes.c_int,
        ]
        self.lib.proc_listpgrppids.restype = ctypes.c_int
        self.lib.proc_pid_rusage.argtypes = [
            ctypes.c_int,
            ctypes.c_int,
            ctypes.c_void_p,
        ]
        self.lib.proc_pid_rusage.restype = ctypes.c_int

    @staticmethod
    def _check_error(operation: str) -> None:
        code = ctypes.get_errno()
        if code not in (0, errno.ESRCH, errno.ENOENT):
            raise OSError(code, f"Cannot supervise macOS worker memory: {operation}")

    def __call__(self, group: int) -> int | None:
        ctypes.set_errno(0)
        count = self.lib.proc_listpgrppids(group, None, 0)
        if count <= 0:
            self._check_error("list process group")
            return None
        # libproc returns a PID count, not a byte count. Spare room allows
        # descendants to start between the sizing call and the actual read.
        pids = (ctypes.c_int * (count + 32))()
        ctypes.set_errno(0)
        count = self.lib.proc_listpgrppids(group, pids, ctypes.sizeof(pids))
        if count <= 0:
            self._check_error("read process group")
            return None
        total = 0
        observed = False
        for pid in set(pids[:count]) - {0}:
            usage = _RUsageInfoV0()
            ctypes.set_errno(0)
            if self.lib.proc_pid_rusage(pid, 0, ctypes.byref(usage)) != 0:
                self._check_error("read resident memory")
                continue  # A process can exit between enumeration and reading.
            observed = True
            total += usage.resident_size
        return total if observed else None


class MemoryMonitor:
    """macOS samples a process group's RSS; other platforms use kernel caps."""

    def __init__(self, memory_mb: int):
        self.limit = memory_mb * 1048576
        self.kind = (
            "job_commit"
            if os.name == "nt"
            else "process_group_sampled_rss"
            if sys.platform == "darwin"
            else "per_process_virtual_address"
        )
        self.peak: int | None = None
        self._reader: _DarwinGroupRSS | None = None

    def exceeded(self, group: int) -> bool:
        if self.kind != "process_group_sampled_rss":
            return False
        if self._reader is None:
            self._reader = _DarwinGroupRSS()
        resident = self._reader(group)
        if resident is None:
            return False
        self.peak = max(self.peak or 0, resident)
        return resident > self.limit

    def evidence(self, job=None) -> dict:
        """The limit's kind and, where it is known, the worker's peak memory.

        On Windows the peak is the commit of ``job``, a closed ``WorkerJob``
        that held the worker and its descendants. Linux enforces its limit per
        process and reports no peak here.
        """
        result: dict = {"memoryLimitKind": self.kind}
        peak = self.peak if job is None else job.peak_bytes
        if job is not None or self.kind == "process_group_sampled_rss":
            result["memoryPeakMiB"] = (
                round(peak / 1048576, 3) if peak is not None else None
            )
        return result


@dataclass(frozen=True)
class WorkerRun:
    """How a supervised worker ended."""

    #: The limit that stopped it, or ``cancelled``; ``None`` if it ended alone.
    reason: str | None
    exit_code: int | None
    #: The job refused memory to the worker or a descendant (Windows).
    memory_cap_hit: bool
    evidence: dict

    def failure(self, root: Path) -> dict | None:
        """Why the worker left no result to read, or ``None`` when it left one."""
        if not self.reason and not self.exit_code and (root / "result.json").exists():
            return None
        with (root / "stderr.txt").open("rb") as errors:
            diagnostic = errors.read(16384).decode("utf-8", "replace")
        from linexcel.execution import _failure_details

        failure = _failure_details("crashed", self.exit_code, diagnostic)
        # A descendant such as the renderer, refused memory, then dies with an
        # unrelated code, like a stack overflow.
        kind = "memory_limit" if self.memory_cap_hit else failure["kind"]
        return {
            "kind": self.reason or kind,
            "message": self.reason or failure["summary"],
            "diagnostic": diagnostic,
            "exitCode": self.exit_code,
            **self.evidence,
        }

    def classified(self, error: dict) -> dict:
        """The error a worker wrote, named ``memory_limit`` when that is why."""
        if self.memory_cap_hit or error.get("kind") in {"memory_limit", "MemoryError"}:
            # Linux reports RLIMIT_AS exhaustion as a bare MemoryError.
            error = {
                **error,
                "kind": "memory_limit",
                "diagnostic": error.get("message", ""),
            }
        return {**error, **self.evidence}


def supervise(
    module: str,
    root: Path,
    *,
    seconds: float,
    memory_mb: int,
    over_storage: Callable[[], bool],
    cancelled: threading.Event,
    environment: dict[str, str] | None = None,
) -> WorkerRun:
    """Run a worker on ``root`` within its limits; it never outlives the call."""
    child_env = os.environ.copy()
    if sys.platform == "linux":
        # Reduce CPU-scaled glibc arena reservations under RLIMIT_AS.
        child_env.setdefault("MALLOC_ARENA_MAX", "2")
    child_env.pop("LINEXCEL_WEB_AI_CONFIG", None)
    child_env.update(environment or {})
    memory = MemoryMonitor(memory_mb)
    command = worker_command(module, root, memory_mb)
    started = time.monotonic()
    job = None
    reason = None
    # A scan walks the whole data directory: seconds once it holds
    # thousands of files. Space it out; the exact check below still runs.
    next_scan = started
    with (root / "stderr.txt").open("wb") as log:
        process = subprocess.Popen(
            command,
            env=child_env,
            stdin=subprocess.DEVNULL,
            stdout=subprocess.DEVNULL,
            stderr=log,
            start_new_session=os.name != "nt",
            creationflags=(subprocess.CREATE_NO_WINDOW | 0x4) if os.name == "nt" else 0,
        )
        try:
            if os.name == "nt":
                from linexcel._windows_job import WorkerJob

                job = WorkerJob(process, memory_mb)
                job.resume(process)
            while process.poll() is None:
                # Stop an expired/cancelled job before sampling its process.
                # Native RSS reads can fail during startup; they must not
                # replace a termination reason that is already established.
                if cancelled.is_set():
                    reason = "cancelled"
                    break
                remaining = seconds - (time.monotonic() - started)
                if remaining <= 0:
                    reason = "timeout"
                    break
                if memory.exceeded(process.pid):
                    reason = "memory_limit"
                    break
                scanned = time.monotonic()
                if scanned >= next_scan:
                    if over_storage():
                        reason = "storage_limit"
                        break
                    took = time.monotonic() - scanned
                    next_scan = scanned + max(1.0, 20 * took)
                if cancelled.wait(min(0.05, remaining)):
                    reason = "cancelled"
                    break
            # The child can exit during sampling or the final wait, so
            # poll() alone cannot establish that completion was on time.
            if reason is None:
                if cancelled.is_set():
                    reason = "cancelled"
                elif time.monotonic() - started >= seconds:
                    reason = "timeout"
        finally:
            if job is not None:
                job.close()
            elif os.name != "nt":
                try:
                    os.killpg(process.pid, signal.SIGKILL)
                except ProcessLookupError:
                    pass
            elif process.poll() is None:
                process.kill()
            process.wait(timeout=5)
    # A fast child can finish between polls: enforce limits before publishing.
    if over_storage():
        reason = "storage_limit"
    return WorkerRun(
        reason,
        process.returncode,
        # Windows reports a job cap hit exactly.
        memory_cap_hit=job is not None and job.memory_limit_hit,
        evidence=memory.evidence(job),
    )
