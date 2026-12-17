"""The limits of an analysis, how a worker failed, and what a graph covers."""

from __future__ import annotations

import math
import os
import platform
import re
import signal
import sys
from dataclasses import dataclass
from importlib.metadata import version
from typing import TYPE_CHECKING, Any

from linexcel._deprecated import warn

#: More than a question is allowed: a report reads and calculates the whole
#: workbook, and nobody waits for it to ask the next one.
DEFAULT_ANALYSIS_SECONDS = 120


@dataclass(frozen=True)
class ExecutionPolicy:
    """Limits of an analysis: 120 seconds, and the memory of ``linexcel index``.

    ``isolated=False`` works in this process, for a caller that isolates it
    itself: no limit applies then.

    ``memory_retries`` is deprecated and goes in linexcel 2.0: use ``memory_mb``.
    Until then, when the calculations need more memory than allowed, it is how
    many times a smaller graph is tried, with saved values only.
    """

    seconds: float | None = None
    memory_mb: int | None = None
    isolated: bool = True
    memory_retries: int | None = None

    def __post_init__(self):
        for name, kinds in (("seconds", (int, float)), ("memory_mb", int)):
            value = getattr(self, name)
            if value is None:
                continue
            if isinstance(value, bool) or not isinstance(value, kinds):
                raise TypeError(f"{name} must be a positive number")
            if not math.isfinite(value) or value <= 0:
                raise ValueError(f"{name} must be a positive number")
        if not isinstance(self.isolated, bool):
            raise TypeError("isolated must be boolean")
        retries = self.memory_retries
        if retries is not None:
            if isinstance(retries, bool) or not isinstance(retries, int):
                raise TypeError("memory_retries must be an integer between 0 and 2")
            if not 0 <= retries <= 2:
                raise ValueError("memory_retries must be between 0 and 2")
            warn("memory_retries", "allow more with ExecutionPolicy(memory_mb=...)")


def runtime_versions() -> dict[str, str]:
    return {
        "python": platform.python_version(),
        "platform": sys.platform,
        "linexcel": version("linexcel"),
        "formualizer": version("formualizer"),
    }


def _failure_details(status: str, code: int | None, stderr: str) -> dict:
    """Interpret evidence, without guessing OOM from SIGKILL or every abort."""
    details: dict[str, Any] = {"kind": status, "summary": ""}
    unsigned = code & 0xFFFFFFFF if code is not None else None
    if os.name == "nt" and unsigned is not None:
        details["exitCodeHex"] = f"0x{unsigned:08X}"
    if status == "memory_limit":
        details["summary"] = "Memory allocation failed under the worker memory limit."
    if status != "crashed":
        return details
    windows = {
        0xC0000017: ("memory_limit", "Windows reported insufficient memory."),
        0xC000012D: ("memory_limit", "Windows reported the commitment limit exceeded."),
        0xC00000FD: ("stack_overflow", "Native stack overflow."),
        0xC0000005: ("access_violation", "Native access violation."),
        0xC0000409: (
            "native_abort",
            "Windows fast-fail; the root cause is not established.",
        ),
    }
    if os.name == "nt" and unsigned in windows:
        details["kind"], details["summary"] = windows[unsigned]
    elif os.name != "nt" and code is not None and code < 0:
        try:
            details["signal"] = signal.Signals(-code).name
        except ValueError:
            details["signal"] = str(-code)
        details["kind"] = "native_signal"
        details["summary"] = f"Worker terminated by {details['signal']}."
    # Rust's allocation handler aborts instead of raising Python MemoryError.
    # An abort/fast-fail code alone does not establish memory exhaustion.
    if re.search(r"(?m)^memory allocation of \d+ bytes failed\s*$", stderr):
        details.update(
            kind="memory_limit",
            summary="Native memory allocation failed under the worker memory limit.",
        )
    elif "has overflowed its stack" in stderr:
        details.update(kind="stack_overflow", summary="Native stack overflow.")
    elif "pyo3_runtime.PanicException:" in stderr or re.search(
        r"(?m)^thread .* panicked at ", stderr
    ):
        details.update(
            kind="native_panic",
            summary="Rust engine panic; inspect the diagnostic log.",
        )
    if not details["summary"]:
        details["kind"] = "unknown_exit"
        details["summary"] = (
            "Worker exited without a result; the cause is not established."
        )
    return details


def add_coverage(graph: dict[str, Any]) -> None:
    """Count graph nodes, never extrapolate representative cells to a workbook."""
    categories: dict[str, Any] = {
        key: {"count": 0, "nodeIds": []}
        for key in ("engine", "cache", "unavailable", "other", "divergent")
    }
    for node in graph.get("nodes", []):
        source = node.get("valueSource")
        formula_node = node.get("kind") in {"cell", "group"}
        key = "other"
        if formula_node and node.get("value") is None:
            key = "unavailable"
        elif formula_node and source == "engine":
            key = "engine"
        elif (
            source in {"file", "volatile", "external-cache"}
            and node.get("value") is not None
            and (formula_node or source != "file")
        ):
            key = "cache"
        categories[key]["nodeIds"].append(node["id"])
        if (
            node.get("cachedAgreement") == "differ"
            or node.get("groupCachedAgreement") == "differ"
        ):
            categories["divergent"]["nodeIds"].append(node["id"])
    for value in categories.values():
        value["count"] = len(value["nodeIds"])
    meta = graph.setdefault("meta", {})
    meta["coverage"] = {
        "scope": "graph_nodes",
        "totalNodes": len(graph.get("nodes", [])),
        "categories": categories,
        "omissions": {
            "status": "reported"
            if meta.get("analysisCoverage", {}).get("omissions")
            else "not_certified",
            "items": meta.get("analysisCoverage", {}).get("omissions", []),
            "warnings": meta.get("warnings", []),
        },
    }


if not TYPE_CHECKING:  # A type checker still refuses the names that are gone.

    def __getattr__(name):
        from linexcel._removed import find

        return find(__name__, name)
