"""Compare the JSON block that ends an answer with the expected one.

The expected values are in ``fixtures/ground_truth.json``, which
``build_fixtures.py`` writes and no task copies into the agent's workspace.
"""

from __future__ import annotations

import json
import re
from pathlib import Path
from typing import Any

TRUTH = Path(__file__).resolve().parent.parent / "fixtures" / "ground_truth.json"


def _cell(value: Any) -> str:
    """One spelling for ``Plan!$C$5``, ``'Plan'!c5`` and ``Plan!C5``."""
    return re.sub(r"[$'\s]", "", str(value)).lower()


def _rows(value: Any) -> str:
    """One spelling for ``5:6``, ``Plan!5:6`` and ``5-6``."""
    return _cell(value).rpartition("!")[2].replace("-", ":")


def _same(given: Any, expected: Any) -> bool:
    if isinstance(expected, dict):
        if not isinstance(given, dict) or len(given) != len(expected):
            return False
        found = {_cell(key): value for key, value in given.items()}
        return all(
            _cell(key) in found and _same(found[_cell(key)], value)
            for key, value in expected.items()
        )
    if isinstance(expected, list) and isinstance(expected[0], str):
        return isinstance(given, list) and sorted(map(_cell, given)) == sorted(
            map(_cell, expected)
        )
    if isinstance(expected, list):
        return (
            isinstance(given, list)
            and len(given) == len(expected)
            and all(map(_same, given, expected))
        )
    if isinstance(expected, str):
        return _rows(given) == _rows(expected)
    if isinstance(given, bool) or not isinstance(given, int | float):
        return False
    return abs(given - expected) <= 1e-6 * max(1.0, abs(expected))


def last_block(output: str) -> dict[str, Any] | None:
    """The last JSON object that starts a line, fenced or not."""
    decoder = json.JSONDecoder()
    for match in reversed(list(re.finditer(r"(?m)^\s*(?:`+(?:json)?\s*)?\{", output))):
        try:
            block, _ = decoder.raw_decode(output, match.end() - 1)
        except json.JSONDecodeError:
            continue
        return block
    return None


def failures(task_id: str, output: str) -> list[str]:
    expected = json.loads(TRUTH.read_text(encoding="utf-8"))[task_id]["answer"]
    block = last_block(output)
    if block is None:
        return ["no JSON block in the answer"]
    return [
        f"{key}: expected {value!r}, got {block.get(key)!r}"
        for key, value in expected.items()
        if not _same(block.get(key), value)
    ]
