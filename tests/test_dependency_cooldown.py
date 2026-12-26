"""A dependency waits seven days before it is locked, unless it fixes a flaw.

Three tools update the locks: uv, npm and Dependabot. Each has its own setting,
and one left out would take a release on the day it is published.
"""

import re
import tomllib
from pathlib import Path

import pytest
import yaml

ROOT = Path(__file__).resolve().parent.parent
DAYS = 7
# The placeholder of the example in pyproject.toml is not an advisory.
ADVISORY = r"(?:GHSA(?!-xxxx)(?:-[0-9a-z]{4}){3}|CVE-\d{4}-\d{4,}|PYSEC-\d{4}-\d+)"
EXCEPTION = re.compile(
    rf"""^["']?([\w.-]+)["']?\s*=\s*"\d{{4}}-\d\d-\d\d[^"]*"\s*#.*\b{ADVISORY}\b"""
)


def _unexplained_exceptions(pyproject: str) -> list[str]:
    """Packages let past the window without a time and an advisory on their line.

    `false` would let every later release of the package past as well.
    """
    uv = tomllib.loads(pyproject)["tool"]["uv"]
    table = re.search(
        r"^\[tool\.uv\.exclude-newer-package\]$(.*?)(?=^\[|\Z)", pyproject, re.M | re.S
    )
    lines = table[1].splitlines() if table else []
    explained = {match[1] for line in lines if (match := EXCEPTION.match(line))}
    return sorted(set(uv.get("exclude-newer-package", {})) - explained)


def test_uv_npm_and_dependabot_wait_the_same_days():
    pyproject = (ROOT / "pyproject.toml").read_text(encoding="utf-8")
    assert tomllib.loads(pyproject)["tool"]["uv"]["exclude-newer"] == f"{DAYS} days"

    npmrc = (ROOT / "frontend" / ".npmrc").read_text(encoding="utf-8")
    assert re.findall(r"^min-release-age\s*=\s*(\d+)\s*$", npmrc, re.M) == [str(DAYS)]

    dependabot = (ROOT / ".github" / "dependabot.yml").read_text(encoding="utf-8")
    waits = {
        update["package-ecosystem"]: update.get("cooldown", {}).get("default-days")
        for update in yaml.safe_load(dependabot)["updates"]
    }
    assert waits == {"github-actions": DAYS, "uv": DAYS, "npm": DAYS}


def test_a_release_let_past_the_window_names_the_advisory_it_fixes():
    pyproject = (ROOT / "pyproject.toml").read_text(encoding="utf-8")
    assert _unexplained_exceptions(pyproject) == []


@pytest.mark.parametrize(
    "line, unexplained",
    [
        ('pillow = "2027-01-05T12:00:00Z"  # GHSA-rr9w-vmjp-9cg9', []),
        ('"pillow" = "2027-01-05"  # flaw CVE-2026-137940', []),
        ('pillow = "2027-01-05T12:00:00Z"', ["pillow"]),
        ('pillow = "2027-01-05T12:00:00Z"  # urgent', ["pillow"]),
        ('pillow = "2027-01-05T12:00:00Z"  # GHSA-xxxx-xxxx-xxxx', ["pillow"]),
        ("pillow = false  # GHSA-rr9w-vmjp-9cg9", ["pillow"]),
        ('pillow = "1 day"  # GHSA-rr9w-vmjp-9cg9', ["pillow"]),
    ],
)
def test_an_exception_needs_a_time_and_an_advisory(line, unexplained):
    pyproject = (
        "[tool.other]\npillow = '2027-01-05'  # CVE-2026-137940\n"
        f"[tool.uv.exclude-newer-package]\n{line}\n[tool.ruff]\n"
    )
    assert _unexplained_exceptions(pyproject) == unexplained
