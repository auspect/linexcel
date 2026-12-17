#!/usr/bin/env python3
"""Capture the README screenshots from a generated linexcel report.

The images in ``imgs/`` illustrate the report of ``linexcel analyze``, so they go
stale the moment its sources change and nobody notices, leaving a README showing
an interface the package no longer has. This script captures them from a real
report, and records which sources they were captured from so the commit hook can
tell when they no longer match.

Each shot drives the page the way a reader would, opening a node or a sheet:

    uv run python scripts/capture_viewer.py            # recapture imgs/
    uv run python scripts/capture_viewer.py --check    # are they still current?

Capturing needs Playwright (``uv pip install playwright && playwright install
chromium``); ``--check`` needs nothing and is what CI and the commit hook run.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import sys
import tempfile
from dataclasses import dataclass
from datetime import date
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
IMAGES_DIR = ROOT / "imgs"
MANIFEST = IMAGES_DIR / "manifest.json"
DEFAULT_REPORT = ROOT / "validation_screenshots" / "readme" / "validate_out_en.html"

#: Changing any of these changes what the report looks like.
WATCHED_SOURCES = (
    Path("scripts/capture_viewer.py"),
    Path("validation_workbooks.py"),
    Path("src/linexcel/viewer.py"),
    Path("src/linexcel/report_cells.py"),
    Path("src/linexcel/report_table.py"),
    Path("src/linexcel/assets/report.css"),
    Path("src/linexcel/assets/report-graph.css"),
    Path("src/linexcel/assets/report-graph.js"),
    Path("src/linexcel/i18n.py"),
)

VIEWPORT_WIDTH, VIEWPORT_HEIGHT = 1440, 900
#: Retina-density PNGs: the README is read on high-DPI displays and GitHub
#: downscales, so capturing at 1x looks soft.
SCALE = 2


@dataclass(frozen=True)
class Shot:
    """One README image and the state of the report that it shows."""

    name: str
    caption: str
    #: The part of the page brought to the top of the window.
    target: str
    #: The end of the address: a node to open.
    address: str = ""
    #: A sheet to open.
    sheet: str | None = None


SHOTS = (
    Shot(
        name="viewer_graph.png",
        caption="Lineage of the whole workbook, with the list of its nodes",
        target="#explorer",
    ),
    Shot(
        # Summary!C10 (Net Commercial Contribution) combines Gross Profit, Net
        # Revenue, RebateRate and Commission in a pure numeric
        # formula whose cached value agrees identically between LibreOffice and
        # Formualizer, and showing multi-step subexpression evaluation.
        # Values and provenance align cleanly without locale comma ambiguity.
        name="viewer_node_documented.png",
        caption="Selected KPI: source formula, values, provenance and calculation steps",
        target="#explorer",
        address="#node=c%3ASummary%21C10",
    ),
    Shot(
        name="viewer_workbook_overview.png",
        caption="Workbook summary: rendered Summary sheet",
        target=".shot",
        sheet="Summary",
    ),
    Shot(
        name="viewer_sheets_context.png",
        caption="Sales sheet context: metadata, comments and source rendering",
        target="summary",
        sheet="Sales",
    ),
)


def hash_sources() -> dict[str, str]:
    """SHA-256 of every watched source, keyed by POSIX-style repo path."""
    digests = {}
    for relative in WATCHED_SOURCES:
        path = ROOT / relative
        # Git can check out identical sources with CRLF on Windows and LF on
        # Linux. Line-ending conversion must not make screenshots look stale.
        source = path.read_bytes().replace(b"\r\n", b"\n")
        digests[relative.as_posix()] = hashlib.sha256(source).hexdigest()
    return digests


def check() -> int:
    """Exit non-zero when the recorded sources no longer match the tree."""
    if not MANIFEST.exists():
        print(f"❌ {MANIFEST.relative_to(ROOT)} is missing — the README images have")
        print("   never been captured from a known revision of the report.")
        print("   Run: uv run python scripts/capture_viewer.py")
        return 1

    manifest = json.loads(MANIFEST.read_text(encoding="utf-8"))
    recorded = manifest.get("sources", {})
    current = hash_sources()
    stale = [name for name, digest in current.items() if recorded.get(name) != digest]
    missing = [shot.name for shot in SHOTS if not (IMAGES_DIR / shot.name).exists()]
    changed = [
        shot.name
        for shot in SHOTS
        if (IMAGES_DIR / shot.name).exists()
        and manifest.get("image_sha256", {}).get(shot.name)
        != hashlib.sha256((IMAGES_DIR / shot.name).read_bytes()).hexdigest()
    ]

    if not stale and not missing and not changed:
        print("✅ README screenshots match the current report.")
        return 0
    if stale:
        print("❌ The report changed since the README screenshots were captured:")
        for name in stale:
            print(f"     {name}")
    if missing:
        print("❌ Missing screenshots: " + ", ".join(missing))
    if changed:
        print("❌ Unverified or changed screenshots: " + ", ".join(changed))
    print("\n   Regenerate them, then commit imgs/ with your change:")
    print(
        "     uv run --extra screenshots validate_manual.py --workbook both --no-ai --output-dir validation_screenshots/readme-<new-run>"
    )
    print(
        "     uv run --extra screenshots scripts/capture_viewer.py --report validation_screenshots/readme-<new-run>/validate_out_en.html"
    )
    print("\n   (If the change cannot affect the report, re-record the hashes with")
    print("    --accept instead.)")
    return 1


def accept() -> int:
    """Re-record the source hashes without recapturing."""
    if not MANIFEST.exists():
        print("❌ Capture the screenshots before accepting source-only changes.")
        return 1
    payload = json.loads(MANIFEST.read_text(encoding="utf-8"))
    for shot in SHOTS:
        path = IMAGES_DIR / shot.name
        if (
            not path.exists()
            or payload.get("image_sha256", {}).get(shot.name)
            != hashlib.sha256(path.read_bytes()).hexdigest()
        ):
            print(
                "❌ Capture missing, changed or unverified screenshots before accepting."
            )
            return 1
    payload["sources"] = hash_sources()
    payload["accepted_without_recapture"] = date.today().isoformat()
    MANIFEST.write_text(
        json.dumps(payload, indent=2, ensure_ascii=False) + "\n", encoding="utf-8"
    )
    print(f"✅ {MANIFEST.relative_to(ROOT)} updated without recapturing.")
    return 0


def write_manifest(report: Path, content: dict | None = None) -> None:
    report = report.resolve()
    payload = {
        "captured": date.today().isoformat(),
        "sources": hash_sources(),
        "images": {shot.name: shot.caption for shot in SHOTS},
        "image_sha256": {
            shot.name: hashlib.sha256((IMAGES_DIR / shot.name).read_bytes()).hexdigest()
            for shot in SHOTS
        },
        "report": {
            "path": report.relative_to(ROOT).as_posix()
            if report.is_relative_to(ROOT)
            else report.name,
            "sha256": hashlib.sha256(report.read_bytes()).hexdigest(),
        },
        "viewport": {
            "width": VIEWPORT_WIDTH,
            "height": VIEWPORT_HEIGHT,
            "scale": SCALE,
        },
        "content": content or {},
    }
    MANIFEST.write_text(
        json.dumps(payload, indent=2, ensure_ascii=False) + "\n", encoding="utf-8"
    )


def report_content(report: Path) -> dict[str, bool]:
    """Record AI presence from the report without assuming a model run."""
    page, separator, data = report.read_text(encoding="utf-8").partition(
        '<script type="application/json" id="lineage-data">'
    )
    if not separator:
        raise ValueError("Not a report of linexcel analyze")
    nodes = json.JSONDecoder().raw_decode(data)[0]["nodes"]
    prose = '<div class="ai">'
    _before, _, images = page.partition('<section id="sheets">')
    return {
        "aiNodeDocumentation": any(prose in node["record"] for node in nodes),
        "aiWorkbookOverview": '<section id="overview">' in page,
        "aiImageDescriptions": prose in images,
    }


def capture(report: Path) -> int:
    try:
        from playwright.sync_api import sync_playwright
    except ImportError:
        print("❌ Playwright is not installed. Install it with:")
        print("     uv pip install playwright && uv run playwright install chromium")
        return 1

    if not report.exists():
        print(f"❌ No report at {report}. Generate one first:")
        print(
            "     uv run --extra screenshots validate_manual.py --workbook both --no-ai --output-dir validation_screenshots/readme"
        )
        print(
            "   Optional AI content is captured only when the supplied report contains it."
        )
        return 1

    IMAGES_DIR.mkdir(exist_ok=True)
    content = report_content(report)
    print(f"📸 Capturing {report.name} → {IMAGES_DIR.relative_to(ROOT)}/")

    with (
        tempfile.TemporaryDirectory(
            prefix=".viewer-capture-", dir=IMAGES_DIR
        ) as temporary,
        sync_playwright() as playwright,
    ):
        browser = playwright.chromium.launch(
            channel=os.environ.get("LINEXCEL_BROWSER_CHANNEL") or None
        )
        # Written inline rather than hoisted to a constant: `viewport` wants
        # Playwright's ViewportSize TypedDict, which a module-level dict widens
        # away from.
        page = browser.new_page(
            viewport={"width": VIEWPORT_WIDTH, "height": VIEWPORT_HEIGHT},
            device_scale_factor=SCALE,
        )
        page.goto(report.resolve().as_uri())
        page.wait_for_selector("#graph .flow-card", timeout=30_000)
        for shot in SHOTS:
            target = Path(temporary) / shot.name
            if not apply_shot(page, shot):
                print(f"   ❌ {shot.name} — the required node or sheet is unavailable")
                browser.close()
                return 1
            page.screenshot(path=str(target))
            print(f"   ✅ {shot.name} — {shot.caption}")

        browser.close()
        for shot in SHOTS:
            # TemporaryDirectory has a private Windows ACL. Moving its files
            # preserves that ACL and can make committed images unreadable to
            # other users/tools. Write bytes into imgs/ so its ACL is inherited.
            (IMAGES_DIR / shot.name).write_bytes(
                (Path(temporary) / shot.name).read_bytes()
            )

    write_manifest(report, content)
    print(f"   ✅ {MANIFEST.relative_to(ROOT).as_posix()}")
    return 0


def apply_shot(page, shot: Shot) -> bool:
    """Drive the report into the state ``shot`` documents.

    Returns ``False`` when the node or the sheet it needs is not there.
    """
    hash_ = shot.address or "#explorer"
    page.evaluate("address => { location.hash = address; }", hash_)
    place = page.locator("main")
    if shot.address:
        page.wait_for_selector(".flow-card.focus", timeout=5_000)
    if shot.sheet:
        name = page.locator("summary", has_text=re.compile(rf"^{shot.sheet}\b"))
        place = page.locator("details.sheet", has=name)
        if place.count() != 1:
            return False
        place.evaluate("sheet => { sheet.open = true; }")
    found = place.locator(shot.target).first
    if not found.count():
        return False
    found.evaluate("part => part.scrollIntoView({block: 'start'})")
    page.wait_for_function(
        "() => [...document.images]"
        ".every(image => !image.checkVisibility() || image.complete)"
    )
    page.evaluate("() => document.activeElement?.blur()")
    page.wait_for_timeout(400)  # The graph is fitted in a later frame.
    return True


def main() -> int:
    # This runs from a commit hook and from CI, where stdout is a pipe and
    # defaults to cp1252 on Windows, which cannot encode the symbols below.
    reconfigure = getattr(sys.stdout, "reconfigure", None)
    if reconfigure is not None:
        reconfigure(encoding="utf-8", errors="replace")

    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--report",
        type=Path,
        default=DEFAULT_REPORT,
        help=f"report to capture (default: {DEFAULT_REPORT.relative_to(ROOT)})",
    )
    parser.add_argument(
        "--check",
        action="store_true",
        help="verify the images match the current report, capture nothing",
    )
    parser.add_argument(
        "--accept",
        action="store_true",
        help="re-record the source hashes without recapturing",
    )
    args = parser.parse_args()

    if args.check:
        return check()
    if args.accept:
        return accept()
    return capture(args.report)


if __name__ == "__main__":
    sys.exit(main())
