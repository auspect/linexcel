"""Command-line interface: ``linexcel analyze workbook.xlsx``.

Deterministic by default. AI documentation is opt-in via ``--ai-docs``, which
needs the optional ``openai`` client (``linexcel[ai]``) and an
OpenAI-compatible endpoint.
"""

from __future__ import annotations

import argparse
import json
import os
import shlex
import sys
from pathlib import Path

from linexcel import __version__, agent_cli
from linexcel.contract import Exit, QueryError, Request
from linexcel.execution import DEFAULT_ANALYSIS_SECONDS
from linexcel.i18n import LANGUAGES
from linexcel.report_graph import DEFAULT_NODES, MAX_NODES
from linexcel.web_limits import DEFAULT_WORKERS, MAX_TASK_SECONDS

STORAGE_HELP = (
    "Disk quota in MiB for workspaces, pending uploads and task outputs "
    "(default: what the data directory holds plus its disk's free space, "
    "minus a reserve of a tenth of the disk, at most 10 GiB)."
)


def _serve_port(value: str) -> int:
    try:
        port = int(value)
    except ValueError:
        raise argparse.ArgumentTypeError("must be an integer from 0 to 65535") from None
    if not 0 <= port <= 65535:
        raise argparse.ArgumentTypeError(
            "must be from 0 to 65535 (0 selects a free port)"
        )
    return port


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="linexcel",
        description="Data lineage analysis for Excel workbooks.",
    )
    parser.add_argument(
        "--version", action="version", version=f"linexcel {__version__}"
    )
    sub = parser.add_subparsers(dest="command", required=True)
    agent_cli.add_commands(sub)
    sub.add_parser("mcp", help="Serve workbook questions over MCP on stdio.")

    library = sub.add_parser(
        "library", help="Search the deterministic workbook library."
    )
    library.add_argument("--data-dir", type=Path, default=Path.home() / ".linexcel")
    library.add_argument("--owner", help="Owner hash for an embedded workspace.")
    library.add_argument("--entries-per-workbook", type=int, default=100_000)
    library.add_argument("--catalog-mb", type=int, default=256)
    library.add_argument("--build-seconds", type=int, default=120)
    library.add_argument("--connections", type=int, default=4)
    library.add_argument("--hits", type=int, default=500)
    library.add_argument("--response-kb", type=int, default=1024)
    actions = library.add_subparsers(dest="library_action", required=True)
    actions.add_parser("status", help="Reconcile revisions and show coverage.")
    actions.add_parser("rebuild", help="Publish a new catalog generation.")
    search = actions.add_parser("search", help="Find candidate cells and objects.")
    search.add_argument("query")
    search.add_argument("--kinds", default="")
    search.add_argument("--project")
    search.add_argument("--revision")
    search.add_argument("--generation")
    search.add_argument("--offset", type=int, default=0)
    search.add_argument("--limit", type=int, default=50)
    occurrences = actions.add_parser(
        "occurrences", help="Page a text group's source cells."
    )
    occurrences.add_argument("group", type=int)
    occurrences.add_argument("--generation", required=True)
    occurrences.add_argument("--after", type=int, default=0)
    occurrences.add_argument("--limit", type=int, default=50)
    lineage = actions.add_parser("lineage", help="Read a cell handle's neighborhood.")
    lineage.add_argument("handle")
    lineage.add_argument("--depth", type=int, default=1)
    lineage.add_argument("--limit", type=int, default=200)
    lineage.add_argument("--direction", choices=("upstream", "downstream"))
    lineage.add_argument("--edges", type=int)
    lineage.add_argument("--workbooks", type=int)
    lineage.add_argument("--milliseconds", type=int)
    links = actions.add_parser(
        "links", help="List external references and resolution status."
    )
    links.add_argument(
        "--status", choices=("resolved_by_name", "pinned", "ambiguous", "unresolved")
    )
    links.add_argument("--project")
    links.add_argument("--offset", type=int, default=0)
    links.add_argument("--limit", type=int, default=50)
    pin = actions.add_parser("pin", help="Pin an external link to an owner revision.")
    pin.add_argument("link_id")
    pin.add_argument("target_project")
    pin.add_argument("target_sha256")
    unpin = actions.add_parser("unpin", help="Remove an external revision pin.")
    unpin.add_argument("link_id")

    session = sub.add_parser(
        "session-link", help="Open the running local workspace in another browser."
    )
    session.add_argument("--data-dir", type=Path, default=Path.home() / ".linexcel")

    doctor = sub.add_parser(
        "doctor", help="Check local features without generating AI."
    )
    doctor.add_argument("--data-dir", type=Path, default=Path.home() / ".linexcel")
    doctor.add_argument(
        "--max-storage-mb",
        type=int,
        default=None,
        help=STORAGE_HELP,
    )
    doctor.add_argument("--ai", action="store_true")
    doctor.add_argument("--ai-base-url", default="http://localhost:11434/v1")
    doctor.add_argument("--ai-model", default="qwen3.8")
    doctor.add_argument("--ai-vision-model", default=None)

    macros = sub.add_parser(
        "macros",
        help="Read VBA source from a workbook or .xlam/.xla add-in; never execute it.",
    )
    macros.add_argument("workbook", type=Path)
    macros.add_argument(
        "-o", "--output", type=Path, help="JSON report (default: stdout)."
    )

    serve = sub.add_parser("serve", help="Start the local lazy web application.")
    serve.add_argument(
        "--port",
        type=_serve_port,
        default=8765,
        help="Loopback port (default: 8765); 0 selects a free port.",
    )
    serve.add_argument(
        "--open",
        dest="open_browser",
        action="store_true",
        help="Open the local application in your default browser.",
    )
    serve.add_argument("--mount-path", default="")
    serve.add_argument("--data-dir", type=Path, default=Path.home() / ".linexcel")
    serve.add_argument("--workers", type=int, default=DEFAULT_WORKERS)
    serve.add_argument(
        "--memory-mb",
        type=int,
        default=None,
        help="Memory budget in MiB shared by all running operations "
        "(default: half of this machine's memory, at least 2048).",
    )
    serve.add_argument(
        "--retention-days",
        type=int,
        default=None,
        help="Delete projects older than N days on startup; "
        "default: keep until deleted.",
    )
    serve.add_argument(
        "--max-upload-mb",
        type=int,
        default=256,
        help="Maximum combined workbook and reference size in MiB (default: 256).",
    )
    serve.add_argument(
        "--max-storage-mb",
        type=int,
        default=None,
        help=STORAGE_HELP,
    )
    serve.add_argument(
        "--import-seconds",
        type=int,
        default=MAX_TASK_SECONDS,
        help="Default time budget of an import, a graph construction, sheet "
        f"captures or a report, in seconds, from 1 to {MAX_TASK_SECONDS} "
        f"(default: {MAX_TASK_SECONDS}). Users can still choose another one in "
        "the settings of the page.",
    )
    serve.add_argument(
        "--no-local-import",
        action="store_true",
        help="Disable importing workbook paths from the loopback web interface.",
    )
    serve.add_argument(
        "--ai", action="store_true", help="Enable explicit AI documentation actions."
    )
    serve.add_argument("--ai-base-url", default="http://localhost:11434/v1")
    serve.add_argument("--ai-model", default="qwen3.8")
    serve.add_argument("--ai-vision-model", default=None)
    serve.add_argument("--ai-token-budget", type=int, default=16000)
    serve.add_argument(
        "--ai-question-token-budget",
        type=int,
        default=64000,
        help=(
            "Cumulative tokens for one library question. Each tool step resends "
            "the history, so this is separate from --ai-token-budget, which "
            "bounds documentation tasks (default: 64000)."
        ),
    )
    serve.add_argument("--ai-max-tokens", type=int, default=12000)
    serve.add_argument("--ai-stream", action="store_true")
    serve.add_argument("--ai-reasoning-split", action="store_true")
    serve.add_argument("--ai-thinking", choices=("disabled", "adaptive"), default=None)
    serve.add_argument(
        "--ai-chat-template-thinking",
        choices=("enabled", "disabled"),
        default=None,
        help="Explicit llama.cpp chat_template_kwargs.enable_thinking setting.",
    )

    serve.add_argument(
        "--ai-reasoning-effort",
        choices=("none", "minimal", "low", "medium", "high"),
        default=None,
        help="Explicit OpenAI-compatible reasoning_effort (requires provider support).",
    )

    analyze = sub.add_parser(
        "analyze",
        help="Analyze a workbook and write a standalone HTML report.",
        description=(
            "Analyze a workbook and write a standalone HTML report: the cells "
            "whose result differs from the saved one, then the lineage. "
            "Deterministic only unless --ai-docs is passed."
        ),
    )
    analyze.add_argument(
        "workbook",
        type=Path,
        help="Path to .xlsx/.xlsm/.xlam, or .xla (static VBA only).",
    )
    analyze.add_argument(
        "-o",
        "--output",
        type=Path,
        help="HTML output (default: <workbook>_lineage.html). '-' writes to stdout.",
    )
    analyze.add_argument(
        "--json",
        type=Path,
        dest="json_path",
        help="Also write the graph as JSON. '-' writes to stdout.",
    )
    analyze.add_argument(
        "--diagnostics",
        type=Path,
        metavar="FILE",
        help="Write execution diagnostics without the graph. Native stderr may "
        "contain private paths or formula text; review before sharing.",
    )
    analyze.add_argument(
        "--no-html",
        action="store_true",
        help="Skip the HTML report (use with --json).",
    )
    analyze.add_argument(
        "--language",
        default="en",
        choices=LANGUAGES,
        help="Report and AI prompt language (default: en).",
    )
    analyze.add_argument(
        "--refs-dir",
        type=Path,
        help=(
            "Folder holding the workbooks this one links to, and the add-ins "
            "whose VBA it calls. Without it, a cell reading another file is "
            "named but not resolved."
        ),
    )
    analyze.add_argument(
        "--screenshots",
        type=Path,
        metavar="DIR",
        help=(
            "Render each sheet to a PNG in DIR (needs LibreOffice) and show "
            "them in the report."
        ),
    )
    analyze.add_argument(
        "--nodes",
        type=int,
        default=DEFAULT_NODES,
        help="Most formulas, each with its copies, that get a node of their own "
        f"(default {DEFAULT_NODES}, at most {MAX_NODES}). The others are counted "
        "in one node of their sheet, and a warning says so.",
    )
    analyze.add_argument(
        "--time-budget",
        type=float,
        metavar="SECONDS",
        help=(
            "Ceiling on the step-by-step decomposition (default 300), within "
            "--seconds. Past it cells keep their values and lose only their "
            "breakdown, and the report says so; 0 skips the decomposition."
        ),
    )
    analyze.add_argument(
        "--seconds",
        "--analysis-seconds",
        type=float,
        default=DEFAULT_ANALYSIS_SECONDS,
        help="Time allowed to the analysis, most of it to build the index of the "
        f"workbook (default {DEFAULT_ANALYSIS_SECONDS}, at most {MAX_TASK_SECONDS}); "
        "excludes AI, screenshots and export.",
    )
    analyze.add_argument(
        "--memory-mb",
        type=int,
        help="Memory allowed to its isolated process, in MiB (default: a quarter "
        "of this machine's, at least 1024).",
    )
    analyze.add_argument(
        "--memory-retries",
        type=int,
        choices=(0, 1, 2),
        help="Deprecated, without effect, removed in linexcel 2.0: use --memory-mb.",
    )
    analyze.add_argument(
        "--storage-mb",
        type=int,
        help="Most the data directory may hold, in MiB (default: what it holds "
        "and the free space of its disk, less a reserve).",
    )
    analyze.add_argument(
        "--data-dir",
        help="Where the index is kept, for this command and the questions that "
        "follow (default ~/.linexcel).",
    )
    analyze.add_argument(
        "--target",
        action="append",
        metavar="SHEET!A1",
        help=(
            "Limit the graph to the cells feeding this one (repeatable; "
            "several comma-separated cells accepted in one flag)."
        ),
    )
    analyze.add_argument(
        "--rich",
        action="store_true",
        help=(
            "Print the end-of-run summary as a table (needs the 'progress' "
            "extra; plain text when rich is not installed). Affects stderr "
            "only — the HTML/JSON report is identical either way."
        ),
    )
    analyze.add_argument(
        "--dry-run",
        action="store_true",
        help=(
            "Say what the file declares — sheets, size, linked workbooks — "
            "and stop without analysing it. linexcel inspect says more."
        ),
    )
    analyze.add_argument(
        "-v", "--verbose", action="store_true", help="Progress on stderr."
    )

    mode = analyze.add_mutually_exclusive_group()
    mode.add_argument(
        "--deterministic-only",
        action="store_true",
        help="Lineage only, no AI calls (default).",
    )
    mode.add_argument(
        "--ai-docs",
        action="store_true",
        help=(
            "Also generate AI documentation. Requires the 'ai' extra: "
            "uvx --from 'linexcel[ai]' linexcel analyze --ai-docs ..."
        ),
    )

    ai = analyze.add_argument_group(
        "AI options (with --ai-docs or --vision-docs)",
        "Endpoint defaults come from LINEXCEL_AI_BASE_URL / LINEXCEL_AI_MODEL / "
        "LINEXCEL_AI_API_KEY. No provider is chosen implicitly.",
    )
    ai.add_argument("--base-url", help="OpenAI-compatible endpoint URL.")
    ai.add_argument("--model", help="Model name served by that endpoint.")
    ai.add_argument("--api-key", help="API key (prefer the env var).")
    ai.add_argument(
        "--max-workers", type=int, default=4, help="Concurrent requests (default: 4)."
    )
    ai.add_argument("--max-tokens", type=int, help="Cap output tokens per node.")
    ai.add_argument(
        "--token-budget",
        type=int,
        help="Cap total tokens (in + out) for the whole run.",
    )
    ai.add_argument(
        "--no-workbook-doc",
        action="store_true",
        help="Skip the workbook-level overview, document nodes only.",
    )
    ai.add_argument(
        "--vision-docs",
        action="store_true",
        help=(
            "Describe each sheet screenshot with a multimodal model. Needs "
            "--screenshots; independent of --ai-docs."
        ),
    )
    ai.add_argument(
        "--vision-model",
        help="Model that looks at the screenshots (default: --model).",
    )
    return parser


def _report_dry_run(workbook: Path, facts: dict) -> None:
    """Print what the file claims.

    Written to stdout: unlike the progress and the statistics, this *is* the
    output of the command, and someone will pipe it.
    """
    print(f"{workbook.name}  {workbook.stat().st_size / 1_048_576:.1f} MB")
    sizes = [sheet["declared"] or {"cells": 0} for sheet in facts["sheets"]]
    cells = sum(size["cells"] for size in sizes)
    print(f"{len(sizes)} sheet(s), {cells:,} cells declared")
    for sheet in facts["sheets"]:
        state = "" if sheet["state"] == "visible" else f" [{sheet['state']}]"
        size = sheet["declared"]
        said = f"{size['range']}, {size['cells']:,} cells" if size else "no size"
        print(f"  {sheet['name']}{state}: {said}")
    if facts["externalWorkbooks"]:
        names = ", ".join(facts["externalWorkbooks"])
        print(f"reads {len(facts['externalWorkbooks'])} other workbook(s): {names}")
        print("  pass --refs-dir DIR to resolve them against a folder")
    print(
        "Analysis duration is unknown; it stops by itself after "
        f"{DEFAULT_ANALYSIS_SECONDS} seconds unless --seconds says otherwise."
    )


def _rich_console():
    """A rich console on stderr, or ``None`` if rich is not installed."""
    try:
        from rich.console import Console
    except ImportError:
        return None
    return Console(stderr=True)


def _print_summary(result, *, fancy: bool) -> None:
    """The end-of-run tally: one plain line by default, a table when asked.

    ``fancy`` is opt-in (``--rich``) and degrades to the plain line when rich
    is not installed. Either way it writes to stderr only, so the HTML/JSON
    report is byte-identical with or without it.
    """
    line = (
        f"Nodes: {len(result.nodes)}  Edges: {len(result.edges)}  "
        f"Sheets: {len(result.sheets)}"
    )
    if not fancy:
        print(line, file=sys.stderr)
        return
    console = _rich_console()
    if console is None:
        print(
            "hint: --rich needs the 'progress' extra "
            "(pip install 'linexcel[progress]'); the plain summary follows.",
            file=sys.stderr,
        )
        print(line, file=sys.stderr)
        return
    from collections import Counter

    from rich.table import Table

    kinds = Counter(str(n.get("kind", "unknown")) for n in result.nodes)
    table = Table(title="linexcel summary")
    table.add_column("Node kind")
    table.add_column("Count", justify="right")
    for kind, count in sorted(kinds.items()):
        table.add_row(kind, f"{count:,}")
    table.add_section()
    table.add_row("total", f"{len(result.nodes):,}")
    console.print(table)
    console.print(
        f"Edges: {len(result.edges):,}  Sheets: {len(result.sheets):,}",
        highlight=False,
    )


def _report_recommendations(
    result,
    *,
    screenshots_asked: bool,
    screenshots_failed: bool,
    refs_dir: Path | None,
) -> None:
    """What a rerun could do better, one line each, printed last.

    Same register as the dry-run notes: plain advice about flags, on stderr,
    after the warnings that carry the detail.
    """
    hints: list[str] = []
    if screenshots_failed:
        hints.append(
            "the report has no sheet screenshots — fix the renderer named "
            "above and rerun with --screenshots DIR to include them"
        )
    elif not screenshots_asked and len(result.sheets) > 1:
        hints.append(
            f"{len(result.sheets)} sheets would render as pictures — rerun "
            "with --screenshots DIR to see them in the report "
            "(needs LibreOffice)"
        )
    stats = result.graph.get("meta", {}).get("stats", {})
    unread = stats.get("externalWorkbooks", 0) - stats.get("externalWorkbooksRead", 0)
    if (
        unread > 0
        and refs_dir is None
        and not any("--refs-dir" in w for w in result.warnings)
    ):
        hints.append(
            "pass --refs-dir DIR pointing at the other workbook(s) to read "
            "them instead of trusting the cache Excel left behind"
        )
    for hint in hints:
        print(f"hint: {hint}", file=sys.stderr)


#: The worker that builds the graph has its own cap and names it when it stops;
#: this is the process that writes the reports.
PARENT_OUT_OF_MEMORY = (
    "linexcel: memory_limit: the linexcel process ran out of memory after the "
    "analysis, while reading its graph back or writing the reports. Its limit is "
    "the memory free on this machine: --memory-mb caps only the analysis, and no "
    "linexcel option raises this one. Free memory, or ask for less: --no-html "
    "skips the HTML report, --nodes N draws fewer formulas and --target SHEET!A1 "
    "keeps only the cells that feed one cell. Only the reports listed above are "
    "complete."
)


def _retry(argv: list[str], error: QueryError) -> list[str] | None:
    """The command that failed with the limits of the one to run next."""
    if error.retry is None:
        return None
    if error.retry.op != "analyze":
        return list(error.retry.argv())
    words, raised = ["linexcel", *argv], []
    for name, spellings in (
        ("seconds", ("--seconds", "--analysis-seconds")),
        ("memory_mb", ("--memory-mb",)),
        ("storage_mb", ("--storage-mb",)),
        (None, ("--memory-retries",)),
    ):
        # Any unambiguous beginning of an option stands for it.
        kept, skip = [], False
        for word in words:
            option = word.partition("=")[0]
            if skip:
                skip = False
            elif len(option) > 4 and any(s.startswith(option) for s in spellings):
                skip = "=" not in word
            else:
                kept.append(word)
        words = kept
        value = name and getattr(error.retry, name)
        if value is not None:
            raised += [spellings[0], f"{value:g}"]
    return [*words, *raised]


def _fail(argv: list[str], error: QueryError) -> None:
    print(f"linexcel: {error}", file=sys.stderr)
    if retry := _retry(argv, error):
        print(f"retry: {shlex.join(retry)}", file=sys.stderr)


def _run_analyze(args: argparse.Namespace, argv: list[str]) -> int:
    from linexcel.analyzer import ReportOptions, analyze_file, parse_targets
    from linexcel.result import LineageResult

    if args.memory_retries is not None:
        print(
            "warning: --memory-retries is deprecated and will be removed in linexcel "
            "2.0: it no longer does anything, allow more with --memory-mb.",
            file=sys.stderr,
        )
    if args.dry_run:
        if args.workbook.suffix.lower() in {".xla", ".xlam"}:
            from linexcel.macros import valid_excel_header

            with args.workbook.open("rb") as source:
                if not valid_excel_header(source.read(8), args.workbook.name):
                    raise ValueError("Expected an OOXML .xlam or OLE .xla add-in")
            print("Add-in report: static VBA only; worksheet analysis is unavailable.")
            return 0
        from linexcel.structure import declared_workbook

        _report_dry_run(args.workbook, declared_workbook(args.workbook))
        return 0

    if args.vision_docs and args.screenshots is None:
        raise ValueError(
            "--vision-docs describes the sheet screenshots, so it needs "
            "--screenshots DIR to render them first."
        )
    if args.vision_docs and args.deterministic_only:
        raise ValueError(
            "--vision-docs sends the screenshots to a model, which "
            "--deterministic-only rules out."
        )
    if not 0 <= args.nodes <= MAX_NODES:
        raise ValueError(
            f"--nodes {args.nodes} is out of bounds: from 0 to {MAX_NODES}."
        )

    request = Request(
        "analyze",
        str(args.workbook),
        refs_dir=args.refs_dir and str(args.refs_dir),
        data_dir=args.data_dir,
        seconds=args.seconds,
        memory_mb=args.memory_mb,
        storage_mb=args.storage_mb,
    )
    graph, error = analyze_file(
        request,
        ReportOptions(
            parse_targets(args.target or ()),
            args.nodes,
            step_seconds=args.time_budget,
        ),
        verbose=args.verbose,
    )
    execution = graph["meta"]["execution"]
    if error is not None:
        # The whole command again, not only what the analysis knows of it.
        execution["error"]["retry"] = _retry(argv, error)
        _fail(argv, error)
    result = LineageResult(
        graph,
        source_data=args.workbook.read_bytes() if graph["nodes"] else None,
        filename=args.workbook.name,
    )
    if args.diagnostics:
        args.diagnostics.write_text(
            json.dumps(execution, ensure_ascii=False, indent=2), encoding="utf-8"
        )
        print(f"Diagnostics: {args.diagnostics}", file=sys.stderr)
    if execution["status"] == "cancelled":
        return int(Exit.CANCELLED)
    if error is not None and not graph["nodes"]:
        print("No report was written: it would be empty.", file=sys.stderr)
        return int(error.exit)
    if error is not None:
        args.ai_docs = False
        args.vision_docs = False
        args.screenshots = None
        print(
            "Incomplete analysis: exporting what is known; "
            "AI and rendering were not started.",
            file=sys.stderr,
        )

    screenshots = None
    screenshot_error: str | None = None
    if args.screenshots is not None:
        from linexcel.insights import WorkbookRenderError

        try:
            screenshots = result.save_screenshots(args.screenshots)
        except WorkbookRenderError as exc:
            # The analysis itself is done and worth keeping: the report is
            # written without screenshots, and the message says why and how
            # to enable the renderer.
            screenshot_error = str(exc)
            print(f"warning: {exc}", file=sys.stderr)
        else:
            print(f"Shots: {args.screenshots}", file=sys.stderr)

    screenshot_docs: dict[str, str] | None = None
    if args.vision_docs and screenshots:
        screenshot_docs = result.describe_screenshots(
            screenshots,
            api_key=args.api_key,
            model=args.vision_model or args.model,
            base_url=args.base_url,
            language=args.language,
            max_tokens=args.max_tokens,
            token_budget=args.token_budget,
        )

    docs: dict[str, str] | None = None
    workbook_doc: str | None = None
    if args.ai_docs:
        docs = result.document(
            api_key=args.api_key,
            model=args.model,
            base_url=args.base_url,
            language=args.language,
            max_workers=args.max_workers,
            max_tokens=args.max_tokens,
            token_budget=args.token_budget,
        )
        if not args.no_workbook_doc:
            workbook_doc = result.document_workbook(
                api_key=args.api_key,
                model=args.model,
                base_url=args.base_url,
                language=args.language,
                max_tokens=args.max_tokens,
                token_budget=args.token_budget,
            )

    if args.json_path:
        if str(args.json_path) == "-":
            result.write_json(sys.stdout, indent=2)
            sys.stdout.write("\n")
        else:
            result.save_json(args.json_path, indent=2)
            print(f"JSON:  {args.json_path}", file=sys.stderr)

    if not args.no_html:
        if args.output is not None and str(args.output) == "-":
            sys.stdout.write(
                result.to_html(
                    docs=docs,
                    workbook_doc=workbook_doc,
                    screenshots=screenshots,
                    screenshot_docs=screenshot_docs,
                    language=args.language,
                )
            )
        else:
            out = args.output or args.workbook.with_name(
                f"{args.workbook.stem}_lineage.html"
            )
            result.save_html(
                out,
                docs=docs,
                workbook_doc=workbook_doc,
                screenshots=screenshots,
                screenshot_docs=screenshot_docs,
                language=args.language,
            )
            print(f"HTML:  {out}", file=sys.stderr)

    _print_summary(result, fancy=args.rich)
    if args.ai_docs or args.vision_docs:
        print(f"AI:    {result.token_usage}", file=sys.stderr)
    for warning in result.warnings:
        if error is None or warning != str(error):
            print(f"warning: {warning}", file=sys.stderr)
    _report_recommendations(
        result,
        screenshots_asked=args.screenshots is not None,
        screenshots_failed=screenshot_error is not None,
        refs_dir=args.refs_dir,
    )
    return int(Exit.OK if error is None else error.exit)


def main(argv: list[str] | None = None) -> int:
    argv = sys.argv[1:] if argv is None else argv
    if argv and argv[0] in agent_cli.OPERATIONS:
        return agent_cli.main(argv)
    args = _build_parser().parse_args(argv)
    try:
        if args.command == "mcp":
            import asyncio

            from linexcel.mcp_server import serve

            asyncio.run(serve())
            return 0
        if args.command == "library":
            from linexcel.library_cli import run

            return run(args)
        if args.command == "doctor":
            from linexcel.web import WebConfig
            from linexcel.web_health import directory_health
            from linexcel.web_limits import launcher_limits

            limits = launcher_limits(args.data_dir, None, args.max_storage_mb)
            report = directory_health(
                WebConfig(
                    args.data_dir,
                    max_storage_mb=limits.storage_mb,
                    ai_enabled=args.ai,
                    ai_base_url=args.ai_base_url,
                    ai_model=args.ai_model,
                    ai_vision_model=args.ai_vision_model,
                    ai_api_key=os.getenv("LINEXCEL_AI_API_KEY") if args.ai else None,
                )
            )
            print(json.dumps(report, ensure_ascii=False, indent=2))
            return 0
        if args.command == "session-link":
            from linexcel.web_local import session_link

            print(session_link(args.data_dir))
            return 0
        if args.command == "serve":
            from linexcel.web import serve

            return serve(args)
        if args.command == "macros":
            from linexcel import read_macros

            report = read_macros(args.workbook)
            text = json.dumps(report, ensure_ascii=False, indent=2)
            if args.output is None or str(args.output) == "-":
                print(text)
            else:
                args.output.write_text(text, encoding="utf-8")
            return 3 if report["status"] == "partial" else 0
        try:
            return _run_analyze(args, argv)
        except QueryError as error:
            _fail(argv, error)
            return int(error.exit)
        except MemoryError:
            print(PARENT_OUT_OF_MEMORY, file=sys.stderr)
            return 2
    except KeyboardInterrupt:
        return 130
    except (ValueError, OSError, RuntimeError) as exc:
        print(f"linexcel: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
