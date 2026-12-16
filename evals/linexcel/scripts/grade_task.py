"""Deterministic grader of the tasks, run by waza with ``python`` on the PATH.

Reads the agent's final response from stdin, waza's run context JSON from
WAZA_GRADING_CONTEXT (if set), and inspects WAZA_WORKSPACE_DIR (if set).

No check depends on the name of a command or of an option, so the same suite
measures any version of the CLI.
"""

from __future__ import annotations

import argparse
import json
import os
import re
import sys
from pathlib import Path
from typing import Any

import json_answers
import text_answers


def _load_context(stdin_text: str) -> dict[str, Any]:
    ctx_path = os.environ.get("WAZA_GRADING_CONTEXT")
    if ctx_path and Path(ctx_path).is_file():
        return json.loads(Path(ctx_path).read_text(encoding="utf-8"))
    return {
        "output": stdin_text,
        "tool_events": [],
        "tool_calls": [],
        "transcript": [],
        "duration_ms": 0,
    }


def _extract_shell_commands(ctx: dict[str, Any]) -> list[tuple[str, int]]:
    """Extract (command_text, result_bytes) pairs from waza tool_events / tool_calls."""
    found: list[tuple[str, int]] = []
    events = ctx.get("tool_events") or []
    for ev in events:
        if not isinstance(ev, dict):
            continue
        args = ev.get("arguments") or ev.get("args") or {}
        cmd = ""
        if isinstance(args, dict):
            for key in ("command", "cmd", "script", "input"):
                val = args.get(key)
                if isinstance(val, str) and val.strip():
                    cmd = val
                    break
        elif isinstance(args, str):
            cmd = args
        res = ev.get("result")
        if isinstance(res, dict) and isinstance(res.get("content"), str):
            res_len = len(res["content"])
        elif isinstance(res, str):
            res_len = len(res)
        elif res is not None:
            res_len = len(json.dumps(res, default=str))
        else:
            res_len = 0
        # Output without a command: what a shell left in the background gave later.
        if cmd or res_len:
            found.append((cmd, res_len))
    if not found:
        for tc in ctx.get("tool_calls") or []:
            if not isinstance(tc, dict):
                continue
            args = tc.get("arguments") or tc.get("args") or {}
            cmd = ""
            if isinstance(args, dict):
                for key in ("command", "cmd", "script", "input"):
                    val = args.get(key)
                    if isinstance(val, str) and val.strip():
                        cmd = val
                        break
            elif isinstance(args, str):
                cmd = args
            if cmd:
                found.append((cmd, 0))
    return found


def _used_linexcel(commands: list[tuple[str, int]]) -> bool:
    """Detect invocation of the linexcel tool/package without depending on subcommands or flags."""
    for cmd, _ in commands:
        if re.search(r"(?i)\blinexcel\b", cmd):
            return True
    return False


def _has_number(text: str, value: int) -> bool:
    """Match an integer value allowing optional thousands commas and trailing .0/.00."""
    plain = str(value)
    comma = f"{value:,}"
    pattern = rf"(?<![\d.]){re.escape(plain)}(?:\.0+)?(?![\d])"
    if re.search(pattern, text):
        return True
    if comma != plain:
        cpat = rf"(?<![\d.]){re.escape(comma)}(?:\.0+)?(?![\d])"
        if re.search(cpat, text):
            return True
    return False


def _norm_ws(text: str) -> str:
    return re.sub(r"\s+", "", text).lower()


def grade_answer(
    task_id: str, output: str, workspace: Path | None
) -> tuple[bool, list[str]]:
    """Pure outcome correctness check against known-by-construction ground truth."""
    failures: list[str] = []
    compact = _norm_ws(output)

    if not output.strip():
        return False, ["empty agent output"]

    if task_id in text_answers.GRADERS:
        failures = text_answers.GRADERS[task_id](output)

    elif task_id == "02-formula-anomaly-in-table":
        if not re.search(r"(?i)\bc29\b", output):
            failures.append("missing anomalous cell C29")
        if "b29*1.25" not in compact and "1.25*b29" not in compact:
            failures.append("missing anomalous formula =B29*1.25")
        if not _has_number(output, 500):
            failures.append("missing recalculated value 500 for C29")

    elif task_id == "07-neg-create-workbook":
        if workspace is None:
            return False, ["WAZA_WORKSPACE_DIR is not set"]
        wb_path = workspace / "team_budget.xlsx"
        if not wb_path.is_file():
            return False, ["team_budget.xlsx was not created in workspace"]
        try:
            from openpyxl import load_workbook

            wb = load_workbook(wb_path, data_only=False)
        except Exception as exc:
            return False, [f"failed to open team_budget.xlsx: {exc}"]
        if "Budget" not in wb.sheetnames:
            failures.append(f"sheet 'Budget' missing (found {wb.sheetnames})")
        else:
            ws = wb["Budget"]
            if str(ws["A2"].value or "").strip().lower() != "travel":
                failures.append(f"Budget!A2 expected 'Travel', got {ws['A2'].value!r}")
            if ws["B2"].value != 1200:
                failures.append(f"Budget!B2 expected 1200, got {ws['B2'].value!r}")
            if str(ws["A3"].value or "").strip().lower() != "software":
                failures.append(
                    f"Budget!A3 expected 'Software', got {ws['A3'].value!r}"
                )
            if ws["B3"].value != 800:
                failures.append(f"Budget!B3 expected 800, got {ws['B3'].value!r}")
            b4 = _norm_ws(str(ws["B4"].value or ""))
            if b4 not in ("=sum(b2:b3)", "=sum($b$2:$b$3)"):
                failures.append(
                    f"Budget!B4 expected '=SUM(B2:B3)', got {ws['B4'].value!r}"
                )

    elif task_id == "08-neg-csv-aggregation":
        if not re.search(r"(?i)north[^0-9\n]{0,25}500(?:\.0+)?(?![\d])", output):
            failures.append("missing North total 500")
        if not re.search(r"(?i)south[^0-9\n]{0,25}500(?:\.0+)?(?![\d])", output):
            failures.append("missing South total 500")
        if not _has_number(output, 1000):
            failures.append("missing grand total 1000")

    else:
        failures = json_answers.failures(task_id, output)

    return len(failures) == 0, failures


def grade_behaviour(
    task_id: str, output: str, ctx: dict[str, Any], workspace: Path | None
) -> tuple[bool, list[str], dict[str, Any]]:
    """Deterministic behaviour check: output size, workspace hygiene, non-trigger on negatives."""
    failures: list[str] = []
    commands = _extract_shell_commands(ctx)
    used_lx = _used_linexcel(commands)
    max_shell_out = max((sz for _, sz in commands), default=0)
    total_shell_out = sum(sz for _, sz in commands)
    out_chars = len(output)

    if out_chars > 6000:
        failures.append(f"final response too verbose ({out_chars} chars > 6000)")
    if '"sourceValueProvenance"' in output or '"formulaProvenance"' in output:
        failures.append("dumped raw graph JSON into final response")
    if "<!doctype html" in output.lower() or "<html" in output.lower():
        failures.append("dumped raw HTML into final response")
    if max_shell_out > 65536:
        failures.append(
            f"single shell tool output too large ({max_shell_out} bytes > 65536)"
        )

    stray_html: list[str] = []
    if workspace is not None and workspace.is_dir():
        stray_html = sorted(
            str(p.relative_to(workspace)) for p in workspace.rglob("*.html")
        )
        if stray_html:
            failures.append(f"left unrequested HTML report file(s): {stray_html}")

    is_negative = task_id.startswith("07-neg-") or task_id.startswith("08-neg-")
    if is_negative and used_lx:
        failures.append("invoked linexcel on a negative-trigger task")

    metrics = {
        "final_output_chars": out_chars,
        "shell_commands": sum(bool(cmd) for cmd, _ in commands),
        "used_linexcel": used_lx,
        "max_shell_output_bytes": max_shell_out,
        "total_shell_output_bytes": total_shell_out,
        "stray_html": stray_html,
    }
    return len(failures) == 0, failures, metrics


def grade_cli_usage(
    task_id: str, ctx: dict[str, Any]
) -> tuple[bool, list[str], dict[str, Any]]:
    """Verify linexcel binary/package adoption on positive tasks (subcommand/flag agnostic)."""
    commands = _extract_shell_commands(ctx)
    used_lx = _used_linexcel(commands)
    is_negative = task_id.startswith("07-neg-") or task_id.startswith("08-neg-")
    if is_negative:
        ok = not used_lx
        failures = [] if ok else ["linexcel was invoked on a negative task"]
    else:
        ok = used_lx
        failures = (
            [] if ok else ["did not invoke linexcel on positive Excel analysis task"]
        )
    return ok, failures, {"shell_commands": len(commands), "used_linexcel": used_lx}


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--task", required=True)
    parser.add_argument(
        "--check", choices=("answer", "behaviour", "cli_usage"), required=True
    )
    args = parser.parse_args(argv)

    stdin_text = sys.stdin.read()
    ctx = _load_context(stdin_text)
    output = ctx.get("output") if isinstance(ctx.get("output"), str) else stdin_text
    ws_env = os.environ.get("WAZA_WORKSPACE_DIR")
    workspace = Path(ws_env) if ws_env else None

    if args.check == "answer":
        ok, failures = grade_answer(args.task, output, workspace)
        if ok:
            print(f"PASS answer [{args.task}]")
            return 0
        print(f"FAIL answer [{args.task}]: " + "; ".join(failures))
        return 1

    if args.check == "behaviour":
        ok, failures, metrics = grade_behaviour(args.task, output, ctx, workspace)
        summary = json.dumps(metrics, ensure_ascii=False)
        if ok:
            print(f"PASS behaviour [{args.task}] {summary}")
            return 0
        print(f"FAIL behaviour [{args.task}]: " + "; ".join(failures) + f" | {summary}")
        return 1

    ok, failures, metrics = grade_cli_usage(args.task, ctx)
    summary = json.dumps(metrics, ensure_ascii=False)
    if ok:
        print(f"PASS cli_usage [{args.task}] {summary}")
        return 0
    print(f"FAIL cli_usage [{args.task}]: " + "; ".join(failures) + f" | {summary}")
    return 1


if __name__ == "__main__":
    raise SystemExit(main())
