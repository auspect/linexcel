"""Run the linexcel skill evaluations with waza, and compare the agent's two arms.

    uv run python evals/linexcel/scripts/run_evals.py offline
    uv run python evals/linexcel/scripts/run_evals.py live --arm skill --task "09-*"
    uv run python evals/linexcel/scripts/run_evals.py live --arm none --task "09-*"
    uv run python evals/linexcel/scripts/run_evals.py summary

``offline`` calls no model: it checks the skill against its token budget and runs
every grader on the dummy answers of waza, which must all fail. ``live`` drives a
signed-in Copilot CLI and spends credits; sessions are counted over all runs and
never exceed ``--max-sessions``. Results stay in ``validation_screenshots/``,
which Git ignores: they hold local paths and whole transcripts.

waza is found through ``WAZA_BIN`` or the PATH; its telemetry is turned off.
"""

from __future__ import annotations

import argparse
import json
import os
import shutil
import statistics
import subprocess
import sys
from fnmatch import fnmatch
from pathlib import Path
from typing import Any

import build_fixtures

EVALS = Path(__file__).resolve().parent.parent
ROOT = EVALS.parent.parent
SKILL = ROOT / "skills" / "linexcel"
WORK = ROOT / "validation_screenshots" / "skill-evals"
RESULTS = WORK / "results"

# Each trial builds its own index: the default folder would hand the index of one
# trial to the next ones, and fill the home folder of whoever runs this.
HOME_PER_TRIAL = """\
import os, re, sys
if any("linexcel" in os.path.basename(a) for a in sys.orig_argv[:3]):
    trial = re.search(r"waza-\\w+", os.getcwd())
    home = os.path.join({homes!r}, trial[0] if trial else "none")
    os.makedirs(home, exist_ok=True)
    os.environ["USERPROFILE"] = os.environ["HOME"] = home
"""


def prepare() -> dict[str, str]:
    """An environment of its own for the agent: linexcel as installed, and pip.

    What the agent installs stays there. Returns the variables of the run.
    """
    venv = WORK / "venv"
    scripts = venv / ("Scripts" if os.name == "nt" else "bin")
    python = scripts / ("python.exe" if os.name == "nt" else "python")
    uv = shutil.which("uv") or "uv"
    subprocess.run([uv, "venv", "--clear", "--seed", "-q", str(venv)], check=True)
    subprocess.run(
        [uv, "pip", "install", "-q", "--python", str(python), str(ROOT)], check=True
    )
    site = subprocess.run(
        [python, "-c", "import sysconfig; print(sysconfig.get_path('purelib'))"],
        check=True, capture_output=True, text=True,
    ).stdout.strip()  # fmt: skip
    (Path(site) / "sitecustomize.py").write_text(
        HOME_PER_TRIAL.format(homes=str(WORK / "homes")), encoding="utf-8"
    )
    return {
        **os.environ,
        "PATH": str(scripts) + os.pathsep + os.environ.get("PATH", ""),
        "WAZA_TELEMETRY_OPTOUT": "1",
        "DO_NOT_TRACK": "1",
        "WAZA_NO_UPDATE_CHECK": "1",
        "WAZA_HOME": str(WORK / "waza-home"),
    }


def waza(env: dict[str, str], *arguments: str) -> int:
    binary = os.environ.get("WAZA_BIN") or shutil.which("waza")
    if not binary:
        raise SystemExit("waza was not found: set WAZA_BIN to its path.")
    command = [binary, "--no-telemetry", "--no-update-check", *arguments]
    return subprocess.run(command, cwd=EVALS, env=env).returncode


def offline() -> int:
    env = prepare()
    for check in (
        ["tokens", "check", str(SKILL / "SKILL.md")],
        ["check", str(SKILL)],
        ["preflight", "eval.yaml"],
    ):
        if waza(env, *check):
            return 1
    out = WORK / "offline.json"
    waza(env, "run", "eval.yaml", "--engine", "mock", "-o", str(out))
    summary = json.loads(out.read_text(encoding="utf-8"))["summary"]
    print(f"{summary['succeeded']} of {summary['total_tests']} dummy answers accepted")
    return int(bool(summary["succeeded"] or summary["errors"]))


def trials_of(path: Path) -> list[dict[str, Any]]:
    """What each trial of a result file did, one dictionary for each."""
    data = json.loads(path.read_text(encoding="utf-8"))
    sessions = (data.get("evaluation_usage") or {}).get("sessions") or []
    runs = [(t["test_id"], r) for t in data["tasks"] for r in t.get("runs") or []]
    found = []
    for number, (task, run) in enumerate(runs):
        digest = run.get("session_digest") or {}
        checks = run.get("validations") or {}
        calls = digest.get("tool_calls") or []
        usage = run.get("usage") or digest.get("usage")
        if not usage and len(sessions) == len(runs):
            usage = sessions[number].get("usage")
        usage = usage or {}
        found.append(
            {
                "task": task,
                "file": path.name,
                "status": run.get("status"),
                "correct": bool((checks.get("answer_correctness") or {}).get("passed")),
                "passed": run.get("status") == "passed",
                "tool_calls": digest.get("tool_call_count", 0),
                "seconds": round((run.get("duration_ms") or 0) / 1000, 1),
                "credits": usage.get("ai_credits"),
                "input_tokens": usage.get("input_tokens"),
                "output_tokens": usage.get("output_tokens"),
                "output_bytes": sum(
                    len(str((call.get("result") or {}).get("content", "")).encode())
                    for call in calls
                    if call.get("name") != "skill"
                ),
                "used_linexcel": any(
                    "linexcel" in str((call.get("arguments") or {}).get("command"))
                    for call in calls
                ),
            }
        )
    return found


def results(arm: str, folder: Path = RESULTS) -> list[dict[str, Any]]:
    return [t for p in sorted(folder.glob(f"{arm}-*.json")) for t in trials_of(p)]


def live(arm: str, patterns: list[str], trials: int, model: str, most: int) -> int:
    tasks = [
        path.stem
        for path in sorted((EVALS / "tasks").glob("*.yaml"))
        if any(fnmatch(path.stem, pattern) for pattern in patterns)
    ]
    spent = len(results("skill")) + len(results("none"))
    asked = len(tasks) * trials
    print(f"{spent} sessions spent, {asked} asked, {most} allowed")
    if not tasks or spent + asked > most:
        return 2
    copilot = os.environ.get("COPILOT_CLI_PATH") or shutil.which("copilot")
    if not copilot:
        raise SystemExit("Copilot CLI was not found: set COPILOT_CLI_PATH.")
    env = {**prepare(), "COPILOT_CLI_PATH": copilot}
    RESULTS.mkdir(parents=True, exist_ok=True)
    name = f"{arm}-{len(list(RESULTS.glob('*.json'))) + 1:02d}"
    waza(
        env, "run", "eval.yaml", "--engine", "copilot-sdk", "--model", model,
        "--trials", str(trials), *(["--no-skills"] if arm == "none" else []),
        *(part for task in tasks for part in ("--task", task)),
        "-o", str(RESULTS / f"{name}.json"),
        "--transcript-dir", str(WORK / "transcripts" / name),
    )  # fmt: skip
    return summary()


def summary(folder: Path = RESULTS) -> int:
    """One line for each task and arm, with medians over its trials."""
    columns = ("tool_calls", "seconds", "credits", "output_bytes", "input_tokens")
    print("| Task | Arm | Correct | " + " | ".join(columns) + " |")
    print("|---|---|---:|" + "---:|" * len(columns))
    arms = {arm: results(arm, folder) for arm in ("none", "skill")}
    for task in sorted({t["task"] for trials in arms.values() for t in trials}):
        for arm, trials in arms.items():
            mine = [t for t in trials if t["task"] == task]
            if not mine:
                continue
            cells = []
            for column in columns:
                known = [t[column] for t in mine if t[column] is not None]
                cells.append(f"{statistics.median(known):,.6g}" if known else "n/a")
            correct = f"{sum(t['correct'] for t in mine)}/{len(mine)}"
            print(f"| {task} | {arm} | {correct} | " + " | ".join(cells) + " |")
    return 0


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter
    )
    parser.add_argument("mode", choices=("offline", "live", "summary"))
    parser.add_argument("--arm", choices=("skill", "none"), default="skill")
    parser.add_argument("--task", action="append", help="task name or pattern")
    parser.add_argument("--trials", type=int, default=1)
    parser.add_argument("--model", default="claude-haiku-5.5")
    parser.add_argument("--max-sessions", type=int, default=30)
    parser.add_argument("--results", type=Path, default=RESULTS, help="for summary")
    args = parser.parse_args(argv)
    if args.mode == "summary":
        return summary(args.results)
    WORK.mkdir(parents=True, exist_ok=True)
    build_fixtures.main()
    if args.mode == "offline":
        return offline()
    tasks = args.task or ["*"]
    return live(args.arm, tasks, args.trials, args.model, args.max_sessions)


if __name__ == "__main__":
    sys.exit(main())
