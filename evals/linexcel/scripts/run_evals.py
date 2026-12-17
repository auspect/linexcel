"""Run the linexcel skill evaluations with waza, and compare the agent's two arms.

    uv run python evals/linexcel/scripts/run_evals.py offline
    uv run python evals/linexcel/scripts/run_evals.py live --arm skill --task "09-*"
    uv run python evals/linexcel/scripts/run_evals.py live --arm none --task "09-*"
    uv run python evals/linexcel/scripts/run_evals.py summary

``offline`` calls no model: it checks the skill against its token budget and runs
every grader on the dummy answers of waza, which must all fail. ``live`` drives a
signed-in Copilot CLI and spends credits; sessions are counted over all runs and
never exceed ``--max-sessions``. No session can drive the Excel of the machine
(``without_office.py``), and ``summary`` sets aside those that ran LibreOffice.
Results stay in ``validation_screenshots/``,
which Git ignores: they hold local paths and whole transcripts.

waza is found through ``WAZA_BIN`` or the PATH; its telemetry is turned off.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import shutil
import statistics
import subprocess
import sys
from fnmatch import fnmatch
from pathlib import Path
from typing import Any

import build_fixtures
import grade_task

EVALS = Path(__file__).resolve().parent.parent
ROOT = EVALS.parent.parent
SKILL = ROOT / "skills" / "linexcel"
WORK = ROOT / "validation_screenshots" / "skill-evals"
RESULTS = WORK / "results"
TOKENS = EVALS / "skill_tokens.json"
#: The budget of waza for a SKILL.md.
MOST_TOKENS = 500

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


def waza(*arguments: str) -> list[str]:
    binary = os.environ.get("WAZA_BIN") or shutil.which("waza")
    if not binary:
        raise SystemExit("waza was not found: set WAZA_BIN to its path.")
    return [binary, "--no-telemetry", "--no-update-check", *arguments]


def count_tokens(env: dict[str, str]) -> int:
    """Count the skill as Windows checks it out, and record the count.

    ``tests/test_agent_skill.py`` compares the record with the skill, for waza is
    not there when the tests run.
    """
    text = (SKILL / "SKILL.md").read_bytes().replace(b"\r\n", b"\n")
    copy = WORK / "crlf" / "SKILL.md"
    copy.parent.mkdir(exist_ok=True)
    copy.write_bytes(text.replace(b"\n", b"\r\n"))
    said = subprocess.run(
        waza("tokens", "count", str(copy), "--format", "json"),
        cwd=EVALS, env=env, check=True, capture_output=True, text=True,
    )  # fmt: skip
    tokens = json.loads(said.stdout)["totalTokens"]
    record = {"sha256": hashlib.sha256(text).hexdigest(), "tokens_with_crlf": tokens}
    TOKENS.write_text(json.dumps(record, indent=2) + "\n", encoding="utf-8")
    print(f"The skill has {tokens} tokens with CRLF, of {MOST_TOKENS}")
    return tokens


def crashed(data: dict[str, Any]) -> list[str]:
    """The graders that ended without a verdict.

    waza reads an exit status, and Python ends with the same one after an
    exception as after a refused answer: only the printed verdict tells them apart.
    """
    return [
        f"{task['test_id']}: {name}"
        for task in data["tasks"]
        for run in task.get("runs") or []
        for name, check in (run.get("validations") or {}).items()
        if check.get("type") == "program"
        and not str((check.get("details") or {}).get("stdout")).startswith(
            ("PASS ", "FAIL ")
        )
    ]


def offline() -> int:
    env = prepare()
    if count_tokens(env) > MOST_TOKENS:
        return 1
    for check in (["check", str(SKILL)], ["preflight", "eval.yaml"]):
        if subprocess.run(waza(*check), cwd=EVALS, env=env).returncode:
            return 1
    out = WORK / "offline.json"
    mock = waza("run", "eval.yaml", "--engine", "mock", "-o", str(out))
    subprocess.run(mock, cwd=EVALS, env=env)
    data = json.loads(out.read_text(encoding="utf-8"))
    summary, lost = data["summary"], crashed(data)
    print(f"{summary['succeeded']} of {summary['total_tests']} dummy answers accepted")
    print(f"{len(lost)} graders crashed", *lost, sep="\n  ")
    return int(bool(summary["succeeded"] or summary["errors"] or lost))


def correct(task: str, run: dict[str, Any]) -> bool:
    """The answer graded again, for the graders may have changed since the run.

    Task 07 is graded on a file that only the run had.
    """
    if task.startswith("07-"):
        checks = run.get("validations") or {}
        return bool((checks.get("answer_correctness") or {}).get("passed"))
    return grade_task.grade_answer(task, run.get("final_output") or "", None)[0]


def office_used(calls: list[dict[str, Any]]) -> str:
    """The office suite of this machine that calculated for the agent, if any.

    To look for one, not to find it or to be refused it is not to use it.
    """
    suites = {
        "Excel": r"Excel\.Application|win32com|xlwings",
        "LibreOffice": r"--headless|--convert-to|unoconv",
    }
    for call in calls:
        command = str((call.get("arguments") or {}).get("command"))
        refused = re.search(
            r"(?i)80070005|E_ACCESSDENIED|not (?:found|recognized|installed)",
            str(call.get("result")),
        )
        for suite, pattern in suites.items():
            if re.search(pattern, command, re.I) and not refused:
                return suite
    return ""


def trials_of(path: Path) -> list[dict[str, Any]]:
    """What each trial of a result file did, one dictionary for each."""
    data = json.loads(path.read_text(encoding="utf-8"))
    sessions = (data.get("evaluation_usage") or {}).get("sessions") or []
    runs = [(t["test_id"], r) for t in data["tasks"] for r in t.get("runs") or []]
    found = []
    for number, (task, run) in enumerate(runs):
        digest = run.get("session_digest") or {}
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
                "correct": correct(task, run),
                "passed": run.get("status") == "passed",
                "office": office_used(calls),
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
    session = waza(
        "run", "eval.yaml", "--engine", "copilot-sdk", "--model", model,
        "--trials", str(trials), *(["--no-skills"] if arm == "none" else []),
        *(part for task in tasks for part in ("--task", task)),
        "-o", str(RESULTS / f"{name}.json"),
        "--transcript-dir", str(WORK / "transcripts" / name),
    )  # fmt: skip
    apart = [sys.executable, str(EVALS / "scripts" / "without_office.py")]
    subprocess.run([*apart, *session], cwd=EVALS, env=env)
    return summary()


def summary(folder: Path = RESULTS) -> int:
    """One line for each task and arm, with medians over its trials.

    A session that an office suite of this machine answered is named, not counted.
    """
    columns = ("tool_calls", "seconds", "credits", "output_bytes", "input_tokens")
    print("| Task | Arm | Correct | " + " | ".join(columns) + " |")
    print("|---|---|---:|" + "---:|" * len(columns))
    arms = {arm: results(arm, folder) for arm in ("none", "skill")}
    aside = [(arm, t) for arm in arms for t in arms[arm] if t["office"]]
    arms = {arm: [t for t in arms[arm] if not t["office"]] for arm in arms}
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
    for arm, t in aside:
        right = "right" if t["correct"] else "wrong"
        print(f"Set aside: {t['task']}, {arm}, {right}, with {t['office']}")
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
    # Saved answers are graded again too: the expected ones are written here.
    build_fixtures.main()
    if args.mode == "summary":
        return summary(args.results)
    WORK.mkdir(parents=True, exist_ok=True)
    if args.mode == "offline":
        return offline()
    tasks = args.task or ["*"]
    return live(args.arm, tasks, args.trials, args.model, args.max_sessions)


if __name__ == "__main__":
    sys.exit(main())
