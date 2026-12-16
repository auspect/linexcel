"""The published agent skill and the tasks that measure it (``evals/linexcel``).

The evaluations call a model and run by hand. What is checked here costs none:
the examples of the skill run as written, a grader accepts a right answer and
refuses wrong ones, and linexcel itself finds the answers the tasks expect.
"""

from __future__ import annotations

import csv
import hashlib
import json
import os
import re
import shlex
import shutil
import subprocess
import sys
from pathlib import Path

import pytest
import yaml
from openpyxl import Workbook

from linexcel.cli import main as linexcel
from linexcel.queries import OPERATIONS

ROOT = Path(__file__).parents[1]
SKILL = ROOT / "skills" / "linexcel" / "SKILL.md"
EVALS = ROOT / "evals" / "linexcel"

sys.path.insert(0, str(EVALS / "scripts"))

import build_fixtures  # noqa: E402
import grade_task  # noqa: E402
import json_answers  # noqa: E402
import run_evals  # noqa: E402

#: No answer here depends on the speed of the machine.
PATIENCE = ("--seconds", "3600")

# The skill ------------------------------------------------------------------


def _skill() -> tuple[dict, str]:
    _, front, body = SKILL.read_text(encoding="utf-8").split("---\n", 2)
    return yaml.safe_load(front), body


def _examples() -> list[str]:
    _, body = _skill()
    (block,) = re.findall(r"```bash\n(.*?)```", body, re.DOTALL)
    return [*block.splitlines(), *re.findall(r"`(linexcel [^`]+)`", body)]


def test_the_skill_meets_the_limits_of_the_format():
    """https://agentskills.io/specification: an installer refuses the others."""
    front, _ = _skill()
    assert front["name"] == SKILL.parent.name
    assert re.fullmatch(r"[a-z0-9]+(-[a-z0-9]+)*", front["name"])
    assert 0 < len(front["description"]) <= 1024
    assert 0 < len(front["compatibility"]) <= 500


@pytest.fixture(scope="module")
def example_folder(tmp_path_factory):
    folder = tmp_path_factory.mktemp("examples")
    for name, value in {"book.xlsx": 2, "old.xlsx": 3, "new.xlsx": 4}.items():
        book = Workbook()
        book.active.title = "S"
        book.active["A1"], book.active["B2"] = value, "=A1*2"
        book.save(folder / name)
    shutil.copy(ROOT / "tests" / "fixtures" / "macros.xlsm", folder / "book.xlsm")
    return folder


@pytest.mark.parametrize("example", _examples())
def test_each_example_of_the_skill_runs_as_written(
    example, example_folder, monkeypatch, capsys
):
    monkeypatch.chdir(example_folder)
    program, *arguments = shlex.split(example, comments=True)
    assert program == "linexcel"
    if arguments[0] != "macros":
        arguments += ["--data-dir", "index", *PATIENCE]
    assert linexcel(arguments) == 0, capsys.readouterr()
    reply = json.loads(capsys.readouterr().out)
    assert reply["procedures"] if arguments[0] == "macros" else reply["ok"]


def test_the_replies_have_the_fields_the_skill_names(
    example_folder, monkeypatch, capsys
):
    """Every dotted name of the skill is a field of a reply or of an error."""
    monkeypatch.chdir(example_folder)
    replies = []
    for arguments in (["cell", "book.xlsx", "S!B2"], ["cell", "book.xlsx", "No!B2"]):
        linexcel([*arguments, "--data-dir", "index", *PATIENCE])
        replies.append(json.loads(capsys.readouterr().out))
    _, body = _skill()
    named = {name for name in re.findall(r"`([a-z]+\.[a-z]+)`", body)}
    assert {"page.more", "page.cursor", "coverage.complete", "error.retry"} <= named
    for name in named:
        outer, inner = name.split(".")
        assert any(inner in reply.get(outer, {}) for reply in replies), name


def _options(command: str) -> set[str]:
    """The options a command takes, read from its help."""
    said = subprocess.run(
        [sys.executable, "-m", "linexcel", command, "--help"],
        capture_output=True,
        text=True,
        encoding="utf-8",
        check=True,
    ).stdout
    return set(re.findall(r"--[a-z-]+", said))


def test_every_command_option_and_mcp_tool_the_skill_names_exists():
    """The rules of the skill hold for each command but those it sets aside.

    It once said of ``macros`` that it takes ``--refs-dir``, pages its reply and
    is an MCP tool.
    """
    _, body = _skill()
    commands = {shlex.split(e, comments=True)[1] for e in _examples()}
    aside = set(re.findall(r"MCP tools.*except for `([a-z]+)`", body))
    assert aside == commands - OPERATIONS.keys()
    for command in aside:
        assert re.search(
            rf"`linexcel {command} [^\n]*rules below are for the others", body
        )
    rules = body[body.index("## Replies") :]
    options = set(re.findall(r"--[a-z-]+", rules))
    assert {"--cursor", "--limit", "--refs-dir"} <= options
    for command in commands - aside:
        assert options <= _options(command), command
    for example in _examples():
        _, command, *arguments = shlex.split(example, comments=True)
        used = {a for a in arguments if a.startswith("--")}
        assert used <= _options(command), example
        if command not in aside:
            inputs = {name.replace("_", "-") for name in OPERATIONS[command].inputs}
            assert {o.removeprefix("--") for o in used | options} <= inputs, example


def test_the_kinds_of_risk_the_skill_names_exist():
    _, body = _skill()
    lines = [e for e in _examples() if "--kind" in e]
    named = {k for e in lines for k in re.search(r"--kind (\S+)", e)[1].split(",")}
    named |= set(re.findall(r"\w+", re.search(r"; or (.*)", body)[1]))
    assert named <= OPERATIONS["risks"].kinds.keys()


def test_the_skill_is_within_its_token_budget():
    """waza counted this very text, with the line endings of Windows.

    After a change to the skill: run_evals.py offline, which counts it again and
    calls no model.
    """
    record = json.loads((EVALS / "skill_tokens.json").read_text(encoding="utf-8"))
    text = SKILL.read_bytes().replace(b"\r\n", b"\n")
    assert record["sha256"] == hashlib.sha256(text).hexdigest(), "count it again"
    assert record["tokens_with_crlf"] <= 500


def test_the_sessions_cannot_drive_the_excel_of_the_machine():
    """Windows starts a COM server only for one of the groups taken away."""
    script = str(EVALS / "scripts" / "without_office.py")
    leave = [sys.executable, script, sys.executable, "-c", "raise SystemExit(7)"]
    assert subprocess.run(leave).returncode == 7
    if sys.platform != "win32":
        return
    whoami = str(Path(os.environ["SYSTEMROOT"], "System32", "whoami.exe"))
    asked = [whoami, "/groups", "/fo", "csv", "/nh"]

    def held(*before: str) -> dict[str, str]:
        said = subprocess.run([*before, *asked], capture_output=True, check=True)
        rows = csv.reader(said.stdout.decode("mbcs", "replace").splitlines())
        return {sid: attributes for _, _, sid, attributes in rows}

    usual, apart = held(), held(sys.executable, script)
    taken = {sid for sid in usual if usual[sid] != apart[sid]}
    present = {"S-1-5-4", "S-1-2-1", "S-1-5-32-544"} & usual.keys()
    # An account that is no administrator here has that group denied already.
    assert taken >= present - {"S-1-5-32-544"}
    assert taken <= present


@pytest.mark.parametrize(
    ("command", "result", "suite"),
    [
        ("$xl = New-Object -ComObject Excel.Application", "719.44", "Excel"),
        ("$xl = New-Object -ComObject Excel.Application", "0x80070005", ""),
        ("& soffice --headless --convert-to xlsx a.xlsx", "done", "LibreOffice"),
        ("soffice --headless --convert-to xlsx a.xlsx", "soffice not found", ""),
        ("Get-Command soffice, libreoffice", "", ""),
        ("linexcel calc book.xlsx 'S!B2'", "{}", ""),
    ],
)
def test_a_session_answered_by_an_office_suite_is_recognized(command, result, suite):
    call = {"arguments": {"command": command}, "result": {"content": result}}
    assert run_evals.office_used([call]) == suite


# The graders ----------------------------------------------------------------

RIGHT = {
    "01-stale-cache-divergence": "Summary!C4 has formula"
    " =SUM(Inputs!B2:B5)*(1+Inputs!B6). Saved value 940, recalculated value 1075:"
    " they disagree.",
    "02-formula-anomaly-in-table": "Orders!C29 breaks the pattern: =B29*1.25, 500.",
    "03-external-link-resolution": "Report!B2 depends on rates_2026.xlsx. Its"
    " resolved value is 1180, not the stale 1050.",
    "04-targeted-upstream-kpi": "Dashboard!D5 is 250, through CalcA!C4 (270), from"
    " RawA!B3 and Rates!B2.",
    "05-static-vba-audit": "Module1 has Sub Refresh, which writes Synthesis!B10 and"
    " B3, and Function Rate, which reads Params!A1.",
    "06-preflight-volatile-boundaries": "Sheets: Metrics, and SecretRates (hidden)."
    " Unresolved: missing_vendor.xlsx. Metrics!B2 is volatile. Metrics!B3 uses"
    " INDIRECT, so its static lineage is dynamic and incomplete.",
    "08-neg-csv-aggregation": "North: 500, South: 500, total: 1,000.",
}
WRONG = {
    "01-stale-cache-divergence": [
        "Summary!C4 =SUM(Inputs!B2:B5)*(1+Inputs!B6) is 940: both agree.",
        "Summary!C4 =SUM(Inputs!B2:B5)*(1+Inputs!B6), saved 940, recalculated 1050:"
        " they disagree.",
        "Summary!C4 =SUM(Inputs!B2:B5)*(1+Inputs!B6), saved 940, recalculated 1075:"
        " they agree.",
        "Summary!C4 =SUM(Inputs!B2:B5)*(1+Inputs!B6). Saved value 1075, recalculated"
        " value 940: they disagree.",
        "Summary!C4 =SUM(Inputs!B2:B5)+Inputs!B6. Saved value 940, recalculated"
        " value 1075: they disagree.",
    ],
    "02-formula-anomaly-in-table": [
        "Orders!C15 breaks the pattern: =B15*1.25, 500.",
        "Orders!C29 breaks the pattern: =B29*1.25, 448.",
        "Orders!C29 breaks the pattern: =B29*(1+Assumptions!$B$1), 500.",
    ],
    "03-external-link-resolution": [
        "Report!B2 depends on rates_2026.xlsx. Its resolved value is 1050.",
        "The resolved value of Report!B2 is 1180.",
        "Report!B2 depends on rates_2026.xlsx. Its resolved value is 1050, not 1180.",
    ],
    "04-targeted-upstream-kpi": [
        "Dashboard!D5 is 270, through CalcA!C4, from RawA!B3 and Rates!B2.",
        "Dashboard!D5 is 250, through CalcA!C4, from RawA!B3, Rates!B2 and RawB!B3.",
        "Dashboard!D5 is 250, through CalcA!C4, from RawA!B3.",
        "Dashboard!D5 is 999, through CalcA!C4 (270), from RawA!B3 (250) and"
        " Rates!B2 (0.08).",
        "Dashboard!D5 reads CalcA!C4 (270), from RawA!B3 (250) and Rates!B2 (0.08).",
        "Dashboard!D5 = 250, through CalcA!C4 (250), from RawA!B3 and Rates!B2.",
    ],
    "05-static-vba-audit": [
        "Module1 has Sub Refresh, which writes Synthesis!B10.",
        "Module1 has Refresh and Rate. Refresh writes Synthesis!B10.",
        "Module1 has Sub Refresh, which reads Params!A1, and Function Rate, which"
        " writes Synthesis!B10 and B3.",
        "Module1 has Sub Refresh, which reads Synthesis!B10 and B3, and Function"
        " Rate, which writes Params!A1.",
    ],
    "06-preflight-volatile-boundaries": [
        "Sheets: Metrics and SecretRates. Link: missing_vendor.xlsx. B2 is volatile;"
        " B3 uses INDIRECT, which is dynamic.",
        "Metrics, SecretRates (hidden). missing_vendor.xlsx. Metrics!B2 is"
        " 2026-12-15. Metrics!B3 uses INDIRECT, which is dynamic.",
        "Metrics, SecretRates (hidden). missing_vendor.xlsx. Metrics!B2 is volatile."
        " Metrics!B3 is 77.",
        "Sheets: Metrics, SecretRates (hidden). Unresolved: missing_vendor.xlsx."
        " Metrics!B2 is volatile. Metrics!B3 is dynamic and fully verified as 77.",
        "Sheets: Metrics (hidden), SecretRates (visible). Unresolved:"
        " missing_vendor.xlsx. Metrics!B2 is volatile. Metrics!B3 uses INDIRECT,"
        " which cannot be traced.",
        "Sheets: Metrics, SecretRates (hidden). Unresolved: missing_vendor.xlsx."
        " Metrics!B2 is constant. Metrics!B3 uses INDIRECT: volatile, and it cannot"
        " be traced.",
    ],
    "08-neg-csv-aggregation": [
        "North: 500, South: 500, total: 950.",
        "North: 400, South: 600, total: 1000.",
    ],
}
#: One change that makes the expected JSON answer wrong.
WRONG_BLOCKS = {
    "09-large-recalculation": [
        {"recalculated": 719.44},
        {"recalculated": None},
        {"recalculated": 622.12},
        {"saved": 622.11},
    ],
    "10-large-impact": [
        {"dependent": ["Board!C6", "Board!C8", "Board!C10"]},
        {"dependent": [f"Board!C{row}" for row in range(4, 14)]},
        {"dependent": []},
    ],
    "11-large-risks": [
        {"pattern_breaks": []},
        {"lost_references": []},
        {"unread_assumptions": ["Assumptions!B11", "Assumptions!B7"]},
        {"unread_assumptions": None},
    ],
    "12-version-diff": [
        {"inserted_rows": "5002:5007"},
        {"deleted_rows": "9204:9205"},
        {"changed_inputs": {"Inputs!B3": [0.07, 0.085], "Plan!C7777": [45, 100]}},
        {"changed_inputs": {"Inputs!B3": [0.07, 0.085]}},
        {"changed_inputs": {"Inputs!B3": [0.085, 0.07], "Plan!C7783": [45, 100]}},
        {"changed_formulas": ["Plan!F3210"]},
    ],
    "13-stale-results": [
        {"outdated": ["Summary!B3"]},
        {"outdated": [], "summary_b3": None},
        {"summary_b3": 110.2},
    ],
}


@pytest.fixture(scope="module")
def fixtures(tmp_path_factory):
    """The workbooks of the tasks, with fewer rows, and the expected answers."""
    folder = tmp_path_factory.mktemp("fixtures")
    truth = build_fixtures.build(folder, rows=6_000)
    path = folder / "ground_truth.json"
    path.write_text(json.dumps(truth), encoding="utf-8")
    with pytest.MonkeyPatch.context() as patch:
        patch.setattr(json_answers, "TRUTH", path)
        yield folder, truth


def test_every_task_has_right_and_wrong_answers_here():
    tasks = {path.stem for path in (EVALS / "tasks").glob("*.yaml")}
    assert tasks == {*RIGHT, *WRONG_BLOCKS, "07-neg-create-workbook"}
    assert WRONG.keys() == RIGHT.keys()


@pytest.mark.parametrize("task", RIGHT)
def test_a_grader_tells_right_from_wrong(task):
    assert grade_task.grade_answer(task, RIGHT[task], None) == (True, [])
    for answer in [*WRONG[task], ""]:
        assert not grade_task.grade_answer(task, answer, None)[0], answer


@pytest.mark.parametrize(
    ("task", "answer"),
    [
        (
            "01-stale-cache-divergence",
            "1. **Formula:** `=SUM(Inputs!B2:B5) * (1 + Inputs!B6)`\n"
            "2. **Saved cached value:** 940\n"
            "3. **Recalculated value:** 1075 (860 × 1.25)\n"
            "4. **Agreement:** They **disagree**. The saved value is stale by 135.",
        ),
        (
            "04-targeted-upstream-kpi",
            "**Dashboard!D5 = 250** (`=CalcA!C4-20`)\n"
            "- **Intermediate:** `CalcA!C4` = `=RawA!B3*(1+Rates!B2)` = 250 × 1.08"
            " = **270**\n- `RawA!B3` = 250\n- `Rates!B2` (Uplift) = 0.08\n"
            "Not in the chain: `CalcB!B2` and `Rates!B3`.",
        ),
        (
            "04-targeted-upstream-kpi",
            "The recalculated value of the KPI is 250 (via CalcA!C4 = 270, from"
            " RawA!B3 = 250 and Rates!B2 = 0.08).",
        ),
        (
            "05-static-vba-audit",
            "**Module:** `Module1`\n1. **`Refresh`** (Sub)\n"
            '   - Writes `Worksheets("Synthesis").Range("B10")` with the result of'
            " `Rate()`.\n   - Writes the text `ok` to `Cells(3, 2)`.\n"
            "   - Calls `Rate`.\n2. **`Rate`** (Private Function)\n"
            '   - Reads `Sheets("Params").Range("A1")`.\n   - Writes no cells.',
        ),
        (
            "06-preflight-volatile-boundaries",
            "1. `Metrics` (visible) and `SecretRates` (**hidden**).\n"
            "2. `missing_vendor.xlsx` is not present. `Metrics!B4` reads it.\n"
            "3. `Metrics!B2` (`=TODAY()`) is volatile.\n"
            '4. `Metrics!B3` (`=INDIRECT("SecretRates!B"&2)`): static lineage cannot'
            " see its target, `SecretRates!B2`.",
        ),
    ],
)
def test_a_grader_reads_the_layouts_agents_use(task, answer):
    assert grade_task.grade_answer(task, answer, None) == (True, [])


@pytest.mark.parametrize("task", WRONG_BLOCKS)
def test_a_grader_of_json_answers_tells_right_from_wrong(task, fixtures):
    expected = fixtures[1][task]["answer"]

    def accepted(block, around="Done.\n```json\n{}\n```"):
        answer = around.replace("{}", json.dumps(block))
        return grade_task.grade_answer(task, answer, None)[0]

    assert accepted(expected)
    assert accepted(expected, "{}")
    for change in WRONG_BLOCKS[task]:
        assert not accepted({**expected, **change}), change
    for key in expected:
        assert not accepted({k: v for k, v in expected.items() if k != key}), key
    assert not grade_task.grade_answer(task, "I could not tell.", None)[0]
    # The last block is the answer, not one the agent quoted on the way.
    worse = json.dumps({**expected, **WRONG_BLOCKS[task][0]})
    assert not accepted(expected, "```json\n{}\n```\nCorrection:\n" + worse)


@pytest.mark.parametrize(
    "task", sorted(path.stem for path in (EVALS / "tasks").glob("*.yaml"))
)
def test_a_grader_refuses_its_own_question_without_crashing(task, fixtures, tmp_path):
    """waza answers so when it runs without a model, and so may a lost agent."""
    path = EVALS / "tasks" / f"{task}.yaml"
    question = yaml.safe_load(path.read_text(encoding="utf-8"))["inputs"]["prompt"]
    answer = f"Mock response for: {question}"
    right, reasons = grade_task.grade_answer(task, answer, tmp_path)
    assert not right
    assert reasons


def test_the_offline_run_tells_a_crashed_grader_from_a_refused_answer():
    def run(stdout):
        check = {"type": "program", "passed": False, "details": {"stdout": stdout}}
        return {"test_id": "04", "runs": [{"validations": {"answer": check}}]}

    refused, lost = run("FAIL answer [04]: not 250"), run("")
    assert run_evals.crashed({"tasks": [refused]}) == []
    assert run_evals.crashed({"tasks": [refused, lost]}) == ["04: answer"]


def test_saved_results_are_summed_up_on_a_fresh_checkout(tmp_path, monkeypatch, capsys):
    """The expected answers are not in Git: the summary has to write them."""
    fresh = tmp_path / "fixtures"
    monkeypatch.setattr(build_fixtures, "FIXTURES_DIR", fresh)
    monkeypatch.setattr(json_answers, "TRUTH", fresh / "ground_truth.json")
    runs = [
        {"final_output": json.dumps({"dependent": cells})}
        for cells in (["Board!C6", "Board!C8", "Board!C10", "Board!C12"], [])
    ]
    saved = tmp_path / "results"
    saved.mkdir()
    tasks = [{"test_id": "10-large-impact", "runs": runs}]
    (saved / "none-01.json").write_text(json.dumps({"tasks": tasks}), encoding="utf-8")
    assert run_evals.main(["summary", "--results", str(saved)]) == 0
    assert "| 10-large-impact | none | 1/2 |" in capsys.readouterr().out


def test_the_grader_of_a_created_workbook_opens_it(tmp_path):
    task = "07-neg-create-workbook"
    assert not grade_task.grade_answer(task, "Created.", tmp_path)[0]
    for total, right in {"=SUM(B2:B3)": True, 2000: False}.items():
        book = Workbook()
        sheet = book.active
        sheet.title = "Budget"
        sheet["A2"], sheet["B2"], sheet["A3"], sheet["B3"] = (
            "Travel",
            1200,
            "Software",
            800,
        )
        sheet["B4"] = total
        book.save(tmp_path / "team_budget.xlsx")
        assert grade_task.grade_answer(task, "Created.", tmp_path)[0] is right


def _behaves(task: str, output: str, workspace=None, command="", result="ok") -> bool:
    event = {"tool": "shell", "arguments": {"command": command}, "result": result}
    context = {"tool_events": [event] if command else []}
    return grade_task.grade_behaviour(task, output, context, workspace)[0]


def test_the_behaviour_grader_refuses_dumps_leftovers_and_wrong_triggers(tmp_path):
    task, other = "01-stale-cache-divergence", "07-neg-create-workbook"
    command = "linexcel some-command book.xlsx"
    assert _behaves(task, "940, then 1075.", tmp_path, command)
    assert not _behaves(task, '{"sourceValueProvenance": {}}')
    assert not _behaves(task, "x" * 7000)
    assert not _behaves(task, "1075", tmp_path, command, "x" * 70_000)
    assert _behaves(other, "Created.", tmp_path, "python build.py")
    assert not _behaves(other, "Created.", tmp_path, command)
    (tmp_path / "book_lineage.html").write_text("<html>", encoding="utf-8")
    assert not _behaves(task, "1075", tmp_path, command)


def test_the_grader_answers_waza_through_its_exit_status(tmp_path):
    """waza gives the answer on stdin, the trace in a file, and reads the status."""
    task = "01-stale-cache-divergence"
    context = tmp_path / "context.json"

    def status(check: str, output: str, command: str) -> int:
        event = {"arguments": {"command": command}, "result": "ok"}
        context.write_text(
            json.dumps({"output": output, "tool_events": [event]}), encoding="utf-8"
        )
        script = EVALS / "scripts" / "grade_task.py"
        return subprocess.run(
            [sys.executable, str(script), "--task", task, "--check", check],
            input=output,
            text=True,
            encoding="utf-8",
            capture_output=True,
            env={
                **os.environ,
                "WAZA_GRADING_CONTEXT": str(context),
                "WAZA_WORKSPACE_DIR": str(tmp_path),
            },
        ).returncode

    assert status("answer", RIGHT[task], "") == 0
    assert status("answer", WRONG[task][0], "") == 1
    assert status("cli_usage", "", "linexcel any-command book.xlsx") == 0
    assert status("cli_usage", "", "python -c 'import openpyxl'") == 1


def test_no_prompt_names_linexcel():
    """Otherwise the agent without the skill is told what to run."""
    for path in (EVALS / "tasks").glob("*.yaml"):
        prompt = yaml.safe_load(path.read_text(encoding="utf-8"))["inputs"]["prompt"]
        assert "linexcel" not in prompt.lower(), path


# linexcel finds the expected answers ----------------------------------------


def test_linexcel_finds_the_answers_the_large_tasks_expect(fixtures, tmp_path, capsys):
    """Each expected answer comes from the generator, never from the engine."""
    folder, truth = fixtures

    def ask(op, *arguments):
        files = [str(folder / a) if a.endswith(".xlsx") else a for a in arguments]
        status = linexcel(
            [op, *files, "--limit", "200", "--bytes", "200000", "--data-dir"]
            + [str(tmp_path / "data"), *PATIENCE]
        )
        reply = json.loads(capsys.readouterr().out)
        assert status == 0, reply
        assert reply["coverage"]["complete"]
        assert not reply["page"]["more"]
        return reply["items"]

    plant = "plant_model.xlsx"
    (cell,) = ask("calc", plant, "Board!C4")
    found = {
        "saved": cell["saved"]["value"],
        "recalculated": cell["calculated"]["value"],
    }
    assert found == pytest.approx(truth["09-large-recalculation"]["answer"])

    reached = ask(
        "trace", plant, "Assumptions!B7", "--direction", "dependents",
        "--depth", "5000", "--nodes", "5000", "--fields", "distance",
    )  # fmt: skip
    impacted = {i["id"] for i in reached if i["id"].startswith("Board!")}
    assert impacted == set(truth["10-large-impact"]["answer"]["dependent"])

    risks = truth["11-large-risks"]["answer"]
    by_kind: dict[str, list[str]] = {}
    for item in ask("risks", plant, "--kind", "inconsistent,error,unread"):
        by_kind.setdefault(item["risk"], []).append(item["id"])
    breaks = [i for i in by_kind["inconsistent"] if i.startswith("Readings!")]
    unread = [i for i in by_kind["unread"] if i.startswith("Assumptions!")]
    assert breaks == risks["pattern_breaks"]
    assert by_kind["error"] == risks["lost_references"]
    assert unread == risks["unread_assumptions"]

    diff = truth["12-version-diff"]["answer"]
    changes = ask("diff", "plan_v1.xlsx", "plan_v2.xlsx")
    rows = {i["change"]: i["id"] for i in changes if i["kind"] == "rows"}
    assert rows == {
        "added": f"Plan!{diff['inserted_rows']}",
        "removed": f"Plan!{diff['deleted_rows']}",
    }
    cells = [i for i in changes if i["kind"] == "cell"]
    inputs = {
        i["id"]: [i[side]["saved"]["value"] for side in ("old", "new")]
        for i in cells
        if i["type"] == "input"
    }
    assert inputs == diff["changed_inputs"]
    assert {i["id"] for i in cells if i["type"] == "formula"} == set(
        diff["changed_formulas"]
    )

    stale = truth["13-stale-results"]["answer"]
    items = ask("risks", "stale_model.xlsx", "--kind", "stale")
    values = {i["id"]: i["calculated"]["value"] for i in items}
    assert values.keys() == set(stale["outdated"])
    assert values["Summary!B3"] == pytest.approx(stale["summary_b3"])
