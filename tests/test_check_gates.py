"""CI and the commit hook run the same gates, through scripts/check.py only."""

import ast
import fnmatch
import importlib.util
import re
import tomllib
from pathlib import Path

import pytest
import yaml

ROOT = Path(__file__).parents[1]
WORKFLOWS = sorted((ROOT / ".github" / "workflows").glob("*.yml"))
SCRIPT = "scripts/check.py"


@pytest.fixture(scope="module")
def gates():
    spec = importlib.util.spec_from_file_location("check_gates", ROOT / SCRIPT)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module.GATES


def workflow(path: Path) -> dict:
    data = yaml.safe_load(path.read_text(encoding="utf-8"))
    # YAML 1.1 reads the bare key `on` as the boolean true.
    data["on"] = data.pop(True, data.get("on"))
    return data


def workflow_commands(path: Path) -> list[str]:
    return [
        step["run"]
        for job in workflow(path)["jobs"].values()
        for step in job.get("steps", [])
        if "run" in step
    ]


def prek_hooks() -> list[dict]:
    config = tomllib.loads((ROOT / "prek.toml").read_text(encoding="utf-8"))
    return [hook for repo in config["repos"] for hook in repo["hooks"]]


def commands() -> list[tuple[str, str]]:
    found = [(path.name, run) for path in WORKFLOWS for run in workflow_commands(path)]
    return found + [("prek.toml", hook["entry"]) for hook in prek_hooks()]


def lines(command: str) -> list[tuple[list[str], list[str]]]:
    """Per line, the words that run tools and the gate names given to the script."""
    split = []
    for line in command.splitlines():
        words = re.findall(r"[^\s'\"]+", line)
        at = words.index(SCRIPT) if SCRIPT in words else len(words)
        split.append((words[:at], words[at + 1 :]))
    return split


def gates_called(command: str) -> list[str]:
    return [name for _, names in lines(command) for name in names]


def signature(argv: tuple[str, ...]) -> list[str]:
    program, first, *_ = argv
    return [first] if program == "python" else [program, first]


def runs(command: str, sequence: list[str]) -> bool:
    return any(
        words[i : i + len(sequence)] == sequence
        for words, _ in lines(command)
        for i in range(len(words) - len(sequence) + 1)
    )


def test_ci_and_hook_run_gate_tools_only_through_the_script(gates):
    direct = [
        f"{source}: `{command.strip()}` runs `{' '.join(signature(gate.argv))}`"
        f" directly; call `uv run python {SCRIPT} {name}` instead"
        for source, command in commands()
        for name, gate in gates.items()
        if runs(command, signature(gate.argv))
    ]
    assert not direct, (
        f"Gate commands are defined once, in {SCRIPT}, so CI and the hook cannot"
        " drift apart:\n" + "\n".join(direct)
    )


def test_every_gate_named_in_ci_and_hook_exists(gates):
    unknown = [
        f"{source}: {name}"
        for source, command in commands()
        for name in gates_called(command)
        if name not in gates
    ]
    assert not unknown, f"Not a gate of {SCRIPT}: {unknown}"


def test_gate_hooks_run_on_every_commit():
    """Only a gate knows which files it reads; a hook pattern copy goes stale."""
    filtered = [
        hook["id"]
        for hook in prek_hooks()
        if gates_called(hook["entry"])
        and (
            not hook.get("always_run")
            or hook.get("pass_filenames", True)
            or hook.keys() & {"files", "exclude", "types", "types_or", "exclude_types"}
        )
    ]
    assert not filtered, (
        f"prek.toml hooks {filtered} filter the files that fire them. A gate of"
        f" {SCRIPT} decides its own inputs: set always_run = true and"
        " pass_filenames = false, with no files or types filter"
    )


def test_ci_runs_every_gate(gates):
    in_ci = {
        name
        for command in workflow_commands(ROOT / ".github" / "workflows" / "ci.yml")
        for name in gates_called(command)
    }
    assert in_ci == set(gates), (
        f"ci.yml must run every gate of {SCRIPT}; missing {set(gates) - in_ci}"
    )


@pytest.mark.parametrize("path", WORKFLOWS, ids=lambda path: path.name)
def test_pull_requests_are_checked_whatever_their_base(path):
    trigger = workflow(path)["on"]
    pull_request = trigger.get("pull_request") if isinstance(trigger, dict) else None
    assert not (pull_request or {}).keys() & {"branches", "branches-ignore"}, (
        f"{path.name}: a branch filter skips stacked pull requests; filter by"
        " `paths` or guard a deployment job with `if:` instead"
    )


def browser_arguments(command: str) -> list[str]:
    """The test files, patterns and node ids a pytest command selects."""
    words = re.findall(r"[^\s'\"]+", command)
    return [word for word in words if word.startswith("tests/")]


@pytest.mark.parametrize("path", WORKFLOWS, ids=lambda path: path.name)
def test_every_test_file_a_workflow_names_exists(path):
    """pytest ends at once on one that was deleted, and runs none of the others."""
    named = {
        word.split("::")[0]
        for command in workflow_commands(path)
        for word in browser_arguments(command)
    }
    gone = sorted(name for name in named if not list(ROOT.glob(name)))
    assert not gone, f"{path.name} runs tests that do not exist: {gone}"


def test_every_browser_test_runs_in_the_browser_job():
    """A browser test left out of `viewer-browser` never runs on slowed pages,
    and its reads of a page not yet finished go unseen: eight files were."""
    steps = workflow(ROOT / ".github" / "workflows" / "ci.yml")["jobs"][
        "viewer-browser"
    ]["steps"]
    selected = [arg for step in steps for arg in browser_arguments(step.get("run", ""))]
    # Playwright needed, a page opened, a browser launched, or the browser
    # fixture of another browser test borrowed; a test that only stands in for
    # Playwright does none of these.
    drives = re.compile(
        r"importorskip\(\s*[\"']playwright|\.new_page\(|sync_playwright\(\)"
        r"|^browser = \w+\.browser$|^from test_\w+ import [^\n]*\bbrowser\b",
        re.MULTILINE,
    )
    sources = {
        path.relative_to(ROOT).as_posix(): path.read_text(encoding="utf-8")
        for path in (ROOT / "tests").glob("test_*.py")
    }
    browser_files = sorted(
        name for name, text in sources.items() if drives.search(text)
    )
    whole = [arg for arg in selected if "::" not in arg]
    missing = []
    for name in browser_files:
        if any(fnmatch.fnmatch(name, arg) for arg in whole):
            continue
        # Chosen test by test: every test of the file that drives a browser.
        chosen = {arg.split("::")[1] for arg in selected if arg.split("::")[0] == name}
        tree = ast.parse(sources[name])
        missing += [
            f"{name}::{node.name}"
            for node in tree.body
            if isinstance(node, ast.FunctionDef)
            and node.name.startswith("test_")
            and drives.search(ast.get_source_segment(sources[name], node) or "")
            and node.name not in chosen
        ] or ([] if chosen else [name])
    assert not missing, (
        f"{missing} drive a browser, but the viewer-browser job of ci.yml does not"
        " run them: add them to its pytest command and to the one of AGENTS.md"
    )
    # The job leaves out the ai marker: a whole file under it would not run.
    ai = re.compile(r"^pytestmark\s*=.*\bmark\.ai\b", re.MULTILINE)
    marked = [name for name in browser_files if ai.search(sources[name])]
    assert not marked, f"{marked} are marked ai: the viewer-browser job skips them"
    agents = (ROOT / "AGENTS.md").read_text(encoding="utf-8")
    command = next(
        line for line in agents.splitlines() if "LINEXCEL_CPU_THROTTLE=4" in line
    )
    assert sorted(browser_arguments(command)) == sorted(selected), (
        "the AGENTS.md command for slowed browser tests does not list the files"
        " of the viewer-browser job of ci.yml"
    )
