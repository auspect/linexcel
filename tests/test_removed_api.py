"""Public names of linexcel 1.23 that are gone: each is still found, and warns."""

import importlib
import io
import json
import re
import subprocess
import sys
import warnings

import pytest
from openpyxl import Workbook

from linexcel import ExecutionPolicy, _removed, analyze
from linexcel.cli import main
from linexcel.contract import Code, QueryError
from linexcel.external import ExternalBook

MODULES = sorted(_removed._MODULES)
NAMES = [(m, n) for m in sorted(_removed._INSTEAD) for n in _removed.removed_names(m)]
WORKING = {(m, n) for m, names in _removed._WORKING.items() for n in names}
GONE = {(m, n) for m, names in _removed._GONE.items() for n in names}


def workbook(cells):
    book = Workbook()
    book.active.title = "S"
    for address, value in cells.items():
        book.active[address] = value
    stream = io.BytesIO()
    book.save(stream)
    return stream.getvalue()


def lost(module, name):
    """The name as ``from linexcel.module import name`` finds it, and its warning."""
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        found = importlib.import_module(f"linexcel.{module}")
    with pytest.warns(DeprecationWarning) as record:
        value = getattr(found, name)
    (said,) = record
    assert said.filename == __file__
    assert str(said.message).startswith(f"linexcel.{module}.{name} is deprecated and ")
    assert "will be removed in linexcel 2.0: " in str(said.message)
    return value


def names_what_exists(advice):
    """Each option, command and dotted name that a warning advises is real."""
    from linexcel.cli import _build_parser

    commands = _build_parser()._subparsers._group_actions[0].choices
    for command in re.findall(r"run linexcel (\w+)", advice):
        assert command in commands
    for path in re.findall(r"linexcel\.[a-z_.]+\w+", advice):
        module, _, name = path.rpartition(".")
        assert hasattr(importlib.import_module(module), name), path


@pytest.mark.parametrize("name", MODULES)
def test_a_removed_module_still_imports_and_says_what_replaces_it(name):
    # A new process: the warning of an import is given once.
    code = f"import warnings; warnings.simplefilter('always'); import linexcel.{name}"
    ran = subprocess.run(
        [sys.executable, "-c", code], capture_output=True, text=True, check=True
    )
    said = f"The module linexcel.{name} is deprecated and will be removed in linexcel "
    assert f"<string>:1: DeprecationWarning: {said}2.0: " in ran.stderr
    assert _removed._MODULES[name] in ran.stderr


def test_linexcel_itself_uses_none_of_them():
    code = "import linexcel, linexcel.cli, linexcel.web, linexcel.result"
    flag = "error::DeprecationWarning:linexcel"
    subprocess.run([sys.executable, "-W", flag, "-c", code], check=True)
    for name in MODULES:
        code += f"; import sys; assert 'linexcel.{name}' not in sys.modules"
    subprocess.run([sys.executable, "-c", code], check=True)


@pytest.mark.parametrize("module, name", NAMES)
def test_a_removed_name_is_found_and_says_what_replaces_it(module, name):
    value = lost(module, name)
    names_what_exists(
        _removed._PRECISELY.get(f"{module}.{name}", _removed._INSTEAD[module])
    )
    if (module, name) in GONE:
        with pytest.raises(NotImplementedError, match=f"linexcel.{module}.{name} no"):
            value(b"", [], anything=1)
        assert not isinstance(1, value)
    elif (module, name) in WORKING:
        assert callable(value)
    else:
        assert value


def test_a_name_that_never_was_is_still_refused():
    import linexcel.external as external

    with pytest.raises(AttributeError, match="no attribute 'never_was'"):
        _ = external.never_was
    with pytest.raises(ImportError, match="never_was"):
        exec("from linexcel.refs import never_was")


def test_the_loader_still_reads_the_saved_values():
    import datetime

    day = datetime.datetime(2024, 1, 2)
    data = workbook(
        {"A1": 2, "B1": "text", "C1": day, "A2": "#N/A", "B3": datetime.timedelta(2)}
    )
    load = lost("loader", "load_cached_values")
    found = load(data)
    assert isinstance(found, lost("loader", "CachedValues"))
    assert [found.get("S", 1, c) for c in (1, 2, 3, 4)] == [2, "text", day, None]
    assert type(found.get("S", 1, 1)) is float
    assert found.is_date("S", 1, 3) and not found.is_date("S", 3, 2)
    assert found.is_temporal("S", 3, 2) and not found.is_temporal("S", 1, 1)
    assert found.is_error("S", 2, 1) and not found.is_error("S", 1, 2)
    assert len(found) == 5 and found.epoch_1904 is False

    said = []
    cut = load(data, said, max_cells_per_sheet=4)
    assert cut.truncated_sheets == {"S"} and "first 4 cells" in said[0]
    assert cut.get("S", 1, 3) == day and cut.get("S", 3, 2) is None
    # The rectangle that the sheet declares, whatever it holds.
    declared = lost("loader", "declared_cells")
    assert declared(workbook({"B2": 1, "C4": 1})) == 12
    assert declared(b"not a workbook") == 0


def test_the_values_of_a_linked_workbook_are_still_read(tmp_path):
    (tmp_path / "Rates.xlsx").write_bytes(workbook({"A1": 5, "B2": "#N/A"}))
    read = lost("external", "read_workbook_values")
    values = read(tmp_path / "Rates.xlsx")
    assert values == {("S", 1, 1): 5, ("S", 2, 2): "#N/A"}
    assert type(values["S", 2, 2]).__name__ == "SpreadsheetError"
    (tmp_path / "Large.xlsx").write_bytes(workbook({"XFD13": 1}))
    with pytest.raises(ValueError, match="ceiling of 200,000 cells"):
        read(tmp_path / "Large.xlsx")
    with pytest.raises(ValueError, match="declares a used range of 4 cells"):
        read(tmp_path / "Rates.xlsx", max_dense_cells=3)

    known = ExternalBook("1", "Rates.xlsx", "Rates.xlsx", cached={("S", 9, 9): 1})
    absent = ExternalBook("2", "Absent.xlsx", "Absent.xlsx")
    said = []
    lost("external", "resolve_books")({"1": known, "2": absent}, tmp_path, said)
    (missing,) = said
    assert "Absent.xlsx" in missing and known.path == tmp_path / "Rates.xlsx"
    with pytest.warns(DeprecationWarning, match="ExternalBook.resolved") as record:
        assert known.resolved and not absent.resolved
    assert {w.filename for w in record} == {__file__}
    with pytest.warns(DeprecationWarning, match="ExternalBook.value is") as record:
        assert known.value("S", 1, 1) == (5, "external")
        assert known.value("S", 9, 9) == (1, "external-cache")
        assert known.value("S", 8, 8) == (None, None)
    assert {w.filename for w in record} == {__file__}


def test_a_reference_is_still_stretched_over_a_copied_formula():
    from linexcel.refs import parse_ref_detailed

    stretch = lost("refs", "stretch_ref")
    for written, read in (
        ("S!A2", "S!A2:B9"),
        ("S!$A$2", "S!A2"),
        ("S!A$2:A2", "S!A2:B9"),
        ("S!A5:A$5", "S!A5:B12"),
    ):
        area = stretch(parse_ref_detailed(written), 2, 3, (2, 9), (3, 4))
        assert area.to_a1() == read


def test_the_small_helpers_still_answer():
    qualify = lost("rewrite", "qualify_sheet")
    assert qualify("=SUM(A1:A3)+T!B1", "My S") == "=SUM('My S'!A1:A3)+T!B1"
    default = lost("limits", "limit_or_default")
    assert default("n", None, 7) == 7 and default("n", 0, 7) == 0
    with pytest.raises(ValueError, match="n must be"):
        default("n", -1, 7)
    count = lost("report_table", "count")
    assert (count(1, "cell", "cells"), count(2, "cell", "cells")) == (
        "1 cell",
        "2 cells",
    )
    data = workbook({"A1": 1, "A2": "=A1", "A3": "=A2"})
    assert lost("structure", "count_formulas")(data) == 2
    assert lost("structure", "sheet_bytes")(data) > 100
    assert lost("structure", "estimate_seconds")(data) is None


def test_the_old_entry_points_still_analyze(tmp_path):
    run = lost("execution", "run_isolated")
    data = workbook({"A1": 2, "B1": "=A1*3"})
    found = run(data, {"filename": "b.xlsx"}, ExecutionPolicy(isolated=False))
    values = {n.get("addr"): n["value"] for n in found["graph"]["nodes"]}
    assert values["B1"] == 6 and found["engine"] is None and found["analysisId"]

    addin = lost("macros", "analyze_macro_addin")
    source = "tests/fixtures/macros.xlsm"
    with open(source, "rb") as file:
        found = addin(file.read(), "macros.xlam")
    assert found["graph"]["meta"]["stats"]["vbaModules"] > 0
    assert found["graph"]["meta"]["macroOnly"] is True
    with pytest.raises(ValueError, match="macro-only"):
        addin(b"", "macros.xlam", targets=["S!A1"])


# --memory-retries -----------------------------------------------------------


@pytest.mark.parametrize("retries", ["0", "2"])
def test_memory_retries_only_warns_on_stderr(tmp_path, capsys, retries):
    path = tmp_path / "book.xlsx"
    path.write_bytes(workbook({"A1": 2, "B1": "=A1*3"}))
    common = ["analyze", str(path), "--no-html", "--json", "-"]
    common += ["--data-dir", str(tmp_path / "data")]
    assert main(common) == 0
    plain = capsys.readouterr()
    assert main([*common, "--memory-retries", retries]) == 0
    given = capsys.readouterr()
    (said,) = [x for x in given.err.splitlines() if "--memory-retries" in x]
    assert "deprecated and will be removed in linexcel 2.0" in said
    assert "--memory-mb" in said and "--memory-retries" not in plain.err

    def answer(out):
        graph = json.loads(out)
        # They tell one run from another.
        del graph["meta"]["execution"], graph["meta"]["analyzedAt"]
        return graph

    assert answer(given.out) == answer(plain.out)
    assert set(json.loads(given.out)["meta"]["execution"]) == set(
        json.loads(plain.out)["meta"]["execution"]
    )


def test_the_command_to_run_next_leaves_memory_retries_out(tmp_path, capsys):
    path = tmp_path / "book.xlsx"
    path.write_bytes(workbook({"A1": 2}))
    options = ["--memory-retries=1", "--seconds", "0.001", "--no-html"]
    assert main(["analyze", str(path), *options, "--data-dir", str(tmp_path / "d")])
    (again,) = [
        line for line in capsys.readouterr().err.splitlines() if "retry: " in line
    ]
    assert "--seconds" in again and "--memory-retries" not in again


# meta.execution -------------------------------------------------------------

OLD_FIELDS = {
    "completedPhases",
    "diagnostic",
    "diagnosticTruncated",
    "engineAvailable",
    "exitCode",
    "failure",
    "memoryLimitMiB",
    "operation",
    "phase",
    "phaseMetrics",
}


def test_a_completed_analysis_has_the_old_fields():
    meta = analyze(workbook({"A1": 2, "B1": "=A1*3"})).graph["meta"]
    execution = meta["execution"]
    assert OLD_FIELDS <= set(execution)
    assert execution["memoryLimitMiB"] == execution["memoryBudgetMiB"] > 0
    assert execution["phase"] == execution["completedPhases"][-1] == "graph"
    seconds = {k: v["elapsedSeconds"] for k, v in execution["phaseMetrics"].items()}
    assert seconds.items() <= execution["phaseSeconds"].items()
    assert list(seconds) == execution["completedPhases"]
    assert execution["exitCode"] == 0 and execution["engineAvailable"] is False
    assert execution["failure"] is execution["operation"] is None
    assert execution["diagnostic"] == "" and not execution["diagnosticTruncated"]
    assert not {"attempts", "recovery"} & set(execution)
    limits = meta["analysisLimits"]
    assert [limits[x] for x in ("cellsPerSheet", "denseCells", "recoveryDepth")] == [
        None
    ] * 3
    assert meta["engineCapabilities"]["definedNames"] == []

    policy = ExecutionPolicy(isolated=False)
    here = analyze(workbook({"A1": 2}), execution=policy).graph["meta"]["execution"]
    assert here["engineAvailable"] is True and "failure" not in here


def test_a_stopped_analysis_has_the_old_fields():
    with pytest.warns(RuntimeWarning):
        result = analyze(workbook({"A1": 2}), execution=ExecutionPolicy(seconds=0.001))
    execution = result.graph["meta"]["execution"]
    assert OLD_FIELDS <= set(execution)
    error = execution["error"]
    assert execution["failure"] == {"kind": "timed_out", "summary": error["message"]}
    assert execution["phase"] == error["phase"] and execution["exitCode"] is None
    assert result.graph["meta"]["sourceEvidence"] == {}


def test_a_worker_that_died_gives_its_errors_and_its_exit_code(monkeypatch):
    from linexcel.file_index import FileIndexes

    died = {
        "kind": "stack_overflow",
        "message": "Native stack overflow.",
        "diagnostic": "thread 'main' has overflowed its stack",
        "exitCode": 3221225725,
    }

    def crash(files, index, question):
        raise files._failed(died, "calculation")

    monkeypatch.setattr(FileIndexes, "report", crash)
    with pytest.warns(RuntimeWarning):
        execution = analyze(workbook({"A1": 2})).graph["meta"]["execution"]
    assert execution["status"] == "crashed"
    assert execution["failure"] == {"kind": died["kind"], "summary": died["message"]}
    assert execution["diagnostic"] == died["diagnostic"]
    assert execution["exitCode"] == died["exitCode"]
    assert "worker" not in execution["error"]


def test_the_attempts_of_memory_retries_are_told(monkeypatch):
    from linexcel.file_index import FileIndexes

    report = FileIndexes.report

    def short_of_memory(files, index, question):
        if not question.get("savedOnly"):
            raise QueryError(
                "analyze", Code.LIMIT, "Out of memory.", "x", limit="--memory-mb"
            )
        return report(files, index, question)

    monkeypatch.setattr(FileIndexes, "report", short_of_memory)
    with pytest.warns(DeprecationWarning):
        policy = ExecutionPolicy(memory_retries=2)
    result = analyze(workbook({"A1": 2, "B1": "=A1"}), execution=policy)
    execution = result.graph["meta"]["execution"]
    assert execution["status"] == execution["failure"]["kind"] == "memory_limit"
    assert execution["attempts"] == [
        {"status": "memory_limit", "mode": "analysis"},
        {"status": "completed", "mode": "source_only", "nodes": 2_000},
    ]
    assert execution["recovery"] == {
        "status": "completed",
        "mode": "source_only",
        "recalculated": False,
    }
