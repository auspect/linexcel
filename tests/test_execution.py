"""Real subprocess tests: monkeypatch only worker workload, not supervision."""

import io
import json
import os
import subprocess
import sys
import time
import warnings

import pytest
from openpyxl import Workbook

from linexcel import ExecutionPolicy, analyze
from linexcel.contract import Code, QueryError
from linexcel.execution import _failure_details, add_coverage


def workload(monkeypatch, code):
    real_popen = subprocess.Popen
    children = []

    def launch(args, **kwargs):
        # Use the real interpreter, process gate and parent Job/session.
        root = args[-1]
        script = (
            "import sys,time,json,os; from pathlib import Path; "
            "root=Path(sys.argv[1]);\n"
            "while not (root/'ready').exists(): time.sleep(.01)\n" + code
        )
        child = real_popen([sys.executable, "-c", script, root], **kwargs)
        children.append(child)
        return child

    monkeypatch.setattr(subprocess, "Popen", launch)
    return children


def test_the_graph_is_the_same_in_a_worker_and_in_this_process(lineage_excel):
    isolated = analyze(lineage_excel)
    execution = isolated.graph["meta"]["execution"]
    assert (execution["status"], execution["isolated"]) == ("completed", True)
    here = analyze(lineage_excel, execution=ExecutionPolicy(isolated=False))
    assert here.graph["meta"]["execution"]["isolated"] is False
    assert here.nodes == isolated.nodes
    assert here.edges == isolated.edges


@pytest.mark.parametrize("seconds", [-1, 0, float("inf"), float("nan"), True])
def test_invalid_budget_before_any_work(seconds):
    with pytest.raises((ValueError, TypeError)):
        ExecutionPolicy(seconds=seconds)


@pytest.mark.skipif(os.name != "nt", reason="Reproduced with Windows Job memory cap")
def test_a_calculation_past_its_memory_names_the_limit():
    from openpyxl import Workbook

    workbook = Workbook()
    workbook.active["A1"] = "=SUM(SEQUENCE(100000,100))"
    data = io.BytesIO()
    workbook.save(data)
    result = analyze(
        data.getvalue(), "big.xlsx", execution=ExecutionPolicy(memory_mb=128)
    )
    execution = result.graph["meta"]["execution"]
    assert execution["status"] == "memory_limit", execution
    error = execution["error"]
    assert (error["limit"], error["value"]) == ("--memory-mb", 128)
    # What is asked again is the workbook of the caller, with more memory.
    assert error["retry"][:3] == ["linexcel", "analyze", "big.xlsx"]
    assert "128" not in error["retry"]
    assert not result.nodes


@pytest.mark.parametrize(
    "stderr,kind",
    [
        ("thread '<unknown>' has overflowed its stack", "stack_overflow"),
        ("thread '<unnamed>' panicked at src/eval.rs:42:1:\nbad graph", "native_panic"),
        ("pyo3_runtime.PanicException: bad graph", "native_panic"),
        ("some formula contains memory allocation of 12 bytes failed", "unknown_exit"),
        ("", "unknown_exit"),
    ],
)
def test_crash_evidence_is_not_guessed(stderr, kind):
    assert _failure_details("crashed", 17, stderr)["kind"] == kind


@pytest.mark.skipif(os.name != "nt", reason="Windows exit codes")
@pytest.mark.parametrize(
    "code,kind",
    [
        (0xC00000FD, "stack_overflow"),
        (0xC0000005, "access_violation"),
        (0xC0000017, "memory_limit"),
        (0xC000012D, "memory_limit"),
        (0xC0000409, "native_abort"),
    ],
)
def test_windows_native_exit_codes(code, kind):
    for value in (code, code - 2**32):
        details = _failure_details("crashed", value, "")
        assert details["kind"] == kind
        assert details["exitCodeHex"] == f"0x{code:08X}"


@pytest.mark.skipif(os.name == "nt", reason="POSIX signals")
def test_sigkill_is_not_proof_of_oom():
    details = _failure_details("crashed", -9, "")
    assert details["signal"] == "SIGKILL"
    assert details["kind"] == "native_signal"


def stopped(code, status):
    """An analysis that an error stopped, as the command line receives it."""
    error = QueryError("analyze", code, "Stopped.", "calculation")
    graph = {
        "meta": {
            "execution": {"status": status, "error": error.to_dict()["error"]},
            "warnings": ["Stopped."],
            "stats": {},
        },
        "nodes": [],
        "edges": [],
    }
    return lambda *args, **kwargs: (graph, error)


def test_cli_diagnostics_excludes_graph_and_keeps_stdout_clean(
    monkeypatch, tmp_path, capsys
):
    from linexcel.cli import main

    monkeypatch.setattr(
        "linexcel.analyzer.analyze_file", stopped(Code.INTERNAL, "crashed")
    )
    path = tmp_path / "diagnostics.json"
    argv = ["analyze", "private.xlsx", "--no-html", "--diagnostics", str(path)]
    assert main(argv) == 1
    written = json.loads(path.read_text(encoding="utf-8"))
    assert written["status"] == "crashed" and "nodes" not in written
    assert capsys.readouterr().out == ""


def test_coverage_counts_nodes_without_extrapolating_groups():
    graph = {
        "meta": {},
        "nodes": [
            {
                "id": "group",
                "kind": "group",
                "count": 500,
                "value": 3,
                "valueSource": "engine",
                "cachedAgreement": "differ",
            },
            {"id": "file", "kind": "cell", "value": 4, "valueSource": "file"},
            {"id": "missing", "kind": "cell", "value": None},
        ],
    }
    add_coverage(graph)
    coverage = graph["meta"]["coverage"]
    assert coverage["totalNodes"] == 3
    assert coverage["categories"]["engine"]["count"] == 1
    assert coverage["categories"]["divergent"]["nodeIds"] == ["group"]


def test_range_samples_and_constants_are_not_missing_or_recalculated():
    graph = {
        "meta": {},
        "nodes": [
            {"id": "range", "kind": "input", "values": [{"value": 3}]},
            {"id": "constant", "kind": "input", "value": 3, "valueSource": "file"},
            {"id": "vba", "kind": "vba"},
            {
                "id": "group",
                "kind": "group",
                "value": 3,
                "valueSource": "engine",
                "cachedAgreement": "same",
                "groupCachedAgreement": "differ",
            },
        ],
    }
    add_coverage(graph)
    categories = graph["meta"]["coverage"]["categories"]
    assert categories["other"]["count"] == 3
    assert categories["unavailable"]["count"] == 0
    assert categories["engine"]["count"] == 1
    assert categories["divergent"]["nodeIds"] == ["group"]


@pytest.mark.ai
def test_timeout_overview_preserves_unknown_counts(lineage_excel):
    from linexcel.aidoc import build_workbook_dossier

    result = analyze(lineage_excel, execution=ExecutionPolicy(seconds=0.01))
    dossier = build_workbook_dossier(
        result.graph, context={"sheets": [{"name": "Sales"}]}
    )
    assert dossier["analysis"]["formula_cells"] is None
    assert dossier["sheets"][0]["formula_cells"] is None
    assert dossier["execution"]["status"] == "timed_out"


def test_cancelled_cli_does_not_start_optional_work(monkeypatch, tmp_path):
    import linexcel
    from linexcel.cli import main

    monkeypatch.setattr(
        "linexcel.analyzer.analyze_file", stopped(Code.CANCELLED, "cancelled")
    )

    def fail(*a, **k):
        pytest.fail("cancellation must not start another stage")

    monkeypatch.setattr(linexcel.LineageResult, "document", fail)
    monkeypatch.setattr(linexcel.LineageResult, "save_screenshots", fail)
    assert (
        main(
            [
                "analyze",
                str(tmp_path / "book.xlsx"),
                "--ai-docs",
                "--screenshots",
                str(tmp_path / "shots"),
            ]
        )
        == 130
    )


def _one_sheet():
    book = Workbook()
    for row in range(1, 10):
        book.active.cell(row, 1, row)
        book.active.cell(row, 2, f"=A{row}*2")
    stream = io.BytesIO()
    book.save(stream)
    return stream.getvalue()


def test_a_limit_that_leaves_nothing_warns_and_its_advice_works(monkeypatch):
    """The result has no nodes, as before: nobody should take it for a report."""
    from linexcel import file_index

    data = _one_sheet()
    with monkeypatch.context() as late:
        # All but four of the seconds of the build are gone when it starts.
        gone = 120 * file_index._INDEX_SHARE - 4
        late.setattr(file_index, "wall_clock", lambda: time.time() - gone)
        with pytest.warns(RuntimeWarning) as record:
            result = analyze(data, "long.xlsx")
    assert result.nodes == []
    assert result.graph["meta"]["execution"]["status"] == "timed_out"
    (found,) = record
    said = str(found.message)
    assert found.filename == __file__
    assert "long.xlsx" in said and "no nodes" in said and "120 s" in said
    # Spelled as Python does: no option of the command line.
    assert "ExecutionPolicy(seconds=3600)" in said and "--" not in said
    with warnings.catch_warnings():
        warnings.simplefilter("error")
        again = analyze(data, "long.xlsx", execution=ExecutionPolicy(seconds=3600))
    assert again.stats["totalFormulas"] == 9


@pytest.mark.parametrize(
    "given, retry, said",
    [
        (128, None, "leave memory_mb out of ExecutionPolicy"),
        (None, 4_096, "ExecutionPolicy(memory_mb=4096)"),
        (4_096, False, "ExecutionPolicy(memory_mb=4096) allowed"),
    ],
)
def test_the_warning_about_memory_says_what_allows_more(
    monkeypatch, given, retry, said
):
    from dataclasses import replace

    from linexcel.contract import Code, QueryError
    from linexcel.file_index import FileIndexes

    def short_of_memory(files, index, question):
        more = replace(files.request, memory_mb=retry or None)
        raise QueryError(
            "analyze",
            Code.LIMIT,
            "The calculation needed more memory than allowed.",
            "calculation",
            limit="--memory-mb",
            value=given or 2_048,
            unit="MiB",
            retry=None if retry is False else more,
        )

    monkeypatch.setattr(FileIndexes, "report", short_of_memory)
    with pytest.warns(RuntimeWarning) as record:
        analyze(_one_sheet(), execution=ExecutionPolicy(memory_mb=given))
    (found,) = record
    assert said in str(found.message)
    assert ("again" in str(found.message)) is (retry is not False)


@pytest.mark.parametrize(
    "given, limit, retry, advised",
    [
        (
            {"seconds": 90.5, "memory_mb": 4_096},
            "--seconds",
            {"seconds": 3_600},
            {"seconds": 3_600, "memory_mb": 4_096},
        ),
        (
            {"seconds": 600, "memory_mb": 2_048},
            "--memory-mb",
            {"memory_mb": 8_192},
            {"seconds": 600, "memory_mb": 8_192},
        ),
        # The default allows more than what was asked for.
        (
            {"seconds": 600, "memory_mb": 128},
            "--memory-mb",
            {"memory_mb": None},
            {"seconds": 600},
        ),
        (
            {"memory_mb": 4_096, "memory_retries": 0},
            "--seconds",
            {"seconds": 3_600},
            {"seconds": 3_600, "memory_mb": 4_096, "memory_retries": 0},
        ),
    ],
)
@pytest.mark.filterwarnings("ignore::DeprecationWarning")
def test_the_policy_advised_keeps_what_the_caller_had_set(
    monkeypatch, given, limit, retry, advised
):
    """It is pasted as it is: a value that it leaves out is lost."""
    from dataclasses import replace

    from linexcel.file_index import FileIndexes

    def stopped(files, index, question):
        raise QueryError(
            "analyze",
            Code.LIMIT,
            "Stopped.",
            "calculation",
            limit=limit,
            value=1,
            unit="",
            retry=replace(files.request, **retry),
        )

    monkeypatch.setattr(FileIndexes, "report", stopped)
    with pytest.warns(RuntimeWarning) as record:
        analyze(_one_sheet(), execution=ExecutionPolicy(**given))
    (found,) = [w for w in record if w.category is RuntimeWarning]
    advice = str(found.message).split("execution=")[1].removesuffix(".")
    assert eval(advice, {"ExecutionPolicy": ExecutionPolicy}) == ExecutionPolicy(
        **advised
    )


def test_a_limit_that_leaves_a_graph_does_not_warn(monkeypatch):
    """What is missing from it is in its own warnings, as before."""
    from linexcel.file_index import FileIndexes

    inner = FileIndexes._calculated

    def no_time(files, index, question):
        return inner(files, index, {**question, "until": 0, "stepsUntil": 0})

    monkeypatch.setattr(FileIndexes, "_calculated", no_time)
    with warnings.catch_warnings():
        warnings.simplefilter("error")
        result = analyze(_one_sheet())
    assert result.graph["meta"]["execution"]["status"] == "timed_out"
    assert result.nodes
