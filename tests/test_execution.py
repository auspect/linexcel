"""Real subprocess tests: monkeypatch only worker workload, not supervision."""

import io
import json
import os
import subprocess
import sys

import pytest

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
