"""Names that linexcel 2.0 removes: each still works, and says what replaces it."""

import io
from dataclasses import replace

import pytest
from openpyxl import Workbook

from linexcel import ExecutionPolicy, LineageResult, analyze, analyzer
from linexcel.analyzer import analyze_workbook
from linexcel.contract import Code, QueryError


def workbook(cells, title="S"):
    book = Workbook()
    book.active.title = title
    for address, value in cells.items():
        book.active[address] = value
    stream = io.BytesIO()
    book.save(stream)
    return stream.getvalue()


SMALL = {"A1": 2, "B1": "=A1*3", "C1": "=B1+1", "A2": "=A1+10"}


def told(record, name):
    """The one warning about a name: in the caller's file, with its end of life."""
    (found,) = [w for w in record if name in str(w.message)]
    assert found.category is DeprecationWarning
    assert found.filename == __file__
    assert "will be removed in linexcel 2.0" in str(found.message)
    return str(found.message)


def test_the_live_engine_answers_and_recalculates():
    policy = ExecutionPolicy(isolated=False)
    result = analyze(workbook(SMALL), execution=policy)
    with pytest.warns(DeprecationWarning) as record:
        engine = result.engine
    assert "result.nodes" in told(record, "LineageResult.engine")
    shown = {n["addr"]: n["value"] for n in result.nodes if n["kind"] == "cell"}
    assert shown == {"B1": 6, "C1": 7, "A2": 12}
    assert {
        "B1": engine.get_value("S", 1, 2),
        "C1": engine.get_value("S", 1, 3),
        "A2": engine.get_value("S", 2, 1),
    } == shown
    engine.set_value("S", 1, 1, 5)
    assert engine.evaluate_cell("S", 1, 3) == 16
    with pytest.warns(DeprecationWarning):
        assert result.engine is engine


def test_the_live_engine_gives_no_result_for_what_calc_refuses():
    book = workbook({"A1": "=NoSheet!A1", "B1": "=IFERROR(A1,3)", "C1": "=1+1"})
    result = analyze(book, execution=ExecutionPolicy(isolated=False))
    with pytest.warns(DeprecationWarning):
        engine = result.engine
    assert engine.get_value("S", 1, 2) != 3
    assert engine.get_value("S", 1, 3) == 2


def test_an_isolated_result_has_no_live_engine():
    with pytest.warns(DeprecationWarning):
        assert analyze(workbook(SMALL)).engine is None
    # The order of the arguments it was built with is accepted too.
    given = LineageResult({"nodes": [], "edges": []}, "an engine", "an id")
    assert given.analysis_id == "an id"
    with pytest.warns(DeprecationWarning):
        assert given.engine == "an engine"


@pytest.mark.parametrize(
    "name, instead",
    [
        ("max_cells_per_sheet", "max_nodes_per_sheet"),
        ("max_chain_depth", "ExecutionPolicy(seconds=...)"),
        ("max_dense_cells", "ExecutionPolicy(memory_mb=...)"),
    ],
)
@pytest.mark.parametrize("entry", [analyze, analyze_workbook])
def test_the_old_limits_are_accepted(entry, name, instead):
    with pytest.warns(DeprecationWarning) as record:
        found = entry(
            workbook(SMALL),
            execution=ExecutionPolicy(isolated=False),
            **{name: 1_000},
        )
    said = told(record, name)
    assert instead in said
    # The two that bound nothing any more say it.
    assert ("no longer does anything" in said) == (name != "max_cells_per_sheet")
    graph = found["graph"] if entry is analyze_workbook else found.graph
    assert {n["addr"]: n["value"] for n in graph["nodes"] if n["kind"] == "cell"} == {
        "B1": 6,
        "C1": 7,
        "A2": 12,
    }


@pytest.mark.parametrize("entry", ["analyze", "analyze_workbook", "inspect_workbook"])
@pytest.mark.parametrize(
    "name", ["max_cells_per_sheet", "max_chain_depth", "max_dense_cells"]
)
@pytest.mark.parametrize(
    "value, error", [(-1, ValueError), (True, TypeError), ("2", TypeError)]
)
def test_invalid_limits_fail_before_the_workbook_is_read(entry, name, value, error):
    entry = analyze if entry == "analyze" else getattr(analyzer, entry)
    with pytest.raises(error, match=name):
        entry(b"not a workbook", **{name: value})


@pytest.mark.filterwarnings("ignore::DeprecationWarning")
@pytest.mark.parametrize(
    "most, drawn",
    [(0, set()), (1, {"A1"}), (2, {"A1", "B1"}), (4, {"A1", "B1", "C1", "A2"})],
)
def test_the_cell_limit_still_draws_the_first_cells_only(most, drawn):
    cells = {"A1": "=1+1", "B1": "=A1*3", "C1": "=B1+1", "A2": "=A1*3", "C3": "=A2"}
    result = analyze(
        workbook(cells),
        max_cells_per_sheet=most,
        execution=ExecutionPolicy(isolated=False),
    )
    found = {
        cell["addr"]
        for node in result.nodes
        if node["kind"] in {"cell", "group"}
        for cell in node["samples"] or [node]
    }
    assert found == drawn
    assert result.graph["meta"]["analysisLimits"]["cellsPerSheet"] == most
    (said,) = [w for w in result.warnings if "max_cells_per_sheet" in w]
    assert f"{len(cells) - len(drawn)} formulas" in said
    omitted = result.graph["meta"]["analysisCoverage"]["omissions"]
    assert {"reason": "cell_limit", "sheet": "S"}.items() <= omitted[0].items()


@pytest.mark.filterwarnings("ignore::DeprecationWarning")
def test_the_cell_limit_never_cuts_what_a_target_reads():
    data, policy = workbook({"A999": "=2+3"}), ExecutionPolicy(isolated=False)
    for execution in (policy, None):
        options = {"targets": ["S!A999"], "execution": execution}
        result = analyze(data, max_cells_per_sheet=1, **options)
        assert [node["value"] for node in result.nodes] == [5]
        with pytest.raises(ValueError, match="complete traced lineage"):
            analyze(data, max_cells_per_sheet=0, **options)


def test_memory_retries_show_saved_values_when_calculating_takes_too_much(monkeypatch):
    from linexcel.file_index import FileIndexes

    with pytest.warns(DeprecationWarning) as record:
        policy = ExecutionPolicy(memory_retries=2)
    assert "memory_mb" in told(record, "memory_retries")
    asked, report = [], FileIndexes.report

    def short_of_memory(files, index, question):
        asked.append((question["nodes"], question.get("savedOnly", False)))
        if len(asked) < 3:
            raise QueryError(
                "analyze", Code.LIMIT, "Out of memory.", "x", limit="--memory-mb"
            )
        return report(files, index, question)

    monkeypatch.setattr(FileIndexes, "report", short_of_memory)
    result = analyze(workbook(SMALL), execution=policy)
    assert asked == [(None, False), (2_000, True), (500, True)]
    nodes = {node.get("addr"): node for node in result.nodes}
    assert nodes["B1"]["formula"] == "=A1*3" and nodes["B1"]["value"] is None
    # It stays what it is: an analysis that a limit stopped.
    meta = result.graph["meta"]
    assert meta["execution"]["status"] == "memory_limit"
    assert any("Nothing was calculated" in said for said in result.warnings)
    (left,) = meta["analysisCoverage"]["omissions"]
    assert (left["phase"], left["reason"]) == ("results", "memory_limit")

    asked.clear()
    with pytest.warns(RuntimeWarning, match="Out of memory"):
        result = analyze(workbook(SMALL), execution=ExecutionPolicy())
    assert asked == [(None, False)] and result.nodes == []


def test_memory_retries_are_checked_and_only_warn_when_given(recwarn):
    policy = replace(ExecutionPolicy(seconds=5), memory_mb=2_000)
    assert policy.memory_retries is None and not recwarn.list
    for value, error in ((True, TypeError), ("1", TypeError), (3, ValueError)):
        with pytest.raises(error, match="memory_retries"):
            ExecutionPolicy(memory_retries=value)


def test_inspect_workbook_still_says_what_a_file_declares():
    book = Workbook()
    book.active.title = "Visible"
    book.active["B3"] = 1
    book.create_sheet("Far")["XFD1048576"] = "corner"
    book.create_sheet("Secret").sheet_state = "hidden"
    stream = io.BytesIO()
    book.save(stream)
    with pytest.warns(DeprecationWarning) as record:
        facts = analyzer.inspect_workbook(stream.getvalue(), max_chain_depth=3)
    assert "linexcel inspect" in told(record, "inspect_workbook")
    sheets = {sheet["name"]: sheet for sheet in facts["sheets"]}
    assert sheets["Visible"] | {"rows": 3, "cols": 2, "cells": 6} == sheets["Visible"]
    assert sheets["Visible"]["truncated"] is False
    assert sheets["Far"]["truncated"] is True and facts["densePathRefused"] is True
    assert sheets["Secret"]["state"] == "hidden"
    assert facts["declaredCells"] == sum(s["cells"] for s in facts["sheets"])
    assert facts["recoveryDepth"] == 3
    assert set(facts["ceilings"]) == {"cellsPerSheet", "nodesPerSheet", "denseCells"}
    assert facts["bytes"] == len(stream.getvalue()) and facts["sheetBytes"] > 0


def test_the_strings_of_the_old_viewer_are_still_given():
    from linexcel.i18n import UI_STRINGS, ui_payload

    with pytest.warns(DeprecationWarning) as record:
        strings = ui_payload("ja")
    assert "Translator" in told(record, "ui_payload")
    assert strings == {"en": UI_STRINGS["en"], "ja": UI_STRINGS["ja"]}
    with pytest.warns(DeprecationWarning), pytest.raises(ValueError, match="klingon"):
        ui_payload("klingon")
