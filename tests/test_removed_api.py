"""What linexcel 2.0 removed stays removed: a caller is told at once."""

import importlib

import pytest

import linexcel
from linexcel import i18n
from linexcel.execution import ExecutionPolicy


@pytest.mark.parametrize(
    "module",
    [
        "loader",
        "graph",
        "resolver",
        "sweep",
        "tables",
        "recovery",
        "progress",
        "excel_compat",
        "_deprecated",
    ],
)
def test_the_modules_of_the_old_analysis_are_gone(module):
    with pytest.raises(ModuleNotFoundError):
        importlib.import_module(f"linexcel.{module}")


@pytest.mark.parametrize(
    "name", ["max_cells_per_sheet", "max_chain_depth", "max_dense_cells"]
)
def test_the_deprecated_limits_of_analyze_are_refused(name):
    with pytest.raises(TypeError, match=name):
        linexcel.analyze(b"", **{name: 1})


def test_the_deprecated_names_are_gone():
    with pytest.raises(TypeError, match="memory_retries"):
        ExecutionPolicy(memory_retries=1)
    assert not hasattr(linexcel.LineageResult, "engine")
    assert not hasattr(i18n, "ui_payload")
    analyzer = importlib.import_module("linexcel.analyzer")
    assert not hasattr(analyzer, "inspect_workbook")


def test_a_result_takes_its_options_by_name():
    graph = {"nodes": [], "edges": [], "meta": {}}
    assert linexcel.LineageResult(graph, analysis_id="an-id").analysis_id == "an-id"


def test_the_positional_call_of_1_x_is_refused():
    """``LineageResult(graph, engine, analysis_id)`` must not take the id for data."""
    graph = {"nodes": [], "edges": [], "meta": {}}
    with pytest.raises(TypeError):
        linexcel.LineageResult(graph, None, "my-id")
    with pytest.raises(TypeError):
        linexcel.LineageResult(graph, "my-id")


def test_the_command_refuses_memory_retries(capsys):
    from linexcel import cli

    with pytest.raises(SystemExit) as stopped:
        cli.main(["analyze", "book.xlsx", "--memory-retries", "1"])
    assert stopped.value.code == 2
    assert "--memory-retries" in capsys.readouterr().err
