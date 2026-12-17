"""Regressions for target parsing, chain diagnostics and value comparisons."""

import datetime
import io
from functools import partial

import pytest
from openpyxl import Workbook

from linexcel import ExecutionPolicy
from linexcel import analyze as _analyze
from linexcel.values import readings_agree

analyze = partial(_analyze, execution=ExecutionPolicy(isolated=False))


def test_quoted_target_is_evaluated_end_to_end():
    wb = Workbook()
    ws = wb.active
    ws.title = "Costs, FY26"
    ws["A1"] = "=2+3"
    buf = io.BytesIO()
    wb.save(buf)
    result = analyze(buf.getvalue(), targets=["'Costs, FY26'!A1"])
    assert next(n for n in result.nodes if n.get("formula"))["value"] == 5


def chain_graph(pairs):
    nodes = {nid: {"kind": "cell"} for pair in pairs for nid in pair}
    edges = {
        str(i): {"source": src, "target": dst, "kind": "dep"}
        for i, (src, dst) in enumerate(pairs)
    }
    return nodes, edges


@pytest.mark.parametrize(
    ("left", "right", "expected"),
    [
        (False, True, "differ"),
        (True, 1, "differ"),
        (0, False, "differ"),
        (True, True, "same"),
        (7, "seven", "differ"),
        ("7", 7, "differ"),
        (7, "7", "differ"),
        (1, 1.0, "same"),
        (1.0, 1.0 + 1e-10, "same"),
        ("6,7 €", "6.7 €", "format"),
    ],
)
def test_value_verdicts_respect_excel_types(left, right, expected):
    assert readings_agree(left, right, None) == expected


def test_date_serial_agreement_keeps_date_semantics():
    assert readings_agree(46023, datetime.date(2026, 1, 1), "2026-01-01") == "same"
    assert readings_agree(46023, "2026-01-01", "2026-01-01") == "same"
    assert readings_agree(46023, "2026-01-02", "2026-01-01") == "differ"
    assert readings_agree({"type": "Error", "kind": "Div"}, "#DIV/0!", None) == "same"
    assert (
        readings_agree(
            {"type": "Error", "kind": "Div"}, datetime.date(2026, 1, 1), None
        )
        == "differ"
    )


@pytest.mark.parametrize("formula", ['=INDIRECT("A2")', "=OFFSET(A1,1,0)"])
def test_a_target_is_traced_through_a_dynamic_reference(formula):
    wb = Workbook()
    ws = wb.active
    ws["A1"] = 2
    ws["A2"] = "=30+40"
    ws["B1"] = formula
    buf = io.BytesIO()
    wb.save(buf)
    result = analyze(buf.getvalue(), targets=["Sheet!B1"])
    values = {node["id"]: node["value"] for node in result.nodes}
    assert values["c:Sheet!A2"] == values["c:Sheet!B1"] == 70
    assert ("c:Sheet!A2", "c:Sheet!B1") in {
        (edge["source"], edge["target"]) for edge in result.edges
    }
