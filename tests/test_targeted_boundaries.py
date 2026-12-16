"""Targeted evaluation must keep its cost and side effects inside the closure."""

import io
from functools import partial

from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName

from linexcel import ExecutionPolicy
from linexcel import analyze as _analyze

analyze = partial(_analyze, execution=ExecutionPolicy(isolated=False))


def test_unrelated_defined_name_does_not_recalculate_its_formula():
    wb = Workbook()
    ws = wb.active
    ws.title = "S"
    ws["A1"] = 2
    ws["B1"] = "=A1*3"
    ws["C1"] = "=A1*100"
    wb.defined_names.add(DefinedName("Unrelated", attr_text="'S'!$C$1"))
    output = io.BytesIO()
    wb.save(output)

    result = analyze(output.getvalue(), targets=["S!B1"])

    assert "c:S!C1" not in {node["id"] for node in result.nodes}
    assert "n:Unrelated" not in {node["id"] for node in result.nodes}


def test_a_sparse_group_does_not_invent_blank_inputs_between_targets():
    wb = Workbook()
    ws = wb.active
    ws.title = "S"
    for address, value in {
        "A1": 2,
        "A2": "=30+40",
        "A3": 5,
        "B1": "=A1*2",
        "B2": "=A2*2",
        "B3": "=A3*2",
    }.items():
        ws[address] = value
    output = io.BytesIO()
    wb.save(output)

    result = analyze(output.getvalue(), targets=["S!B1", "S!B3"])
    ids = {node["id"] for node in result.nodes}
    assert "i:S!A1" in ids and "i:S!A3" in ids
    assert "i:S!A1:A3" not in ids
    assert "c:S!A2" not in ids


def test_targeted_query_provenance_keeps_only_the_relevant_query():
    from pathlib import Path

    result = analyze(Path("tests/fixtures/power_query.xlsx"), targets=["Loaded!A2"])
    queries = {node["label"] for node in result.nodes if node["kind"] == "query"}
    assert queries == {"BusyProducts"}


def test_a_used_defined_name_keeps_its_precedents():
    wb = Workbook()
    ws = wb.active
    ws.title = "S"
    ws["A1"] = 2
    ws["B1"] = "=Rate*3"
    wb.defined_names.add(DefinedName("Rate", attr_text="'S'!$A$1"))
    output = io.BytesIO()
    wb.save(output)
    result = analyze(output.getvalue(), targets=["S!B1"])
    ids = {node["id"] for node in result.nodes}
    assert {"n:Rate", "i:S!A1", "c:S!B1"} <= ids
    assert next(node for node in result.nodes if node["id"] == "c:S!B1")["value"] == 6
