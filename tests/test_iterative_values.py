"""Iteration limits are not convergence: keep unverified results out of reports."""

import io
import re
import zipfile

import pytest
from openpyxl import Workbook
from openpyxl.workbook.properties import CalcProperties

from linexcel.analyzer import analyze_workbook
from linexcel.engine import _open_workbook


def iterative_workbook(
    *, count=3, delta=0.001, iterate=True, cache=False, divergent=False, broken=False
):
    workbook = Workbook()
    workbook.calculation = CalcProperties(
        iterate=iterate, iterateCount=count, iterateDelta=delta
    )
    sheet = workbook.active
    sheet.title = "Model"
    # Financing and interest expense depend on one another; C1 uses the result.
    sheet["A1"] = "=B1+1" if divergent else "=100+B1/2"
    sheet["B1"] = "=A1" if divergent else "=A1*0.1"
    sheet["C1"] = "=A1-B1"
    sheet["D1"] = "=2+3"
    if broken:
        sheet["E1"] = "=IFERROR(NoSheet!A1,7)"
    original = io.BytesIO()
    workbook.save(original)
    if not cache:
        return original.getvalue()
    output = io.BytesIO()
    with zipfile.ZipFile(original) as source, zipfile.ZipFile(output, "w") as dest:
        for part in source.infolist():
            payload = source.read(part.filename)
            if part.filename == "xl/worksheets/sheet1.xml":
                for address, value in {"A1": 105, "B1": 10.5, "C1": 94.5}.items():
                    pattern = rf'(<c r="{address}"[^>]*><f>.*?</f>)<v(?:\s*/>|></v>)'
                    payload = re.sub(
                        pattern.encode(),
                        rf"\g<1><v>{value}</v>".encode(),
                        payload,
                    )
            dest.writestr(part, payload)
    return output.getvalue()


@pytest.mark.parametrize("targeted", [False, True])
@pytest.mark.parametrize("cache", [False, True])
@pytest.mark.parametrize("divergent", [False, True])
def test_iteration_cap_keeps_cycles_and_dependents_unverified(
    targeted, cache, divergent
):
    # delta=0.0001 ensures three passes stay uncapped neither from 0 nor from
    # the cached seed 105 (pass-3 delta is 0.000625 > 0.0001).
    graph = analyze_workbook(
        iterative_workbook(delta=0.0001, cache=cache, divergent=divergent),
        targets=["Model!C1", "Model!D1"] if targeted else None,
    )["graph"]
    nodes = {node.get("addr"): node for node in graph["nodes"] if node.get("formula")}
    for address, stored in {"A1": 105, "B1": 10.5, "C1": 94.5}.items():
        assert nodes[address]["value"] == (stored if cache else None)
        assert nodes[address].get("valueSource") == ("file" if cache else None)
        assert nodes[address]["steps"] is None
    assert nodes["D1"]["value"] == 5
    assert nodes["D1"]["valueSource"] == "engine"
    assert any("did not converge in 3" in w for w in graph["meta"]["warnings"])


def test_declared_iteration_count_and_delta_reach_the_engine():
    engine = _open_workbook(iterative_workbook(count=2, delta=0.00001), parallel=False)
    engine.evaluate_all()
    telemetry = engine.last_cycle_telemetry()
    assert telemetry.max_passes_single_scc == 2
    assert telemetry.capped_sccs == 1
    engine = _open_workbook(iterative_workbook(count=100, delta=1000), parallel=False)
    engine.evaluate_all()
    telemetry = engine.last_cycle_telemetry()
    assert telemetry.max_passes_single_scc <= 2
    assert telemetry.converged_sccs == 1


@pytest.mark.parametrize("targeted", [False, True])
def test_a_converged_declared_iteration_can_be_reported(targeted):
    graph = analyze_workbook(
        iterative_workbook(count=100, delta=0.000001),
        targets=["Model!C1"] if targeted else None,
    )["graph"]
    nodes = {node.get("addr"): node for node in graph["nodes"] if node.get("formula")}
    assert nodes["A1"]["value"] == pytest.approx(100 / 0.95, abs=0.000001)
    assert nodes["C1"]["valueSource"] == "engine"
    assert not any("did not converge" in w for w in graph["meta"]["warnings"])


def test_cached_seed_can_converge_within_declared_iterations():
    """formualizer 0.17.0 seeds circular formulas from cached values (#653)."""
    graph = analyze_workbook(
        iterative_workbook(count=3, delta=0.001, cache=True, divergent=False)
    )["graph"]
    nodes = {node.get("addr"): node for node in graph["nodes"] if node.get("formula")}
    assert nodes["A1"]["value"] == pytest.approx(105.263125, abs=1e-9)
    assert nodes["A1"]["valueSource"] == "engine"
    assert not any("did not converge" in w for w in graph["meta"]["warnings"])


def test_undeclared_iteration_does_not_approve_a_circular_result():
    data = iterative_workbook(count=100, iterate=False, cache=True)
    engine = _open_workbook(data, parallel=False)
    engine.evaluate_all()
    telemetry = engine.last_cycle_telemetry()
    assert telemetry.iterated_sccs == 0
    assert telemetry.live_cycles_witnessed >= 1

    graph = analyze_workbook(data)["graph"]
    node = next(node for node in graph["nodes"] if node.get("addr") == "A1")
    assert node["valueSource"] == "file"
    assert any(
        "without workbook iteration enabled" in w for w in graph["meta"]["warnings"]
    )


@pytest.mark.parametrize("targeted", [False, True])
def test_failed_evaluation_does_not_recover_a_cycle_as_a_number(targeted):
    graph = analyze_workbook(
        iterative_workbook(broken=True, divergent=True),
        targets=["Model!C1", "Model!D1", "Model!E1"] if targeted else None,
    )["graph"]
    nodes = {node.get("addr"): node for node in graph["nodes"] if node.get("formula")}
    assert nodes["A1"]["value"] is None
    assert nodes["C1"]["value"] is None
    assert nodes["A1"]["steps"] is None
    assert nodes["D1"]["value"] == 5
    assert nodes["E1"]["value"] == 7


def test_a_cycle_reaches_its_readers_through_ranges_columns_and_sheets():
    """Every reader of the cycle, direct or not, keeps its file reading."""
    workbook = Workbook()
    loop = workbook.active
    loop.title = "Loop"
    loop["A1"] = 3
    loop["E1"] = "=F1+1"
    loop["F1"] = "=E1+1"
    loop["G1"] = "=F1*2"
    loop["H1"] = "=SUM(E1:E5)"
    loop["J1"] = "=SUM(F:F)"
    loop["K1"] = "=A1*2"
    workbook.create_sheet("Next sheet")["A1"] = "=Loop!G1"
    workbook.create_sheet("Tab")["A1"] = "=SUM(Loop!E:E)+'Next sheet'!A1"
    stream = io.BytesIO()
    workbook.save(stream)
    graph = analyze_workbook(stream.getvalue())["graph"]
    sources = {
        (node["sheet"], node["addr"]): node.get("valueSource")
        for node in graph["nodes"]
        if node.get("formula")
    }
    readers = {("Loop", a) for a in ("E1", "F1", "G1", "H1", "J1")}
    readers |= {("Next sheet", "A1"), ("Tab", "A1")}
    assert {cell for cell, source in sources.items() if source != "engine"} == readers
    assert sources[("Loop", "K1")] == "engine"


@pytest.mark.parametrize("title", ["Données", "Data.1", "TRUE"])
def test_a_cycle_stays_located_on_a_sheet_the_engine_spells_its_own_way(title):
    """Only the cycle and its readers lose their reading, whatever the sheet name."""
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = title
    sheet["A1"] = 3
    sheet["E1"] = "=F1+1"
    sheet["F1"] = "=E1+1"
    sheet["G1"] = '=INDIRECT("A1")*2'
    sheet["K1"] = "=A1*2"
    stream = io.BytesIO()
    workbook.save(stream)
    graph = analyze_workbook(stream.getvalue())["graph"]
    sources = {
        node["addr"]: node.get("valueSource")
        for node in graph["nodes"]
        if node.get("formula")
    }
    assert sources["K1"] == "engine"
    assert {cell for cell, source in sources.items() if source != "engine"} == {
        "E1",
        "F1",
        "G1",
    }


def test_a_cycle_reaches_readers_through_let_and_lambda_locals_only():
    """A local bound to a cycle cell carries it; one bound elsewhere does not."""
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Loop"
    sheet["A1"] = 3
    sheet["E1"] = "=F1+1"
    sheet["F1"] = "=E1+1"
    sheet["G1"] = "=_xlfn.LET(_xlpm.x,F1,_xlpm.x*2)"
    sheet["H1"] = "=_xlfn.LET(_xlpm.Rate,A1,_xlpm.Rate*2)"
    sheet["I1"] = "=_xlfn.LAMBDA(_xlpm.v,_xlpm.v+1)(E1)"
    sheet["J1"] = "=_xlfn.LAMBDA(_xlpm.v,_xlpm.v+1)(A1)"
    stream = io.BytesIO()
    workbook.save(stream)
    graph = analyze_workbook(stream.getvalue())["graph"]
    nodes = {node["addr"]: node for node in graph["nodes"] if node.get("formula")}
    for address in ("E1", "F1", "G1", "I1"):
        assert nodes[address].get("valueSource") != "engine", address
    assert (nodes["H1"]["valueSource"], nodes["H1"]["value"]) == ("engine", 6)
    assert (nodes["J1"]["valueSource"], nodes["J1"]["value"]) == ("engine", 4)
