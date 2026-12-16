"""``trace``, ``links`` and ``calc``, driven as an agent drives them.

Expected sources, consumers and results are written by hand from the workbooks
built here; none comes from linexcel.
"""

import hashlib
import io
import itertools
import json
import re
import shutil
import sqlite3
import threading
import time
import tracemalloc
import zipfile
from concurrent.futures import ThreadPoolExecutor
from contextlib import closing
from dataclasses import replace
from types import SimpleNamespace

import pytest
from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.formula import ArrayFormula, DataTableFormula
from openpyxl.worksheet.table import Table
from test_agent_cli import DEFAULT_BYTES, DEFAULT_ITEMS, Agent, ids
from test_external import _link

from linexcel.contract import Code, QueryError, Request
from linexcel.lazy_store import NOT_ANALYZED, WorkbookIndex
from linexcel.queries import answer

WIDE = 300


def write(book, path, saved):
    """Save a workbook with the formula results given, as Excel would."""
    buffer = io.BytesIO()
    book.save(buffer)
    with zipfile.ZipFile(buffer) as source:
        parts = {name: source.read(name) for name in source.namelist()}
    for (sheet, cell), value in saved.items():
        name = f"xl/worksheets/sheet{book.sheetnames.index(sheet) + 1}.xml"
        kind = "e" if isinstance(value, str) else "n"
        text, count = re.subn(
            rf'<c r="{cell}"([^>]*)>(<f.*?</f>)<v ?/?>(?:</v>)?',
            rf'<c r="{cell}" t="{kind}">\2<v>{value}</v>',
            parts[name].decode(),
        )
        assert count == 1, cell
        parts[name] = text.encode()
    with zipfile.ZipFile(path, "w") as target:
        for name, part in parts.items():
            target.writestr(name, part)


def save_model(path, factor=2):
    book = Workbook()
    data = book.active
    data.title = "Data"
    for row in range(1, 6):
        data[f"A{row}"] = row
    data["B1"], data["B2"], data["B3"] = "=SUM(A1:A5)", f"=B1*{factor}", "=A3+1"
    data["C1"], data["C2"], data["C3"] = "=C2+1", "=C3", "=C1"
    data["C5"] = "=C5+1"
    data["D1"] = ArrayFormula("D1:D2", "=A1:A2*2")
    data["D2"], data["E1"] = 4, "=D2+1"
    out = book.create_sheet("Out put")
    out["A1"], out["A2"] = "=Data!B2", "=Rate*3"
    out["A3"], out["A4"] = "='[1]Rates'!A1+1", "=NoSheet!A1"
    out["A5"], out["A6"], out["A7"] = "=A1/A9", "=RAND()", '=FILTERXML(A8,"//a")'
    book.defined_names.add(DefinedName("Rate", attr_text="Data!$A$2"))
    book._external_links.append(_link("rates.xlsx", "Rates", {"A1": 7}))
    dynamic = book.create_sheet("Dyn")
    dynamic["A1"], dynamic["A2"], dynamic["A3"] = 42, 0, "A1"
    dynamic["B1"], dynamic["B2"] = "=OFFSET(A2,-1,0)", "=INDIRECT(A3)"
    dynamic["B3"] = '=INDIRECT("Data!A5")'
    local = book.create_sheet("Local")
    local["A1"] = 2
    local["B1"] = "=LET(Rate,A1,Rate*3)"
    local["B2"] = "=_xlfn.LET(_xlpm.Rate,A1,_xlpm.Rate*3)"
    local["B3"] = "=_xlfn.LET(_xlpm.f,_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1),_xlpm.f(A1))"
    rows = book.create_sheet("Rows")
    for value in ["Qty", 10, 20, 30]:
        rows.append([value])
    rows.add_table(Table(displayName="Lines", ref="A1:A4"))
    rows["C1"] = "=SUM(Lines[Qty])"
    saved = {("Data", "B1"): 15, ("Data", "B2"): 999, ("Data", "D1"): 2}
    saved |= {("Out put", "A3"): 8, ("Out put", "A5"): "#DIV/0!"}
    write(book, path, saved)


def save_fan(path):
    """One input with many consumers, and totals above them."""
    book = Workbook()
    sheet = book.active
    sheet.title = "Fan"
    sheet["A1"] = 1
    for row in range(1, WIDE + 1):
        sheet[f"B{row}"] = f"=$A$1*{row}"
    sheet["C1"] = f"=SUM(B1:B{WIDE})"
    sheet["D1"] = "=SUM(E1:E900)"
    for row in range(1, 901):
        sheet[f"E{row}"] = row
    sheet["E450"] = "=A1"
    book.save(path)


@pytest.fixture(scope="module")
def reader(tmp_path_factory):
    """An agent for the tests that change nothing."""
    folder = tmp_path_factory.mktemp("trace")
    save_model(folder / "book.xlsx")
    save_fan(folder / "fan.xlsx")
    rates = Workbook()
    rates.active.title = "Rates"
    rates.active["A1"] = 9
    (folder / "refs").mkdir()
    rates.save(folder / "refs" / "rates.xlsx")
    return Agent(folder)


@pytest.fixture
def agent(tmp_path):
    save_model(tmp_path / "book.xlsx")
    return Agent(tmp_path)


def items(reply):
    return {item["id"]: item for item in reply["items"]}


def distances(reply):
    return {item["id"]: item["distance"] for item in reply["items"]}


def trace(agent, ref, direction, *options):
    argv = ("trace", "book.xlsx", ref, "--direction", direction, "--limit", 200)
    return agent.run(*argv, *options)


# ---- where a value comes from, and where it goes -------------------------------


def test_sources_are_listed_by_distance_with_their_facts(reader):
    reply = reader.run("trace", "book.xlsx", "Data!B2")
    assert distances(reply) == {
        "Data!B2": 0,
        "Data!B1": 1,
        "Data!A1:A5": 2,
        **{f"Data!A{row}": 2 for row in range(1, 6)},
    }
    assert [item["distance"] for item in reply["items"]] == [0, 1, 2, 2, 2, 2, 2, 2]
    found = items(reply)
    assert found["Data!B2"]["formula"] == "=B1*2"
    assert found["Data!B2"]["saved"]["value"] == 999
    assert found["Data!B1"]["feeds"] == ["Data!B2"]
    assert found["Data!A1:A5"]["feeds"] == ["Data!B1"]
    assert found["Data!A1:A5"]["cells"] == 5
    assert found["Data!A3"]["feeds"] == ["Data!A1:A5"]
    assert found["Data!A3"]["saved"]["value"] == 3
    assert reply["coverage"]["complete"] is True


def test_a_cell_inside_a_range_reaches_the_formulas_that_read_the_range(reader):
    reply = trace(reader, "Data!A3", "dependents", "--depth", 3)
    assert distances(reply) == {
        "Data!A3": 0,
        "Data!A1:A5": 1,
        "Data!B1": 1,
        "Data!B3": 1,
        "Data!B2": 2,
        "'Out put'!A1": 3,
    }
    found = items(reply)
    assert found["Data!B1"]["reads"] == ["Data!A1:A5"]
    assert found["'Out put'!A1"]["reads"] == ["Data!B2"]


@pytest.mark.parametrize(
    "cell, reads",
    [
        ("Data!B1", {f"Data!A{row}" for row in range(1, 6)}),
        ("'Out put'!A1", {"Data!B2"}),
        ("'Out put'!A2", {"Data!A2"}),  # Through the name Rate.
        ("Rows!C1", {"Rows!A2", "Rows!A3", "Rows!A4"}),  # Through a table column.
        ("Dyn!B1", {"Dyn!A1", "Dyn!A2"}),  # Where OFFSET lands, and its start.
        ("Dyn!B2", {"Dyn!A1", "Dyn!A3"}),  # INDIRECT of an address in a cell.
        ("Dyn!B3", {"Data!A5"}),  # INDIRECT of an address in the formula.
        ("Local!B1", {"Local!A1"}),  # A local Rate hides the name Rate.
        ("Local!B2", {"Local!A1"}),
        ("Local!B3", {"Local!A1"}),
        ("Data!D1", {"Data!A1", "Data!A2"}),
        ("Data!D2", {"Data!D1"}),  # Filled by the array formula of D1.
    ],
)
def test_a_link_is_found_from_both_ends(reader, cell, reads):
    back = trace(reader, cell, "precedents", "--depth", 1)
    cells = {item["id"] for item in back["items"] if item["kind"] == "cell"}
    assert cells == reads | {cell}
    for source in reads:
        forward = trace(reader, source, "dependents", "--depth", 1)
        assert distances(forward)[cell] == 1


def test_a_local_name_is_not_the_workbook_name_it_hides(reader):
    reply = trace(reader, "Data!A2", "dependents", "--depth", 5)
    assert "'Out put'!A2" in ids(reply)
    assert not [cell for cell in ids(reply) if cell.startswith("Local!")]


def test_a_dynamic_reference_says_what_it_resolved_to(reader):
    found = items(reader.run("trace", "book.xlsx", "Dyn!B1"))
    assert found["Dyn!B1"]["resolved"] == [
        {"expression": "OFFSET(A2,-1,0)", "reference": "Dyn!A1"}
    ]
    assert found["Dyn!A1"]["saved"]["value"] == 42


def test_names_are_listed_between_a_formula_and_the_cells_they_mean(reader):
    found = items(reader.run("trace", "book.xlsx", "Out put!A2"))
    assert found["Rate"]["kind"] == "name"
    assert found["Rate"]["formula"] == "=Data!$A$2"
    assert found["Rate"]["distance"] == found["Data!A2"]["distance"] == 1


@pytest.mark.parametrize("direction", ["precedents", "dependents"])
@pytest.mark.parametrize(
    "start, members",
    [("Data!C1", {"Data!C1", "Data!C2", "Data!C3"}), ("Data!C5", {"Data!C5"})],
)
def test_a_cycle_is_reported_and_ends(reader, direction, start, members):
    for depth in (2, 5_000):
        reply = trace(reader, start, direction, "--depth", depth)
        assert set(ids(reply)) == members and len(reply["items"]) == len(members)
        for item in reply["items"]:
            assert item["boundary"] == ["cycle"]
        (warning,) = reply["warnings"]
        assert all(member in warning for member in members)
        assert reply["coverage"]["complete"] is True


def save_plain(path, cells):
    book = Workbook()
    book.active.title = "S"
    for address, value in cells.items():
        book.active[address] = value
    book.save(path)


def test_the_cells_of_a_starting_range_are_the_start(reader):
    reply = trace(reader, "Data!B1:B3", "precedents", "--depth", 1)
    found = distances(reply)
    assert {found[f"Data!B{row}"] for row in (1, 2, 3)} == {0}
    assert {found[f"Data!A{row}"] for row in range(1, 6)} == {1}
    assert reply["coverage"]["complete"] is True


def test_a_range_can_be_the_start(reader):
    reply = trace(reader, "Data!A3:A4", "dependents", "--depth", 1)
    assert {"Data!B1", "Data!B3"} <= set(ids(reply))
    assert "Data!B2" not in ids(reply)


def test_a_cell_the_file_does_not_have_is_still_an_answer(reader):
    reply = trace(reader, "Data!Z99", "dependents")
    (item,) = reply["items"]
    assert (item["id"], item["formula"]) == ("Data!Z99", None)
    assert item["saved"]["status"] == "absent"
    # Here a formula divides by the cell that is not there.
    reply = trace(reader, "Out put!A9", "dependents")
    assert ids(reply) == ["'Out put'!A9", "'Out put'!A5"]


# ---- where a trace stops, and what it does not know ----------------------------


def test_a_link_to_a_workbook_that_was_not_supplied_is_a_boundary(reader):
    reply = reader.run("trace", "book.xlsx", "Out put!A3")
    link = items(reply)["'[rates.xlsx]Rates'!A1"]
    assert link["workbook"] == "rates.xlsx" and link["distance"] == 1
    assert link["boundary"] == ["unresolved_external"]
    value = {"status": "present", "type": "number", "value": 7}
    assert link["saved"] == {**value, "source": "link_cache"}
    assert reply["coverage"]["complete"] is False
    assert "rates.xlsx" in " ".join(reply["coverage"]["reasons"])


def test_a_supplied_workbook_is_followed(reader):
    reply = reader.run("trace", "book.xlsx", "Out put!A3", "--refs-dir", "refs")
    link = items(reply)["'[rates.xlsx]Rates'!A1"]
    assert (link["workbook"], link["saved"]["value"]) == ("rates.xlsx", 9)
    assert "boundary" not in link
    assert reply["coverage"]["complete"] is True


def test_a_reference_to_nothing_is_unresolved_not_absent(reader):
    reply = reader.run("trace", "book.xlsx", "Out put!A4")
    item = items(reply)["NoSheet!A1"]
    assert item["kind"] == "unresolved"
    assert item["boundary"] == ["unsupported_reference"]
    assert reply["coverage"]["complete"] is False


def test_a_reference_that_cannot_be_resolved_leaves_both_directions_open(agent):
    book = Workbook()
    book.active.title = "S"
    book.active["A1"], book.active["B1"] = 1, '=INDIRECT(CONCAT("A",1))'
    book.active["C1"] = "=A1"
    book.save(agent.folder / "open.xlsx")
    reply = agent.run("trace", "open.xlsx", "S!B1")
    assert reply["items"][0]["boundary"] == ["unsupported_reference"]
    assert reply["items"][0]["notes"]
    assert reply["coverage"]["complete"] is False
    # B1 does read A1. Nothing here can say so, and the answer must not hide it.
    reply = agent.run("trace", "open.xlsx", "S!A1", "--direction", "dependents")
    assert ids(reply) == ["S!A1", "S!C1"]
    assert reply["coverage"]["complete"] is False
    assert "S!B1" in " ".join(reply["coverage"]["reasons"])
    # Nor can anything say that it stays inside the workbook and its sheet.
    for argv in (("links", "open.xlsx"), ("links", "open.xlsx", "--from", "S")):
        coverage = agent.run(*argv)["coverage"]
        assert coverage["complete"] is False
        assert "S!B1" in " ".join(coverage["reasons"])


def test_a_formula_that_cannot_be_parsed_may_read_anything(agent):
    save_plain(agent.folder / "odd.xlsx", {"A1": 1, "B1": "=A1", "B2": "=#ref!"})
    reply = agent.run("trace", "odd.xlsx", "S!B2")
    assert reply["items"][0]["boundary"] == ["unsupported_reference"]
    reply = agent.run("trace", "odd.xlsx", "S!A1", "--direction", "dependents")
    assert reply["coverage"]["complete"] is False
    assert "S!B2" in " ".join(reply["coverage"]["reasons"])


def test_a_result_of_a_what_if_table_is_not_an_input(agent):
    book = Workbook()
    book.active.title = "S"
    book.active["A1"], book.active["B1"] = 1, "=A1*2"
    book.active["A2"], book.active["A3"] = 5, 6
    book.active["B2"] = DataTableFormula(ref="B2:B3", r1="A1")
    book.active["B3"], book.active["C1"] = 12, "=B3+1"
    book.save(agent.folder / "table.xlsx")
    reply = agent.run("trace", "table.xlsx", "S!C1")
    assert items(reply)["S!B3"]["boundary"] == ["unsupported_reference"]
    assert reply["coverage"]["complete"] is False
    assert agent.error("calc", "table.xlsx", "S!B3", code=3)["code"] == "unsupported"


def test_what_lies_beyond_the_depth_is_said(reader):
    reply = trace(reader, "Data!A3", "dependents", "--depth", 1)
    assert items(reply)["Data!B1"]["boundary"] == ["depth"]
    assert "boundary" not in items(reply)["Data!B3"]
    assert reply["coverage"]["complete"] is False
    assert "--depth" in " ".join(reply["coverage"]["reasons"])
    reply = trace(reader, "Data!A3", "dependents", "--depth", 5)
    assert reply["coverage"] == {"complete": True, "scope": "dependents", "reasons": []}


def test_a_large_fan_stops_at_its_limit_and_says_which(reader):
    argv = ("trace", "fan.xlsx", "Fan!A1", "--direction", "dependents")
    pages = reader.drain(*argv, "--limit", 60)
    assert len(ids(*pages)) == len(set(ids(*pages))) == 200
    for page in pages:
        assert page["coverage"]["complete"] is False
        assert "--nodes" in " ".join(page["coverage"]["reasons"])
    pages = reader.drain(*argv, "--nodes", 2_000, "--limit", 200)
    expected = {"Fan!A1", "Fan!C1", "Fan!D1", "Fan!E450"}
    expected |= {f"Fan!B{row}" for row in range(1, WIDE + 1)}
    expected |= {f"Fan!B1:B{WIDE}", "Fan!E1:E900"}
    assert len(ids(*pages)) == len(expected) and set(ids(*pages)) == expected
    assert pages[0]["coverage"]["complete"] is True


def test_a_formula_a_stopped_build_did_not_analyze_is_not_called_sourceless(agent):
    agent.run("index", "book.xlsx")
    (path,) = (agent.folder / "data").rglob("index-*.sqlite")
    # What a build out of time leaves: the sheet read, B2 not analyzed.
    with WorkbookIndex(path, writable=True) as store:
        node = store["Data!B2"]
        node.update(dependencies=[], diagnostics=[NOT_ANALYZED])
        store.put(node)
        store.db.execute("DELETE FROM edges WHERE target='Data!B2'")
        store.db.execute(
            "UPDATE metadata SET value=json_set(value,'$.sheetDetails[0].status',"
            "'partial') WHERE key='meta'"
        )
        store.db.execute(
            "UPDATE metadata SET value=json_set(value,'$.stopped','--seconds',"
            "'$.stoppedAt',50) WHERE key='fileBuild'"
        )
        store.db.commit()
    error = agent.error("trace", "book.xlsx", "Data!B2", code=3)
    assert (error["code"], error["limit"]) == ("limit", "--seconds")
    # What was analyzed is still answered, and said to be incomplete.
    reply = agent.run("trace", "book.xlsx", "Data!B1")
    assert "Data!A3" in ids(reply) and reply["coverage"]["complete"] is False
    assert "Data!B1" in ids(agent.retry(error))


def test_a_large_range_is_one_item_and_its_formulas_are_followed(reader):
    reply = reader.run("trace", "fan.xlsx", "Fan!D1")
    assert distances(reply) == {
        "Fan!D1": 0,
        "Fan!E1:E900": 1,
        "Fan!E450": 1,
        "Fan!A1": 2,
    }
    assert items(reply)["Fan!E1:E900"]["cells"] == 900
    assert reply["coverage"]["complete"] is True


def test_a_walk_costs_what_its_limit_allows_not_what_the_workbook_holds(
    tmp_path, monkeypatch, capsysbinary
):
    """Counted in bytes allocated, so a busy machine changes nothing."""
    from linexcel.cli import main

    monkeypatch.chdir(tmp_path)
    peaks = []
    for rows in (1_000, 10_000):
        book = Workbook(write_only=True)
        sheet = book.create_sheet("Fan")
        sheet.append([1])
        for row in range(2, rows + 1):
            # Each reads the first cell, by itself and inside a longer range.
            sheet.append([row, f"=$A$1*{row}", f"=SUM($A$1:A{row})"])
        book.save(f"fan{rows}.xlsx")
        argv = ["trace", f"fan{rows}.xlsx", "Fan!A:A", "--direction", "dependents"]
        # The build is not what is measured: it ends, however slow the machine.
        argv += ["--data-dir", "data", "--seconds", "3600"]
        assert main(argv) == 0
        tracemalloc.start()
        try:
            assert main(argv) == 0
            peaks.append(tracemalloc.get_traced_memory()[1])
        finally:
            tracemalloc.stop()
    reply = json.loads(capsysbinary.readouterr().out.splitlines()[-1])
    assert "--nodes 200" in reply["coverage"]["reasons"][0]
    assert peaks[1] < 1.5 * peaks[0]


def test_one_reader_of_many_cells_does_not_hide_the_next(agent):
    cells = {f"A{row}": row for row in range(1, 1206)}
    cells["B1"] = "=" + "+".join(f"A{row}" for row in range(1, 1101))
    cells["C1"] = "=A1200*2"
    save_plain(agent.folder / "wide.xlsx", cells)
    argv = ("trace", "wide.xlsx", "S!A1:A1205", "--direction", "dependents")
    reply = agent.run(*argv)
    assert ids(reply) == ["S!A1:A1205", "S!B1", "S!C1"]
    assert reply["coverage"]["complete"] is True


def test_blanks_that_formulas_name_take_no_place_in_a_range(agent):
    cells = {"A20": 42, "B1": "=SUM(A1:A25)"}
    cells["C1"] = "=" + "+".join(f"A{row}" for row in range(1, 16))
    # 48 cells and 5 such blanks: few enough to be listed one by one.
    cells |= {f"E{row}": row for row in range(1, 49)}
    cells |= {"F1": "=SUM(E1:E60)", "G1": "=E50+E51+E52+E53+E54"}
    save_plain(agent.folder / "blanks.xlsx", cells)
    reply = agent.run("trace", "blanks.xlsx", "S!B1", "--nodes", 10)
    assert ids(reply) == ["S!B1", "S!A1:A25", "S!A20"]
    assert reply["coverage"]["complete"] is True
    reply = agent.run("trace", "blanks.xlsx", "S!F1", "--limit", 200)
    assert items(reply)["S!E1:E60"]["cells"] == 48
    assert len(reply["items"]) == 50


def test_a_trace_called_complete_is_the_whole_one(tmp_path):
    """At every limit: a smaller answer either says so or is the same."""
    cells = {f"A{row}": row for row in range(1, 41, 3)}
    cells |= {f"B{row}": f"=SUM(A1:A{row * 4})+A{row}" for row in range(1, 11)}
    cells |= {f"C{row}": f"=B{row}+A{row + 1}+A{row + 2}" for row in range(1, 11)}
    cells |= {"D1": "=SUM(B1:C10)", "D2": "=D1+SUM(A1:A60)", "D3": "=D2+E3+A40"}
    cells |= {"E1": "=E2", "E2": "=E1+C3", "E3": "=E1+A1"}
    save_plain(tmp_path / "mesh.xlsx", cells)
    data = str(tmp_path / "data")

    def ask(ref, direction, depth, nodes):
        request = Request("trace", str(tmp_path / "mesh.xlsx"), (ref,), data_dir=data)
        request = replace(request, direction=direction, depth=depth, nodes=nodes)
        reply = answer(replace(request, limit=200))
        return {item["id"] for item in reply.items}, reply.coverage.complete

    cut = 0
    for direction in ("precedents", "dependents"):
        for ref in ("S!D3", "S!A1", "S!A1:A40", "S!B1:C5", "S!E1"):
            whole, complete = ask(ref, direction, 60, 1_000)
            assert complete and not any("more" in item for item in whole)
            for depth, nodes in itertools.product(
                (1, 2, 3, 60), (*range(1, 20), 40, 90)
            ):
                found, complete = ask(ref, direction, depth, nodes)
                assert found <= whole
                assert not complete or found == whole, (ref, direction, depth, nodes)
                cut += not complete
    assert cut > 200


def test_links_between_the_cells_visited_have_room(agent):
    """11 nodes hold 30 links: an ordinary small model, not a limit."""
    cells = {f"A{row}": row for row in range(1, 6)}
    cells |= {f"B{row}": "=A1+A2+A3+A4+A5" for row in range(1, 6)}
    cells["C1"] = "=B1+B2+B3+B4+B5"
    save_plain(agent.folder / "dense.xlsx", cells)
    reply = agent.run("trace", "dense.xlsx", "S!C1", "--nodes", 11)
    assert len(reply["items"]) == 11 and reply["coverage"]["complete"] is True


# ---- pages ---------------------------------------------------------------------


def test_a_trace_is_one_bounded_page_by_default(reader):
    argv = ("trace", "fan.xlsx", "Fan!A1", "--direction", "dependents", *reader.data)
    done = reader.raw(*argv)
    assert len(done.stdout) <= DEFAULT_BYTES
    assert len(json.loads(done.stdout)["items"]) == DEFAULT_ITEMS
    assert reader.raw(*argv).stdout == done.stdout


@pytest.mark.parametrize("limits", [("--bytes", 900), ("--limit", 7)])
def test_pages_hold_unicode_whole_and_drain_without_gap_or_duplicate(agent, limits):
    book = Workbook()
    book.active.title = "Été 😀"
    book.active["A1"] = "prix: 12 €"
    for row in range(1, 31):
        book.active[f"B{row}"] = f'=A1&"{"é€😀" * (row % 9)}"'
    book.active["C1"] = "='Été 😀'!B1&\"€\""
    book.save(agent.folder / "wörk 😀.xlsx")
    argv = ("trace", "wörk 😀.xlsx", "Été 😀!A1", "--direction", "dependents")
    whole = agent.run(*argv, "--limit", 200)
    assert len(whole["items"]) == 32
    pages = agent.drain(*argv, *limits)
    assert len(pages) > 3
    assert [item for page in pages for item in page["items"]] == whole["items"]
    if "--bytes" in limits:
        for page in pages:
            line = json.dumps(page, ensure_ascii=False, separators=(",", ":"))
            assert len(line.encode()) + 1 <= 900


@pytest.mark.parametrize(
    "question",
    [
        ("trace", "Data!A3", "--direction", "dependents"),
        ("links",),
        ("links", "--from", "Data"),
    ],
)
def test_a_cursor_holds_for_one_question_on_one_version(agent, question):
    op, *rest = question
    argv = (op, "book.xlsx", *rest, "--limit", 1)
    cursor = agent.run(*argv)["page"]["cursor"]
    others = [("sheets", "book.xlsx")]
    if op == "trace":
        others += [(*argv, "--depth", 3), (*argv, "--nodes", 50)]
        others += [("trace", "book.xlsx", "Data!A3"), (*argv[:2], "Data!A4")]
    elif "--from" in question:
        others += [("links", "book.xlsx"), ("links", "book.xlsx", "--from", "Dyn")]
    for other in others:
        error = agent.error(*other, "--cursor", cursor, code=2)
        assert error["code"] == "invalid_cursor"
        assert agent.retry(error)["ok"]
    save_model(agent.folder / "book.xlsx", factor=3)
    error = agent.error(*argv, "--cursor", cursor, code=2)
    assert error["code"] == "stale_cursor"
    assert agent.retry(error)["ok"]


def test_a_trace_over_the_byte_limit_gives_the_command_that_reads_it(reader):
    argv = ("trace", "book.xlsx", "Data!B2", "--depth", 1, "--bytes", 400)
    error = reader.error(*argv, code=3)
    assert (error["limit"], error["value"]) == ("--bytes", 400)
    assert ids(reader.retry(error))[0] == "Data!B2"


# ---- links ---------------------------------------------------------------------


def test_links_name_the_other_workbooks_and_the_sheets_that_read_each_other(reader):
    reply = reader.run("links", "book.xlsx")
    book, *sheets = reply["items"]
    assert book == {
        "kind": "workbook",
        "id": "rates.xlsx",
        "path": "rates.xlsx",
        "supplied": False,
        "sheets": ["Rates"],
        "formulas": 1,
        "unresolved": 1,
        "example": "'Out put'!A3",
    }
    assert [(s["kind"], s["from"], s["to"]) for s in sheets] == [
        ("sheets", "Data", "Out put"),
        ("sheets", "Data", "Dyn"),
    ]
    assert [(s["formulas"], s["example"]) for s in sheets] == [
        (2, "'Out put'!A1"),  # And A2, through the name Rate.
        (1, "Dyn!B3"),
    ]
    assert reply["coverage"]["complete"] is True
    supplied = reader.run("links", "book.xlsx", "--refs-dir", "refs")["items"][0]
    assert (supplied["supplied"], supplied["unresolved"]) == (True, 0)


def test_links_from_one_place_list_each_formula_that_reads_it(reader):
    reply = reader.run("links", "book.xlsx", "--from", "RATES.xlsx")
    assert reply["items"] == [
        {
            "kind": "cell",
            "id": "'Out put'!A3",
            "formula": "='[1]Rates'!A1+1",
            "reads": ["'[rates.xlsx]Rates'!A1"],
        }
    ]
    pages = reader.drain("links", "book.xlsx", "--from", "data", "--limit", 1)
    found = {item["id"]: item["reads"] for page in pages for item in page["items"]}
    assert found == {
        "'Out put'!A1": ["Data!B2"],
        "'Out put'!A2": ["Rate"],
        "Dyn!B3": ["Data!A5"],
    }
    assert len(pages) == 3


def test_a_formula_with_one_source_missing_is_unresolved(agent):
    book = Workbook()
    book.active.title = "S"
    book.active["A1"] = "='[1]Rates'!A1+SUM('[1]Rates'!B:B)"
    book.active["A2"] = "='[1]Rates'!A1+'[1]Missing'!A1"
    book.active["A3"] = "='[1]Rates'!A1"
    book._external_links.append(_link("rates.xlsx", "Rates", {"A1": 7}))
    book.save(agent.folder / "mixed.xlsx")
    rates = Workbook()
    rates.active.title = "Rates"
    rates.active["A1"] = 9
    (agent.folder / "refs").mkdir()
    rates.save(agent.folder / "refs" / "rates.xlsx")
    (link,) = agent.run("links", "mixed.xlsx", "--refs-dir", "refs")["items"]
    assert (link["formulas"], link["unresolved"]) == (3, 2)


def test_an_error_kept_by_a_link_is_an_error(agent):
    book = Workbook()
    book.active.title = "S"
    book.active["A1"], book.active["A2"] = "='[1]Rates'!A1", "='[1]Rates'!A2"
    link = _link("rates.xlsx", "Rates", {"A1": "#N/A", "A2": "text"})
    link.externalBook.sheetDataSet.sheetData[0].row[0].cell[0].t = "e"
    book._external_links.append(link)
    book.save(agent.folder / "errors.xlsx")
    for cell, kind in {"A1": "error", "A2": "text"}.items():
        saved = agent.run("trace", "errors.xlsx", f"S!{cell}")["items"][1]["saved"]
        assert saved["type"] == kind and saved["source"] == "link_cache"


def test_a_formula_with_many_sources_stays_one_short_item(agent):
    book = Workbook()
    book.active.title = "S"
    book.create_sheet("T")["A1"] = "=" + "+".join(f"S!A{n}" for n in range(1, 41))
    book.save(agent.folder / "many.xlsx")
    (item,) = agent.run("links", "many.xlsx", "--from", "S")["items"]
    assert len(item["reads"]) == 11 and item["reads"][-1] == "30 more"


def test_a_workbook_without_links_has_an_empty_page(reader):
    reply = reader.run("links", "fan.xlsx")
    assert reply["items"] == [] and reply["coverage"]["complete"] is True
    assert reader.run("links", "fan.xlsx", "--from", "Fan")["items"] == []


def test_links_to_names_and_whole_columns_elsewhere_are_listed(agent):
    book = Workbook()
    book.active.title = "S"
    book.active["A1"] = "=SUM('[1]Rates'!A:A)"
    book.active["A2"] = "=[1]!Factor*2"
    book._external_links.append(_link("rates.xlsx", "Rates", {"A1": 7}))
    book._external_links.append(_link("unused.xlsx", "Other", {"A1": 7}))
    book.save(agent.folder / "names.xlsx")
    rates, unused = agent.run("links", "names.xlsx")["items"]
    assert (rates["formulas"], rates["unresolved"]) == (2, 2)
    assert (unused["id"], unused["formulas"]) == ("unused.xlsx", 0)
    reply = agent.run("links", "names.xlsx", "--from", "rates.xlsx")
    assert ids(reply) == ["S!A1", "S!A2"]


# ---- calc ----------------------------------------------------------------------


def test_calc_tells_a_stale_saved_value_from_a_fresh_one(reader):
    reply = reader.run("calc", "book.xlsx", "Data!B2")
    (item,) = reply["items"]
    assert (item["id"], item["formula"]) == ("Data!B2", "=B1*2")
    assert item["saved"]["value"] == 999
    assert item["calculated"] == {"status": "completed", "type": "number", "value": 30}
    assert item["comparison"] == "different"
    assert reply["coverage"]["complete"] is True


@pytest.mark.parametrize(
    "ref, kind, value, comparison",
    [
        ("Data!B1", "number", 15, "equal"),
        ("Out put!A5", "error", "#DIV/0!", "equal"),  # An Excel error is data.
        ("Out put!A2", "number", 6, "unknown"),  # No saved value to compare.
        ("Local!B1", "number", 6, "unknown"),
        ("Local!B2", "number", 6, "unknown"),
        ("Local!B3", "number", 3, "unknown"),
        ("Dyn!B1", "number", 42, "unknown"),
        ("Dyn!B3", "number", 5, "unknown"),
        ("Data!D2", "number", 4, "equal"),
    ],
)
def test_calc_gives_the_result_excel_would(reader, ref, kind, value, comparison):
    (item,) = reader.run("calc", "book.xlsx", ref)["items"]
    assert item["calculated"] == {"status": "completed", "type": kind, "value": value}
    assert item["comparison"] == comparison


def test_calc_reads_the_supplied_workbook(reader):
    argv = ("calc", "book.xlsx", "Out put!A3", "--refs-dir", "refs")
    (item,) = reader.run(*argv)["items"]
    assert (item["calculated"]["value"], item["saved"]["value"]) == (10, 8)
    assert item["comparison"] == "different"


def test_calc_has_nothing_to_do_for_a_cell_without_a_formula(reader):
    (item,) = reader.run("calc", "book.xlsx", "Data!A3")["items"]
    assert item["calculated"] == {"status": "no_formula"}
    assert item["saved"]["value"] == 3


def test_calc_says_when_a_result_changes_at_each_calculation(reader):
    (item,) = reader.run("calc", "book.xlsx", "Out put!A6")["items"]
    assert item["volatile"] is True


@pytest.mark.parametrize(
    "ref, formula, saved, said",
    [
        ("Out put!A7", '=FILTERXML(A8,"//a")', "absent", "FILTERXML"),
        ("Out put!A3", "='[1]Rates'!A1+1", "present", "rates.xlsx"),
        ("Out put!A4", "=NoSheet!A1", "absent", "NoSheet!A1"),
        ("Data!C1", "=C2+1", "absent", "Circular"),
    ],
)
def test_what_cannot_be_calculated_exits_3_with_what_is_known(
    reader, ref, formula, saved, said
):
    error = reader.error("calc", "book.xlsx", ref, code=3)
    assert error["code"] == "unsupported" and error["phase"] == "calculation"
    assert said in error["message"] and error["retry"] is None
    assert error["known"]["formula"] == formula
    assert error["known"]["saved"]["status"] == saved
    assert "calculated" not in error["known"]


def test_a_missing_function_below_the_cell_is_not_a_result_either(agent):
    book = Workbook()
    book.active.title = "S"
    book.active["A1"] = '=FILTERXML("<a/>","//a")'
    book.active["B1"] = "=IFERROR(A1,0)"
    book.save(agent.folder / "missing.xlsx")
    error = agent.error("calc", "missing.xlsx", "S!B1", code=3)
    assert "FILTERXML" in error["message"]


def stop_index(agent, name, change):
    """Make the index of a workbook what a build out of time would leave."""
    snapshot = agent.run("index", name)["snapshot"]
    key = hashlib.sha256(snapshot.encode()).hexdigest()[:32]
    (path,) = (agent.folder / "data" / "cli" / "indexes" / key).glob("index-*.sqlite")
    with WorkbookIndex(path, writable=True) as store:
        change(store)
        store.db.execute(
            "UPDATE metadata SET value=json_set(value,'$.stopped','--seconds',"
            "'$.stoppedAt',50) WHERE key='fileBuild'"
        )
        store.db.commit()


def test_only_what_the_stopped_build_left_out_asks_for_more_time(agent):
    cells = {"A1": '=FILTERXML("<a/>","//a")', "A2": "=A2+1", "A3": "='[1]R'!A1"}
    cells |= {"A4": "=NoSheet!A1", "A5": "=A6+1", "A6": "=1+1", "A7": "=A6+A2"}
    save_plain(agent.folder / "part.xlsx", cells)

    def change(store):
        node = store["S!A6"]
        node["diagnostics"] = [NOT_ANALYZED]
        store.put(node)

    stop_index(agent, "part.xlsx", change)
    reasons = {"A1": "FILTERXML", "A2": "Circular", "A4": "NoSheet!A1"}
    # A7 also reads A6, but more time would not break its circle.
    for cell, said in {**reasons, "A3": "not supplied", "A7": "Circular"}.items():
        error = agent.error("calc", "part.xlsx", f"S!{cell}", code=3)
        assert error["code"] == "unsupported" and error["retry"] is None, cell
        assert said in error["message"]
    error = agent.error("calc", "part.xlsx", "S!A5", code=3)
    assert (error["code"], error["limit"]) == ("limit", "--seconds")
    assert agent.retry(error)["items"][0]["calculated"]["value"] == 3


def test_calc_says_when_some_cells_gave_no_value(agent, monkeypatch, capsysbinary):
    """No formula known here does it with this engine: the worker's answer is set."""
    from linexcel import file_index
    from linexcel._process_budget import WorkerRun
    from linexcel.cli import main

    agent.run("index", "book.xlsx")

    def worker(_, root, **limits):
        result = {"status": "completed", "value": 30.0, "valueKind": "scalar"}
        result |= {"comparison": "different", "coverage": {"status": "partial"}}
        (root / "result.json").write_text(json.dumps({"result": result}), "utf-8")
        return WorkerRun(None, 0, False, {})

    monkeypatch.setattr(file_index, "supervise", worker)
    monkeypatch.chdir(agent.folder)
    assert main(["calc", "book.xlsx", "Data!B2", *agent.data]) == 0
    reply = json.loads(capsysbinary.readouterr().out)
    assert reply["items"][0]["calculated"]["value"] == 30
    assert reply["coverage"]["complete"] is False and reply["coverage"]["reasons"]


@pytest.mark.parametrize("spent, workers", [(30, 2), (60, 1)])
def test_the_index_and_the_calculation_share_the_time_allowed(
    agent, monkeypatch, capsysbinary, spent, workers
):
    """The build is made to last; a worker that cannot finish is not started."""
    from linexcel import file_index
    from linexcel.cli import main

    real, allowed, late = file_index.supervise, [], 0

    def slow(*argv, seconds, **limits):
        nonlocal late
        allowed.append(seconds)
        run = real(*argv, seconds=seconds, **limits)
        late = spent
        return run

    clock = SimpleNamespace(monotonic=lambda: time.monotonic() + late, sleep=time.sleep)
    monkeypatch.setattr(file_index, "time", clock)
    monkeypatch.setattr(file_index, "supervise", slow)
    monkeypatch.chdir(agent.folder)
    status = main(["calc", "book.xlsx", "Data!B2", *agent.data])
    reply = json.loads(capsysbinary.readouterr().out)
    assert len(allowed) == workers
    if workers == 2:
        assert status == 0 and allowed[1] <= 50 - spent
    else:
        assert status == 3 and reply["error"]["limit"] == "--seconds"


def test_calc_stops_at_its_time_limit_and_the_retry_works(agent):
    snapshot = agent.run("index", "book.xlsx")["snapshot"]
    for workbook in ("book.xlsx", "@" + snapshot):
        error = agent.error("calc", workbook, "Data!B2", "--seconds", 0.01, code=3)
        assert (error["code"], error["limit"]) == ("limit", "--seconds")
        assert error["phase"] == "calculation"
        assert agent.retry(error)["items"][0]["calculated"]["value"] == 30


def test_calc_out_of_memory_asks_for_more_until_there_is_no_more(
    agent, monkeypatch, capsysbinary
):
    from linexcel import file_index
    from linexcel._process_budget import WorkerRun
    from linexcel.cli import main

    snapshot = agent.run("index", "book.xlsx")["snapshot"]
    monkeypatch.chdir(agent.folder)

    def refused(_, root, **limits):
        (root / "stderr.txt").write_bytes(b"")
        return WorkerRun("memory_limit", 1, True, {})

    monkeypatch.setattr(file_index, "supervise", refused)
    for workbook in ("book.xlsx", "@" + snapshot):
        argv = ["calc", workbook, "Data!B2", "--memory-mb", "128", *agent.data]
        asked = []
        while argv:
            assert main(argv) == 3
            asked.append(sorted(argv))
            error = json.loads(capsysbinary.readouterr().out)["error"]
            assert (error["code"], error["limit"]) == ("limit", "--memory-mb")
            assert "calculation" in error["message"]
            argv = (error["retry"] or [None])[1:]
            assert sorted(argv) not in asked
        assert len(asked) > 1


class Waits(threading.Event):
    """What stops a request, which tells when the request waits for its turn."""

    def __init__(self):
        super().__init__()
        self.waiting = threading.Event()

    def wait(self, timeout=None):
        self.waiting.set()
        return super().wait(timeout)


@pytest.fixture
def meanwhile(monkeypatch):
    """Asks ``first``, then ``second`` while the worker of the first runs."""
    from linexcel import file_index

    real, workers, running = file_index.supervise, [], threading.Lock()

    def ask(first, second, once_waiting=lambda: None):
        second, replies = replace(second, cancelled=Waits()), []

        def supervise(*argv, **limits):
            workers.append(limits)
            assert running.acquire(blocking=False), "Two workers at once."
            try:
                if len(workers) == 1:
                    replies.append(pool.submit(answer, second))
                    assert second.cancelled.waiting.wait(60)
                    assert not replies[0].done()
                    once_waiting()
                return real(*argv, **limits)
            finally:
                running.release()

        monkeypatch.setattr(file_index, "supervise", supervise)
        with ThreadPoolExecutor(1) as pool:
            before = answer(first)
            return before, replies[0].result(), workers

    return ask


@pytest.mark.parametrize("first", ["calc", "index"])
def test_a_calculation_and_a_build_take_turns(agent, meanwhile, first):
    """They share one allowance of memory. The build replaces the very index
    that the calculation would read."""
    agent.run("index", "book.xlsx")
    book, data = str(agent.folder / "book.xlsx"), str(agent.folder / "data")
    calc = Request("calc", book, ("Data!B2",), data_dir=data)
    build = Request("index", book, data_dir=data, rebuild=True)
    if first == "calc":
        calculated, built, workers = meanwhile(calc, build)
    else:
        built, calculated, workers = meanwhile(build, calc)
    assert len(workers) == 2
    assert built.items[0]["reused"] is False
    assert calculated.items[0]["calculated"]["value"] == 30


def test_waiting_takes_nothing_from_the_time_of_a_calculation(
    agent, meanwhile, monkeypatch
):
    from linexcel import file_index

    agent.run("index", "book.xlsx")
    late = 0
    clock = SimpleNamespace(monotonic=lambda: time.monotonic() + late, sleep=time.sleep)
    monkeypatch.setattr(file_index, "time", clock)

    def long_after():
        nonlocal late
        late = 2_000

    book, data = str(agent.folder / "book.xlsx"), str(agent.folder / "data")
    build = Request("index", book, data_dir=data, rebuild=True)
    calc = Request("calc", book, ("Data!B2",), data_dir=data, seconds=3_600)
    _, reply, workers = meanwhile(build, calc, long_after)
    assert reply.items[0]["calculated"]["value"] == 30
    assert workers[1]["seconds"] > 3_000


def test_calc_needs_no_folder_of_builds(agent):
    """Nothing is left in it to keep: the indexes are elsewhere."""
    snapshot = agent.run("index", "book.xlsx")["snapshot"]
    for workbook in ("book.xlsx", "@" + snapshot):
        shutil.rmtree(agent.folder / "data" / "cli" / "builds")
        (item,) = agent.run("calc", workbook, "Data!B2")["items"]
        assert item["calculated"]["value"] == 30


def test_a_calculation_that_waited_too_long_says_for_what(agent, monkeypatch):
    from linexcel import file_index

    snapshot = agent.run("index", "book.xlsx")["snapshot"]
    real, errors = file_index.supervise, []

    def during(*argv, **limits):
        for workbook in ("book.xlsx", "@" + snapshot):
            argument = ("calc", workbook, "Data!B2", "--seconds", 0.1)
            errors.append(agent.error(*argument, code=3))
            # What is indexed is still read.
            assert agent.run("trace", workbook, "Data!B2")["ok"]
        return real(*argv, **limits)

    monkeypatch.setattr(file_index, "supervise", during)
    book, data = str(agent.folder / "book.xlsx"), str(agent.folder / "data")
    answer(Request("index", book, data_dir=data, rebuild=True))
    for error in errors:
        assert (error["code"], error["limit"]) == ("limit", "--seconds")
        assert error["phase"] == "waiting"
        assert "holds the data directory" in error["message"]
        assert agent.retry(error)["items"][0]["calculated"]["value"] == 30


def test_an_error_stays_within_the_byte_limit(agent):
    book = Workbook()
    book.active.title = "S"
    book.active["A1"] = f'=FILTERXML("{"é" * 200}","//a")&"{"é" * 200}"'
    book.save(agent.folder / "long.xlsx")
    done = agent.raw("calc", "long.xlsx", "S!A1", "--bytes", 600, *agent.data)
    assert done.returncode == 3 and len(done.stdout) <= 600
    assert json.loads(done.stdout)["error"]["known"]["id"] == "S!A1"


@pytest.mark.parametrize(
    "op, options",
    [
        ("trace", {"refs": ("S!A:A",), "direction": "dependents", "nodes": 5_000}),
        ("links", {}),
    ],
)
def test_a_question_cancelled_under_way_stops_there(agent, op, options):
    """Its thread would otherwise go on, and keep a server that was closed."""

    class Later(threading.Event):
        """Set once asked ten times: enough to open the index and write a page."""

        asked = 0

        def is_set(self):
            self.asked += 1
            return self.asked > 10

    book = Workbook(write_only=True)
    source, reader = book.create_sheet("S"), book.create_sheet("T")
    for row in range(1, 4_001):
        source.append([row])
        reader.append([f"=S!A{row}*2"])
    book.save(agent.folder / "wide.xlsx")
    path, data = str(agent.folder / "wide.xlsx"), str(agent.folder / "data")
    request = Request(op, path, data_dir=data, limit=1, **options)
    assert answer(request).items
    with pytest.raises(QueryError) as stopped:
        answer(replace(request, cancelled=Later()))
    assert stopped.value.code == Code.CANCELLED


# ---- requests ------------------------------------------------------------------


@pytest.mark.parametrize(
    "argv, code, retried",
    [
        (("trace", "book.xlsx"), "usage", False),
        (("trace", "book.xlsx", "Rate"), "usage", False),
        (("trace", "book.xlsx", "Nowhere!A1", "--depth", 3), "unknown_sheet", True),
        (("trace", "book.xlsx", "Data!A1", "--depth", 0), "usage", True),
        (("trace", "book.xlsx", "Data!A1", "--depth", 9_999), "usage", True),
        (("trace", "book.xlsx", "Data!A1", "--nodes", 9_999), "usage", True),
        (("trace", "book.xlsx", "Data!A1", "--direction", "up"), "usage", False),
        (("trace", "book.xlsx", "Data!A1", "--fields", "colour"), "usage", True),
        (("links", "book.xlsx", "--from", "nowhere.xlsx"), "usage", True),
        (("calc", "book.xlsx", "Data!A1:A3"), "usage", False),
        (("calc", "book.xlsx", "Nowhere!A1"), "unknown_sheet", True),
        (("calc", "absent.xlsx", "Data!A1"), "unreadable", False),
    ],
)
def test_a_request_that_cannot_work_exits_2(reader, argv, code, retried):
    error = reader.error(*argv, code=2)
    assert error["code"] == code and error["message"]
    assert bool(error["retry"]) is retried
    if retried:
        assert reader.retry(error)["ok"]


def test_an_index_of_an_earlier_version_is_not_read(agent):
    """It lacks what these questions need, and its workbook may be gone."""
    snapshot = agent.run("index", "book.xlsx")["snapshot"]
    (path,) = (agent.folder / "data").rglob("index-*.sqlite")
    with closing(sqlite3.connect(path)) as db:
        db.execute(
            "UPDATE metadata SET value=json_remove(value,'$.unknownReads') "
            "WHERE key='meta'"
        )
        db.execute(
            "UPDATE metadata SET value=json_remove(value,'$.content') "
            "WHERE key='fileBuild'"
        )
        db.commit()
    dependents = ("Data!A1", "--direction", "dependents")
    for op, *rest in (("links",), ("trace", *dependents), ("sheets",)):
        error = agent.error(op, "@" + snapshot, *rest, code=2)
        assert error["code"] == "unknown_snapshot"
    # Nor is it offered when the workbook cannot be indexed again.
    content = (agent.folder / "book.xlsx").read_bytes()
    (agent.folder / "book.xlsx").write_bytes(content[:-400])
    assert agent.run("links", "book.xlsx", code=2)["snapshot"] is None
    (agent.folder / "book.xlsx").write_bytes(content)
    assert agent.run("trace", "book.xlsx", *dependents)["ok"]


def test_the_workbook_is_never_written(agent):
    book = agent.folder / "book.xlsx"
    before = book.read_bytes(), book.stat().st_mtime_ns
    agent.run("trace", "book.xlsx", "Data!B2")
    agent.run("links", "book.xlsx")
    agent.run("calc", "book.xlsx", "Data!B2")
    assert (book.read_bytes(), book.stat().st_mtime_ns) == before
    assert sorted(p.name for p in agent.folder.iterdir()) == ["book.xlsx", "data"]


def test_a_range_with_a_computed_end_is_not_called_complete(tmp_path):
    """``INDEX(A:A,1):INDEX(C:C,2)`` reads column B, which neither end names."""
    book = Workbook()
    sheet = book.active
    for row in ((1, 2, 3), (4, 5, 6)):
        sheet.append(row)
    sheet["E1"] = "=SUM(INDEX(A1:A2,1):INDEX(C1:C2,2))"
    sheet["E2"] = "=SUM(A1:INDEX(C1:C2,2))"
    book.save(tmp_path / "book.xlsx")
    agent = Agent(tmp_path)
    for cell, first in (("Sheet!E1", "Sheet!A2"), ("Sheet!E2", "Sheet!A1")):
        reply = agent.run("trace", "book.xlsx", cell)
        assert reply["coverage"]["complete"] is False
        assert any(cell in reason for reason in reply["coverage"]["reasons"])
        assert first in {item["id"] for item in reply["items"]}
        error = agent.error("calc", "book.xlsx", cell, code=3)
        assert "one of which is computed" in error["message"]
