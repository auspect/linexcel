"""Formulas that read a workbook not supplied, from the values Excel kept of it.

A file keeps the values it last read of the workbooks it links to. ``calc`` and
``analyze`` calculate from them, through one evaluator, and both say so: which
workbook they stand for. A cell that the file does not keep is never a blank.
"""

import io
from functools import partial

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.formula import ArrayFormula
from test_agent_cli import Agent
from test_external import _link, linked_workbook, workbook

from linexcel import ExecutionPolicy, lazy_batch
from linexcel.analyzer import analyze_workbook
from linexcel.execution import add_coverage
from linexcel.lazy import _evaluate_index
from linexcel.lazy_store import WorkbookIndex, build_index

analyze_workbook = partial(analyze_workbook, execution=ExecutionPolicy(isolated=False))
KEPT = {"B1": 7, "B2": 5, "B3": "text", "C1": 2}


@pytest.fixture
def agent(tmp_path):
    return Agent(tmp_path)


def evaluate(tmp_path, data, cell, refs=None):
    path, index = tmp_path / "book.xlsx", tmp_path / "book.sqlite"
    path.write_bytes(data)
    build_index(path, index, refs)
    with WorkbookIndex(index) as store:
        return _evaluate_index(store, cell, 20_000)


def both(tmp_path, data, refs=None):
    """``{cell: (value, linkCache)}`` by the evaluator of calc, then by analyze."""
    path, built = tmp_path / "both.xlsx", tmp_path / "both.sqlite"
    path.write_bytes(data)
    build_index(path, built, refs)
    alone = {}
    with WorkbookIndex(built) as store:
        cells = [
            node["id"]
            for node in store.values()
            if node["kind"] in {"cell", "array_result"} and not node.get("external")
        ]
        for cell in cells:
            result = _evaluate_index(store, cell, 20_000)
            if result["status"] == "completed":
                alone[cell] = result["value"], result.get("linkCache", [])
        results = lazy_batch.Results(store, lambda: False)
        assert results.settle(cells)
    together = {
        cell: (reading.value, sorted(results.kept.get(cell, ())))
        for cell, reading in results.readings.items()
        if cell in cells
    }
    graph = analyze_workbook(data, "both.xlsx", refs_dir=refs)["graph"]
    shown = {}
    for node in graph["nodes"]:
        if node["kind"] in {"cell", "group"}:
            for one in node["samples"] or [node]:
                if "notCalculated" not in one:
                    cell = f"{node['sheet']}!{one['addr']}"
                    shown[cell] = one["value"], one.get("linkCache", [])
                    assert (one["valueSource"] == "external-cache") == bool(
                        shown[cell][1]
                    )
    assert together == alone
    assert shown == {cell: alone[cell] for cell in alone if cell in shown}
    assert shown.keys() == {c for c in alone if not c.startswith("Arr!")}
    return alone


def test_calc_and_analyze_calculate_from_what_excel_kept(tmp_path):
    found = both(
        tmp_path,
        linked_workbook(
            {
                "A1": "='[1]Data'!B1+1",
                "A2": "=A1*2",
                "A3": "=SUM('[1]Data'!B1:B2)",
                "A4": "='[1]Data'!B3&\"!\"",
                "A5": "=SUM('[1]Data'!B$1:B1)",
                "A6": "=SUM('[1]Data'!B$1:B2)",
                "A7": "=1+1",
                "A8": "=A7+'[1]data'!C1",
            },
            [_link("Rates.xlsx", "Data", KEPT)],
        ),
    )
    rates = ["Rates.xlsx"]
    assert found == {
        "S!A1": (8, rates),
        "S!A2": (16, rates),
        "S!A3": (12, rates),
        "S!A4": ("text!", rates),
        "S!A5": (7, rates),
        "S!A6": (12, rates),
        "S!A7": (2, []),  # Reads nothing there, though one of its readers does.
        "S!A8": (4, rates),
    }


def test_kept_errors_booleans_and_texts_keep_their_type(tmp_path):
    link = _link("Rates.xlsx", "Data", {"B1": "#N/A", "B2": 1, "B3": "#N/A"})
    cells = link.externalBook.sheetDataSet.sheetData[0].row
    cells[0].cell[0].t, cells[1].cell[0].t = "e", "b"
    found = both(
        tmp_path,
        linked_workbook(
            {
                "A1": "=IFERROR('[1]Data'!B1,42)",
                "A2": '=IF(\'[1]Data\'!B2,"yes","no")',
                "A3": "=ISTEXT('[1]Data'!B3)",
                # A boolean in a cell is not a number for SUM.
                "A4": "=SUM('[1]Data'!B2:B3)",
            },
            [link],
        ),
    )
    assert [found[f"S!A{n}"][0] for n in range(1, 5)] == [42, "yes", True, 0]


def test_a_cell_that_the_file_does_not_keep_is_not_a_blank(tmp_path):
    data = linked_workbook(
        {
            "A1": "=SUM('[1]Data'!B1:B4)",
            "A2": "=IFERROR('[1]Data'!D9,0)",
            "A3": "='[1]Other'!B1",
            "A4": "=A1+1",
        },
        [_link("Rates.xlsx", "Data", KEPT)],
    )
    for cell, missing in {"A1": "B4", "A2": "D9", "A3": "B1", "A4": "B4"}.items():
        result = evaluate(tmp_path, data, f"S!{cell}")
        assert result["status"] == "unsupported", cell
        assert "linkCache" not in result
        said = result["diagnostics"][0]
        assert "not supplied: Rates.xlsx" in said and missing in said
    graph = analyze_workbook(data, "book.xlsx")["graph"]
    nodes = {node.get("addr"): node for node in graph["nodes"]}
    assert all("Rates.xlsx" in nodes[c]["notCalculated"] for c in ("A1", "A2", "A4"))
    # The place is spelled as in Excel, not as the index names it.
    assert nodes["A4"]["notCalculated"].startswith("'[Rates.xlsx]Data'!B1:B4: ")
    assert not any("external-unresolved" in w for w in graph["meta"]["warnings"])


def test_a_supplied_workbook_comes_before_what_was_kept(tmp_path):
    refs = tmp_path / "refs"
    refs.mkdir()
    (refs / "Rates.xlsx").write_bytes(workbook({"B1": 100}, sheet="Data"))
    data = linked_workbook(
        {"A1": "='[1]Data'!B1+1", "A2": "='[1]Gone'!B1", "A3": "='[2]Data'!B1"},
        [
            _link("Rates.xlsx", "Data", KEPT),
            _link("Other.xlsx", "Data", {"B1": 3}),
        ],
    )
    found = both(tmp_path, data, refs)
    # It has no sheet Gone: what Excel kept does not hide that.
    assert found == {"S!A1": (101, []), "S!A3": (3, ["Other.xlsx"])}


def test_two_workbooks_of_one_name_keep_their_own_values(tmp_path):
    found = both(
        tmp_path,
        linked_workbook(
            {"A1": "='[1]Data'!B1", "A2": "='[2]Data'!B1", "A3": "=A1+A2"},
            [
                _link("file:///C:/north/Rates.xlsx", "Data", {"B1": 1}),
                _link("file:///C:/south/Rates.xlsx", "Data", {"B1": 20}),
            ],
        ),
    )
    assert {cell: value for cell, (value, _) in found.items()} == {
        "S!A1": 1,
        "S!A2": 20,
        "S!A3": 21,
    }


def test_a_supplied_workbook_calculates_from_what_it_kept_itself(tmp_path):
    """Both files read Far.xlsx, and each kept its own values of it."""
    refs = tmp_path / "refs"
    refs.mkdir()
    (refs / "Near.xlsx").write_bytes(
        linked_workbook(
            {"A1": "='[1]Data'!B1*10"},
            [_link("Far.xlsx", "Data", {"B1": 2})],
            sheet="Data",
        )
    )
    found = both(
        tmp_path,
        linked_workbook(
            {"A1": "='[1]Data'!A1", "A2": "='[2]Data'!B1", "A3": "=A1+A2"},
            [_link("Near.xlsx", "Data"), _link("Far.xlsx", "Data", {"B1": 5})],
        ),
        refs,
    )
    far = ["Far.xlsx"]
    assert found == {"S!A1": (20, far), "S!A2": (5, far), "S!A3": (25, far)}


def test_a_name_an_array_and_a_circular_reference_use_the_kept_values(tmp_path):
    source = load_workbook(
        io.BytesIO(
            linked_workbook(
                {
                    "A1": "=Rate*2",
                    # A7 is in the circle too, on another way round.
                    "A2": "=A3*0.5+'[1]Data'!C1+A7*0",
                    "A7": "=A3+A6",
                    "A3": "=A2",
                    "A4": "=SUBTOTAL(9,A1)+1",
                    "A5": "=A6+1",
                    "A6": "=2+2",
                },
                [_link("Rates.xlsx", "Data", KEPT)],
            )
        )
    )
    source.defined_names.add(DefinedName("Rate", attr_text="[1]Data!$B$1"))
    source["S"]["C1"] = ArrayFormula("C1", "=SUM('[1]Data'!B1:B2*2)")
    source.calculation.iterate = True
    source.calculation.iterateCount = 100
    stream = io.BytesIO()
    source.save(stream)
    found = both(tmp_path, stream.getvalue())
    rates = ["Rates.xlsx"]
    assert found["S!A1"] == (14, rates)
    assert found["S!A2"][0] == pytest.approx(4, abs=0.01)
    assert found["S!A2"][1] == found["S!A3"][1] == found["S!A7"][1] == rates
    assert found["S!A4"] == (15, rates)
    assert found["S!A5"] == (5, []) and found["S!A6"] == (4, [])
    assert found["S!C1"] == (24, rates)


def test_the_report_says_which_workbook_the_kept_values_stand_for():
    data = linked_workbook(
        {"A1": "='[1]Data'!B1+1", "A2": "=A1*2", "A3": "=1+1", "A4": "='[2]X'!A1"},
        [_link("Rates.xlsx", "Data", KEPT), _link("Silent.xlsx", "X")],
    )
    graph = analyze_workbook(data, "book.xlsx")["graph"]
    nodes = {node.get("addr"): node for node in graph["nodes"]}
    # However far from the link.
    assert nodes["A2"]["value"] == 16
    assert nodes["A2"]["valueSource"] == "external-cache"
    assert nodes["A2"]["linkCache"] == ["Rates.xlsx"]
    assert nodes["A2"]["steps"]
    (read, _) = nodes["A1"]["steps"]["inputs"]
    assert (read["ref"], read["value"]) == ("'[1]Data'!B1", 7)
    assert "linkCache" not in nodes["A3"] and nodes["A3"]["valueSource"] == "engine"
    (said,) = [w for w in graph["meta"]["warnings"] if "external workbook" in w]
    kept, silent = said.split("Neither supplied nor kept")
    assert "calculated from the values Excel kept" in kept and "Rates.xlsx" in kept
    assert "Silent.xlsx" in silent and "Silent.xlsx" not in kept
    assert "--refs-dir" in said
    # What lies behind the link is still not known.
    assert graph["meta"]["analysisCoverage"]["dependencyCompleteness"] == "incomplete"
    assert graph["meta"]["stats"]["externalWorkbooksRead"] == 0


def model():
    """Two linked rates under 24 of 25 formulas, and a total saved long ago."""
    cells = {"A1": "='[1]Data'!B1/100", "A2": "='[1]Data'!B2/100"}
    for row in range(3, 14):
        cells[f"B{row}"] = row * 100
        cells[f"C{row}"] = f"=B{row}*(1+$A$1)"
    for row in range(3, 13):
        cells[f"D{row}"] = f"=C{row}*$A$2"
    cells |= {"C16": "=SUM(C3:C13)-SUM(D3:D12)", "E1": "=1+1"}
    data = linked_workbook(cells, [_link("Rates.xlsx", "Data", KEPT)])
    return _saved(data, "C16", 12_345)


def test_one_link_does_not_hide_a_stale_total(agent):
    graph = analyze_workbook(model(), "model.xlsx")["graph"]
    add_coverage(graph)
    formulas = [n for n in graph["nodes"] if n["kind"] in {"cell", "group"}]
    assert sum(node["count"] for node in formulas) == 25
    assert not any("notCalculated" in node for node in formulas)
    assert all(node["steps"] for node in formulas)
    total = next(node for node in formulas if node["addr"] == "C16")
    right = sum(row * 107 for row in range(3, 14))
    right -= sum(row * 107 * 0.05 for row in range(3, 13))
    assert total["value"] == pytest.approx(right)
    assert (total["cachedValue"], total["cachedAgreement"]) == (12_345, "differ")
    assert total["linkCache"] == ["Rates.xlsx"]
    (said,) = [w for w in graph["meta"]["warnings"] if "differs from file" in w]
    assert "S!C16" in said and "12345" in said
    assert len(graph["meta"]["coverage"]["categories"]["divergent"]["nodeIds"]) == 1
    (agent.folder / "model.xlsx").write_bytes(model())
    (item,) = agent.run("calc", "model.xlsx", "S!C16")["items"]
    assert item["comparison"] == "different"
    (item,) = agent.run("risks", "model.xlsx", "--kind", "stale")["items"]
    assert item["id"] == "S!C16"


def test_many_running_totals_load_each_kept_cell_once(tmp_path, monkeypatch):
    """A column of 400 totals reads 80,200 cells, of which the file keeps 400."""
    from linexcel import lazy

    cells = {f"A{n}": f"=SUM('[1]Data'!B$1:B{n})" for n in range(1, 401)}
    kept = {f"B{n}": n for n in range(1, 401)}
    path, index = tmp_path / "book.xlsx", tmp_path / "book.sqlite"
    path.write_bytes(linked_workbook(cells, [_link("Rates.xlsx", "Data", kept)]))
    build_index(path, index)
    loaded = []
    original = lazy._load_inputs

    def counted(engine, inputs, aliases, *args):
        inputs = list(inputs)
        loaded.extend(inputs)
        original(engine, inputs, aliases, *args)

    monkeypatch.setattr(lazy, "_load_inputs", counted)
    with WorkbookIndex(index) as store:
        results = lazy_batch.Results(store, lambda: False)
        assert results.settle(f"S!A{n}" for n in range(1, 401))
        assert results.readings["S!A400"].value == 80_200
        assert store.db.execute("SELECT count(*) FROM link_cells").fetchone() == (400,)
    assert len(loaded) == 400


def test_calc_names_the_workbook_whose_kept_values_it_used(agent):
    data = linked_workbook(
        {
            "A1": "='[1]Data'!B1+1",
            "A2": "=A1*2",
            "A3": "=1+1",
            "A4": "='[1]Data'!Z9",
        },
        [_link("Rates.xlsx", "Data", KEPT)],
    )
    (agent.folder / "linked.xlsx").write_bytes(_saved(data, "A4", 30))
    reply = agent.run("calc", "linked.xlsx", "S!A2")
    (item,) = reply["items"]
    assert item["calculated"] == {"status": "completed", "type": "number", "value": 16}
    assert item["linkCache"] == ["Rates.xlsx"]
    (reason,) = reply["coverage"]["reasons"]
    assert reply["coverage"]["complete"] is False
    assert "Rates.xlsx" in reason and "--refs-dir" in reason
    own = agent.run("calc", "linked.xlsx", "S!A3")
    assert "linkCache" not in own["items"][0] and own["coverage"]["complete"] is True
    error = agent.error("calc", "linked.xlsx", "S!A4", code=3)
    assert "Rates.xlsx" in error["message"] and "Z9" in error["message"]
    assert error["code"] == "unsupported" and error["retry"] is None
    assert error["known"]["formula"] == "='[1]Data'!Z9"
    assert error["known"]["saved"]["value"] == 30
    assert "calculated" not in error["known"]
    # The place it leads to is still the edge of what is known.
    trace = agent.run("trace", "linked.xlsx", "S!A1")
    assert trace["items"][1]["boundary"] == ["unresolved_external"]
    assert trace["coverage"]["complete"] is False


def test_a_stale_result_says_that_it_was_checked_with_kept_values(agent):
    data = linked_workbook(
        {"A1": "='[1]Data'!B1+1"}, [_link("Rates.xlsx", "Data", KEPT)]
    )
    (agent.folder / "stale.xlsx").write_bytes(_saved(data, "A1", 999))
    (item,) = agent.run("risks", "stale.xlsx", "--kind", "stale")["items"]
    assert item["calculated"]["value"] == 8
    assert item["linkCache"] == ["Rates.xlsx"]


def _saved(data, cell, value):
    """The same workbook, with a result saved for one of its formulas."""
    import re
    import zipfile

    out = io.BytesIO()
    with (
        zipfile.ZipFile(io.BytesIO(data)) as source,
        zipfile.ZipFile(out, "w") as target,
    ):
        for name in source.namelist():
            part = source.read(name)
            if name == "xl/worksheets/sheet1.xml":
                part, found = re.subn(
                    rf'(<c r="{cell}"[^>]*>.*?</f>)<v ?/?>(?:</v>)?'.encode(),
                    rf"\g<1><v>{value}</v>".encode(),
                    part,
                )
                assert found == 1
            target.writestr(name, part)
    return out.getvalue()


def test_an_index_without_kept_cells_still_refuses(tmp_path):
    """The projects of ``serve`` keep the index that an earlier version built."""
    path, index = tmp_path / "book.xlsx", tmp_path / "book.sqlite"
    path.write_bytes(
        linked_workbook(
            {"A1": "='[1]Data'!B1"}, [_link("Rates.xlsx", "Data", {"B1": 7})]
        )
    )
    build_index(path, index)
    with WorkbookIndex(index, writable=True) as store:
        (name,) = [n["id"] for n in store.values() if n["kind"] == "unresolved"]
        node = store[name]
        del node["linkCache"]
        store.put(node)
        store.db.execute("DROP TABLE link_cells")
        store.db.commit()
        result = _evaluate_index(store, "S!A1", 20_000)
    assert result["status"] == "unsupported"


def test_a_book_without_links_is_not_flagged(tmp_path):
    book = Workbook()
    book.active["A1"] = "=1+1"
    stream = io.BytesIO()
    book.save(stream)
    assert both(tmp_path, stream.getvalue()) == {"Sheet!A1": (2, [])}


@pytest.mark.parametrize("supplied", [True, False])
@pytest.mark.parametrize("text, value", [("[1]Data!$B$1", 14), ("[1]Data!B1", None)])
def test_a_name_for_a_place_in_another_workbook(tmp_path, supplied, text, value):
    """Absolute, it is one place. Relative, it depends on the cell that reads it."""
    refs = tmp_path / "refs"
    refs.mkdir()
    if supplied:
        (refs / "Rates.xlsx").write_bytes(workbook({"B1": 7}, sheet="Data"))
    book = load_workbook(
        io.BytesIO(
            linked_workbook({"A1": "=Rate*2"}, [_link("Rates.xlsx", "Data", KEPT)])
        )
    )
    book.defined_names.add(DefinedName("Rate", attr_text=text))
    stream = io.BytesIO()
    book.save(stream)
    result = evaluate(tmp_path, stream.getvalue(), "S!A1", refs)
    assert result["value"] == value, result["diagnostics"]
    if value is None:
        assert result["status"] == "unsupported"
    else:
        assert result.get("linkCache") == (None if supplied else ["Rates.xlsx"])


def test_stale_cells_behind_a_link_are_flagged_without_reading_it_all_again(
    tmp_path, monkeypatch
):
    """A chain of 300 cells behind a link. What is read is counted, not timed."""
    from linexcel.lazy import evaluate_node

    cells = {"A1": "='[1]Data'!B1", "B1": "=1+1"}
    cells |= {f"A{row}": f"=A{row - 1}+1" for row in range(2, 301)}
    cells["C1"] = "=A300+B1"
    data = linked_workbook(cells, [_link("Rates.xlsx", "Data", KEPT)])
    read, original = [], WorkbookIndex.__getitem__

    def counted(store, node_id):
        read.append(node_id)
        return original(store, node_id)

    monkeypatch.setattr(WorkbookIndex, "__getitem__", counted)

    def calculate(name, stale):
        path, index = tmp_path / f"{name}.xlsx", tmp_path / f"{name}.sqlite"
        content = data
        for cell in stale:
            content = _saved(content, cell, 99_999)
        path.write_bytes(content)
        build_index(path, index)
        read.clear()
        result = evaluate_node(path, "S!C1", index_path=index)
        return result, len(read)

    result, once = calculate("right", [])
    assert result["value"] == 308 and result["differences"]["total"] == 0
    stale = [f"A{row}" for row in range(282, 301)]
    result, again = calculate("stale", [*stale, "B1"])
    found = {
        cell["nodeId"]: cell.get("linkCache") for cell in result["differences"]["cells"]
    }
    # B1 differs too, but reads no link.
    assert found == {f"S!{cell}": ["Rates.xlsx"] for cell in stale} | {"S!B1": None}
    # Each of the 20 reads itself once more, and not the chain below it.
    assert again - once < 300
