"""A calculation says which of the cells it read differ from their saved result,
and where the differences start."""

import pytest
from conftest import build_discrepancy_workbook, with_saved_results
from openpyxl import Workbook

from linexcel.lazy import evaluate_node
from linexcel.lazy_store import build_index


@pytest.fixture
def calculate(tmp_path):
    def run(raw, node_id):
        path, index = tmp_path / "book.xlsx", tmp_path / "index.sqlite"
        if not index.exists():
            path.write_bytes(raw)
            build_index(path, index, None)
        return evaluate_node(path, node_id, index_path=index)

    return run


def ids(result):
    return [cell["nodeId"] for cell in result["differences"]["cells"]]


def test_a_stale_cell_whose_sources_match_is_where_the_difference_starts(calculate):
    result = calculate(build_discrepancy_workbook(), "Board!B4")
    assert result["comparison"] == "different"
    assert result["differences"]["starts"] == ["Board!B4"]
    assert ids(result) == [] and result["differences"]["total"] == 0


def test_a_matching_cell_still_names_the_stale_cell_it_reads(calculate):
    result = calculate(build_discrepancy_workbook(), "Board!B6")
    assert result["comparison"] == "equal"
    assert result["differences"]["total"] == 1
    assert result["differences"]["starts"] == ["Board!B4"]
    [cell] = result["differences"]["cells"]
    assert cell["nodeId"] == "Board!B4"
    assert cell["cachedValue"] == 12345678
    assert cell["calculatedValue"] == pytest.approx(18574925.91)


def test_the_start_is_found_through_a_range_and_past_the_presented_steps(calculate):
    book = Workbook()
    sheet = book.active
    sheet.title = "Ledger"
    saved = {}
    for row in range(1, 401):
        sheet.cell(row, 1, row)
        sheet.cell(row, 2, f"=A{row}*2")
        saved[f"B{row}"] = "999" if row == 390 else str(row * 2)
    sheet["D1"] = "=SUM(B1:B400)"
    saved["D1"] = "5"
    result = calculate(with_saved_results(book, {"Ledger": saved}), "Ledger!D1")
    assert result["omittedSteps"] > 0
    assert "Ledger!B390" not in [step["nodeId"] for step in result["steps"]]
    assert result["differences"]["starts"] == ["Ledger!B390"]
    assert ids(result) == ["Ledger!B390"]


def test_the_list_of_differences_is_bounded_and_says_how_many_there_are(calculate):
    book = Workbook()
    sheet = book.active
    sheet.title = "Ledger"
    for row in range(1, 101):
        sheet.cell(row, 1, row)
        sheet.cell(row, 2, f"=A{row}*2")
    sheet["D1"] = "=SUM(B1:B100)"
    saved = {f"B{row}": "1" for row in range(1, 101)} | {"D1": "10100"}
    result = calculate(with_saved_results(book, {"Ledger": saved}), "Ledger!D1")
    found = result["differences"]
    assert found["total"] == found["startTotal"] == 100
    assert len(found["cells"]) == len(found["starts"]) == 20


def test_cells_without_a_saved_result_are_counted_not_called_equal(calculate):
    book = Workbook()
    book.active.title = "S"
    book.active["A1"], book.active["B1"], book.active["C1"] = 1, "=A1+1", "=B1+1"
    result = calculate(with_saved_results(book, {"S": {"C1": "9"}}), "S!C1")
    assert result["differences"]["starts"] == ["S!C1"]
    assert result["differences"]["origin"]["uncompared"] == 1
    # A cell with no saved result of its own is not counted among what it reads.
    assert calculate(b"", "S!B1")["differences"]["origin"]["uncompared"] == 0


def iterative(cells, saved):
    """A workbook that asks Excel to iterate on its circular references."""
    book = Workbook()
    book.active.title = "S"
    book.calculation.iterate = True
    for cell, formula in cells.items():
        book.active[cell] = formula
    return with_saved_results(book, {"S": saved})


def test_a_converged_cycle_without_saved_results_is_not_a_difference(calculate):
    cells = {"A1": "=10+0.5*B1", "B1": "=0.5*A1", "C1": "=A1+1"}
    result = calculate(iterative(cells, {"C1": "999"}), "S!C1")
    assert result["status"] == "completed" and result["comparison"] == "different"
    found = result["differences"]
    assert found["total"] == 0 and found["starts"] == ["S!C1"]
    assert found["origin"]["startsHere"] is True
    assert found["origin"]["uncompared"] == 2


def test_a_cycle_that_gives_its_saved_results_brings_no_difference(calculate):
    """The range between its cells has no saved result, and raises no doubt."""
    cells = {"A1": "=MIN(10,SUM(B1:B2)+6)", "B1": "=A1*0+2", "B2": "=1+1"}
    raw = iterative(
        cells | {"C1": "=SUM(B1:B2)"}, {"A1": "10", "B1": "2", "B2": "2", "C1": "999"}
    )
    found = calculate(raw, "S!C1")["differences"]
    assert found["total"] == 0 and found["starts"] == ["S!C1"]
    assert found["origin"]["startsHere"] is True
    assert found["origin"]["uncompared"] == 0


def test_a_difference_is_followed_through_a_cycle_to_where_it_starts(calculate):
    cells = {"D1": "=2*3", "A1": "=D1+0.5*B1", "B1": "=0.5*A1", "C1": "=A1+1"}
    result = calculate(iterative(cells, {"D1": "5", "C1": "999"}), "S!C1")
    found = result["differences"]
    assert found["starts"] == ["S!D1"] and ids(result) == ["S!D1"]
    assert found["origin"]["startsHere"] is False
    assert found["origin"]["starts"] == ["S!D1"]
    assert found["cells"][0]["origin"]["startsHere"] is True


def test_cells_that_differ_around_a_cycle_have_no_start(calculate):
    """Each one reads the other: neither can be called the cause."""
    cells = {"A1": "=10+0.5*B1", "B1": "=0.5*A1", "C1": "=A1+1"}
    result = calculate(iterative(cells, {"A1": "1", "B1": "1", "C1": "999"}), "S!C1")
    assert result["differences"]["total"] == 2
    assert result["differences"]["starts"] == []
    assert result["differences"]["origin"]["startsHere"] is False


def test_the_only_cell_that_differs_in_a_cycle_is_the_start(calculate):
    """It reads itself in the end, but no other cell brings it a difference."""
    cells = {"A1": "=10+0.5*B1", "B1": "=0.5*A1", "C1": "=A1+1"}
    raw = iterative(cells, {"A1": "1", "C1": "999"})
    found = calculate(raw, "S!C1")["differences"]
    assert found["starts"] == ["S!A1"]
    assert found["origin"]["starts"] == ["S!A1"]


def test_a_volatile_or_refused_calculation_compares_nothing(calculate):
    raw = build_discrepancy_workbook()
    assert "differences" not in calculate(raw, "Board!B10")  # TODAY()
    assert "differences" not in calculate(raw, "Board!B8")  # A missing workbook.
