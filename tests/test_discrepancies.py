"""Rows of the discrepancy table: what is compared, what is not, what is left out."""

import io

import pytest
from conftest import build_discrepancy_workbook, with_saved_results
from openpyxl import Workbook

from linexcel.discrepancies import MAX_TRACE, discrepancy_rows
from linexcel.i18n import Translator
from linexcel.lazy import evaluate_node
from linexcel.lazy_store import WorkbookIndex, build_index
from linexcel.report_table import discrepancy_table


@pytest.fixture
def table(tmp_path):
    """The rows of some cells, after calculating those of them that are asked."""

    def make(raw, chosen, *, calculate=None, recorded=(), limit=30, language="en"):
        path, index = tmp_path / "book.xlsx", tmp_path / "index.sqlite"
        path.write_bytes(raw)
        index.unlink(missing_ok=True)
        build_index(path, index, None)
        results = {
            cell: evaluate_node(path, cell, index_path=index)
            for cell in [*(chosen if calculate is None else calculate), *recorded]
        }
        with WorkbookIndex(index) as store:
            rows, omitted = discrepancy_rows(
                store,
                [(cell, results.get(cell)) for cell in chosen],
                list(recorded),
                results.get,
                language=language,
                limit=limit,
            )
        return rows, omitted

    return make


def html(rows, omitted=0, french=False):
    return discrepancy_table(rows, omitted, {}, Translator("fr" if french else "en"))


def ledger(lines, saved, total):
    book = Workbook()
    sheet = book.active
    sheet.title = "Ledger"
    for row in range(1, lines + 1):
        sheet.cell(row, 1, row)
        sheet.cell(row, 2, f"=A{row}*2")
    sheet["D1"] = f"=SUM(B1:B{lines})"
    cells = {f"B{row}": saved(row) for row in range(1, lines + 1)}
    return with_saved_results(book, {"Ledger": cells | {"D1": total}})


def test_a_cell_that_was_not_calculated_is_not_called_equal(table):
    rows, _ = table(build_discrepancy_workbook(), ["Board!B3"], calculate=[])
    assert rows[0]["verdict"] == "pending"
    assert rows[0]["saved"] == "$70,728,469.49" and "calculated" not in rows[0]
    assert "Not calculated" in html(rows) and "Matches the cache" not in html(rows)
    # What it reads is shown all the same, from the workbook alone.
    assert rows[0]["trace"]["children"][0]["id"] == "Inputs!B2:B5"


def test_a_stale_cell_is_listed_past_a_bound_and_the_bound_is_said(table):
    raw = ledger(40, lambda row: "1", "1640")
    rows, omitted = table(raw, ["Ledger!D1"], limit=5)
    assert [row["verdict"] for row in rows] == ["equal"] + ["different"] * 5
    assert omitted == 35
    assert "not listed here: at least 35" in html(rows, omitted)


def test_a_discrepancy_recorded_earlier_is_listed_once(table):
    raw = build_discrepancy_workbook()
    rows, omitted = table(raw, ["Board!B6"], recorded=["Board!B4", "Board!B7"])
    assert [row["id"] for row in rows] == ["Board!B6", "Board!B4", "Board!B7"]
    assert omitted == 0
    # Both were calculated for themselves, not only met on the way to B6.
    assert not any("foundIn" in row for row in rows)


def test_a_result_recorded_by_an_earlier_version_makes_no_claim(table, monkeypatch):
    raw = build_discrepancy_workbook()
    import linexcel.lazy

    monkeypatch.setattr(linexcel.lazy, "_differences", lambda *_: None)
    rows, _ = table(raw, ["Board!B4", "Board!B6"])
    assert "Recalculate this cell to know where" in html(rows[:1])
    assert "depends on" not in html(rows[1:])


def test_a_trace_is_bounded_and_says_what_it_leaves_out(table):
    book = Workbook()
    sheet = book.active
    sheet.title = "Chain"
    sheet["A1"] = 1
    for row in range(2, 100):
        sheet.cell(row, 1, f"=A{row - 1}+1")
    sheet["C1"] = "=SUM(A1:A99)"
    stream = io.BytesIO()
    book.save(stream)
    rows, _ = table(stream.getvalue(), ["Chain!A99", "Chain!C1"], calculate=[])
    deep, wide = (row["trace"] for row in rows)

    def size(item):
        return 1 + sum(size(child) for child in item.get("children", ()))

    assert size(deep) < MAX_TRACE
    assert "The trace stops here; this cell reads others." in html(rows[:1])
    members = wide["children"][0]
    assert len(members["children"]) + members["more"] == 99
    assert f"and {members['more']} more cells read" in html(rows[1:])
    assert size(wide) <= MAX_TRACE * 3


def test_a_cell_read_twice_is_detailed_once(table):
    book = Workbook()
    sheet = book.active
    sheet.title = "S"
    sheet["A1"], sheet["B1"] = 5, "=A1*2"
    sheet["C1"], sheet["D1"] = "=B1+1", "=C1+B1"
    stream = io.BytesIO()
    book.save(stream)
    rows, _ = table(stream.getvalue(), ["S!D1"])
    assert html(rows).count("<pre>=A1*2</pre>") == 1
    assert "already detailed above" in html(rows)


def test_a_difference_keeps_its_sign_and_its_unit(table):
    rows, _ = table(build_discrepancy_workbook(), ["Board!B4"], language="fr")
    assert rows[0]["difference"] == "+$6,229,248" and rows[0]["relative"] == "+50.5 %"
    book = Workbook()
    book.active.title = "S"
    for cell, formula, number_format in (
        ("A1", "=10-12", "$#,##0.00"),
        ("A2", "=DATE(2026,1,1)", "dddd d mmmm yyyy"),
        ("A3", "=1/4", "0.0%"),
        ("A4", "=5*1", "General"),
        ("A5", '="5"&""', "General"),
        ("A6", "=1000000+1", "#,##0"),
    ):
        book.active[cell] = formula
        book.active[cell].number_format = number_format
    saved = {"S": {"A1": "1.5", "A2": "46024", "A3": "0.5", "A4": "0"}}
    saved["S"] |= {"A5": "5", "A6": "1000000"}
    rows, _ = table(
        with_saved_results(book, saved), [f"S!A{row}" for row in range(1, 7)]
    )
    said = [(r["saved"], r["calculated"], r.get("difference")) for r in rows]
    assert said == [
        ("$1.50", "-$2.00", "-$3.50"),
        ("2026-01-02", "2026-01-01", "-1 day"),
        ("50.0%", "25.0%", "-25 pt"),
        ("0", "5", "+5"),
        ("5", '"5"', None),  # A number was saved, the formula gives a text.
        ("1,000,000", "1,000,001", "+1"),
    ]
    assert rows[5]["relative"] == "< 0.01%"
    assert "relative" not in rows[3]  # Nothing is a share of zero.


def test_what_the_workbook_says_is_text_in_the_report(table):
    book = Workbook()
    book.active.title = "<i>S"
    book.active["A1"], book.active["B1"] = "<script>alert(1)</script>", '="<b>"&"x"'
    raw = with_saved_results(book, {"<i>S": {"B1": "old"}})
    rows, _ = table(raw, ["'<i>S'!B1"])
    page = html(rows)
    assert "<script" not in page and "<b>" not in page and "<i>" not in page
    assert "&lt;b&gt;x" in page and "&lt;script&gt;" in page
