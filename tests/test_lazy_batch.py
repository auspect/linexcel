"""A report calculates thousands of cells at once; ``calc`` calculates one.

Both answers must be the same, to the last refusal. Each workbook here is
calculated whole, then cell by cell with the evaluator of ``calc``, and the two
are compared: the value and its kind, what is said of the saved value, and
which cells have no result. Engines that hold few formulas at a time prove that
a result carried from one to the next keeps its type.
"""

import datetime as dt
import io
import runpy
from pathlib import Path

import pytest
import test_batch_source_regions
import test_calculation_oracle
import test_formualizer_release_contracts as contracts
from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.formula import ArrayFormula

from linexcel import lazy_batch
from linexcel.lazy import _evaluate_index
from linexcel.lazy_store import WorkbookIndex, build_index

#: One formula a row: a later one often reads the type that an earlier one gave.
TYPES = (
    '=""',
    "=ISBLANK(A1)",
    '=A1=""',
    "=LEN(A1)",
    "=A1&1",
    '="007"',
    "=A6+1",
    "=ISTEXT(A6)",
    "=TRUE",
    "=A9+1",
    "=SUM(A9,1)",
    "=SUM(A9:A9,1)",
    "=1/0",
    "=ISERROR(A13)",
    '=IFERROR(A13,"e")',
    "=NA()",
    "=IFNA(A16,5)",
    "=DATE(2025,1,31)",
    "=A18+1",
    '=TEXT(A18,"yyyy-mm")',
    "=0.1+0.2",
    "=A21=0.3",
    "=B1",
    "=ISBLANK(A23)",
    "=A23=0",
    '=B99&"x"',
    "=-2^2",
    '="a"="A"',
    "=COUNTA(A1:A5)",
    "=COUNT(A1:A12)",
    '=SUMPRODUCT((A1:A12<>"")*1)',
    "=MAX(A1:A12)",
    '=COUNTIF(A1:A12,"")',
    "=COUNTBLANK(A1:A12)",
    '=VLOOKUP("007",A6:B6,1,FALSE)',
    "=INDEX(A1:A12,6)",
    "=MATCH(TRUE,A9:A12,0)",
    "=Local+1",
    "=Deep*2",
    "=SUBTOTAL(9,A6:A12)",
    "=NOTAFUNCTION(A1)",
    "=A41+1",
    "=IF(TRUE,1,A41)",
    "=A46",
    "=A44",
    "=A45+1",
    "=NoSheet!A1",
    "=IFERROR(A47,1)",
    "=SUM(INDEX(C1:C3,1):INDEX(C1:C3,3))",
    "=TODAY()",
    "=A50+1",
    "=ISFORMULA(A7)",
    "=ISFORMULA(C1)",
)


def types_book():
    book = Workbook()
    sheet = book.active
    sheet.title = "T"
    for row, formula in enumerate(TYPES, 1):
        sheet.cell(row, 1, formula)
    for row in (1, 2, 3):
        sheet.cell(row, 3, row)
    sheet["D1"] = ArrayFormula("D1:D3", "=C1:C3*2")
    for address, formula in {
        # Only the first cell of the array is in the file.
        "E1": "=SUM(D1:D3)",
        "E2": "=D2+1",
        "E3": "=SUM(Arr)",
        "E4": "=E1+E2",
        "F2": "=F1+30",
        "F3": "=YEAR(F2)",
        "F4": "=F2-F1",
        "F5": "=C1:C3",
    }.items():
        sheet[address] = formula
    sheet["F1"] = dt.datetime(2025, 5, 1)
    for name, text in {
        "Arr": "T!$D$1:$D$3",
        "Local": "T!$A$10",
        "Deep": "T!$A$7*2",
    }.items():
        book.defined_names.add(DefinedName(name, attr_text=text))
    stream = io.BytesIO()
    book.save(stream)
    return stream.getvalue()


@pytest.fixture(scope="module")
def indexes(tmp_path_factory):
    stress = runpy.run_path(str(Path(__file__).parents[1] / "validation_workbooks.py"))
    folder = tmp_path_factory.mktemp("indexes")
    oracle = test_calculation_oracle.write_books(tmp_path_factory.mktemp("oracle"))
    sources = {path.stem: path.read_bytes() for path in oracle.glob("*.xlsx")}
    sources["types"] = types_book()
    sources["spill"] = contracts._saved_dynamic_spill()
    sources["anchor"] = test_batch_source_regions.dynamic_array_package()
    sources["stress"] = stress["build_stress_workbook"]()
    built = {}
    for name, data in sources.items():
        path, built[name] = folder / f"{name}.xlsx", folder / f"{name}.sqlite"
        path.write_bytes(data)
        build_index(path, built[name])
    build_index(oracle / "book.xlsx", folder / "refs.sqlite", oracle / "refs")
    return {**built, "supplied": folder / "refs.sqlite"}


@pytest.mark.parametrize("chunk", [1, 7, 5_000])
@pytest.mark.parametrize(
    "name",
    [
        "types",
        "spill",
        "anchor",
        "book",
        "supplied",
        "dynamic",
        "shadow",
        "operators",
        "stress",
    ],
)
def test_many_results_are_those_of_calc(indexes, name, chunk, monkeypatch):
    monkeypatch.setattr(lazy_batch, "_CHUNK", chunk)
    with WorkbookIndex(indexes[name]) as store:
        cells = [
            node["id"]
            for node in store.values()
            if node["kind"] in {"cell", "array_result"} and not node.get("external")
        ]
        results = lazy_batch.Results(store, lambda: False)
        assert results.settle(cells)
        step = max(1, len(cells) // 150)
        for cell in cells[::step]:
            alone = _evaluate_index(store, cell, 20_000, results.context)
            found = results.readings.get(cell)
            if alone["status"] != "completed":
                assert found is None, cell
                assert results.refused[cell], cell
                continue
            assert found is not None, (cell, results.refused.get(cell))
            assert (found.value, found.kind, found.comparison) == (
                alone["value"],
                alone["valueKind"],
                alone["comparison"],
            ), cell


def test_a_chain_longer_than_calc_allows_is_calculated_in_parts(tmp_path, monkeypatch):
    """Each engine starts from the results of the one before it."""
    monkeypatch.setattr(lazy_batch, "_CHUNK", 100)
    book = Workbook()
    sheet = book.active
    sheet.title = "Chain"
    sheet["A1"] = 1
    for row in range(2, 2_002):
        sheet.cell(row, 1, f"=A{row - 1}+1")
    book.save(tmp_path / "chain.xlsx")
    build_index(tmp_path / "chain.xlsx", tmp_path / "chain.sqlite")
    with WorkbookIndex(tmp_path / "chain.sqlite") as store:
        results = lazy_batch.Results(store, lambda: False)
        assert results.settle(["Chain!A2001"])
        assert results.readings["Chain!A2001"].value == 2_001


def test_what_time_leaves_out_is_not_taken_for_a_result(tmp_path, monkeypatch):
    (tmp_path / "book.xlsx").write_bytes(types_book())
    build_index(tmp_path / "book.xlsx", tmp_path / "book.sqlite")
    monkeypatch.setattr(lazy_batch, "_CHUNK", 1)
    with WorkbookIndex(tmp_path / "book.sqlite") as store:
        asked = iter([False, False])
        results = lazy_batch.Results(store, lambda: next(asked, True))
        assert not results.settle(["T!A7", "T!A10", "T!A19"])
        assert len(results.readings) == 2
