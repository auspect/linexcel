"""The problem cells and labelled results of the rail, read from a real index."""

import base64
import json
import threading

import pytest
from conftest import build_rail_workbook as model_bytes
from openpyxl import Workbook
from test_web import request, wait

import linexcel.highlights as module
from linexcel.highlights import workbook_highlights
from linexcel.lazy_store import ImportBudget, build_index
from linexcel.web import create_app


@pytest.fixture
def index(tmp_path):
    def build(source):
        path = tmp_path / "book.xlsx"
        if isinstance(source, bytes):
            path.write_bytes(source)
        else:
            source.save(path)
        module._surveys.clear()
        build_index(path, tmp_path / "book.sqlite")
        return tmp_path / "book.sqlite"

    return build


def ids(part):
    return [item["id"] for item in part["items"]]


def test_problems_are_the_saved_errors_then_the_missing_values(index):
    found = workbook_highlights(index(model_bytes()))["problems"]
    assert [(i["id"], i["label"], i["reason"]) for i in found["items"]] == [
        ("Model!B4", "Growth on last year", "error"),
        ("Summary!B5", "Forecast", "missing"),
    ]
    assert found["items"][0]["value"] == "#DIV/0!"
    assert (found["total"], found["partial"]) == (2, False)


def test_a_recalculation_that_differs_comes_first_and_is_counted_once(index):
    path = index(model_bytes())
    found = workbook_highlights(path, mismatches=["Summary!B3", "Model!B4"])
    assert [(i["id"], i["reason"]) for i in found["problems"]["items"]] == [
        ("Summary!B3", "mismatch"),
        ("Model!B4", "mismatch"),
        ("Summary!B5", "missing"),
    ]
    assert found["problems"]["total"] == 3
    # A cell that no longer exists is not a problem of this index.
    gone = workbook_highlights(path, mismatches=["Summary!Z99"])["problems"]
    assert gone["total"] == 2


def test_labelled_results_are_the_formulas_of_the_sheets_that_read_the_others(index):
    results = workbook_highlights(index(model_bytes()))["results"]
    assert [(i["id"], i["label"]) for i in results["items"]] == [
        ("Summary!B2", "Net revenue"),
        ("Summary!B3", "EBITDA"),
        ("Summary!B5", "Forecast"),
    ]


def test_a_sheet_of_checks_does_not_hide_the_summary_it_reads(index):
    book = Workbook()
    data = book.active
    data.title = "Data"
    summary, checks = book.create_sheet("Résumé d'année"), book.create_sheet("Checks")
    for row in range(1, 4):
        data.cell(row, 1, row)
        summary.cell(row, 1, f"Figure {row}")
        summary.cell(row, 2, f"=Data!A{row}*2")
    checks["A1"], checks["B1"] = "Tie-out", "='Résumé d''année'!B1-Data!A1*2"
    results = workbook_highlights(index(book))["results"]
    assert [i["label"] for i in results["items"]] == [
        "Figure 1",
        "Figure 2",
        "Figure 3",
        "Tie-out",
    ]
    assert ids(results)[0] == "'Résumé d''année'!B1"


def test_a_formula_with_an_unresolved_source_is_a_problem(index):
    book = Workbook()
    book.active["A1"] = "Prior year"
    book.active["B1"] = "=[missing.xlsx]Sheet1!A1"
    (found,) = workbook_highlights(index(book))["problems"]["items"]
    assert (found["id"], found["reason"]) == ("Sheet!B1", "unresolved")


def test_the_total_counts_what_the_limit_leaves_out(index):
    book = Workbook()
    for row in range(1, 41):
        book.active.cell(row, 1, f"Line {row}")
        book.active.cell(row, 2, f"={row}+1")
    path = index(book)
    few, all_of_them = (workbook_highlights(path, limit=n) for n in (3, 200))
    for part in ("problems", "results"):
        assert len(few[part]["items"]) == 3
        assert few[part]["total"] == 40
        assert len(all_of_them[part]["items"]) == 40
        assert not few[part]["partial"]


def test_a_bounded_scan_says_that_its_total_is_a_lower_bound(index, monkeypatch):
    book = Workbook()
    for row in range(1, 41):
        book.active.cell(row, 1, f"Line {row}")
        book.active.cell(row, 2, f"={row}+1")
    path = index(book)
    monkeypatch.setattr(module, "MAX_SCANNED", 10)
    module._surveys.clear()
    try:
        found = workbook_highlights(path)
        assert found["problems"]["partial"] and found["results"]["partial"]
        assert found["problems"]["total"] <= 40
    finally:
        module._surveys.clear()


def test_a_partial_import_never_passes_for_a_full_count(tmp_path):
    path = tmp_path / "book.xlsx"
    path.write_bytes(model_bytes())
    found = []
    for name, budget in (("full", None), ("cut", ImportBudget.for_task(0, 0.001))):
        index = tmp_path / f"{name}.sqlite"
        build_index(path, index, budget=budget)
        found.append(workbook_highlights(index))
    full, cut = found
    assert not full["problems"]["partial"] and not full["results"]["partial"]
    assert cut["problems"]["partial"] and cut["results"]["partial"]


def test_a_total_is_never_below_the_problems_already_known(index, monkeypatch):
    path = index(model_bytes())
    monkeypatch.setattr(module, "MAX_SCANNED", 1)
    module._surveys.clear()
    try:
        # The scan stops before Model!B4, whose saved value is an error.
        assert workbook_highlights(path)["problems"] == {
            "items": [],
            "total": 0,
            "partial": True,
        }
        found = workbook_highlights(path, mismatches=["Model!B4"])["problems"]
        assert ids(found) == ["Model!B4"]
        assert (found["total"], found["partial"]) == (1, True)
    finally:
        module._surveys.clear()


def test_the_results_of_all_sheets_share_one_budget(index, monkeypatch):
    """Ledgers come last: the short summary is read whatever their size."""
    book = Workbook()
    for number in range(5):
        ledger = book.create_sheet(f"Ledger {number}")
        for row in range(1, 41):
            ledger.cell(row, 1, f"Line {row}")
            ledger.cell(row, 2, f"={row}+1")
    summary = book.create_sheet("Summary")
    summary["A1"], summary["B1"] = "Total", "='Ledger 0'!B1"
    path = index(book)
    read = []
    real = module.WorkbookIndex.formula_cells

    class Counted:
        def __init__(self, rows):
            self.rows = rows

        def __iter__(self):
            return iter(self.rows)

        def fetchall(self):
            return self.rows

    def formula_cells(self, *, sheet=None, limit):
        rows = real(self, sheet=sheet, limit=limit).fetchall()
        if sheet is not None:
            read.append(len(rows))
        return Counted(rows)

    monkeypatch.setattr(module.WorkbookIndex, "formula_cells", formula_cells)
    monkeypatch.setattr(module, "MAX_SCANNED", 60)
    module._surveys.clear()
    try:
        results = workbook_highlights(path, limit=200)["results"]
        assert sum(read) <= 61
        assert results["partial"]
        assert "Summary!B1" in ids(results)
    finally:
        module._surveys.clear()


@pytest.mark.parametrize("source", ["Rates", "Export"])
def test_a_small_sheet_read_by_many_lines_does_not_hide_the_summary(
    index, monkeypatch, source
):
    """It comes before the summary, and its links alone pass the budget."""
    book = Workbook()
    sheet = book.active
    sheet.title = source
    sheet["A1"], sheet["B1"] = "Rate", 2
    # Rates has one formula, Export none.
    sheet["A2"], sheet["B2"] = "Uplift", "=B1*1.1" if source == "Rates" else 3
    calc = book.create_sheet("Calc")
    for row in range(1, 56):
        calc.cell(row, 1, f"Line {row}")
        calc.cell(row, 2, f"={source}!$B$1*{source}!$B$2+{row}")
    summary = book.create_sheet("Summary")
    for row, formula in enumerate(["=SUM(Calc!B1:B55)", "=Calc!B1", "=Calc!B55"], 1):
        summary.cell(row, 1, f"Total {row}")
        summary.cell(row, 2, formula)
    path = index(book)
    monkeypatch.setattr(module, "MAX_SCANNED", 100)
    module._surveys.clear()
    try:
        results = workbook_highlights(path, limit=200)["results"]
        listed = [node_id for node_id in ids(results) if node_id.startswith("Summary!")]
        assert listed == ["Summary!B1", "Summary!B2", "Summary!B3"]
        assert results["partial"]
    finally:
        module._surveys.clear()


def test_the_last_sheet_read_may_use_all_that_is_left_of_the_budget(index, monkeypatch):
    """Nothing comes after it: a half kept back would hide a lone long ledger."""
    book = Workbook()
    ledger = book.active
    ledger.title = "Ledger"
    for row in range(1, 31):
        ledger.cell(row, 1, f"Line {row}")
        ledger.cell(row, 2, row)
        ledger.cell(row, 3, f"=B{row}*2+{row}")
    path = index(book)
    monkeypatch.setattr(module, "MAX_SCANNED", 100)
    module._surveys.clear()
    try:
        results = workbook_highlights(path, limit=200)["results"]
        assert (results["total"], results["partial"]) == (30, False)
    finally:
        module._surveys.clear()


def test_the_route_serves_one_owner_and_learns_from_a_recalculation(tmp_path):
    app = create_app(tmp_path / "data", resolve_user=lambda env: env["user"])
    try:
        workbook = {
            "name": "model.xlsx",
            "data": base64.b64encode(model_bytes()).decode(),
        }
        code, body, _ = request(app, "POST", "/api/projects", {"workbook": workbook})
        assert code == 200, body
        imported = json.loads(body)
        wait(app.store, imported["task"]["id"])
        path = f"/api/projects/{imported['project']['id']}/highlights"

        def read(**query):
            code, body, _ = request(app, "GET", path, **query)
            assert code == 200, body
            return json.loads(body)

        assert ids(read()["problems"]) == ["Model!B4", "Summary!B5"]
        code, body, _ = request(
            app,
            "POST",
            path.replace("highlights", "tasks"),
            {"operation": "evaluate", "nodeId": "Summary!B3"},
        )
        assert code == 200, body
        task = json.loads(body)["task"]
        assert wait(app.store, task["id"])["status"] == "succeeded"
        assert ids(read()["problems"])[0] == "Summary!B3"
        assert len(read(QUERY_STRING="limit=1")["problems"]["items"]) == 1
        assert request(app, "GET", path, QUERY_STRING="limit=0")[0] == 400
        assert request(app, "GET", path, user="bob")[0] == 404
    finally:
        app.close()


def test_a_long_read_of_the_rail_holds_up_no_request_and_survives_an_import(
    tmp_path, monkeypatch
):
    app = create_app(tmp_path / "data", resolve_user=lambda env: env["user"])
    reading, finish, real = threading.Event(), threading.Event(), module._read_survey

    def held(index_path, check, stopped):
        if not reading.is_set():
            with module.WorkbookIndex(index_path):
                reading.set()
                while not finish.wait(0.005):
                    check()
        return real(index_path, check, stopped)

    monkeypatch.setattr(module, "_read_survey", held)
    try:
        workbook = {
            "name": "model.xlsx",
            "data": base64.b64encode(model_bytes()).decode(),
        }
        body = request(app, "POST", "/api/projects", {"workbook": workbook})[1]
        imported = json.loads(body)
        wait(app.store, imported["task"]["id"])
        path = f"/api/projects/{imported['project']['id']}"
        answer = []
        rail = threading.Thread(
            target=lambda: answer.extend(request(app, "GET", path + "/highlights"))
        )
        rail.start()
        assert reading.wait(10)
        answered = threading.Event()

        def other():
            request(app, "GET", path + "/node", QUERY_STRING="nodeId=Summary!B3")
            answered.set()

        threading.Thread(target=other, daemon=True).start()
        assert answered.wait(10), "the request waited for the rail"
        assert rail.is_alive()
        # An import replaces the index being read: the rail reads the new one.
        again = {"operation": "import", "force": True}
        code, body, _ = request(app, "POST", path + "/tasks", again)
        assert code == 200, body
        done = wait(app.store, json.loads(body)["task"]["id"])
        assert done["status"] == "succeeded"
        rail.join(10)
        assert answer[0] == 200
        assert ids(json.loads(answer[1])["problems"]) == ["Model!B4", "Summary!B5"]
    finally:
        finish.set()
        app.close()
