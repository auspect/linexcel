"""What an exported report lists beside the chosen cells, and what it says of them.

Each workbook is calculated by the server, then exported as a person would.
"""

import base64
import html
import io
import json
import re

import pytest
from conftest import with_saved_results
from graph_test_helpers import french_words
from openpyxl import Workbook
from test_web import request, wait

from linexcel import web_report
from linexcel.web import create_app


@pytest.fixture
def export(tmp_path):
    """The text of each row of the report on some cells, by cell."""
    app = create_app(tmp_path / "data", resolve_user=lambda env: env.get("user"))

    def make(raw, chosen, calculate, *, references=(), language="en"):
        def upload(name, data):
            return {"name": name, "data": base64.b64encode(data).decode()}

        body = {
            "workbook": upload("main.xlsx", raw),
            "references": [upload(name, data) for name, data in references],
        }
        code, answer, _ = request(app, "POST", "/api/projects", body)
        assert code == 200, answer
        created = json.loads(answer)
        assert wait(app.store, created["task"]["id"])["status"] == "succeeded"
        owner = app.store.tasks[created["task"]["id"]]["owner"]
        project = created["project"]["id"]
        for cell in calculate:
            task = app.store.submit(owner, project, "evaluate", cell, {})
            assert wait(app.store, task["id"])["status"] == "succeeded", cell
        with app.store.lock:
            snapshot = web_report.prepare_report(
                app.store, owner, project, {"nodeIds": chosen, "language": language}
            )
        root = tmp_path / "report"
        root.mkdir()
        page = (root / web_report.write_report(snapshot, root)["file"]).read_text(
            "utf-8"
        )

        def text(part):
            return " ".join(html.unescape(re.sub(r"<[^>]+>", " ", part)).split())

        table = page.split("<tbody", 1)[1].split("</tbody>", 1)[0]
        rows = [text(row) for row in table.split("<tr")[1:]]
        return text(page.split("<tbody", 1)[0].split("<body>")[1]), rows, text(page)

    yield make
    app.close()


def row_of(rows, cell):
    found = [row for row in rows if f" Cell {cell} " in f" {row} "]
    assert len(found) == 1, (cell, rows)
    return found[0]


def sheet(cells, saved):
    book = Workbook()
    book.active.title = "S"
    for cell, value in cells.items():
        book.active[cell] = value
    return with_saved_results(book, {"S": saved})


def test_every_known_discrepancy_is_listed_or_counted(export, monkeypatch):
    monkeypatch.setattr(web_report, "MAX_FOUND", 2)
    stale = {f"A{row}": f"={row}*2" for row in range(2, 7)}
    raw = sheet({"A1": 1} | stale, dict.fromkeys(stale, "1"))
    head, rows, _ = export(raw, ["S!A1"], [f"S!{cell}" for cell in stale])
    assert sum("Differs from the cache" in row for row in rows) == 2
    assert "Known discrepancies not listed here: at least 3." in head


def test_a_source_of_a_chosen_cell_comes_before_unrelated_discrepancies(
    export, monkeypatch
):
    monkeypatch.setattr(web_report, "MAX_FOUND", 2)
    cells = {"A2": "=2*2", "A3": "=3*2", "C1": "=2*3", "C2": "=C1-C1"}
    raw = sheet(cells, {"A2": "1", "A3": "1", "C1": "5", "C2": "0"})
    head, rows, _ = export(raw, ["S!C2"], ["S!A2", "S!A3", "S!C2"])
    assert "It depends on S!C1, whose saved result differs." in row_of(rows, "S!C2")
    assert "Found while calculating S!C2." in row_of(rows, "S!C1")
    assert "not listed here: at least 1" in head


def test_a_source_without_a_saved_result_keeps_the_cause_open(export):
    """D1 was calculated; C1, met on the way, reads B1 which the file leaves empty."""
    cells = {"A1": 10, "B1": "=A1+1", "C1": "=B1+1", "D1": "=C1+1"}
    raw = sheet(cells, {"C1": "99", "D1": "100"})
    _, rows, page = export(raw, ["S!D1"], ["S!D1"])
    assert "Starts at S!C1." in row_of(rows, "S!D1")
    met = row_of(rows, "S!C1")
    assert "No compared cell it reads differs, but 1 has no saved result" in met
    assert "Nothing it reads differs" not in page


def test_a_difference_is_followed_through_a_cell_without_a_saved_result(export):
    cells = {"A1": "=2*3", "B1": "=A1+1", "C1": "=B1+1"}
    _, rows, _ = export(sheet(cells, {"A1": "5", "C1": "7"}), ["S!C1"], ["S!C1"])
    assert "Starts at S!A1." in row_of(rows, "S!C1")
    assert "Nothing it reads differs" in row_of(rows, "S!A1")


def test_a_report_on_a_cycle_claims_no_difference_that_is_not_there(export):
    book = Workbook()
    book.active.title = "S"
    book.calculation.iterate = True
    cells = {"A1": "=10+0.5*B1", "B1": "=0.5*A1", "C1": "=A1+1"}
    for cell, formula in cells.items():
        book.active[cell] = formula
    raw = with_saved_results(book, {"S": {"C1": "999"}})
    _, rows, page = export(raw, ["S!C1"], ["S!C1"])
    said = "No compared cell it reads differs, but 2 have no saved result"
    assert said in row_of(rows, "S!C1")
    assert "It reads another cell that differs" not in page


def test_a_cell_of_another_workbook_is_named_as_excel_does(export):
    main, other = Workbook(), Workbook()
    main.active.title, other.active.title = "Main", "Ref"
    main.active["A1"] = "=[ref.xlsx]Ref!B1+1"
    other.active["A1"], other.active["B1"] = 5, "=A1*2"
    _, rows, _ = export(
        with_saved_results(main, {"Main": {"A1": "100"}}),
        ["Main!A1"],
        ["Main!A1"],
        references=[("ref.xlsx", with_saved_results(other, {"Ref": {"B1": "99"}}))],
    )
    row = row_of(rows, "Main!A1")
    assert "Starts at '[ref.xlsx]Ref'!B1." in row
    assert not any("external:" in row for row in rows), rows


def test_a_french_report_says_in_french_why_a_cell_was_refused(export):
    book = Workbook()
    book.active.title = "S"
    book.active["A1"] = "=[Absent.xlsx]Summary!C12"
    book.active["A2"], book.active["A3"] = "=A3+1", "=A2+1"
    stream = io.BytesIO()
    book.save(stream)
    chosen = ["S!A1", "S!A2"]
    _, rows, page = export(stream.getvalue(), chosen, chosen, language="fr")
    refused = [row for row in rows if "Calcul impossible" in row]
    assert len(refused) == 2
    assert any("le classeur Absent.xlsx n’a pas été fourni" in row for row in refused)
    assert any("Référence circulaire" in row for row in refused)
    said = page.split("Preuves et couverture détaillées")[0]
    for english in ("Unresolved", "not supplied", "Circular", "require"):
        assert english not in said
    assert french_words(said)


def test_the_size_of_a_difference_is_written_with_one_sign(export):
    book = Workbook()
    book.active.title = "S"
    book.active["A1"] = "=3*100"
    book.active["A1"].number_format = "+$#,##0;-$#,##0"
    raw = with_saved_results(book, {"S": {"A1": "200"}})
    _, rows, _ = export(raw, ["S!A1"], ["S!A1"])
    assert "+$100 +50%" in row_of(rows, "S!A1") and "++" not in rows[0]


@pytest.mark.parametrize("language", ["en", "fr"])
def test_a_row_says_whose_kept_values_its_result_rests_on(export, language):
    """And a value that Excel did not keep is named in the language of the report."""
    from test_external import _link, linked_workbook
    from test_kept_links import _saved

    cells = {
        "A1": "='[1]Data'!B1*2",
        "A2": "=A1+1",
        "A3": "='[1]Data'!Z9",
        "A4": "=1+1",
    }
    raw = linked_workbook(cells, [_link("Rates.xlsx", "Data", {"B1": 7})])
    chosen = [f"S!{cell}" for cell in cells]
    _, rows, _ = export(_saved(raw, "A2", 99), chosen, chosen, language=language)
    word = {"en": "Cell", "fr": "Cellule"}[language]

    def of(cell):
        (found,) = [row for row in rows if f"{word} {cell} " in row]
        return found

    said = {
        "en": "Calculated from the values Excel kept of Rates.xlsx, not supplied.",
        "fr": "Calculée avec les valeurs qu’Excel a gardées de Rates.xlsx, non fourni.",
    }[language]
    assert [said in of(cell) for cell in chosen] == [True, True, False, False]
    stale = of("S!A2")
    assert "99" in stale and "15" in stale
    refused = of("S!A3")
    if language == "fr":
        assert "le classeur Rates.xlsx n’a pas été fourni." in refused
        assert "Ce fichier ne garde aucune valeur de sa cellule Z9." in refused
        assert "keeps no value" not in refused
    else:
        assert "This file keeps no value of its Z9" in refused


def test_a_cell_met_on_the_way_says_so_too_if_it_rests_on_kept_values(export):
    """Both differ and were met while calculating A4; only one reads the link."""
    from test_external import _link, linked_workbook
    from test_kept_links import _saved

    cells = {
        "A1": "='[1]Data'!B1*2",
        "A2": "=SUM(A1:A1)+1",
        "A3": "=1+1",
        "A4": "=A2+A3",
    }
    raw = linked_workbook(cells, [_link("Rates.xlsx", "Data", {"B1": 7})])
    raw = _saved(_saved(raw, "A2", 99), "A3", 98)
    _, rows, _ = export(raw, ["S!A4"], ["S!A4"])
    said = "Calculated from the values Excel kept of Rates.xlsx, not supplied."
    met = "Found while calculating S!A4."
    assert said in row_of(rows, "S!A4") and met not in row_of(rows, "S!A4")
    assert said in row_of(rows, "S!A2") and met in row_of(rows, "S!A2")
    assert said not in row_of(rows, "S!A3") and met in row_of(rows, "S!A3")
