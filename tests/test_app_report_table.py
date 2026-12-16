"""The investigation report as its reader opens it: a file, without JavaScript.

Its first screen says what differs, where, by how much and why.
"""

import base64
import json

import pytest
import test_app_layout_invariants as layout
import test_app_shell_browser as shell
from conftest import build_discrepancy_workbook, with_saved_results
from graph_test_helpers import french_words
from test_web import request, wait

from linexcel.web import create_app
from linexcel.web_report import prepare_report, write_report

playwright = pytest.importorskip("playwright.sync_api")
browser = shell.browser
expect = playwright.expect

SIZES = [shell.DESKTOP, (824, 768), shell.PHONE]
BOARD = [f"Board!B{row}" for row in range(3, 14)]
VERDICTS = {
    "en": {
        "Board!B4": "Differs from the cache",
        "Board!B7": "Differs from the cache",
        "Board!B12": "Differs from the cache",
        "Board!B8": "Cannot be calculated",
        "Board!B5": "No saved value",
        "Board!B10": "Volatile formula · not compared",
        "Board!B3": "Matches the cache",
    },
    "fr": {
        "Board!B4": "Différent du cache",
        "Board!B8": "Calcul impossible",
        "Board!B5": "Sans valeur enregistrée",
        "Board!B3": "Identique au cache",
    },
}


@pytest.fixture(scope="module")
def report(tmp_path_factory):
    """A report on chosen cells of a workbook, after calculating some of them."""
    root = tmp_path_factory.mktemp("report")
    app = create_app(root / "data", resolve_user=lambda env: env.get("user"))
    # Built once: each build has its own bytes, and would be imported again.
    projects, board = {}, build_discrepancy_workbook()

    def make(chosen, *, language="en", calculate=None, raw=None):
        raw = raw or board
        if raw not in projects:
            book = {"name": "board.xlsx", "data": base64.b64encode(raw).decode()}
            body = {"workbook": book, "name": "Board pack"}
            created = json.loads(request(app, "POST", "/api/projects", body)[1])
            task = wait(app.store, created["task"]["id"])
            assert task["status"] == "succeeded", task
            owner = app.store.tasks[task["id"]]["owner"]
            projects[raw] = (owner, created["project"]["id"])
        owner, project = projects[raw]
        for cell in chosen if calculate is None else calculate:
            task = app.store.submit(owner, project, "evaluate", cell, {})
            assert wait(app.store, task["id"])["status"] == "succeeded", cell
        with app.store.lock:
            snapshot = prepare_report(
                app.store, owner, project, {"nodeIds": chosen, "language": language}
            )
        out = root / f"report-{len(list(root.iterdir()))}"
        out.mkdir()
        return out / write_report(snapshot, out)["file"]

    yield make
    app.close()


@pytest.fixture
def read(browser):
    """Open a report as a file, with scripts disabled and requests recorded."""
    contexts = []

    def open_report(path, size=shell.DESKTOP, *, scripts=False):
        context = browser.new_context(
            java_script_enabled=scripts,
            viewport={"width": size[0], "height": size[1]},
        )
        contexts.append(context)
        page = context.new_page()
        page.asked = []
        page.on("request", lambda request: page.asked.append(request.url))
        page.goto(path.as_uri())
        return page

    yield open_report
    for context in contexts:
        context.close()


def rows(page):
    return page.get_by_role("table").first.locator("tbody tr")


def line(page, cell):
    """What a person reads on the line of a cell."""
    found = rows(page).filter(has_text=cell)
    for place in range(found.count()):
        text = found.nth(place).inner_text()
        first = next(part for part in text.split() if "!" in part)
        if first == cell:
            return " ".join(text.split())
    raise AssertionError(f"no line for {cell}")


def order(page):
    """The cells from top to bottom, as they are laid out."""
    lines = []
    for place in range(rows(page).count()):
        item = rows(page).nth(place)
        name = next(part for part in item.inner_text().split() if "!" in part)
        lines.append((item.bounding_box()["y"], name))
    return [name for _, name in sorted(lines)]


@pytest.mark.parametrize("language", ["en", "fr"])
@pytest.mark.parametrize("size", SIZES)
def test_the_report_opens_on_the_discrepancies(report, read, size, language):
    page = read(report(BOARD, language=language), size)
    heading = page.get_by_role("heading", level=2).first
    expect(heading).to_be_in_viewport(ratio=1)
    total = {"en": "4 of 11 cells differ", "fr": "4 cellules sur 11 diffèrent"}
    assert total[language] in heading.inner_text()
    # The largest difference comes first, whole, on the first screen.
    stale = line(page, "Board!B4")
    for text in ("Ending cash balance", "$12,345,678", "$18,574,926", "+$6,229,248"):
        assert text in stale
    expect(rows(page).first.get_by_text("+$6,229,248")).to_be_in_viewport(ratio=1)
    for cell, words in VERDICTS[language].items():
        assert words in line(page, cell)
    assert "26.3%" in line(page, "Board!B7") and "+8.81 pt" in line(page, "Board!B7")
    assert "2026-12-31" in line(page, "Board!B11")
    days = {"en": "+365 days", "fr": "+365 jours"}
    assert days[language] in line(page, "Board!B11")
    assert "Short" in line(page, "Board!B12") and "Funded" in line(page, "Board!B12")
    # No float noise, no null, and no request but the file itself.
    text = page.locator("body").inner_text()
    assert "18574925.9" not in line(page, "Board!B4")
    assert "null" not in text and "None" not in text
    assert all(url.startswith("file:") for url in page.asked)
    if language == "en":
        assert not french_words(text), french_words(text)


def test_each_row_says_where_its_difference_starts(report, read):
    page = read(report(BOARD))
    assert "Nothing it reads differs" in line(page, "Board!B4")
    assert "Starts at Board!B4." in line(page, "Board!B7")
    assert "Starts at Board!B4." in line(page, "Board!B12")
    # A result that matches does not hide the stale one it was made from.
    matching = line(page, "Board!B6")
    assert "Matches the cache" in matching
    assert "depends on Board!B4, whose saved result differs" in matching
    assert "PriorYear.xlsx" in line(page, "Board!B8")


def test_a_discrepancy_nobody_chose_is_listed_with_its_origin(report, read):
    from openpyxl import Workbook

    book = Workbook()
    book.active.title = "S"
    book.active.append(["Base", "=2*3"])
    book.active.append(["Change", "=B1-B1"])
    raw = with_saved_results(book, {"S": {"B1": "5", "B2": "0"}})
    page = read(report(["S!B2"], raw=raw))
    assert rows(page).count() == 2
    assert (
        "1 of 2 cells differs"
        in page.get_by_role("heading", level=2).first.inner_text()
    )
    stale = line(page, "S!B1")
    assert "Differs from the cache" in stale and "+1" in stale
    assert "Found while calculating S!B2." in stale
    # Nobody chose it: it has no evidence section to lead to.
    expect(page.get_by_role("link", name="S!B1")).to_have_count(0)
    expect(page.get_by_role("link", name="S!B2")).to_have_count(1)


def test_the_trace_opens_source_by_source_without_javascript(report, read):
    page = read(report(BOARD))
    first = rows(page).first
    trace = first.get_by_text("Net cash flow", exact=True)
    expect(trace).to_be_hidden()
    first.get_by_text("Nothing it reads differs").click()
    expect(first.get_by_text("=Cash!B4", exact=True)).to_be_visible()
    first.get_by_text("Ending cash", exact=True).click()
    expect(first.get_by_text("=B2+B3", exact=True)).to_be_visible()
    trace.click()
    first.get_by_text("Inputs!B2:B5", exact=True).click()
    expect(first.get_by_text("17000000.11")).to_be_visible()
    # The differing source of another row is marked in its trace.
    margin = rows(page).filter(has_text="Cash margin")
    margin.get_by_text("Starts at Board!B4.").click()
    expect(margin.get_by_text("$12,345,678 → $18,574,926")).to_be_visible()


@pytest.mark.parametrize("size", [shell.DESKTOP, shell.PHONE])
def test_the_table_is_sorted_without_javascript(report, read, size):
    page = read(report(BOARD), size)
    default = order(page)
    assert default[0] == "Board!B4"
    assert set(default[:4]) == {"Board!B4", "Board!B7", "Board!B11", "Board!B12"}
    page.get_by_text("Workbook order", exact=True).click()
    assert order(page) == BOARD
    page.get_by_text("Amount of the difference", exact=True).click()
    assert order(page)[:3] == ["Board!B4", "Board!B11", "Board!B7"]
    page.get_by_text("Difference in %", exact=True).click()
    assert order(page)[:3] == ["Board!B7", "Board!B4", "Board!B11"]


def test_a_difference_the_format_hides_shows_its_digits(report, read):
    from openpyxl import Workbook

    book = Workbook()
    book.active.title = "Rates"
    book.active["A1"], book.active["B1"] = "Rounded total", "=2+0.3"
    book.active["B1"].number_format = "$#,##0"
    raw = with_saved_results(book, {"Rates": {"B1": "2.1"}})
    text = line(read(report(["Rates!B1"], raw=raw)), "Rates!B1")
    assert "2.1" in text and "2.3" in text and "+0.2" in text
    assert "$2" not in text


@pytest.mark.parametrize("language", ["en", "fr"])
@pytest.mark.parametrize("viewport", list(layout.VIEWPORTS))
def test_the_controls_of_the_report_can_be_hit(report, read, viewport, language):
    chosen = [*BOARD, "Inputs!B2:B5"]
    page = read(
        report(chosen, language=language), layout.VIEWPORTS[viewport], scripts=True
    )
    page.locator("#discrepancies .why summary").first.click()
    page.locator("#discrepancies .trace summary").first.click()
    found = page.evaluate(layout.PROBE, ["body", viewport == "phone"])
    assert found["checked"] > 20
    # The radio of a label is small: the whole label is what a finger meets.
    small = [p for p in found["problems"] if not p[0].startswith("input#sort-")]
    # A report is a document: its page scrolls.
    assert [p for p in small if p[0] != "document" or "sideways" in p[1]] == []
    for label in page.locator(".sort label").all():
        assert label.bounding_box()["height"] >= (44 if viewport == "phone" else 24)


def test_green_marks_an_action_never_a_word(report, read):
    page = read(report(BOARD), scripts=True)
    green = page.evaluate("""() => [...document.querySelectorAll('body *')]
      .filter(e => [...e.childNodes].some(n => n.nodeType === 3 && n.data.trim()))
      .filter(e => getComputedStyle(e).color === 'rgb(20, 91, 75)')
      .map(e => e.textContent)""")
    assert green == []
