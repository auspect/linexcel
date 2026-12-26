"""The sheet grid on a real server: a value is read whole, under its plain name."""

import pytest
import test_app_shell_browser as shell
from conftest import build_discrepancy_workbook
from graph_test_helpers import french_words

playwright = pytest.importorskip("playwright.sync_api")
browser, live = shell.browser, shell.live

# The text of a cell against the box that cuts it, and the width of each column.
MEASURE = """root => {
  const cells = [...root.querySelectorAll('td')].map(td => {
    const text = document.createRange();
    text.selectNodeContents(td);
    const inner = text.getBoundingClientRect(), box = td.getBoundingClientRect();
    return {cell: td.dataset.cell, text: td.textContent,
      cut: Math.round(Math.max(inner.right - box.right, box.left - inner.left))};
  });
  const columns = [...root.querySelectorAll('thead th')].slice(1)
    .map(th => Math.round(th.getBoundingClientRect().width));
  return {cells, columns};
}"""


def grid(browser, live, size, raw, language="en"):
    _, url, upload = live
    project = upload("board.xlsx", raw)
    page = shell.open_page(
        browser, url, size, f"lang={language}&project={project['id']}"
    )
    page.locator("#project-title").get_by_text("board").wait_for()
    page.locator("#tab-data").click()
    playwright.expect(page.locator("#excel-window td").first).to_be_visible(
        timeout=20000
    )
    return page


@pytest.mark.parametrize("size", shell.VIEWPORTS)
def test_every_value_of_a_narrow_column_is_shown_whole(browser, live, size):
    page = grid(browser, live, size, build_discrepancy_workbook())
    try:
        measured = page.locator("#excel-window").evaluate(MEASURE)
        cells = {cell["cell"]: cell for cell in measured["cells"]}
        assert cells["B3"]["text"] == "$70,728,469.49"
        assert cells["B4"]["text"] == "$12,345,678"
        # The minus sign goes before the currency, as Excel writes it.
        assert cells["B13"]["text"] == "-$18,574,926"
        assert cells["B11"]["text"] == "2025-12-31"
        for name in ("A4", "A6", "A9", "B3", "B4", "B6", "B11", "B13"):
            assert cells[name]["cut"] <= 0, cells[name]
        assert min(measured["columns"]) >= 88
        # The title spills over the empty cells beside it: it widens no column.
        assert measured["columns"][0] < 200
        assert not page.failures
    finally:
        page.close()


def test_a_long_text_does_not_push_the_values_away(browser, live):
    from io import BytesIO

    from openpyxl import Workbook

    book = Workbook()
    book.active.append(["An explanation nobody shortened. " * 20, 1234567890.5])
    book.active["B1"].number_format = "#,##0.00"
    raw = BytesIO()
    book.save(raw)
    page = grid(browser, live, shell.DESKTOP, raw.getvalue())
    try:
        measured = page.locator("#excel-window").evaluate(MEASURE)
        assert measured["columns"][0] <= 240
        assert measured["cells"][1]["text"] == "1,234,567,890.50"
        assert measured["cells"][1]["cut"] <= 0
    finally:
        page.close()


@pytest.mark.parametrize(
    ("language", "expected"),
    [
        (
            "en",
            "Columns B–D, F are hidden in Excel and are not in the grid. "
            "Rows 2–3 are hidden in Excel and are not in the grid.",
        ),
        (
            "fr",
            "Colonnes B–D, F masquées dans Excel, absentes de la grille. "
            "Lignes 2–3 masquées dans Excel, absentes de la grille.",
        ),
    ],
)
def test_the_grid_says_what_excel_hides(browser, live, language, expected):
    """The area announced seven columns over a grid that drew three, with a blank
    strip where the others would be."""
    from io import BytesIO

    from openpyxl import Workbook

    book = Workbook()
    for row in range(1, 6):
        book.active.append([f"{row}{letter}" for letter in "abcdefg"])
    for column in "BCDF":
        book.active.column_dimensions[column].hidden = True
    for row in (2, 3):
        book.active.row_dimensions[row].hidden = True
    raw = BytesIO()
    book.save(raw)
    page = grid(browser, live, shell.DESKTOP, raw.getvalue(), language)
    try:
        playwright.expect(page.locator("#excel-key")).to_have_text(expected)
        window = page.locator("#excel-window")
        assert window.locator("thead th").all_inner_texts()[1:] == ["A", "E", "G"]
        # The frame ends with the last column, but for its own border.
        beyond = window.evaluate(
            """frame => frame.getBoundingClientRect().right
              - frame.querySelector('table').getBoundingClientRect().right"""
        )
        assert 0 <= beyond <= 3, beyond
        assert not page.failures
    finally:
        page.close()


def test_the_grid_explains_its_sign_only_where_it_uses_it(browser, live):
    page = grid(browser, live, shell.DESKTOP, build_discrepancy_workbook())
    try:
        # Board!B5 is a formula without a saved value; nothing is hidden.
        cell = page.locator("#excel-window td[data-cell='B5']")
        playwright.expect(cell).to_have_text("∅")
        key = page.locator("#excel-key")
        playwright.expect(key).to_have_text("∅: a formula without a saved value.")
        page.locator("#data-sheet").select_option(index=1)
        playwright.expect(cell).not_to_have_text("∅")
        playwright.expect(key).to_be_hidden()
        assert not page.failures
    finally:
        page.close()


@pytest.mark.parametrize(
    ("language", "name"), [("en", "Sheet grid"), ("fr", "Grille de la feuille")]
)
def test_the_grid_is_named_for_what_it_shows(browser, live, language, name):
    page = grid(browser, live, shell.DESKTOP, build_discrepancy_workbook(), language)
    try:
        view = page.locator("#view-data")
        heading = view.get_by_role("heading", name=name, exact=True)
        playwright.expect(heading).to_be_visible()
        pane = view.get_by_role("button", name=name, exact=True)
        playwright.expect(pane).to_have_attribute("aria-pressed", "true")
        if language == "en":
            assert not french_words(page.locator("#sheet-grid > h3").inner_text())
    finally:
        page.close()
