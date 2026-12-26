"""The Report pill: cells collected while investigating, then exported."""

import json

import pytest
import test_app_shell_browser as shell
from conftest import build_discrepancy_workbook
from graph_test_helpers import french_words, open_project

playwright = pytest.importorskip("playwright.sync_api")
browser, live = shell.browser, shell.live
expect = playwright.expect


@pytest.fixture
def board(browser, live):
    """The board pack, open; ``board(size, language)`` gives its page."""
    _, url, upload = live
    project = upload("board.xlsx", build_discrepancy_workbook())
    pages = []

    def open_board(size=shell.DESKTOP, language="en"):
        query = f"lang={language}&project={project['id']}"
        page = shell.open_page(browser, url, size, query)
        pages.append(page)
        page.locator("#project-title").get_by_text("board").wait_for()
        page.project = project["id"]
        return page

    yield open_board
    for page in pages:
        page.close()


def investigate(page, cell):
    """Open a cell from the search of the lineage, as a person does."""
    page.locator("#graph-search").fill(cell)
    page.locator(f"#graph-results [data-related='{cell}']").click()
    reader = page.locator("#graph-preview")
    expect(reader).to_contain_text(
        cell.replace("!", " · "), use_inner_text=True, timeout=20000
    )


def pill(page, count, word="Report"):
    return page.get_by_role("button", name=f"{word} ({count})", exact=True)


@pytest.mark.parametrize("size", shell.VIEWPORTS)
def test_the_pill_counts_the_cells_without_leaving_the_investigation(board, size):
    page = board(size)
    expect(pill(page, 0)).to_be_in_viewport(ratio=1)
    investigate(page, "Board!B4")
    reader = page.locator("#graph-preview")
    reader.get_by_role("button", name="Add to report").click()
    expect(pill(page, 1)).to_be_visible()
    # The cell stays on screen: no dialog comes over it.
    expect(page.get_by_role("dialog")).to_have_count(0)
    investigate(page, "Board!B7")
    expect(reader.get_by_role("button", name="Add to report")).to_be_visible()
    reader.get_by_role("button", name="Add to report").click()
    expect(pill(page, 2)).to_be_visible()
    reader.get_by_role("button", name="Remove from report").click()
    expect(pill(page, 1)).to_be_visible()
    # The choice outlives a reload.
    page.reload()
    expect(pill(page, 1)).to_be_visible()
    pill(page, 1).click()
    dialog = page.get_by_role("dialog", name="Investigation report")
    shell.reads(dialog, "Board!B4")
    expect(dialog.get_by_text("Board!B7", exact=True)).to_have_count(0)
    assert not page.failures


def test_a_cell_of_the_sheet_grid_is_added_too(board):
    page = board()
    page.locator("#tab-data").click()
    page.locator("#excel-window td[data-cell='B5']").click(timeout=20000)
    view = page.locator("#view-data")
    view.get_by_role("button", name="Add to report").click()
    expect(pill(page, 1)).to_be_visible()
    expect(page.get_by_role("dialog")).to_have_count(0)
    expect(view.get_by_role("button", name="Remove from report")).to_be_visible()
    page.locator("#excel-window td[data-cell='B6']").click()
    add = view.get_by_role("button", name="Add to report")
    expect(add).to_be_enabled()
    # There is nothing to report on a blank cell.
    page.locator("#excel-window td[data-cell='A2']").click()
    expect(add).to_be_disabled()
    pill(page, 1).click()
    shell.reads(
        page.get_by_role("dialog", name="Investigation report"), "Free cash flow"
    )


# From the help of the dialog to the title of its first section, in pixels.
APART = """dialog => {
  const help = [...dialog.querySelectorAll('.report-body > .help')].at(-1);
  const title = dialog.querySelector('.report-selection > h3');
  return title.getBoundingClientRect().top - help.getBoundingClientRect().bottom;
}"""


@pytest.mark.parametrize("size", shell.VIEWPORTS)
def test_the_dialog_lists_adds_removes_and_exports(board, size, tmp_path):
    page = board(size)
    investigate(page, "Board!B4")
    page.locator("#graph-add-report").click()
    pill(page, 1).click()
    dialog = page.get_by_role("dialog", name="Investigation report")
    shell.reads(dialog, "Ending cash balance")
    field = dialog.get_by_label("Add a cell")
    field.fill("Board!B6")
    field.press("Enter")
    shell.reads(dialog, "Board!B6")
    field.fill("Board!B999")
    field.press("Enter")
    # A cell that is not in the workbook is refused at once, and can be corrected.
    shell.reads(dialog, "No cell Board!B999 in this workbook")
    expect(field).to_have_value("Board!B999")
    expect(field).to_be_enabled()
    field.fill("Board!B3")
    dialog.get_by_role("button", name="Add", exact=True).click()
    shell.reads(dialog, "Board!B3")
    dialog.get_by_role("button", name="Remove Board!B6").click()
    expect(dialog.get_by_text("Board!B6", exact=True)).to_have_count(0)
    dialog.get_by_role("button", name="Generate HTML report").click()
    link = dialog.get_by_role("link", name="Download HTML report")
    expect(link).to_be_visible(timeout=30000)
    with page.expect_download() as download:
        link.click()
    target = tmp_path / "investigation.html"
    download.value.save_as(target)
    text = target.read_text("utf-8")
    assert "Ending cash balance" in text and 'href="#cell-1"' in text
    assert 'href="#cell-2"' not in text  # B6 was removed.
    # Its head is the one of the other dialogs, and a title stands apart from the
    # help above it.
    close = dialog.get_by_role("button", name="Close the report")
    expect(close).to_have_text("×")
    apart = dialog.evaluate(APART)
    assert apart >= 16, apart
    # The file no longer says what is chosen: it is not offered any more.
    dialog.get_by_role("button", name="Remove Board!B3").click()
    expect(link).to_be_hidden()
    expect(dialog.get_by_role("button", name="Generate HTML report")).to_be_enabled()
    close.click()
    expect(dialog).to_be_hidden()
    expect(page.locator("#report-open")).to_be_focused()
    assert not page.failures


def test_a_chosen_cell_or_capture_that_is_gone_does_not_block_the_report(board):
    """A workbook imported again loses cells, and its images with them."""
    page = board()
    chosen = [{"id": "Board!B4", "label": ""}, {"id": "Board!Z99", "label": ""}]
    page.evaluate(
        "([key, value]) => localStorage.setItem(key, value)",
        [f"linexcel-report:{page.project}", json.dumps(chosen)],
    )

    def with_old_report(route):
        answer = route.fetch()
        body = answer.json()
        body["tasks"].append(
            {
                "id": "0" * 32,
                "operation": "export_html",
                "status": "failed",
                "createdAt": 1,
                "options": {
                    "nodeIds": ["Board!B4"],
                    "captureIds": ["1" * 32 + ":0"],
                    "language": "en",
                },
            }
        )
        route.fulfill(response=answer, json=body)

    page.route(f"**/api/projects/{page.project}", with_old_report)
    page.reload()
    pill(page, 2).click()
    dialog = page.get_by_role("dialog", name="Investigation report")
    generate = dialog.get_by_role("button", name="Generate HTML report")
    generate.click()
    shell.reads(dialog, "Chosen cell not found: Board!Z99")
    dialog.get_by_role("button", name="Remove Board!Z99").click()
    generate.click()
    expect(dialog.get_by_role("link", name="Download HTML report")).to_be_visible(
        timeout=30000
    )


def test_the_dialog_keeps_the_focus_while_the_page_refreshes(board):
    page = board()
    investigate(page, "Board!B4")
    page.locator("#graph-add-report").click()
    pill(page, 1).click()
    remove = page.get_by_role("button", name="Remove Board!B4")
    remove.focus()
    page.get_by_role("dialog").get_by_role(
        "button", name="Generate HTML report"
    ).click()
    remove.focus()
    expect(page.get_by_role("link", name="Download HTML report")).to_be_visible(
        timeout=30000
    )
    expect(remove).to_be_focused()


@pytest.mark.parametrize(
    "typed", ["Cost Centre!$B$2", "cost centre!b2", "'Cost Centre'!b2"]
)
def test_a_reference_is_read_as_the_search_reads_it(browser, live, typed):
    from io import BytesIO

    from openpyxl import Workbook

    _, url, upload = live
    book = Workbook()
    book.active.title = "Cost Centre"
    book.active.append(["Centre", "Cost"])
    book.active.append(["Paris", "=2*3"])
    raw = BytesIO()
    book.save(raw)
    project = upload("costs.xlsx", raw.getvalue())
    page = shell.open_page(browser, url, query=f"lang=en&project={project['id']}")
    try:
        page.locator("#project-title").get_by_text("costs").wait_for()
        pill(page, 0).click()
        page.get_by_label("Add a cell").fill(typed)
        page.keyboard.press("Enter")
        dialog = page.get_by_role("dialog", name="Investigation report")
        shell.reads(dialog, "'Cost Centre'!B2")
        expect(pill(page, 1)).to_be_attached()
    finally:
        page.close()


@pytest.mark.parametrize("answer", ["accepted", "refused"])
def test_another_workbook_can_export_while_the_first_one_waits(
    browser, live, board, answer
):
    _, _, upload = live
    other = upload("other.xlsx", shell.model_bytes())
    page = board()
    for project, cell in ((page.project, "Board!B4"), (other["id"], "Summary!B2")):
        page.evaluate(
            "([key, value]) => localStorage.setItem(key, value)",
            [f"linexcel-report:{project}", json.dumps([{"id": cell, "label": ""}])],
        )
    page.reload()
    held = []

    def hold(route):
        if (route.request.post_data_json or {}).get("operation") == "export_html":
            held.append(route)
        else:
            route.fallback()

    page.route(f"**/api/projects/{page.project}/tasks", hold)
    dialog = page.get_by_role("dialog", name="Investigation report")
    generate = dialog.get_by_role("button", name="Generate HTML report")
    pill(page, 1).click()
    generate.click()
    expect(generate).to_be_disabled()
    page.keyboard.press("Escape")
    open_project(page, other["id"])
    page.locator("#project-title").get_by_text("other").wait_for()
    pill(page, 1).click()
    expect(generate).to_be_enabled()  # The other workbook waits for nothing.
    if answer == "accepted":
        held[0].continue_()
    else:
        held[0].fulfill(status=503, json={"error": {"message": "Serveur occupé"}})
    generate.click()
    expect(dialog.get_by_role("link", name="Download HTML report")).to_be_visible(
        timeout=30000
    )
    assert "Serveur occupé" not in dialog.inner_text()
    page.keyboard.press("Escape")
    open_project(page, page.project)
    page.locator("#project-title").get_by_text("board").wait_for()
    pill(page, 1).click()
    expect(generate).to_be_enabled(timeout=30000)


def test_the_dialog_warns_that_the_table_adds_cells(board):
    page = board()
    pill(page, 0).click()
    dialog = page.get_by_role("dialog", name="Investigation report")
    shell.reads(dialog, "even in cells you did not choose")


def test_an_empty_report_says_how_to_fill_it(board):
    page = board()
    pill(page, 0).click()
    dialog = page.get_by_role("dialog", name="Investigation report")
    shell.reads(dialog, "No cell chosen yet")
    expect(dialog.get_by_role("button", name="Generate HTML report")).to_be_disabled()
    page.keyboard.press("Escape")
    expect(dialog).to_be_hidden()


def test_a_report_the_server_refuses_can_be_asked_again(board):
    page = board()
    investigate(page, "Board!B4")
    page.locator("#graph-add-report").click()
    refusals = []

    def refuse(route):
        body = route.request.post_data_json or {}
        if body.get("operation") == "export_html" and not refusals:
            refusals.append(1)
            route.fulfill(status=503, json={"error": {"message": "Serveur occupé"}})
        else:
            route.fallback()

    page.route("**/api/projects/*/tasks", refuse)
    pill(page, 1).click()
    dialog = page.get_by_role("dialog", name="Investigation report")
    generate = dialog.get_by_role("button", name="Generate HTML report")
    generate.click()
    shell.reads(dialog, "Serveur occupé")
    expect(generate).to_be_enabled()
    generate.click()
    expect(dialog.get_by_role("link", name="Download HTML report")).to_be_visible(
        timeout=30000
    )


def test_each_workbook_keeps_its_own_selection(browser, live, board):
    _, _, upload = live
    other = upload("other.xlsx", shell.model_bytes())
    page = board()
    investigate(page, "Board!B4")
    page.locator("#graph-add-report").click()
    pill(page, 1).click()
    dialog = page.get_by_role("dialog", name="Investigation report")
    dialog.get_by_role("button", name="Generate HTML report").click()
    expect(dialog.get_by_role("link", name="Download HTML report")).to_be_visible(
        timeout=30000
    )
    said = dialog.locator("#report-status").inner_text()
    assert said
    page.keyboard.press("Escape")
    open_project(page, other["id"])
    page.locator("#project-title").get_by_text("other").wait_for()
    pill(page, 0).click()
    expect(dialog.locator("#report-status")).to_have_text("")  # Not the other's.
    expect(dialog.get_by_role("link", name="Download HTML report")).to_be_hidden()
    page.keyboard.press("Escape")
    open_project(page, page.project)
    expect(pill(page, 1)).to_be_visible()


def test_a_report_holds_twenty_cells_at_most(board):
    page = board()
    chosen = [{"id": f"Inputs!A{row}", "label": ""} for row in range(1, 21)]
    page.evaluate(
        "([key, value]) => localStorage.setItem(key, value)",
        [f"linexcel-report:{page.project}", json.dumps(chosen)],
    )
    page.reload()
    expect(pill(page, 20)).to_be_visible()
    investigate(page, "Board!B4")
    page.locator("#graph-add-report").click()
    shell.reads(shell.shown_alert(page), "at most 20 cells")
    expect(pill(page, 20)).to_be_visible()


@pytest.mark.parametrize("size", shell.VIEWPORTS)
def test_the_pill_and_the_dialog_speak_the_chosen_language(board, size):
    page = board(size, "fr")
    expect(pill(page, 0, "Rapport")).to_be_in_viewport(ratio=1)
    investigate(page, "Board!B4")
    page.get_by_role("button", name="Ajouter au rapport").click()
    page.locator("#ui-language").select_option("en")
    expect(pill(page, 1)).to_be_in_viewport(ratio=1)
    # It leaves the name of the workbook, a short one here, whole.
    assert page.locator("#project-title").evaluate(
        "e => e.scrollWidth <= e.clientWidth"
    )
    expect(page.get_by_role("button", name="Remove from report")).to_be_visible()
    pill(page, 1).click()
    dialog = page.get_by_role("dialog", name="Investigation report")
    text = dialog.inner_text().replace("Français", "")
    assert not french_words(text), text
