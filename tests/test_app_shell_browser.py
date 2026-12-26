"""The studio shell on a real server: Welcome, three views, rail and workbook dialog."""

import io
import json
import os
import re
import threading
from socketserver import ThreadingMixIn
from wsgiref.simple_server import WSGIRequestHandler, WSGIServer, make_server

import pytest
from conftest import build_rail_workbook as model_bytes
from graph_test_helpers import french_words
from openpyxl import Workbook
from test_web import request, wait

from linexcel import highlights
from linexcel._files import once_released
from linexcel.lazy_store import INDEX_FILENAME, LEGACY_INDEX_FILENAMES
from linexcel.web import create_app

playwright = pytest.importorskip("playwright.sync_api")

DESKTOP = (1440, 900)
VIEWPORTS = [DESKTOP]
VIEWS = {
    "en": ["Lineage", "Sheets", "Health"],
    "fr": ["Lignage", "Feuilles", "État"],
}
CORRUPT = b"this is not a workbook at all"


@pytest.fixture(scope="module")
def browser():
    with playwright.sync_playwright() as driver:
        instance = driver.chromium.launch(
            channel=os.environ.get("LINEXCEL_BROWSER_CHANNEL") or None
        )
        yield instance
        instance.close()


def serve(folder):
    """The application on a real server with its data in `folder`, and an upload."""
    app = create_app(folder / "data", resolve_user=lambda env: "alice")

    class Server(ThreadingMixIn, WSGIServer):
        daemon_threads = True

    class Handler(WSGIRequestHandler):
        def log_message(self, *args):
            pass

    server = make_server(
        "127.0.0.1", 0, app, server_class=Server, handler_class=Handler
    )
    thread = threading.Thread(target=server.serve_forever, daemon=True)
    thread.start()

    def upload(name, raw):
        code, body, _ = request(
            app, "POST", "/api/uploads", {"workbook": {"name": name, "size": len(raw)}}
        )
        assert code == 200, body
        upload_id = json.loads(body)["upload"]["id"]
        code, body, _ = request(
            app,
            "PUT",
            f"/api/uploads/{upload_id}/files/0",
            CONTENT_TYPE="application/octet-stream",
            CONTENT_LENGTH=str(len(raw)),
            HTTP_X_UPLOAD_OFFSET="0",
            **{"wsgi.input": io.BytesIO(raw)},
        )
        assert code == 200, body
        code, body, _ = request(app, "POST", f"/api/uploads/{upload_id}/complete", {})
        assert code == 200, body
        result = json.loads(body)
        assert wait(app.store, result["task"]["id"])["status"] == "succeeded"
        return result["project"]

    yield app, f"http://127.0.0.1:{server.server_port}", upload
    server.shutdown()
    thread.join(5)
    server.server_close()
    app.close()


@pytest.fixture
def live(tmp_path):
    yield from serve(tmp_path)


def reads(locator, text, timeout=5000):
    """The text a person sees there, without closed details and hidden panes."""
    playwright.expect(locator).to_contain_text(
        text, use_inner_text=True, timeout=timeout
    )


def open_page(browser, url, size=DESKTOP, query="lang=en"):
    page = browser.new_page(viewport={"width": size[0], "height": size[1]})
    page.failures = []
    page.on("pageerror", lambda error: page.failures.append(str(error)))
    page.goto(f"{url}/?{query}")
    page.locator("#connection[data-state=ok]").wait_for(state="attached")
    return page


def choose_workbook(page, name, raw):
    """Pick a file as a user does, through a visible button and its chooser."""
    button = page.locator("[data-file-pick=workbook]")
    if not button.is_visible():
        button = page.locator("#begin-import")
    with page.expect_file_chooser() as chooser:
        button.click()
    chooser.value.set_files(
        {"name": name, "mimeType": "application/octet-stream", "buffer": raw}
    )
    reads(page.locator("#workbook-files"), name)


def shown_alert(page):
    return page.get_by_role("alert").filter(has_text=re.compile(r"\w"))


# ---------------------------------------------------------------- upload errors


@pytest.mark.parametrize("size", VIEWPORTS)
def test_a_corrupt_workbook_is_refused_in_english_and_the_next_one_imports(
    browser, live, size
):
    _, url, _ = live
    page = open_page(browser, url, size)
    try:
        choose_workbook(page, "broken.xlsx", CORRUPT)
        page.locator("#import-button").click()
        alert = shown_alert(page)
        playwright.expect(alert).to_be_visible()
        text = alert.inner_text()
        assert "workbook" in text and not french_words(text), text
        playwright.expect(alert).to_be_in_viewport(ratio=1)
        # The server will never accept these bytes: there is nothing to resume.
        playwright.expect(page.locator("#upload-resume")).to_be_hidden()
        playwright.expect(page.locator("#import-button")).to_be_enabled()

        choose_workbook(page, "model.xlsx", model_bytes())
        page.locator("#import-button").click()
        playwright.expect(page.locator("#project-title")).to_have_text(
            "model.xlsx", timeout=20000
        )
        playwright.expect(shown_alert(page)).to_have_count(0)
        assert not page.failures
    finally:
        page.close()


def test_a_refused_upload_leaves_nothing_to_resume_after_a_reload(browser, live):
    app, url, _ = live
    page = open_page(browser, url)
    try:
        choose_workbook(page, "broken.xlsx", CORRUPT)
        page.locator("#import-button").click()
        playwright.expect(shown_alert(page)).to_be_visible()
        playwright.expect(page.locator("#import-button")).to_be_enabled()
        assert not app.store.uploads.sessions  # Its bytes no longer use the quota.
        page.reload()
        page.locator("#connection[data-state=ok]").wait_for(state="attached")
        with page.expect_file_chooser():
            page.locator("#begin-import").click()
        playwright.expect(page.locator("#import-button")).to_be_visible()
        playwright.expect(page.locator("#upload-resume")).to_be_hidden()
    finally:
        page.close()


def test_an_interrupted_upload_can_still_be_resumed(browser, live):
    _, url, _ = live
    page = open_page(browser, url)
    try:
        page.route("**/api/uploads/*/files/0", lambda route: route.abort())
        choose_workbook(page, "model.xlsx", model_bytes())
        page.locator("#import-button").click()
        playwright.expect(page.locator("#upload-resume")).to_be_visible()
        page.unroute("**/api/uploads/*/files/0")
        page.locator("#import-button").click()
        playwright.expect(page.locator("#project-title")).to_have_text(
            "model.xlsx", timeout=20000
        )
    finally:
        page.close()


@pytest.mark.parametrize(
    ("answer", "text"),
    [
        ("Connexion interrompue ; reprenez le transfert", "Connection interrupted"),
        ("Transfert interrompu ; fragment incomplet", "Upload interrupted"),
    ],
)
def test_an_upload_the_server_timed_out_is_kept_and_said_in_english(
    browser, live, answer, text
):
    app, url, _ = live
    page = open_page(browser, url)
    try:
        page.route(
            "**/api/uploads/*/files/0",
            lambda route: route.fulfill(
                status=408, json={"error": {"message": answer}}
            ),
        )
        choose_workbook(page, "model.xlsx", model_bytes())
        page.locator("#import-button").click()
        reads(shown_alert(page), text)
        assert not french_words(shown_alert(page).inner_text())
        playwright.expect(page.locator("#upload-resume")).to_be_visible()
        assert len(app.store.uploads.sessions) == 1
        page.unroute("**/api/uploads/*/files/0")
        page.locator("#import-button").click()
        playwright.expect(page.locator("#project-title")).to_have_text(
            "model.xlsx", timeout=20000
        )
    finally:
        page.close()


# ---------------------------------------------------------------- Welcome

# Visible buttons filled with the accent colour, whatever their class names.
PRIMARY = """() => {
  const probe=document.createElement('i');
  probe.style.color='var(--accent)';
  document.body.append(probe);
  const accent=getComputedStyle(probe).color;probe.remove();
  return [...document.querySelectorAll('button,a[href]')]
    .filter(e=>e.checkVisibility({opacityProperty:true,visibilityProperty:true})
      &&getComputedStyle(e).backgroundColor===accent)
    .map(e=>{const b=e.getBoundingClientRect();
      return {text:e.innerText.trim(),top:b.top,bottom:b.bottom,left:b.left,
        right:b.right,hit:e.contains(document.elementFromPoint(
          (b.left+b.right)/2,(b.top+b.bottom)/2))}});
}"""


@pytest.mark.parametrize("workbooks", [0, 12])
@pytest.mark.parametrize("language", ["en", "fr"])
@pytest.mark.parametrize("size", VIEWPORTS)
def test_welcome_shows_one_primary_button_above_the_fold(
    browser, live, size, language, workbooks
):
    _, url, upload = live
    for number in range(workbooks):
        upload(f"workbook {number}.xlsx", model_bytes())
    page = open_page(browser, url, size, f"lang={language}")
    try:
        page.locator("#begin-import").wait_for()
        if workbooks:
            page.get_by_text("workbook 3.xlsx").filter(visible=True).wait_for()
        (primary,) = page.evaluate(PRIMARY)
        assert "Excel" in primary["text"]
        assert primary["top"] >= 0 and primary["bottom"] <= size[1], primary
        assert primary["left"] >= 0 and primary["right"] <= size[0], primary
        assert primary["hit"], "something covers the primary button"
        # The font is the system's: wider on Linux and Android than on Windows.
        for spacing in ("normal", "0.1em"):
            page.add_style_tag(content=f"* {{ letter-spacing: {spacing} }}")
            cut = page.locator("#project-title").evaluate(
                "e => e.scrollWidth - e.clientWidth"
            )
            assert cut <= 0, f"the header cuts the workbook button, {spacing} letters"
        assert not page.failures
    finally:
        page.close()


# ---------------------------------------------------------------- three views


def view_tabs(page):
    views = re.compile("^(Workbook views|Vues du classeur)$")
    return page.get_by_role("tablist", name=views).get_by_role("tab")


@pytest.mark.parametrize("language", ["en", "fr"])
@pytest.mark.parametrize("size", VIEWPORTS)
def test_three_views_are_reachable_with_the_keyboard(browser, live, size, language):
    _, url, upload = live
    project = upload("model.xlsx", model_bytes())
    page = open_page(browser, url, size, f"lang={language}&project={project['id']}")
    try:
        tabs = view_tabs(page)
        playwright.expect(tabs).to_have_count(3)
        for tab, name in zip(tabs.all(), VIEWS[language], strict=True):
            assert name in tab.inner_text()
        tabs.first.focus()
        for key, index in [
            ("End", 2),
            ("Home", 0),
            ("ArrowDown", 1),
            ("ArrowRight", 2),
            ("ArrowUp", 1),
        ]:
            page.keyboard.press(key)
            tab = tabs.nth(index)
            playwright.expect(tab).to_have_attribute("aria-selected", "true")
            playwright.expect(tab).to_be_focused()
            panel = page.locator("#" + (tab.get_attribute("aria-controls") or ""))
            playwright.expect(panel).to_be_visible()
        panels = page.locator("#workspace-content > [role=tabpanel]:visible")
        playwright.expect(panels).to_have_count(1)
        assert not page.failures
    finally:
        page.close()


# ---------------------------------------------------------------- rail


def open_rail(page):
    problems = page.locator("#rail-discrepancies")
    if not problems.is_visible():
        page.locator("#workspace-menu").click()
    playwright.expect(problems).to_be_visible()


@pytest.mark.parametrize("size", VIEWPORTS)
def test_the_rail_lists_problems_and_labeled_results_and_opens_each(
    browser, live, size
):
    _, url, upload = live
    project = upload("model.xlsx", model_bytes())
    page = open_page(browser, url, size, f"lang=en&project={project['id']}")
    try:
        open_rail(page)
        problems = page.locator("#rail-discrepancies")
        reads(problems, "Growth on last year")
        reads(problems, "Forecast")
        results = page.locator("#rail-results")
        reads(results, "Labeled results")
        reads(results, "Net revenue")
        reads(results, "EBITDA")
        reads(results, "at least as often as they are read")
        # The same cell exists on every sheet: a line names its sheet, on screen.
        growth = problems.locator("[data-rail-node='Model!B4']")
        reads(growth, "Model")
        reads(results.locator("[data-rail-node='Summary!B3']"), "Summary")
        # Summary reads Model: its totals are steps, not labeled results.
        assert "Total revenue" not in results.inner_text()

        results.get_by_role("button").filter(has_text="EBITDA").press("Enter")
        reader = page.locator("#graph-preview")
        playwright.expect(reader).to_be_visible()
        reads(reader, "Model!B2-Model!B3")
        reads(reader, "210", timeout=20000)
        # The file saved 999: once calculated, the rail lists the difference.
        open_rail(page)
        reads(problems, "EBITDA", timeout=20000)
        problems.get_by_role("button").filter(has_text="Growth").click()
        reads(reader, "B2/0")
        assert not page.failures
    finally:
        page.close()


def choose_in_rail(page, cell, result):
    """Open a labeled result from the rail, and wait until no task is left.

    The page is rendered as a whole when a task ends, and that marks any cell.
    """
    page.locator(f"#rail-results [data-rail-node='{cell}']").click()
    reader = page.locator("#graph-preview")
    reads(reader, f"Selected cell · {cell}")
    reads(reader, f"Linexcel result: {result}", timeout=20000)
    reads(page.locator("#stats"), "0 active operations", timeout=20000)


def marks_only(page, cell):
    marked = page.locator("#rail-results [aria-current]")
    playwright.expect(marked).to_have_count(1)
    playwright.expect(marked).to_have_attribute("data-rail-node", cell)


def test_the_rail_marks_a_cell_chosen_again(browser, live):
    """Its neighbourhood and its result are kept: no task renders the page."""
    _, url, upload = live
    project = upload("model.xlsx", model_bytes())
    page = open_page(browser, url, query=f"lang=en&project={project['id']}")
    try:
        choose_in_rail(page, "Summary!B2", 350)
        marks_only(page, "Summary!B2")
        choose_in_rail(page, "Summary!B3", 210)
        # The difference found is the last thing that this calculation renders.
        found = page.locator("#rail-discrepancies [data-rail-node='Summary!B3']")
        playwright.expect(found).to_be_visible(timeout=20000)
        marks_only(page, "Summary!B3")
        choose_in_rail(page, "Summary!B2", 350)
        marks_only(page, "Summary!B2")
        assert not page.failures
    finally:
        page.close()


def test_a_cell_of_both_lists_is_marked_once(browser, live):
    """EBITDA is a result to read, and once calculated a cell to check: its two
    rows were marked, as if two cells were chosen."""
    _, url, upload = live
    project = upload("model.xlsx", model_bytes())
    page = open_page(browser, url, query=f"lang=en&project={project['id']}")
    marked = page.locator("#rail-index [aria-current]")
    try:
        choose_in_rail(page, "Summary!B3", 210)
        to_check = page.locator("#rail-discrepancies [data-rail-node='Summary!B3']")
        playwright.expect(to_check).to_be_visible(timeout=20000)
        # The row that was pressed keeps the mark; then the other one takes it.
        for part in ("#rail-results", "#rail-discrepancies"):
            row = page.locator(f"{part} [data-rail-node='Summary!B3']")
            row.click()
            playwright.expect(row).to_have_attribute("aria-current", "true")
            playwright.expect(marked).to_have_count(1)
        assert not page.failures
    finally:
        page.close()


def test_the_rail_marks_a_calculated_cell_after_a_reload(browser, live):
    """The cell the workbook opens on: its neighbourhood comes with the page."""
    _, url, upload = live
    book = Workbook()
    book.active.title = "Data"
    book.active["A1"] = 2
    summary = book.create_sheet("Summary")
    summary["A1"], summary["B1"] = "Total", "=Data!A1*2"
    raw = io.BytesIO()
    book.save(raw)
    project = upload("total.xlsx", raw.getvalue())
    page = open_page(browser, url, query=f"lang=en&project={project['id']}")
    try:
        choose_in_rail(page, "Summary!B1", 4)
        page.reload()
        # The sheet map is the last thing that opening a workbook renders.
        sheets = page.locator(".react-flow__node")
        playwright.expect(sheets).to_have_count(2, timeout=20000)
        reads(page.locator("#stats"), "0 active operations")
        choose_in_rail(page, "Summary!B1", 4)
        marks_only(page, "Summary!B1")
        assert not page.failures
    finally:
        page.close()


# The lines of a row of the rail, and how many of its dots are inside the part
# of it that is drawn.
DOTS = """row => {
  const cut = parseFloat(/inset\\(0px 0px 0px ([\\d.]+)px\\)/
    .exec(getComputedStyle(row).clipPath)[1]);
  const edge = row.getBoundingClientRect().left + cut;
  const parts = [...row.children].map(part => part.getBoundingClientRect());
  return {
    lines: new Set(parts.map(part => Math.round(part.top))).size,
    seen: parts.filter(part => part.left >= edge - 1).length,
  };
}"""


@pytest.mark.parametrize("language", ["en", "fr"])
def test_a_rail_line_shows_the_whole_reason_and_sheet(browser, live, language):
    _, url, upload = live
    project = upload("model.xlsx", model_bytes())
    page = open_page(browser, url, query=f"lang={language}&project={project['id']}")
    try:
        line = page.locator("#rail-discrepancies [data-rail-node='Summary!B5'] small")
        reads(line, {"en": "No saved value", "fr": "Sans valeur enregistrée"}[language])
        reads(line, "Summary")
        # The title covers a cell without a saved value, which is no discrepancy.
        title = {"en": "Cells to check", "fr": "Cellules à vérifier"}[language]
        reads(page.locator("#rail-discrepancies h3"), title)
        # Where the two do not fit on one line, the dot between them goes: the
        # part that holds it is cut off at the start of a line.
        page.add_style_tag(content=".rail-row > small { width: 150px }")
        wrapped = line.evaluate(DOTS)
        assert wrapped["lines"] == 2 and wrapped["seen"] == 0, wrapped
        page.add_style_tag(content=".rail-row > small { width: 300px }")
        assert line.evaluate(DOTS) == {"lines": 1, "seen": 1}
        cut = """root => [root, ...root.querySelectorAll('*')]
            .filter(e => e.scrollWidth > e.clientWidth && e.clientWidth)
            .map(e => e.textContent)"""
        assert line.evaluate(cut) == []
        assert not page.failures
    finally:
        page.close()


@pytest.mark.parametrize("size", VIEWPORTS)
def test_the_rail_says_how_many_problems_it_leaves_out(browser, live, size):
    _, url, upload = live
    book = Workbook()
    sheet = book.active
    sheet.title = "Rates"
    for row in range(1, 31):
        sheet.cell(row, 1, f"Rate {row}")
        sheet.cell(row, 2, f"={row}*2")  # openpyxl saves no result.
    raw = io.BytesIO()
    book.save(raw)
    project = upload("rates.xlsx", raw.getvalue())
    page = open_page(browser, url, size, f"lang=en&project={project['id']}")
    try:
        open_rail(page)
        problems = page.locator("#rail-discrepancies")
        reads(problems, "of 30")
        rows = problems.locator("[data-rail-node]")
        assert 0 < rows.count() < 30
        problems.get_by_role("button", name="Show more").click()
        playwright.expect(rows).to_have_count(30)
        assert not page.failures
    finally:
        page.close()


@pytest.mark.parametrize("language", ["en", "fr"])
def test_a_scan_that_was_cut_is_never_an_all_clear(
    browser, live, monkeypatch, language
):
    _, url, upload = live
    project = upload("model.xlsx", model_bytes())
    monkeypatch.setattr(highlights, "MAX_SCANNED", 1)
    highlights._surveys.clear()
    page = open_page(browser, url, query=f"lang={language}&project={project['id']}")
    read = (
        "None found in the part of the workbook that was read"
        if language == "en"
        else "Rien trouvé dans la partie lue du classeur"
    )
    try:
        for part in ("#rail-discrepancies", "#rail-results"):
            reads(page.locator(part), read)
            text = page.locator(part).inner_text()
            for wrong in ("No saved error", "Aucune erreur", "No labeled", "Aucune f"):
                assert wrong not in text
            assert not re.search(r"\b0 (of|sur)\b", text), text
    finally:
        highlights._surveys.clear()
        page.close()


def test_a_failed_rail_request_says_so_and_can_be_retried(browser, live):
    _, url, upload = live
    project = upload("model.xlsx", model_bytes())
    page = browser.new_page(viewport={"width": 1440, "height": 900})
    try:
        page.route(
            "**/highlights*",
            lambda route: route.fulfill(
                status=503,
                json={"error": {"message": "Service temporairement indisponible"}},
            ),
        )
        page.goto(f"{url}/?lang=en&project={project['id']}")
        problems = page.locator("#rail-discrepancies")
        reads(problems, "Service temporarily unavailable")
        page.unroute("**/highlights*")
        problems.get_by_role("button", name="Retry").click()
        reads(problems, "Growth on last year")
    finally:
        page.close()


# ---------------------------------------------------------------- workbook dialog


@pytest.mark.parametrize("size", VIEWPORTS)
def test_the_workbook_dialog_switches_and_imports(browser, live, size):
    _, url, upload = live
    first = upload("first.xlsx", model_bytes())
    upload("second.xlsx", model_bytes())
    page = open_page(browser, url, size, f"lang=en&project={first['id']}")
    try:
        title = page.locator("#project-title")
        playwright.expect(title).to_have_text("first.xlsx")
        switch = page.locator("#workbook-switch")
        switch.focus()
        page.keyboard.press("Enter")
        dialog = page.get_by_role("dialog", name="Workbooks")
        playwright.expect(dialog).to_be_visible()
        page.keyboard.press("Escape")
        playwright.expect(dialog).to_be_hidden()
        playwright.expect(switch).to_be_focused()

        switch.click()
        dialog.get_by_role("searchbox").fill("second")
        playwright.expect(dialog.locator("[data-project]")).to_have_count(1)
        dialog.locator("[data-project]").click()
        playwright.expect(dialog).to_be_hidden()
        playwright.expect(title).to_have_text("second.xlsx")

        switch.click()
        if not page.locator("#import-button").is_visible():
            dialog.get_by_text("Import a workbook").click()
        choose_workbook(page, "broken.xlsx", CORRUPT)
        page.locator("#import-button").click()
        alert = dialog.get_by_role("alert").filter(has_text="workbook")
        playwright.expect(alert).to_be_visible()
        playwright.expect(alert).to_be_in_viewport(ratio=1)
        playwright.expect(title).to_have_text("second.xlsx")
        assert not page.failures
    finally:
        page.close()


@pytest.mark.parametrize("size", VIEWPORTS)
def test_an_index_to_rebuild_says_so_once_with_its_button(browser, live, size):
    app, url, upload = live
    project = upload("model.xlsx", model_bytes())
    owner = next(iter(app.store.tasks.values()))["owner"]
    folder = app.store.project_path(owner, project["id"])
    old = folder / LEGACY_INDEX_FILENAMES[0]
    # The library catalog may still be reading the index that was published.
    once_released(lambda: (folder / INDEX_FILENAME).rename(old), seconds=20)
    page = open_page(browser, url, size, f"lang=en&project={project['id']}")
    try:
        said = page.get_by_text("Index created by an earlier version").filter(
            visible=True
        )
        playwright.expect(said).to_have_count(1)
        box = page.locator("#pattern-refresh .notice").bounding_box()
        view = page.locator("#view-graph").bounding_box()
        assert box and view
        assert view["x"] + 8 <= box["x"]
        assert box["x"] + box["width"] <= view["x"] + view["width"] - 8
        page.locator("#refresh-structure").click()
        open_rail(page)
        reads(page.locator("#rail-results"), "Net revenue", timeout=20000)
        playwright.expect(said).to_have_count(0)
        assert not page.failures
    finally:
        page.close()


# ---------------------------------------------------------------- former tabs


@pytest.mark.parametrize("size", VIEWPORTS)
def test_nothing_of_the_seven_former_tabs_is_out_of_reach(browser, live, size):
    """Where each former tab went, found by what the user reads and clicks."""
    _, url, upload = live
    project = upload("model.xlsx", model_bytes())
    page = open_page(browser, url, size, f"lang=en&project={project['id']}")
    tabs = view_tabs(page)
    expect = playwright.expect
    try:
        # Nodes: the filtered list of cells, and the complete record of one.
        tabs.nth(0).click()
        page.get_by_role("button", name="Cell list").click()
        page.locator("#sheet-filter").select_option("Summary")
        rows = page.locator("#node-list [data-node]:not([disabled])")
        expect(rows.filter(has_text="Data")).to_have_count(0)
        page.locator("#search").fill("EBITDA")
        reads(rows.first, "EBITDA")
        rows.filter(has_text="=Model!B2-Model!B3").click()
        reader = page.locator("#graph-preview")
        reads(reader, "=Model!B2-Model!B3")
        expect(reader.get_by_role("button", name="Recalculate")).to_be_visible()
        reads(reader, "Sources · 2")
        reads(reader, "Dependents · 0")
        reader.get_by_text("Canonical formula and provenance").click()
        reads(reader, "Saved value / cache")
        expect(reader.get_by_text("Recalculation technical details")).to_be_visible(
            timeout=20000
        )
        reader.get_by_role("tab", name="AI documentation").click()
        expect(reader.get_by_role("button", name="Generate")).to_be_visible()

        # Graph: the neighbourhood of that cell, then the map of the sheets.
        if page.locator("#node-back-list").is_visible():
            page.locator("#node-back-list").click()
        page.get_by_role("button", name="Cell lineage").click()
        cards = page.locator(".react-flow__node")
        expect(cards.filter(has_text="Summary · B3")).to_be_attached()
        page.get_by_role("button", name="Sheet map").click()
        sheets = page.locator(".react-flow__node-sheet")
        expect(sheets.filter(has_text="Model")).to_be_attached(timeout=20000)

        # Data and Captures: the sheet grid, Datasette and the sheet images.
        tabs.nth(1).click()
        reads(page.locator("#excel-window"), "Revenue", timeout=20000)
        options = page.locator("#data-options")
        if options.is_visible():
            options.locator("summary").click()
        expect(page.get_by_role("link", name="Open Datasette")).to_be_visible()
        page.get_by_role("button", name="Sheet captures").click()
        expect(page.get_by_role("button", name="Generate captures")).to_be_visible()

        # Operations, Diagnostics, and what the Sheets tab counted per sheet.
        tabs.nth(2).click()
        health = page.locator("#view-health")
        for text in [
            "Import complete",
            "Structural import",  # An operation, with its result.
            "Capabilities recorded at import",
            "Requested budget",
            "AI workbook overview",
        ]:
            reads(health, text)
        sheet = health.locator(".diagnostic-sheet").filter(has_text="Summary")
        reads(sheet, "3 formulas")
        sheet.get_by_role("button", name="Explore this sheet").click()
        expect(page.locator("#sheet-filter")).to_have_value("Summary")
        expect(rows.first).to_be_visible()

        # The sidebar: settings, storage, backup, export, report and deletion.
        page.locator("#settings-open").click()
        expect(page.get_by_role("dialog", name="Settings")).to_be_visible()
        page.keyboard.press("Escape")
        page.locator(".project-utilities > summary").click()
        for name in ["Report (0)", "Delete"]:
            expect(page.get_by_role("button", name=name)).to_be_visible()
        for name in ["Back up workspace", "Export JSON"]:
            expect(page.get_by_role("link", name=name)).to_be_visible()
        page.keyboard.press("Escape")
        page.locator("#workbook-switch").click()
        dialog = page.get_by_role("dialog", name="Workbooks")
        expect(dialog.get_by_text("Local storage")).to_be_visible()
        assert not page.failures
    finally:
        page.close()
