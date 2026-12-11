"""Screens of an import cut by its time budget (lot 2 ter, budget step,
reprise after the independent visual review).

A mounted application with a partial index: a formula not analyzed with a
saved value, one without, and the refused calculation the server returns
for them, as the import and lazy.py produce them.
"""

import json
import os
from pathlib import Path
from urllib.parse import parse_qs, urlsplit

import pytest
from graph_test_helpers import open_workspace_menu
from openpyxl import Workbook

from linexcel.lazy_store import NOT_ANALYZED, build_index, graph_page

playwright = pytest.importorskip("playwright.sync_api")
APP = Path(__file__).parents[1] / "src/linexcel/assets/app.html"


@pytest.fixture(scope="module")
def browser():
    with playwright.sync_playwright() as driver:
        instance = driver.chromium.launch(
            channel=os.environ.get("LINEXCEL_BROWSER_CHANNEL") or None
        )
        yield instance
        instance.close()


def _formula(cell, cached):
    return {
        "id": f"Third!{cell}",
        "sheet": "Third",
        "cell": cell,
        "kind": "cell",
        "formula": f"=B{cell[1:]}*3",
        "cachedValue": cached,
        "cached_value": cached,
        "valueSource": "saved_cache",
        "dependencies": [],
        "diagnostics": [NOT_ANALYZED],
    }


META = {
    "status": "partial",
    "sheetDetails": [
        {"name": "First", "status": "complete", "formulas": 1, "diagnostics": []},
        {
            "name": "Third",
            "status": "partial",
            "reason": "time_budget",
            "formulas": 2,
            "unanalyzedFormulas": 2,
            "diagnostics": [],
        },
    ],
    "diagnostics": [],
    "importEstimate": {
        "readSeconds": 3.0,
        "bytesRead": 50_000,
        "bytesTotal": 50_000,
        "budgetSeconds": 20,
        "seconds": 80,
        "beyondMaximum": False,
        "cause": ["reading", "analysis", "regions"],
        "formulasAnalyzed": 17,
        "formulasPredicted": 243,
        "processedShare": 0.07,
        "uncertain": True,
    },
}
GRAPH = {
    "nodes": [
        _formula("A7", None),
        _formula("A8", 24),
        {
            "id": "Third!B7",
            "sheet": "Third",
            "cell": "B7",
            "kind": "input",
            "value": 70,
            "cachedValue": 70,
            "valueSource": "saved_input",
            "dependencies": [],
            "diagnostics": [],
        },
        {
            "id": "First!A1",
            "sheet": "First",
            "cell": "A1",
            "kind": "cell",
            "formula": "=Third!B7*2",
            "cachedValue": 140,
            "valueSource": "saved_cache",
            "dependencies": ["Third!B7"],
            "diagnostics": [],
        },
    ],
    "edges": [{"source": "Third!B7", "target": "First!A1"}],
    "meta": META,
}


def open_app(browser, viewport, language, *, tasks=None, graph=GRAPH, index=None):
    """The application on ``graph``; ``index``, a workbook index, answers the
    node searches of a lazy ``graph`` as the server does."""
    page = browser.new_page(viewport={"width": viewport[0], "height": viewport[1]})
    errors = []
    page.on("pageerror", lambda error: errors.append(str(error)))
    project = {"id": "p1", "name": "model.xlsx", "revision": 1}
    created = []

    def handle(route):
        request = route.request
        if request.url.endswith(("app-graph.js", "app-graph.css")):
            route.fulfill(
                body=(APP.parent / request.url.rsplit("/", 1)[-1]).read_text(
                    encoding="utf-8"
                ),
                content_type="text/css"
                if request.url.endswith(".css")
                else "application/javascript",
            )
            return
        path = request.url.split("/mounted/", 1)[-1].split("?", 1)[0]
        if not path:
            route.fulfill(
                body=APP.read_text(encoding="utf-8"), content_type="text/html"
            )
            return
        if path == "api/config":
            body = {"limits": {"memoryMb": 1024, "uploadMb": 64}}
        elif path == "api/projects":
            body = {"projects": [project]}
        elif path == "api/projects/p1":
            body = {"project": project, "graph": graph, "tasks": tasks or []}
        elif path == "api/projects/p1/tasks" and request.method == "POST":
            body_in = request.post_data_json
            if body_in.get("operation") != "evaluate":
                route.fulfill(status=409, json={"error": {"message": "fixture"}})
                return
            node_id = body_in.get("nodeId")
            task = {
                "id": str(len(created)),
                "operation": "evaluate",
                "nodeId": node_id,
                "status": "succeeded",
                "result": {
                    "nodeId": node_id,
                    "status": "unsupported",
                    "value": None,
                    "diagnostics": [f"{node_id}: {NOT_ANALYZED}"],
                    "steps": [],
                },
            }
            created.append(task)
            body = {"task": task}
        elif path.startswith("api/tasks/"):
            task = next(t for t in created if t["id"] == path.rsplit("/", 1)[-1])
            body = {"task": task}
        elif path == "api/projects/p1/nodes" and index:
            params = {
                key: values[0]
                for key, values in parse_qs(urlsplit(request.url).query).items()
            }
            body = graph_page(
                index,
                offset=int(params.get("offset", 0)),
                limit=int(params.get("limit", 200)),
                sheet=params.get("sheet") or None,
                query=params.get("q") or None,
                kind=params.get("kind") or None,
            )
        else:
            route.fulfill(status=404, json={"error": {"message": "fixture"}})
            return
        route.fulfill(body=json.dumps(body), content_type="application/json")

    page.route("**/*", handle)
    page.goto(f"http://localhost/mounted/?lang={language}")
    open_workspace_menu(page)
    page.locator("[data-project='p1']").click()
    page.locator("[data-node]").first.wait_for()
    return page, errors


def select(page, node_id):
    if page.locator("#node-back-list").is_visible():
        page.locator("#node-back-list").click()
    page.locator(f"[data-node='{node_id}']").first.click()
    page.locator("#node-detail").wait_for()


VIEWPORTS = [(1440, 900), (390, 844)]


@pytest.mark.parametrize("viewport", VIEWPORTS)
def test_the_refused_result_badge_is_translated(browser, viewport):
    """U1. "Linexcel result · Non pris en charge" in the English interface:
    the status of the inspector summary did not go through translation."""
    page, errors = open_app(browser, viewport, "en")
    try:
        select(page, "Third!A7")
        summary = page.locator(".inspector-summary")
        summary.get_by_text("Linexcel result · Unsupported").wait_for()
        assert "Non pris en charge" not in page.locator("body").inner_text()
        assert not errors
    finally:
        page.close()


@pytest.mark.parametrize("viewport", VIEWPORTS)
def test_unanalyzed_formula_is_explained_before_a_result_exists(browser, viewport):
    page, errors = open_app(browser, viewport, "en")
    try:
        # The index already holds the diagnostic. Hold the operation without a result.
        queued = {
            "task": {
                "id": "queued",
                "operation": "evaluate",
                "nodeId": "Third!A7",
                "status": "queued",
            }
        }
        for path in ("projects/p1/tasks", "tasks/queued"):
            page.route("**/api/" + path, lambda route: route.fulfill(json=queued))
        select(page, "Third!A7")
        warning = "Formula not analyzed within the import's time budget"
        playwright.expect(
            page.locator("#node-detail .notice.error").filter(has_text=warning)
        ).to_be_visible()
        page.locator("#tab-graph").click()
        playwright.expect(
            page.locator("#graph-preview .notice.error").filter(has_text=warning)
        ).to_be_visible()
        assert not errors
    finally:
        page.close()


@pytest.mark.parametrize(
    "language,partial", [("en", "Partial import"), ("fr", "Import partiel")]
)
def test_partial_notice_is_visible_in_the_mobile_graph(browser, language, partial):
    page, errors = open_app(browser, (390, 844), language)
    try:
        page.locator("#tab-graph").click()
        notice = page.locator("#graph-partial-import")
        playwright.expect(notice).to_be_visible()
        playwright.expect(notice).to_contain_text(partial)
        page.locator("#tab-sheets").click()
        playwright.expect(notice).to_be_hidden()
        assert not errors
    finally:
        page.close()


@pytest.mark.parametrize("finding", ["unquoted search", "apostrophe", "defined name"])
def test_graph_uses_the_correct_sheet_address_or_scope(browser, finding):
    cells = [
        ("'Cross Refs'!B15", "Cross Refs", "B15"),
        ("'O''Brien''s Café'!B3", "O'Brien's Café", "B3"),
    ]
    graph = {
        "nodes": [
            {"id": node_id, "sheet": sheet, "cell": cell, "kind": "input"}
            for node_id, sheet, cell in cells
        ]
        + [{"id": "name:*:WorkbookRate", "name": "WorkbookRate", "kind": "name"}],
        "edges": [],
        "meta": {"sheets": [sheet for _, sheet, _ in cells]},
    }
    page, errors = open_app(browser, (1440, 900), "en", graph=graph)
    try:
        page.locator("#tab-graph").click()
        picker = page.locator("#graph-sheet")

        def choose(query, node_id):
            page.locator("#graph-search").fill(query)
            page.locator(f'#graph-results [data-related="{node_id}"]').click()

        if finding == "unquoted search":
            choose("Cross Refs!B15", cells[0][0])
            playwright.expect(picker).to_have_value("Cross Refs")
        else:
            quoted, sheet, _ = cells[1]
            choose(quoted, quoted)
            playwright.expect(picker).to_have_value(sheet)
            if finding == "defined name":
                choose("WorkbookRate", "name:*:WorkbookRate")
                playwright.expect(picker).to_have_value("")
            else:
                for selector in (
                    "#graph-notice",
                    ".graph-reader-heading .section-label",
                ):
                    playwright.expect(page.locator(selector)).to_contain_text(
                        "O'Brien's Café!B3"
                    )
        assert not errors
    finally:
        page.close()


@pytest.mark.parametrize("viewport", VIEWPORTS)
def test_a_formula_not_analyzed_is_explained_in_french(browser, viewport):
    """U2. The refusal of a formula not analyzed showed the server's English
    message in the French interface."""
    page, errors = open_app(browser, viewport, "fr")
    try:
        select(page, "Third!A7")
        detail = page.locator("#node-detail")
        # The refused calculation has come back: before it the banner of the
        # index was alone anyway.
        playwright.expect(detail.locator(".inspector-values")).to_contain_text(
            "Résultat Linexcel · Non pris en charge"
        )
        # Said once: the refusal repeats what the index already said of it.
        playwright.expect(
            detail.get_by_text(
                "Third!A7: Formule non analysée dans le budget de temps de l’import",
                exact=False,
            )
        ).to_have_count(1)
        playwright.expect(detail.locator(".notice.error:visible")).to_have_count(1)
        # Nor does the section of coverage and limits say it again, opened.
        detail.locator("details.calculation-evidence").evaluate("e => e.open = true")
        playwright.expect(detail.locator(".notice.error:visible")).to_have_count(1)
        assert "Formula not analyzed" not in detail.inner_text()
        assert not errors
    finally:
        page.close()


@pytest.fixture(scope="module")
def reference_index(tmp_path_factory):
    """Two sheets whose names need quotes; a formula reads one of their cells."""
    book = Workbook()
    cross = book.active
    cross.title = "Cross Refs"
    cross["B15"] = 7
    cross["B150"] = 8
    book.create_sheet("O'Brien's Café")["B3"] = "='Cross Refs'!$B$15*2"
    root = tmp_path_factory.mktemp("reference-search")
    book.save(root / "references.xlsx")
    build_index(root / "references.xlsx", root / "index.sqlite")
    return root / "index.sqlite"


@pytest.mark.parametrize("tab", ["nodes", "graph"])
@pytest.mark.parametrize("lazy", [False, True], ids=["in-memory", "indexed"])
def test_a_reference_is_found_unquoted_with_dollars_or_begun(
    browser, reference_index, tab, lazy
):
    """`Cross Refs!B15` found nothing: the id of the cell quotes its sheet.

    Both searches read a reference the way it is typed, in a workbook held by
    the page and in one the server searches for it."""
    cross, cafe = "'Cross Refs'!", "'O''Brien''s Café'!"
    graph = graph_page(reference_index)
    page, errors = open_app(
        browser,
        (1440, 900),
        "en",
        graph=graph if lazy else {**graph, "lazy": False},
        index=reference_index if lazy else None,
    )
    try:
        if tab == "graph":
            page.locator("#tab-graph").click()
        field = page.locator("#search" if tab == "nodes" else "#graph-search")
        attribute = "data-node" if tab == "nodes" else "data-related"
        found = page.locator(
            "#node-list [data-node]"
            if tab == "nodes"
            else "#graph-results [data-related]"
        )

        def search(query):
            # Empty first: a list left by the previous query cannot pass.
            field.fill("no such cell")
            playwright.expect(found).to_have_count(0)
            field.fill(query)

        for query, cell in [
            ("Cross Refs!B15", cross + "B15"),
            ("cross refs!$B$15", cross + "B15"),
            ("'Cross Refs'!$B$15", cross + "B15"),
            ("O'Brien's Café!B3", cafe + "B3"),
        ]:
            search(query)
            # The cell named comes first.
            playwright.expect(found.first).to_have_attribute(attribute, cell)
        listed = f"e=>e.map(n=>n.getAttribute('{attribute}'))"
        # A reference being typed lists the cells it begins.
        search("Cross Refs!B")
        playwright.expect(found).to_have_count(2)
        assert sorted(found.evaluate_all(listed)) == [cross + "B15", cross + "B150"]
        # A whole reference typed otherwise than its id lists, after its cell,
        # what the search finds too: here the formula that writes $B$15. Both
        # workbooks give the same list.
        search("'Cross Refs'!$B$15")
        playwright.expect(found).to_have_count(3)
        ids = found.evaluate_all(listed)
        assert ids[0] == cross + "B15"
        assert sorted(ids[1:]) == [cross + "B150", cafe + "B3"]
        assert not errors
    finally:
        page.close()


@pytest.mark.parametrize("language", ["fr", "en"])
def test_a_saved_value_is_said_shown_only_when_the_file_holds_one(browser, language):
    """U3. "Its saved value is shown" beside "Saved cache: Not available":
    the message now says the saved value stays shown when the file holds one,
    and the cell shows it when it does."""
    page, errors = open_app(browser, (1440, 900), language)
    when = (
        "quand le fichier en porte une"
        if language == "fr"
        else "when the file holds one"
    )
    try:
        for node_id, cache in (("Third!A7", None), ("Third!A8", "24")):
            select(page, node_id)
            detail = page.locator("#node-detail")
            detail.get_by_text(when, exact=False).first.wait_for()
            text = detail.inner_text()
            assert "Its saved value is shown" not in text
            if cache:
                assert cache in page.locator(".inspector-summary").inner_text()
        assert not errors
    finally:
        page.close()


@pytest.mark.parametrize(
    ("viewport", "language", "note"),
    [
        (
            (1440, 900),
            "fr",
            "Liste peut-être incomplète : une formule non importée ou non analysée "
            "n’y figure pas.",
        ),
        (
            (390, 844),
            "en",
            "This list may be incomplete: a formula not imported or not analyzed "
            "is missing from it.",
        ),
    ],
)
def test_the_uses_of_a_node_warn_that_they_may_be_incomplete(
    browser, viewport, language, note
):
    """U4. The warning that listed uses may be incomplete stood only in
    Diagnostics; it now stands beside the list of uses of a node."""
    page, errors = open_app(browser, viewport, language)
    try:
        select(page, "Third!B7")
        # The lists of sources and uses stand in the card's provenance.
        page.locator("#node-detail .inspector-evidence > summary").click()
        page.locator("#node-detail").get_by_text(note).first.wait_for()
        # The graph's notice, below the dependents it draws, says it too.
        # The graph package hides that notice at phone width (app-graph.css,
        # frontend/, outside this step): it is checked as text there.
        page.locator("#tab-graph").click()
        notice = page.locator("#graph-notice")
        if viewport[0] > 900:
            notice.get_by_text(note.split(":")[0], exact=False).wait_for()
        else:
            page.wait_for_function(
                "text => document.querySelector('#graph-notice')"
                ".textContent.includes(text)",
                arg=note.split(":")[0],
            )
        assert not errors
    finally:
        page.close()


@pytest.mark.parametrize(
    ("language", "texts"),
    [
        (
            "fr",
            [
                "Lecture des feuilles arrêtée par le budget de 20 s après 3 s, "
                "avec 99 % de leur contenu lu.",
                "Analyse des dépendances arrêtée par le budget de 20 s : 17 formules "
                "analysées sur 243.",
                "Régions de données sautées faute de temps dans le budget de 20 s.",
            ],
        ),
        (
            "en",
            [
                "Reading the sheets stopped by the 20 s budget after 3 s, with 99% "
                "of their content read.",
                "Dependency analysis stopped by the 20 s budget: 17 of 243 formulas "
                "analyzed.",
                "Data regions skipped for lack of time within the 20 s budget.",
            ],
        ),
    ],
)
def test_the_stops_name_the_budget_used(browser, language, texts):
    """U5. "stopped by the budget" did not say which budget: the user could
    not compare it with the budget proposed."""
    page, errors = open_app(browser, (1440, 900), language)
    try:
        page.locator("#tab-diagnostics").click()
        page.locator("#import-estimate").wait_for()
        shown = page.locator("#import-estimate").inner_text()
        for text in texts:
            assert text in shown, (text, shown)
        count = page.locator(".diagnostic-sheet", has_text="First")
        playwright.expect(count).to_contain_text(
            "1 Formula" if language == "en" else "1 Formule"
        )
        if language == "en":
            assert "1 Formulas" not in count.inner_text()
        else:
            duration = page.locator(
                "#import-estimate .keep-together", has_text="20 s :"
            )
            playwright.expect(duration).to_have_css("white-space", "nowrap")
        assert not errors
    finally:
        page.close()


def _timed_out(previous):
    return {
        "id": "t1",
        "projectId": "p1",
        "operation": "import",
        "status": "failed",
        "budget": {"seconds": 20, "memoryMb": 1024},
        "createdAt": 1,
        "error": {
            "kind": "timeout",
            "message": "Import arrêté : le budget de 20 s s’est écoulé à une étape "
            "inconnue. Aucun nouvel index n’a été publié ; l’index précédent reste "
            "consultable. Essayez un budget plus grand, par exemple le double "
            "(40 s) : ce n’est pas une estimation. Il se règle avec « Opérations "
            "longues » dans Réglages › Limites par opération.",
            "suggestedSeconds": 40,
            "previousIndex": previous,
        },
    }


@pytest.mark.parametrize(
    ("language", "heading", "sentence"),
    [
        (
            "fr",
            "Index précédent · Import complet",
            "Les feuilles ci-dessous sont celles de l’index précédent",
        ),
        (
            "en",
            "Previous index · Import complete",
            "The sheets below are those of the previous index",
        ),
    ],
)
def test_after_a_timeout_the_sheets_shown_are_said_to_be_the_previous_index(
    browser, language, heading, sentence
):
    """U6. "Import complete" followed the "Import stopped" notice, and nothing
    said that the sheets listed were those of the previous index."""
    complete = {
        "nodes": GRAPH["nodes"][2:],
        "edges": GRAPH["edges"],
        "meta": {
            "status": "complete",
            "sheetDetails": [
                {
                    "name": "First",
                    "status": "complete",
                    "formulas": 1,
                    "diagnostics": [],
                }
            ],
            "diagnostics": [],
        },
    }
    page, errors = open_app(
        browser, (1440, 900), language, tasks=[_timed_out(True)], graph=complete
    )
    try:
        page.locator("#tab-diagnostics").click()
        page.locator("#import-timeout").wait_for()
        text = page.locator("#diagnostics").inner_text()
        assert heading in text and sentence in text, text
        assert not errors
    finally:
        page.close()


def _import_task(task_id="imp1", *, result=None):
    return {
        "id": task_id,
        "projectId": "p1",
        "operation": "import",
        "status": "succeeded",
        "progress": {"phase": "succeeded"},
        "createdAt": 1,
        "finishedAt": 2,
        "result": result,
        "resultAvailable": True,
    }


def _complete_graph():
    return {
        "nodes": GRAPH["nodes"][2:],
        "edges": GRAPH["edges"],
        "meta": {
            "status": "complete",
            "sheetDetails": [
                {
                    "name": "First",
                    "status": "complete",
                    "formulas": 1,
                    "diagnostics": [],
                }
            ],
            "diagnostics": [],
        },
    }


def _open_import_status(page):
    open_workspace_menu(page)
    if not page.locator("#import-panel").evaluate("e => e.open"):
        page.locator("#import-panel > summary").click()
    status = page.locator("#upload-status")
    status.wait_for()
    return status.inner_text()


@pytest.mark.parametrize("viewport", VIEWPORTS)
@pytest.mark.parametrize("language", ["fr", "en"])
def test_a_partial_import_says_so_in_operations_and_the_import_form(
    browser, viewport, language
):
    """A partial import whose task result is omitted from the project snapshot
    must read as partial and point to Diagnostics in Operations and the import
    form, never as a plain completion."""
    page, errors = open_app(browser, viewport, language, tasks=[_import_task()])
    partial = "Import partiel" if language == "fr" else "Partial import"
    completed = "Terminée" if language == "fr" else "Completed"
    ready_old = (
        "Classeur prêt à explorer."
        if language == "fr"
        else "Workbook ready to explore."
    )
    form_old = (
        "Import structurel terminé."
        if language == "fr"
        else "Structural import completed."
    )
    try:
        page.locator("#tab-tasks").click()
        ready = page.locator("#import-ready")
        ready.wait_for()
        ready_text = ready.inner_text()
        assert partial in ready_text, ready_text
        assert "Diagnostics" in ready_text, ready_text
        assert ready_old not in ready_text, ready_text

        entry = page.locator("#task-list .task").first
        entry.wait_for()
        entry_text = entry.inner_text()
        assert partial in entry_text, entry_text
        assert "Diagnostics" in entry_text, entry_text
        assert completed not in entry_text, entry_text
        assert not page.evaluate("document.documentElement.scrollWidth > innerWidth")

        upload_text = _open_import_status(page)
        assert partial in upload_text, upload_text
        assert "Diagnostics" in upload_text, upload_text
        assert form_old not in upload_text, upload_text
        assert not errors
    finally:
        page.close()


@pytest.mark.parametrize("viewport", VIEWPORTS)
@pytest.mark.parametrize("language", ["fr", "en"])
def test_a_complete_import_keeps_its_completion_wording(browser, viewport, language):
    """A complete import reads unchanged in Operations and the import form."""
    page, errors = open_app(
        browser,
        viewport,
        language,
        tasks=[_import_task()],
        graph=_complete_graph(),
    )
    partial = "Import partiel" if language == "fr" else "Partial import"
    completed = "Terminée" if language == "fr" else "Completed"
    ready_expected = (
        "Classeur prêt à explorer."
        if language == "fr"
        else "Workbook ready to explore."
    )
    form_expected = (
        "Import structurel terminé."
        if language == "fr"
        else "Structural import completed."
    )
    try:
        page.locator("#tab-tasks").click()
        ready = page.locator("#import-ready")
        ready.wait_for()
        ready_text = ready.inner_text()
        assert ready_expected in ready_text, ready_text
        assert partial not in ready_text, ready_text

        entry = page.locator("#task-list .task").first
        entry.wait_for()
        entry_text = entry.inner_text()
        assert completed in entry_text, entry_text
        assert partial not in entry_text, entry_text
        assert not page.evaluate("document.documentElement.scrollWidth > innerWidth")

        upload_text = _open_import_status(page)
        assert upload_text == form_expected, upload_text
        assert not errors
    finally:
        page.close()


def test_sheet_details_alone_mark_the_import_partial_in_operations_and_form(browser):
    """When meta.status is absent, a non-complete sheet in sheetDetails still
    marks the import partial, matching Diagnostics."""
    sheet_only_partial = {
        **GRAPH,
        "meta": {
            "sheetDetails": META["sheetDetails"],
            "diagnostics": [],
        },
    }
    page, errors = open_app(
        browser,
        (1440, 900),
        "en",
        tasks=[_import_task()],
        graph=sheet_only_partial,
    )
    try:
        page.locator("#tab-tasks").click()
        entry_text = page.locator("#task-list .task").first.inner_text()
        assert "Partial import" in entry_text and "Diagnostics" in entry_text
        assert "Completed" not in entry_text
        upload_text = _open_import_status(page)
        assert "Partial import" in upload_text and "Diagnostics" in upload_text
        assert not errors
    finally:
        page.close()
