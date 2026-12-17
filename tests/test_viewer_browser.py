"""The report of ``linexcel analyze`` in a real browser: the lineage, and the page.

Run ``uv run --extra screenshots playwright install chromium`` once, then
``uv run --extra screenshots pytest tests/test_viewer_browser.py``. Set
``LINEXCEL_BROWSER_CHANNEL=chrome`` to use an installed browser instead.
What the file says without a browser is in ``test_viewer_report.py``.
"""

import json
import os
import re

import pytest
from conftest import build_discrepancy_workbook

from linexcel import ExecutionPolicy
from linexcel.analyzer import analyze_workbook
from linexcel.viewer import render_html, wrap_iframe

playwright = pytest.importorskip("playwright.sync_api")
expect = playwright.expect

DESKTOP = (1440, 900)


@pytest.fixture(scope="module")
def browser():
    with playwright.sync_playwright() as driver:
        browser = driver.chromium.launch(
            channel=os.environ.get("LINEXCEL_BROWSER_CHANNEL") or None
        )
        yield browser
        browser.close()


@pytest.fixture
def report(browser, tmp_path):
    """Open the report of a graph as a file; what it asks and complains of is kept."""
    contexts = []

    def open_report(graph, *, size=DESKTOP, language="en", scripts=True, at=""):
        context = browser.new_context(
            viewport={"width": size[0], "height": size[1]}, java_script_enabled=scripts
        )
        contexts.append(context)
        page = context.new_page()
        page.troubles, page.asked = [], []
        page.on("pageerror", lambda error: page.troubles.append(str(error)))
        page.on(
            "console",
            lambda said: said.type == "error" and page.troubles.append(said.text),
        )
        page.on("request", lambda request: page.asked.append(request.url))
        path = tmp_path / f"report-{len(contexts)}.html"
        path.write_text(render_html(graph, language=language), encoding="utf-8")
        page.goto(path.as_uri() + at)
        if scripts and graph["nodes"]:
            expect(page.locator("#node-list a").first).to_be_visible()
        return page

    yield open_report
    for context in contexts:
        for page in context.pages:
            assert page.troubles == []
            assert all(re.match("file:|data:|blob:", url) for url in page.asked)
        context.close()


def cell(address, sheet="S", **fields):
    return {
        "id": f"c:{sheet}!{address}",
        "kind": "cell",
        "label": f"{sheet}!{address}",
        "sheet": sheet,
        "addr": address,
        "formula": "=1+1",
        "value": 2,
        "valueSource": "engine",
        "cachedValue": 2,
        "cachedAgreement": "same",
        **fields,
    }


def label(text, role="row"):
    return [{"text": text, "role": role}]


def link(source, target, kind="dep"):
    return {"source": source, "target": target, "kind": kind}


@pytest.fixture
def small():
    """Three sheets: ``Out!A1`` reads ``In!A1`` and differs; ``Other`` is apart."""
    return {
        "nodes": [
            cell("A1", "In", kind="input", formula=None, cellLabels=label("Price")),
            cell(
                "A1",
                "Out",
                formula='=In!A1*LET(x,"<tag>&value",2)',
                cachedValue=1,
                cachedAgreement="differ",
                cellLabels=label("EBITDA"),
            ),
            cell("B2", "Other", kind="group", count=9, bbox="B2:B10", formula="=C2"),
        ],
        "edges": [link("c:In!A1", "c:Out!A1")],
        "meta": {},
    }


def listed(page):
    """The nodes of the list, by what a person reads first on each line."""
    return page.locator("#node-list strong").all_inner_texts()


def expect_drawn(page, names):
    """The cards of the graph, once React Flow has measured and shown them."""
    page.wait_for_function(
        """names => JSON.stringify(
            [...document.querySelectorAll('#graph .flow-card strong')]
                .map(title => title.innerText).sort()) === JSON.stringify(names)""",
        arg=sorted(names),
    )


def title(page):
    return page.locator("#record h3").first


# Finding a node ----------------------------------------------------------------------


def test_a_row_of_the_table_leads_to_the_record_and_the_graph_of_its_cell(report):
    graph = analyze_workbook(
        build_discrepancy_workbook(), execution=ExecutionPolicy(isolated=False)
    )["graph"]
    page = report(graph)
    expect(page.locator("#discrepancies h2")).to_contain_text("differ from the saved")
    page.locator("#discrepancies").get_by_role("link", name="Board!B4").click()
    expect(title(page)).to_contain_text("Board!B4")
    expect(title(page)).to_be_focused()
    expect(title(page)).to_be_in_viewport()
    expect(page.locator("#record .verdict").first).to_have_text(
        "Differs from the cache"
    )
    expect(page.locator(".flow-card.focus strong")).to_have_text("Board!B4")


@pytest.mark.parametrize(
    "query,found",
    [
        ("ebitda", "EBITDA"),
        ("Out!$A$1", "EBITDA"),
        ("let(x", "EBITDA"),
        # A cell inside a copied formula finds the formula, whatever its sheet.
        ("other!b7", "Other!B2:B10"),
        ("B7", "Other!B2:B10"),
    ],
)
def test_search_finds_a_cell_by_label_address_or_formula(report, small, query, found):
    page = report(small)
    page.locator("#search").fill(query)
    expect(page.locator("#node-list strong")).to_have_text([found])
    page.locator("#search").press("Enter")
    expect(title(page)).to_contain_text(found)


def test_search_puts_the_cell_asked_for_before_the_formulas_that_read_it(report):
    nodes = [cell("A1", formula="=SUM(B7,1)"), cell("A2", formula="=B7")]
    page = report({"nodes": [*nodes, cell("B7")], "edges": [], "meta": {}})
    page.locator("#search").fill("B7")
    expect(page.locator("#node-list strong")).to_have_text(["S!B7", "S!A1", "S!A2"])


def test_filters_combine_with_the_search_and_tell_what_they_hide(report, small):
    page = report(small)
    page.locator("#filter-state").select_option("different")
    expect(page.locator("#node-list strong")).to_have_text(["EBITDA"])
    expect_drawn(page, ["Out!A1"])
    page.locator("#search").fill("price")
    expect(page.locator("#shown")).to_have_text("No matches")
    clear = page.locator("#clear-filters")
    expect(clear).to_have_text("1 more outside the filters: clear them")
    clear.click()
    expect(page.locator("#node-list strong")).to_have_text(["Price"])
    expect(page.locator("#search")).to_be_focused()
    expect(clear).to_be_hidden()
    page.locator("#search").fill("nothing like it")
    expect(page.locator("#shown")).to_have_text("No matches")


def test_a_sheet_is_drawn_with_what_it_reads_elsewhere(report, small):
    page = report(small)
    page.locator("#filter-sheet").select_option("Out")
    expect(page.locator("#graph .flow-card")).to_have_count(2)
    expect_drawn(page, ["In!A1", "Out!A1"])
    expect(page.locator(".flow-card.outside strong")).to_have_text("In!A1")
    assert listed(page) == ["EBITDA"]


def test_the_list_is_walked_with_the_keyboard(report, small):
    page = report(small)
    page.keyboard.press("/")
    expect(page.locator("#search")).to_be_focused()
    page.keyboard.press("ArrowDown")
    page.keyboard.press("ArrowDown")
    expect(page.locator("#node-list a").nth(1)).to_be_focused()
    page.keyboard.press("Enter")
    expect(title(page)).to_contain_text("EBITDA")
    expect(page.locator("#node-list [aria-current]")).to_contain_text("EBITDA")
    page.keyboard.press("Escape")
    expect(title(page)).to_have_text("Select a node")
    page.locator("#search").focus()
    page.keyboard.type("a/b")
    expect(page.locator("#search")).to_have_value("a/b")


# Following links ---------------------------------------------------------------------


def test_links_of_the_record_are_followed_and_the_browser_goes_back(report, small):
    page = report(small, at="#node=c%3AOut%21A1")
    expect(title(page)).to_contain_text("EBITDA")
    relations = page.locator("#record .relations")
    expect(relations).to_contain_text("Precedents (1)")
    relations.get_by_role("link", name="In!A1").click()
    expect(title(page)).to_contain_text("Price")
    expect(title(page)).to_be_focused()
    expect(relations).to_contain_text("Dependents (1)")
    page.go_back()
    expect(title(page)).to_contain_text("EBITDA")
    page.go_forward()
    expect(title(page)).to_contain_text("Price")
    page.reload()
    expect(title(page)).to_contain_text("Price")


def test_a_card_of_the_graph_opens_its_node(report, small):
    page = report(small, at="#node=c%3AOut%21A1")
    page.locator(".flow-card.source").click()
    expect(title(page)).to_contain_text("Price")
    expect(page.locator(".flow-card.focus strong")).to_have_text("In!A1")
    expect(page.locator(".flow-card.usage strong")).to_have_text("Out!A1")


def test_depth_adds_the_sources_of_the_sources(report):
    nodes = [cell(f"A{row}") for row in range(1, 6)]
    edges = [link(f"c:S!A{row}", f"c:S!A{row + 1}") for row in range(1, 5)]
    page = report({"nodes": nodes, "edges": edges, "meta": {}}, at="#node=c%3AS%21A5")
    for depth, names in ((1, ["S!A4", "S!A5"]), (3, ["S!A2", "S!A3", "S!A4", "S!A5"])):
        page.locator(f'[data-depth="{depth}"]').click()
        expect(page.locator("#graph .flow-card")).to_have_count(len(names))
        expect_drawn(page, names)
        pressed = page.locator('[data-depth][aria-pressed="true"]')
        expect(pressed).to_have_text(str(depth))
    # The bar on a card says on which side of the chosen one it stands.
    expect(page.locator(".flow-card.source")).to_have_count(3)


def test_a_hub_is_drawn_in_part_says_so_and_lists_every_link(report):
    nodes = [cell(f"A{row}", kind="input", formula=None) for row in range(1, 121)]
    edges = [link(node["id"], "c:S!C1") for node in nodes]
    graph = {"nodes": [*nodes, cell("C1")], "edges": edges, "meta": {}}
    page = report(graph, at="#node=c%3AS%21C1")
    expect(page.locator("#graph .flow-card")).to_have_count(9)
    notice = page.locator("#graph-notice")
    expect(notice).to_contain_text("9 nodes drawn, some of the nearest ones")
    notice.get_by_role("button", name="Draw more").click()
    expect(page.locator("#graph .flow-card")).to_have_count(40)
    expect(notice).to_contain_text("40 nodes drawn")
    expect(notice.get_by_role("button")).to_be_hidden()
    relations = page.locator("#record .relations")
    expect(relations).to_contain_text("Precedents (120)")
    expect(relations.get_by_role("link")).to_have_count(50)
    relations.get_by_role("button", name="Show more").click()
    relations.get_by_role("button", name="Show more").click()
    expect(relations.get_by_role("link")).to_have_count(120)
    expect(relations.get_by_role("button")).to_be_hidden()


def large():
    """Two sheets of sixty formulas, the second one reading the first."""
    nodes = [cell(f"A{row}", sheet) for sheet in ("In", "Out") for row in range(1, 61)]
    edges = [link(f"c:In!A{row}", f"c:Out!A{row}") for row in range(1, 61)]
    return {"nodes": nodes, "edges": edges, "meta": {}}


def test_a_large_workbook_opens_on_its_sheets(report):
    page = report(large())
    expect(page.locator("#graph .flow-card")).to_have_count(2)
    expect_drawn(page, ["In", "Out"])
    expect(page.locator("#graph .flow-count")).to_have_text(["60", "60"])
    expect(page.locator(".react-flow__edge-text")).to_have_text("60")
    page.locator("#graph .flow-card", has_text="Out").click()
    expect(page.locator("#filter-sheet")).to_have_value("Out")
    expect(page.locator("#shown")).to_have_text("Nodes: 60")
    expect(page.locator("#graph-notice")).to_contain_text("40 of 60 nodes drawn")
    expect(page.locator("#node-list a")).to_have_count(50)
    page.locator("#more-nodes").click()
    expect(page.locator("#node-list a")).to_have_count(60)
    expect(page.locator("#node-list a").nth(50)).to_be_focused()


@pytest.mark.parametrize("language", ["en", "fr"])
def test_the_nodes_on_no_sheet_open_from_their_card(report, language):
    graph = large()
    names = [
        {"id": f"n:{name}", "kind": "name", "label": name, "sheet": None, "targets": []}
        for name in ("Rate", "Growth")
    ]
    graph["nodes"] += names
    graph["edges"].append(link("n:Rate", "c:In!A1", "name"))
    page = report(graph, language=language)
    title = {"en": "On no sheet", "fr": "Hors des feuilles"}[language]
    page.locator("#graph .flow-card", has_text=title).click()
    expect(page.locator("#node-list strong")).to_have_text(["Rate", "Growth"])
    chosen = page.locator("#filter-sheet option:checked")
    expect(chosen).to_have_text(f"{title} (2)")
    # With what they feed, as a sheet is drawn.
    expect_drawn(page, ["Growth", "In!A1", "Rate"])


@pytest.mark.parametrize("formulas", [40, 45])
def test_a_large_sheet_keeps_the_cells_it_reads_elsewhere(report, formulas):
    nodes = [cell("A1", "Inputs", kind="input", formula=None)]
    nodes += [cell(f"B{row}", "Big") for row in range(1, formulas + 1)]
    edges = [link("c:Inputs!A1", node["id"]) for node in nodes[1:]]
    page = report({"nodes": nodes, "edges": edges, "meta": {}})
    page.locator("#filter-sheet").select_option("Big")
    expect(page.locator("#graph .flow-card")).to_have_count(41)
    expect(page.locator(".flow-card.outside strong")).to_have_text("Inputs!A1")
    expect(page.locator("#graph-notice")).to_be_visible(visible=formulas > 40)


def test_neighbours_left_out_of_a_sheet_are_counted(report):
    inputs = [cell(f"A{row}", "Inputs", formula=None) for row in range(1, 31)]
    totals = [cell(f"B{row}", "Big") for row in range(1, 46)]
    # The first input feeds every total, the others one each.
    edges = [link(inputs[0]["id"], total["id"]) for total in totals]
    edges += [link(i["id"], t["id"]) for i, t in zip(inputs[1:], totals, strict=False)]
    page = report({"nodes": [*inputs, *totals], "edges": edges, "meta": {}})
    page.locator("#filter-sheet").select_option("Big")
    outside = page.locator(".flow-card.outside strong")
    expect(outside).to_have_count(12)
    expect(outside.filter(has_text=re.compile("^Inputs!A1$"))).to_have_count(1)
    notice = page.locator("#graph-notice")
    expect(notice).to_contain_text("40 of 45 nodes drawn")
    expect(notice).to_contain_text("Linked nodes outside this sheet not drawn: 18.")


def test_cards_never_cover_each_other_and_stay_in_the_frame(report):
    page = report(large(), at="#node=c%3AOut%21A7")
    page.locator("#filter-sheet").select_option("Out")
    expect(page.locator("#graph .flow-card")).to_have_count(52)
    expect(page.locator(".react-flow__node.selected")).to_have_count(0)

    # The view is fitted in a later frame: wait for it, as a reader would.
    page.wait_for_function(
        """() => {
            const frame = document.querySelector('#graph').getBoundingClientRect();
            const cards = [...document.querySelectorAll('#graph .flow-card')]
                .map(card => card.getBoundingClientRect());
            const apart = (a, b) => a.right <= b.left + 1 || b.right <= a.left + 1
                || a.bottom <= b.top + 1 || b.bottom <= a.top + 1;
            return cards.every((a, i) => a.left >= frame.left && a.right <= frame.right
                && a.top >= frame.top && a.bottom <= frame.bottom
                && cards.every((b, j) => i === j || apart(a, b)));
        }"""
    )


# Taking something away --------------------------------------------------------------


def test_a_text_on_several_lines_is_copied_as_the_workbook_holds_it(report):
    page = report({"nodes": [cell("A1", value="a\r\nb")], "edges": [], "meta": {}})
    page.locator("#node-list a").click()
    expect(title(page)).to_contain_text("S!A1")
    copies = page.locator("#record [data-copy]").evaluate_all(
        "buttons => buttons.map(button => button.dataset.copy)"
    )
    assert "a\r\nb" in copies


@pytest.mark.parametrize("refused", [False, True])
def test_what_is_copied_is_exact(report, small, refused):
    page = report(small, at="#node=c%3AOut%21A1")
    # A page opened from a file may be refused the clipboard: it then copies from
    # a selection, which this stands in for.
    page.evaluate(
        """refused => {
            window.copied = [];
            const writeText = async text => {
                if (refused) throw new Error('refused');
                window.copied.push(text);
            };
            Object.defineProperty(navigator, 'clipboard', {value: {writeText}});
            document.execCommand = () =>
                window.copied.push(document.activeElement.value) > 0;
        }""",
        refused,
    )
    page.locator("#record summary", has_text="Copy and share").click()
    for name in ("Copy reference", "Copy formula", "Copy value", "Copy selection link"):
        button = page.locator("#record").get_by_role("button", name=name)
        button.click()
    expect(page.locator(".copies").get_by_text("Copied")).to_have_count(4)
    reference, formula, value, address = page.evaluate("window.copied")
    assert reference == "Out!A1"
    assert formula == '=In!A1*LET(x,"<tag>&value",2)'
    assert value == "2"
    assert address == page.url and address.endswith("#node=c%3AOut%21A1")


def test_the_link_of_a_node_is_its_own_wherever_the_page_went(report, small):
    small["meta"] = {"workbookContext": {"sheets": [{"name": "Out"}]}}
    page = report(small, at="#node=c%3AOut%21A1")
    node = page.url
    for leave in ("See sheet", "Analysis coverage"):
        page.locator("main").get_by_role("link", name=leave).click()
        page.wait_for_url(lambda url: "node=" not in url)
        page.evaluate(
            """() => Object.defineProperty(navigator, 'clipboard', {
                configurable: true,
                value: {writeText: async text => { window.copied = text; }}})"""
        )
        copies = page.locator("#record details", has_text="Copy and share")
        copies.evaluate("details => { details.open = true; }")
        page.locator("#record [data-copy-link]").click()
        page.wait_for_function("window.copied != null")
        assert page.evaluate("window.copied") == node
        page.evaluate("window.copied = null")


def test_the_graph_is_saved_as_a_picture_of_what_is_on_screen(report, small, tmp_path):
    from PIL import Image

    page = report(small, at="#node=c%3AOut%21A1")
    expect(page.locator("#graph .flow-card")).to_have_count(2)
    with page.expect_download() as download:
        page.locator("#save-picture").click()
    assert download.value.suggested_filename == "linexcel-lineage.png"
    download.value.save_as(tmp_path / "graph.png")
    picture = Image.open(tmp_path / "graph.png").convert("RGB")
    frame = page.locator("#graph").bounding_box()
    card = page.locator(".flow-card.focus").bounding_box()
    assert picture.width == pytest.approx(frame["width"] * 2, abs=2)
    corner = [2 * (card[a] - frame[a]) + 20 for a in ("x", "y")]
    assert picture.getpixel((round(corner[0]), round(corner[1]))) == (20, 91, 75)
    colours = picture.getcolors(1 << 20)
    assert len(colours) > 20, "the words and the links are drawn too"


# The page ----------------------------------------------------------------------------


def test_the_sheet_of_a_node_is_one_link_away_and_back(report, small):
    image = (
        "data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' "
        "width='3000' height='900'/%3E"
    )
    small["meta"] = {
        "workbookContext": {
            "sheets": [
                {"name": name, "preview": [{"row": 1, "values": [name]}]}
                for name in ("In", "Out")
            ]
        },
        "screenshots": {"Out": [image]},
    }
    page = report(small, at="#node=c%3AOut%21A1")
    sheet = page.locator("#sheets details", has_text="Out")
    expect(sheet).not_to_have_attribute("open", "")
    page.locator("#record").get_by_role("link", name="See sheet").click()
    expect(sheet).to_have_attribute("open", "")
    expect(sheet).to_be_in_viewport()
    shown = sheet.locator("img")
    assert shown.bounding_box()["width"] < 1440
    sheet.get_by_label("Actual size").check()
    assert shown.bounding_box()["width"] == 3000
    assert page.evaluate("document.documentElement.scrollWidth <= innerWidth")
    page.go_back()
    expect(title(page)).to_contain_text("EBITDA")


@pytest.mark.parametrize("language", ["en", "fr"])
@pytest.mark.parametrize("size", [DESKTOP, (824, 768)])
def test_nothing_scrolls_sideways_and_every_control_can_be_reached(
    report, small, size, language
):
    from test_app_layout_invariants import PROBE

    page = report(small, size=size, language=language, at="#node=c%3AOut%21A1")
    expect(title(page)).to_contain_text("EBITDA")
    found = page.evaluate(PROBE, "main")
    assert found["checked"] > 20
    # A document is taller than its window; the application never is.
    assert [p for p in found["problems"] if "taller than" not in p[1]] == []


def test_the_page_reads_without_javascript(report, small):
    page = report(small, scripts=False)
    expect(page.locator("#discrepancies h2")).to_have_text(
        "1 of 2 cells differs from the saved result"
    )
    page.locator("#discrepancies summary").first.click()
    expect(page.locator("#discrepancies .trace")).to_contain_text("In!A1")
    expect(page.locator("#explorer noscript")).to_be_visible()
    expect(page.locator("#coverage")).to_be_visible()


def test_a_notebook_frame_shows_a_working_report(browser, small):
    page = browser.new_page(viewport={"width": 1000, "height": 700})
    troubles = []
    page.on("pageerror", lambda error: troubles.append(str(error)))
    try:
        page.set_content(wrap_iframe(render_html(small)))
        frame = page.frame_locator("iframe")
        frame.locator("#node-list a", has_text="EBITDA").click()
        expect(frame.locator("#record h3").first).to_contain_text("EBITDA")
        expect(frame.locator(".flow-card.focus")).to_be_visible()
        assert troubles == []
    finally:
        page.close()


def test_a_graph_that_cannot_be_drawn_leaves_the_list_and_the_links(
    browser, small, tmp_path
):
    """The drawing needs what an old or locked browser may not have."""
    page = browser.new_page(viewport={"width": 1440, "height": 900})
    page.add_init_script("delete window.ResizeObserver; window.ResizeObserver = null")
    try:
        path = tmp_path / "locked.html"
        path.write_text(render_html(small), encoding="utf-8")
        page.goto(path.as_uri())
        expect(page.locator("#graph")).to_contain_text("The graph could not be drawn")
        expect(page.locator("#save-picture")).to_be_disabled()
        page.locator("#node-list a", has_text="EBITDA").click()
        expect(title(page)).to_contain_text("EBITDA")
        page.locator("#record .relations a", has_text="In!A1").click()
        expect(title(page)).to_contain_text("Price")
    finally:
        page.close()


def test_hostile_text_is_only_ever_text(report):
    evil = '"><img src=x onerror="window.injected=1"><script>window.injected=1</script>'
    node = cell("A1", formula=evil, value=evil, cachedValue=evil, doc=evil)
    node |= {"cellLabels": label(evil), "sheet": evil, "id": evil}
    other = cell("B1") | {"cellLabels": label(evil)}
    graph = {"nodes": [node, other], "edges": [link(evil, other["id"])], "meta": {}}
    page = report(graph)
    page.locator("#node-list a").first.click()
    page.locator("#search").fill("onerror")
    page.locator("#filter-sheet").select_option(evil)
    expect(page.locator("#graph .flow-card").first).to_be_visible()
    assert page.evaluate("window.injected") is None
    assert page.locator("main img").count() == 0
    assert json.loads(page.locator("#lineage-data").text_content())["nodes"]
