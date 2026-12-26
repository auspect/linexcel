"""The lineage view in a window too short for its fixed panes.

Above 600 px of height the page never scrolls: `test_app_layout_invariants`
holds that. A window is shorter when the page is zoomed. A laptop at 200 %
leaves some 700 px by 330 to 450 px; any screen at 400 % leaves 320 by 256 px,
the window WCAG 1.4.10 names. There the record of a cell used to keep 28 px
for its values, under a heading and a footer that did not scroll.

Under 600 px the record scrolls as one piece. Under 420 px the page scrolls as
a document, and the wheel scrolls it also over the graph. In both, every
control of the record can be hit at its centre and nothing scrolls sideways.
At 320 px the menu of actions opens inside the page. At 200 % the header still
names the workbook, in French too.
"""

import pytest
import test_app_layout_invariants as layout

playwright = pytest.importorskip("playwright.sync_api")
browser = layout.browser
live_app = layout.live_app

# Screen and zoom -> window.
PANES = {
    "1920x1080 at 200 %": (960, 540),
    "1440x900 at 200 %": (720, 450),
}
PAGES = {
    "1366x768 at 200 %": (683, 384),
    "1366x768 at 200 %, less the bars of the browser": (683, 325),
    "1280x1024 at 400 %": (320, 256),
}

MEASURE = """() => {
  const pane = document.querySelector('#graph-preview');
  const body = document.querySelector('#graph-panel-calculation');
  const canvas = document.querySelector('#graph-canvas').getBoundingClientRect();
  return {
    taller: document.documentElement.scrollHeight - innerHeight,
    sideways: document.documentElement.scrollWidth - innerWidth,
    pane: pane.clientHeight,
    hidden: pane.scrollHeight - pane.clientHeight,
    body: getComputedStyle(body).overflowY,
    canvas: [Math.round(canvas.width), Math.round(canvas.height)],
  };
}"""
ZOOM = "document.querySelector('#graph-canvas')._flow.getViewport().zoom"
MENU = """() => {
  const menu = document.querySelector('#project-utilities > .row');
  return [menu, ...menu.children].map(part => {
    const box = part.getBoundingClientRect();
    const hit = document.elementFromPoint(
      box.left + box.width / 2, box.top + box.height / 2);
    return {
      name: part.textContent.trim().slice(0, 24),
      left: Math.round(box.left),
      right: Math.round(innerWidth - box.right),
      width: Math.round(box.width),
      hit: part.contains(hit),
    };
  });
}"""


def open_cell(browser, live_app, size=(1440, 900), language="fr", **context):
    """The record of Summary!B2 once its targeted calculation has drawn its rows."""
    url, project = live_app
    page = browser.new_page(viewport={"width": size[0], "height": size[1]}, **context)
    errors = []
    page.on("pageerror", lambda error: errors.append(str(error)))
    page.goto(f"{url}/?project={project}&node=Summary!B2&lang={language}")
    page.locator("#graph-calculation-steps .step-card").first.wait_for()
    return page, errors


def _unreachable(page):
    """Controls of the record that cannot be hit at their centre."""
    found = page.evaluate(layout.PROBE, "#graph-preview")
    assert found["checked"] >= 8, found
    return [
        problem
        for problem in found["problems"]
        # Whether the page may be taller than the window is each test's question.
        if not (problem[0] == "document" and "taller" in problem[1])
    ]


@pytest.mark.parametrize("screen", list(PANES))
def test_the_record_scrolls_as_one_piece_in_a_short_window(browser, live_app, screen):
    page, errors = open_cell(browser, live_app, PANES[screen])
    try:
        found = page.evaluate(MEASURE)
        assert found["taller"] <= 0 and found["sideways"] <= 0, found
        # The whole height of the pane reads the record, heading included.
        assert found["pane"] >= 280, found
        assert found["hidden"] > 0 and found["body"] == "visible", found
        assert _unreachable(page) == []
        assert errors == []
    finally:
        page.close()


@pytest.mark.parametrize("language", ["fr", "en"])
@pytest.mark.parametrize("screen", list(PAGES))
def test_a_very_short_window_scrolls_as_a_page(browser, live_app, screen, language):
    size = PAGES[screen]
    page, errors = open_cell(browser, live_app, size, language)
    try:
        found = page.evaluate(MEASURE)
        assert found["taller"] > 0 and found["sideways"] <= 0, found
        # The record is as tall as what it holds: one scroll, the page's.
        assert found["hidden"] <= 1 and found["body"] == "visible", found
        assert found["canvas"][0] == size[0] and found["canvas"][1] >= 180, found
        assert _unreachable(page) == []
        assert errors == []
    finally:
        page.close()


# The name of the workbook in the header: whole or cut, and clear of what follows.
NAMED = """() => {
  const name = document.querySelector('#project-title');
  const button = document.querySelector('#workbook-switch').getBoundingClientRect();
  const next = document.querySelector('.library-navigation, .header-actions');
  return {
    whole: name.scrollWidth <= name.clientWidth,
    shown: name.clientWidth,
    inside: name.getBoundingClientRect().right <= button.right,
    apart: Math.round(next.getBoundingClientRect().left - button.right),
  };
}"""


@pytest.mark.parametrize("language", ["fr", "en"])
@pytest.mark.parametrize("size", [(720, 450), (683, 384)])
def test_the_header_of_a_zoomed_page_names_the_workbook(
    browser, live_app, size, language
):
    """In French its button was an empty box: the words of the others are longer."""
    page, errors = open_cell(browser, live_app, size, language)
    try:
        page.locator(".library-search-trigger").wait_for()
        # A longer name than the one of the test, as workbooks have.
        page.locator("#project-title").evaluate(
            "name => { name.textContent = 'FY26 Commercial review'; }"
        )
        found = page.evaluate(NAMED)
        assert found["whole"] or found["shown"] >= 48, found
        assert found["inside"] and found["apart"] >= 8, found
        assert errors == []
    finally:
        page.close()


@pytest.mark.parametrize("language", ["fr", "en"])
def test_the_menu_of_actions_opens_inside_a_320_px_page(browser, live_app, language):
    """Hung from its button, in the middle of the header, its 220 px went
    16 px past the left edge of the page."""
    page, errors = open_cell(browser, live_app, (320, 256), language)
    try:
        page.locator("#project-utilities > summary").click()
        playwright.expect(page.locator("#delete")).to_be_visible()
        parts = page.evaluate(MENU)
        assert len(parts) == 4, parts
        # As wide as on a large page, and all of it on this one.
        assert parts[0]["width"] >= 220, parts
        assert all(part["left"] >= 0 and part["right"] >= 0 for part in parts), parts
        assert all(part["hit"] for part in parts), parts
        assert page.evaluate("document.documentElement.scrollWidth - innerWidth") <= 0
        assert errors == []
    finally:
        page.close()


@pytest.mark.parametrize(
    "size, page_scrolls", [((683, 384), True), ((1440, 900), False)]
)
def test_the_wheel_scrolls_the_page_over_the_graph_where_the_page_scrolls(
    browser, live_app, size, page_scrolls
):
    page, errors = open_cell(browser, live_app, size)
    try:
        page.locator("#graph-canvas .react-flow__node").first.wait_for()
        box = page.locator("#graph-canvas").bounding_box()
        page.mouse.move(box["x"] + box["width"] / 2, box["y"] + box["height"] / 3)
        zoom = page.evaluate(ZOOM)
        page.mouse.wheel(0, 240)
        if page_scrolls:
            page.wait_for_function("() => scrollY > 0")
            assert page.evaluate(ZOOM) == zoom
        else:
            page.wait_for_function(f"() => {ZOOM} !== {zoom}")
            assert page.evaluate("scrollY") == 0
        assert errors == []
    finally:
        page.close()


def test_a_cell_chosen_in_the_list_replaces_the_list_where_the_page_scrolls(
    browser, live_app
):
    """Side by side the list and the record would each be a strip; one under
    the other, the record would follow two hundred rows."""
    page, errors = open_cell(browser, live_app, (683, 384))
    try:
        page.locator("#graph-list-mode").click()
        page.locator("#cell-list").wait_for()
        playwright.expect(page.locator("#graph-preview")).to_be_hidden()
        page.locator("#search").fill("Summary!B1")
        page.locator("[data-node='Summary!B1']").click()
        playwright.expect(page.locator("#graph-reader-title")).to_contain_text("B1")
        playwright.expect(page.locator("#cell-list")).to_be_hidden()
        page.locator("#node-back-list").click()
        playwright.expect(page.locator("#cell-list")).to_be_visible()
        playwright.expect(page.locator("#graph-preview")).to_be_hidden()
        assert errors == []
    finally:
        page.close()
