"""Physical access to secondary graph controls keeps the primary UI closed."""

import re

# French that an English page must not show: function words, accented letters
# and the French units. A French sentence left behind has at least one.
FRENCH = re.compile(
    r"\b(?:le|la|les|des|du|une|un|et|est|sur|pour|dans|avec|aux|au|ou|par|qui"
    r"|que|sa|son|ses|ce|cette|pas|ne|vous|nous|sont|Mio)\b"
    r"|[àâçéèêëîïôûùœ]|\d\s?Go\b",
    re.IGNORECASE,
)


def french_words(text):
    return sorted({match.group(0) for match in FRENCH.finditer(text)})


# What a stubbed server answers when a test is not about the rail.
NO_HIGHLIGHTS = {
    part: {"items": [], "total": 0, "partial": False}
    for part in ("problems", "figures")
} | {"maxItems": 200}


def open_rail(page):
    """Show the rail lists: beside the view, or behind Index on a narrow screen."""
    if not page.locator("#rail-index").is_visible():
        page.locator("#workspace-menu").click()
    page.locator("#rail-index").wait_for()


def open_workbooks(page, importing=False):
    """Open the workbook dialog, with its import form when asked."""
    if not page.locator("#workbooks").is_visible():
        page.locator("#workbook-switch").click()
    form = page.locator("#import-form")
    if importing and not form.is_visible():
        page.locator("#import-panel > summary").click()
        form.wait_for()


def close_workbooks(page):
    if page.locator("#workbooks").is_visible():
        page.locator("#workbooks-close").click()


def open_project(page, project_id):
    """Open a workbook from the dialog, as from any view."""
    page.locator("#connection[data-state='ok']").wait_for(state="attached")
    open_workbooks(page)
    page.locator(f"#projects [data-project='{project_id}']").click()


def open_cell_list(page):
    """The list of cells of the lineage view, not the record of one of them."""
    page.locator("#tab-graph").click()
    if page.locator("#graph-list-mode").get_attribute("aria-pressed") != "true":
        page.locator("#graph-list-mode").click()
    back = page.locator("#node-back-list")
    if back.is_visible():
        back.click()
    page.locator("#cell-list").wait_for()


def open_graph(page):
    """The canvas of the lineage view, also when the list of cells is shown."""
    page.locator("#tab-graph").click()
    if page.locator("#graph-list-mode").get_attribute("aria-pressed") == "true":
        page.locator("#graph-neighborhood").click()


def open_ai(page):
    """The AI documentation of the cell in the reader."""
    page.locator("#graph-tab-ai").click()
    page.locator("#graph-ai").wait_for()


def open_workbook_ai(page):
    page.locator("#tab-health").click()
    if not page.locator("#workbook-ai").is_visible():
        page.locator("#workbook-ai-panel > summary").click()


def open_captures(page):
    page.locator("#tab-data").click()
    page.locator("#pane-captures").click()


def open_settings(page, section="limits"):
    """Open the settings dialog from the header, on one of its sections."""
    page.locator("#settings-open").click()
    page.locator(f"#settings [data-settings='{section}']").click()
    page.locator(f"#settings-{section}").wait_for()


def close_settings(page):
    page.locator("#settings-done").click()
    page.locator("#settings").wait_for(state="hidden")


def open_graph_depth(page):
    if page.locator("#graph-depth").is_hidden():
        open_graph_options(page)


def open_data_options(page):
    options = page.locator("#data-options")
    if options.is_visible() and not options.evaluate("element => element.open"):
        options.locator(":scope > summary").click()


def open_graph_options(page):
    options = page.locator("#graph-options")
    if not options.evaluate("element => element.open"):
        options.locator(":scope > summary").click()
    assert options.evaluate("element => element.open")


def close_graph_options(page):
    """Close the options; on phones they are a bottom sheet over the page."""
    options = page.locator("#graph-options")
    if options.evaluate("element => element.open"):
        options.locator(":scope > summary").click()
    assert not options.evaluate("element => element.open")


def rest_camera(page, selector="#graph-canvas"):
    """Wait until the camera of the graph mounted in ``selector`` has stopped
    moving.

    The view is framed one animation frame after the cards are drawn, or when
    React Flow becomes ready if that comes later; a zoom made before that
    framing is undone by it. At rest means five frames in a row without a move,
    counted from this call: the view a previous call left at rest does not count.
    """
    page.evaluate("()=>{window.__restingFrames=0;window.__restingView=undefined;}")
    page.wait_for_function(
        """selector=>{
          const view=JSON.stringify(
            document.querySelector(selector)._flow?.getViewport());
          window.__restingFrames=
            view!==undefined&&window.__restingView===view
              ?(window.__restingFrames||0)+1:0;
          window.__restingView=view;
          return window.__restingFrames>=5;
        }""",
        arg=selector,
    )


def tap_graph_node(page, node_id):
    """Click the rendered HTML card, falling back to its accessible relation,
    then to Enter, which a card answers as it answers a click."""
    canvas = page.locator("#graph-canvas")
    canvas.scroll_into_view_if_needed()
    # Titles can be user-facing sheet labels; data-id is the stable identity.
    card = page.locator(".react-flow__node").locator(
        f'xpath=./self::*[@data-id="{node_id}"]'
    )
    # A card is measured where the camera has framed it, not on the way:
    # under the toolbar, a card the next frame moves would take no click.
    rest_camera(page)
    box = card.bounding_box()
    if box:
        point = {"x": box["x"] + box["width"] / 2, "y": box["y"] + box["height"] / 2}
        hit = page.evaluate(
            "([p,id]) => document.elementFromPoint(p.x,p.y)"
            "?.closest('.react-flow__node')?.dataset.id === id",
            [point, node_id],
        )
        if hit:
            page.mouse.click(point["x"], point["y"])
            return
    relation = page.locator(f'#graph [data-graph-node="{node_id}"]').first
    if relation.count():
        details = page.locator("#graph-list")
        if not details.evaluate("e => e.open"):
            details.locator(":scope > summary").click()
        relation.click()
        return
    card.press("Enter")


def open_neighborhood(page):
    """Choose the explicit cell mode after the automatic workbook overview."""
    page.locator("#tab-graph").click()
    page.wait_for_function("!document.querySelector('#graph-build').disabled")
    page.locator("#graph-neighborhood").click()
    if page.locator("#graph-sheet").is_hidden():
        open_graph_options(page)


def wait_until(page, condition, seconds=10):
    """Let the page run until ``condition()``, a state held by the test's own
    routes, is true: the routes answer while Playwright waits."""
    for _ in range(seconds * 20):
        if condition():
            return
        page.wait_for_timeout(50)
    raise AssertionError("the page never reached the state waited for")
