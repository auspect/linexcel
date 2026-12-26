"""Behaviour tests for graph mode transitions, keyboard order, HUD, key & MiniMap."""

from __future__ import annotations

import importlib.util
import os
from pathlib import Path
from urllib.parse import parse_qs, urlsplit

import pytest
from graph_test_helpers import (
    open_cell_list,
    open_graph,
    open_graph_depth,
    open_project,
    rest_camera,
    wait_until,
)

from linexcel.highlights import workbook_highlights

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


def _serve_asset(route) -> bool:
    url = route.request.url
    if url.endswith(("app-graph.js", "app-graph.css")):
        route.fulfill(
            body=(APP.parent / url.rsplit("/", 1)[-1]).read_text(encoding="utf-8"),
            content_type="text/css"
            if url.endswith(".css")
            else "application/javascript",
        )
        return True
    parsed = urlsplit(url)
    if parsed.path in {"/mounted", "/mounted/"}:
        route.fulfill(
            body=APP.read_text(encoding="utf-8"),
            content_type="text/html",
        )
        return True
    return False


def _mount_workbook_with_overview(
    page,
    xlsx_path: Path,
    index_path: Path,
    hierarchy_path: Path,
    project_name: str,
):
    from linexcel.graph_store import generation, read_view
    from linexcel.lazy import evaluate_node
    from linexcel.lazy_store import graph_neighborhood, graph_page

    project = {"id": "p1", "name": project_name, "revision": 1}
    tasks: list[dict] = []

    def handle(route):
        if _serve_asset(route):
            return
        url = urlsplit(route.request.url)
        path = url.path.removeprefix("/mounted/api/")
        query = parse_qs(url.query)
        if path == "config":
            body = {}
        elif path == "projects":
            body = {"projects": [project]}
        elif path == "projects/p1":
            body = {"project": project, "graph": graph_page(index_path), "tasks": tasks}
        elif path == "projects/p1/nodes":
            body = graph_page(
                index_path,
                query=query.get("q", [None])[0],
                sheet=query.get("sheet", [None])[0],
                offset=int(query.get("offset", ["0"])[0]),
                limit=int(query.get("limit", ["200"])[0]),
            )
        elif path == "projects/p1/neighborhood":
            body = graph_neighborhood(
                index_path,
                query["nodeId"][0],
                depth=int(query.get("depth", ["1"])[0]),
            )
        elif path == "projects/p1/graph-view":
            body = read_view(
                hierarchy_path,
                generation(index_path),
                view=int(query.get("view", ["0"])[0]),
                node_id=query.get("nodeId", [None])[0],
                sheet=query.get("sheet", [None])[0],
            )
        elif path == "projects/p1/tasks":
            payload = route.request.post_data_json
            if payload["operation"] == "build_graph":
                task = {
                    "id": f"build-{len(tasks) + 1}",
                    "operation": "build_graph",
                    "status": "succeeded",
                }
                tasks.append(task)
                body = {"task": task}
            else:
                assert payload["operation"] == "evaluate"
                node_id = payload["nodeId"]
                result = evaluate_node(xlsx_path, node_id, index_path=index_path)
                task = {
                    "id": f"eval-{len(tasks) + 1}",
                    "operation": "evaluate",
                    "nodeId": node_id,
                    "status": "succeeded",
                    "resultAvailable": True,
                    "result": result,
                }
                tasks.append(task)
                body = {"task": task}
        elif path == "projects/p1/highlights":
            body = workbook_highlights(index_path)
        elif path.startswith("tasks/"):
            task_id = path.split("/")[1]
            body = {"task": next(t for t in tasks if t["id"] == task_id)}
        else:
            raise AssertionError(f"Unexpected request: {path}")
        route.fulfill(json=body)

    page.route("**/*", handle)


def _build_multi_sheet_fixture(tmp_path: Path):
    from openpyxl import Workbook

    from linexcel.graph_store import build_graph
    from linexcel.lazy_store import build_index

    wb = Workbook()
    ws_exec = wb.active
    ws_exec.title = "Exec_Summary"
    ws_exec["A9"] = "Ending Cash Balance"
    ws_exec["B9"] = "=Cashflow!F7"

    ws_cf = wb.create_sheet("Cashflow")
    ws_cf["E7"] = "Net Closing Cash"
    ws_cf["F7"] = "=Operating!C4+100"

    ws_op = wb.create_sheet("Operating")
    ws_op["B4"] = "Operating Inflow"
    ws_op["C4"] = 500
    for row in range(6, 26):
        ws_op[f"A{row}"] = f"Line {row}"
        ws_op[f"B{row}"] = row * 10
        ws_op[f"C{row}"] = f"=B{row}*2"
    ws_op["D6"] = "=SUM(C6:C25)"

    xlsx = tmp_path / "multi_sheet.xlsx"
    index = tmp_path / "index.sqlite"
    hierarchy = tmp_path / "hierarchy.sqlite"
    wb.save(xlsx)
    build_index(xlsx, index)
    build_graph(index, hierarchy)
    return xlsx, index, hierarchy


def _contrast_ratio(
    rgb_fg: tuple[int, int, int], rgb_bg: tuple[int, int, int]
) -> float:
    def lum(rgb: tuple[int, int, int]) -> float:
        channels = []
        for c in rgb:
            s = c / 255.0
            channels.append(s / 12.92 if s <= 0.03928 else ((s + 0.055) / 1.055) ** 2.4)
        return 0.2126 * channels[0] + 0.7152 * channels[1] + 0.0722 * channels[2]

    l1, l2 = sorted((lum(rgb_fg), lum(rgb_bg)), reverse=True)
    return (l1 + 0.05) / (l2 + 0.05)


def test_search_from_overview_exits_to_neighborhood_with_depth_controls(
    browser, tmp_path
):
    xlsx, index, hierarchy = _build_multi_sheet_fixture(tmp_path)
    page = browser.new_page(viewport={"width": 1440, "height": 900})
    errors: list[str] = []
    page.on("pageerror", lambda err: errors.append(str(err)))
    _mount_workbook_with_overview(page, xlsx, index, hierarchy, "FY26 Overview")

    try:
        page.goto("http://localhost/mounted/?lang=en")
        open_project(page, "p1")
        open_graph(page)

        # Overview opens automatically on a fresh lazy workbook.
        playwright.expect(
            page.locator("#graph-build[aria-pressed=true]")
        ).to_be_visible()
        playwright.expect(page.locator("#graph-depth-plus")).to_be_disabled()

        # Searching a specific cell exits overview and lands in its neighborhood.
        page.locator("#graph-search").fill("Exec_Summary!B9")
        page.locator('#graph-results [data-related="Exec_Summary!B9"]').click()

        playwright.expect(
            page.locator("#graph-neighborhood[aria-pressed=true]")
        ).to_be_visible()
        assert not page.locator("#view-graph").evaluate(
            "el => el.classList.contains('hierarchy-view')"
        )
        page.wait_for_function(
            """() => {
              const flow = document.querySelector('#graph-canvas')._flow;
              const ids = (flow?.getNodes() || []).map(n => n.id);
              return ids.includes('Exec_Summary!B9') && ids.includes('Cashflow!F7');
            }"""
        )
        canvas_text = page.locator("#graph-canvas").inner_text()
        assert "Rest of workbook" not in canvas_text
        assert "Reste du classeur" not in canvas_text

        # Depth controls are enabled immediately and can expand to hop 2.
        open_graph_depth(page)
        playwright.expect(page.locator("#graph-depth-plus")).to_be_enabled()
        page.locator("#graph-depth-plus").click()
        page.wait_for_function(
            """() => {
              const flow = document.querySelector('#graph-canvas')._flow;
              const ids = (flow?.getNodes() || []).map(n => n.id);
              return ids.includes('Operating!C4');
            }"""
        )
        assert not errors
    finally:
        page.close()


def test_graph_keyboard_tab_reaches_search_quickly_with_zero_edge_stops(
    browser, tmp_path
):
    xlsx, index, hierarchy = _build_multi_sheet_fixture(tmp_path)
    page = browser.new_page(viewport={"width": 1440, "height": 900})
    errors: list[str] = []
    page.on("pageerror", lambda err: errors.append(str(err)))
    _mount_workbook_with_overview(page, xlsx, index, hierarchy, "Keyboard Focus")

    try:
        page.goto("http://localhost/mounted/?lang=en")
        open_project(page, "p1")
        open_cell_list(page)
        page.locator("#search").fill("Cashflow!F7")
        page.locator("[data-node='Cashflow!F7']").click()
        open_graph(page)
        page.wait_for_function(
            "() => (document.querySelector('#graph-canvas')._flow?.getEdges()"
            ".length || 0) >= 2"
        )

        # Toolbar must precede canvas in DOM order.
        toolbar_before_canvas = page.evaluate(
            """() => {
              const hud = document.querySelector('.graph-hud');
              const canvas = document.getElementById('graph-canvas');
              const following = Node.DOCUMENT_POSITION_FOLLOWING;
              return !!(
                hud && canvas && (hud.compareDocumentPosition(canvas) & following)
              );
            }"""
        )
        assert toolbar_before_canvas

        # SVG edges must not be in the Tab order at all.
        focusable_edges = page.evaluate(
            """() => [...document.querySelectorAll('#graph-canvas .react-flow__edge')]
              .filter(el => el.getAttribute('tabindex') === '0').length"""
        )
        assert focusable_edges == 0

        # Starting from #tab-graph, Tab reaches #graph-search in <= 3 presses,
        # and walking Tab stops hits 0 "Edge from" SVG edges.
        page.locator("#tab-graph").focus()
        search_step = None
        edge_stops: list[str] = []
        for step in range(1, 35):
            page.keyboard.press("Tab")
            active = page.evaluate(
                """() => {
                  const el = document.activeElement;
                  return {
                    id: el?.id || '',
                    aria: el?.getAttribute('aria-label') || '',
                    isEdge: !!el?.closest('.react-flow__edge'),
                  };
                }"""
            )
            if active["id"] == "graph-search" and search_step is None:
                search_step = step
            if active["isEdge"] or active["aria"].startswith("Edge from"):
                edge_stops.append(active["aria"] or "edge")
        assert search_step is not None and search_step <= 3, (
            f"#graph-search reached at Tab step {search_step}"
        )
        assert edge_stops == [], f"Unexpected SVG edge Tab stops: {edge_stops}"
        assert not errors
    finally:
        page.close()


# The height of the credit, then what separates the map from the credit under
# it and the lowest card from the map: negative when one covers the other.
CORNER = """() => {
  const canvas = document.querySelector('#graph-canvas');
  const box = selector => canvas.querySelector(selector).getBoundingClientRect();
  const map = box('.react-flow__minimap'), credit = box('.react-flow__attribution');
  const lowest = Math.max(...[...canvas.querySelectorAll('.react-flow__node')]
    .map(card => card.getBoundingClientRect().bottom));
  return {
    credit: Math.round(credit.height),
    gaps: [Math.round(credit.top - map.bottom), Math.round(map.top - lowest)],
  };
}"""


@pytest.mark.parametrize(("node_count", "expect_minimap"), [(5, False), (20, True)])
def test_minimap_hidden_on_small_graphs(browser, tmp_path, node_count, expect_minimap):
    xlsx, index, hierarchy = _build_multi_sheet_fixture(tmp_path)
    page = browser.new_page(viewport={"width": 1440, "height": 900})
    errors: list[str] = []
    page.on("pageerror", lambda err: errors.append(str(err)))
    _mount_workbook_with_overview(page, xlsx, index, hierarchy, "MiniMap Gate")

    try:
        page.goto("http://localhost/mounted/?lang=en")
        open_project(page, "p1")
        open_cell_list(page)
        page.locator("#search").fill("Cashflow!F7")
        page.locator("[data-node='Cashflow!F7']").click()
        open_graph(page)
        page.wait_for_function("() => !!document.querySelector('#graph-canvas')._flow")

        page.locator("#graph-canvas").evaluate(
            """(el, count) => {
              const nodes = Array.from({ length: count }, (_, i) => ({
                id: `S!A${i + 1}`,
                title: `S · A${i + 1}`,
                kindLabel: 'Formula',
                tone: i === 0 ? 'focus' : 'source',
              }));
              const edges = nodes.slice(1).map(n => ({ source: n.id, target: 'S!A1' }));
              el._flow.render(
                nodes, edges, { language: 'en', selected: 'S!A1', fit: true }
              );
            }""",
            node_count,
        )
        page.wait_for_function(
            "count => document.querySelectorAll("
            "'#graph-canvas .react-flow__node').length === count",
            arg=node_count,
        )
        minimap = page.locator("#graph-canvas .react-flow__minimap")
        if expect_minimap:
            playwright.expect(minimap).to_be_visible()

            # The credit of the library is a 24 px target in the corner of the
            # map: the map stands above it, and the fit keeps the cards above
            # the map.
            def corner_is_clear():
                found = page.evaluate(CORNER)
                return found["credit"] >= 24 and min(found["gaps"]) >= 0

            try:
                wait_until(page, corner_is_clear)
            except AssertionError:
                raise AssertionError(page.evaluate(CORNER)) from None
        else:
            playwright.expect(minimap).to_have_count(0)
        assert not errors
    finally:
        page.close()


def test_fr_graph_toolbar_search_width_and_breadcrumb_contrast(browser, tmp_path):
    xlsx, index, hierarchy = _build_multi_sheet_fixture(tmp_path)
    page = browser.new_page(viewport={"width": 1440, "height": 900})
    errors: list[str] = []
    page.on("pageerror", lambda err: errors.append(str(err)))
    _mount_workbook_with_overview(page, xlsx, index, hierarchy, "Revue FR")

    try:
        page.goto("http://localhost/mounted/?lang=fr")
        open_project(page, "p1")
        open_graph(page)

        # Drill into a sheet in overview mode to render multi-segment breadcrumbs.
        playwright.expect(
            page.locator("#graph-build[aria-pressed=true]")
        ).to_be_visible()
        page.evaluate(
            """() => {
              const flow = document.querySelector('#graph-canvas')._flow;
              const sheet = flow.getNodes().find(n => n.data.title === 'Operating');
              if (sheet) flow.select(sheet.id);
            }"""
        )
        page.wait_for_function(
            "() => document.querySelectorAll('#graph-breadcrumbs button').length >= 2"
        )

        # Breadcrumb separator contrast must be >= 4.5:1 against its background,
        # and the breadcrumb bar must stay inside the viewport.
        crumb_metrics = page.evaluate(
            """() => {
              const nav = document.getElementById('graph-breadcrumbs');
              const panel = nav.closest('.graph-breadcrumb-panel') || nav;
              const sep = nav.querySelector('span');
              const hud = document.querySelector('.graph-hud');
              const toRgba = css => {
                const c = document.createElement('canvas');
                c.width = c.height = 1;
                const ctx = c.getContext('2d');
                ctx.fillStyle = '#ffffff';
                ctx.fillRect(0, 0, 1, 1);
                ctx.fillStyle = css;
                ctx.fillRect(0, 0, 1, 1);
                return [...ctx.getImageData(0, 0, 1, 1).data].slice(0, 3);
              };
              const panelBg = toRgba(getComputedStyle(panel).backgroundColor);
              const sepFg = toRgba(getComputedStyle(sep).color);
              return {
                panelBox: panel.getBoundingClientRect().toJSON(),
                hudBox: hud.getBoundingClientRect().toJSON(),
                fg: sepFg,
                bg: panelBg,
              };
            }"""
        )
        fg = tuple(crumb_metrics["fg"])
        bg_effective = tuple(crumb_metrics["bg"])
        ratio = _contrast_ratio(fg, bg_effective)
        assert ratio >= 4.5, (
            f"Breadcrumb separator contrast {ratio:.2f} < 4.5 ({fg} on {bg_effective})"
        )
        assert crumb_metrics["panelBox"]["x"] >= 0
        assert crumb_metrics["panelBox"]["right"] <= 1440.5
        assert crumb_metrics["panelBox"]["top"] >= crumb_metrics["hudBox"]["bottom"] - 1
        assert (
            crumb_metrics["panelBox"]["top"] <= crumb_metrics["hudBox"]["bottom"] + 24
        )

        # Search Exec_Summary!B9 then Cashflow!F7 so #graph-back is enabled too.
        page.locator("#graph-search").fill("Exec_Summary!B9")
        page.locator('#graph-results [data-related="Exec_Summary!B9"]').click()
        playwright.expect(
            page.locator("#graph-neighborhood[aria-pressed=true]")
        ).to_be_visible()
        page.locator("#graph-search").fill("Cashflow!F7")
        page.locator('#graph-results [data-related="Cashflow!F7"]').click()
        playwright.expect(page.locator("#graph-back")).to_be_enabled()

        # The toolbar is above the canvas, with a search input of 120 px or more
        # in French.
        hud_metrics = page.evaluate(
            """() => {
              const hud = document.querySelector('.graph-hud');
              const search = document.getElementById('graph-search');
              const canvas = document.getElementById('graph-canvas');
              const controls = [...hud.querySelectorAll('button, summary, input')]
                .filter(el => el.checkVisibility && el.checkVisibility())
                .map(el => ({
                  id: el.id || el.tagName,
                  box: el.getBoundingClientRect().toJSON(),
                }));
              return {
                hud: hud.getBoundingClientRect().toJSON(),
                search: search.getBoundingClientRect().toJSON(),
                canvas: canvas.getBoundingClientRect().toJSON(),
                controls,
                scrollOverflow: document.documentElement.scrollWidth - innerWidth,
              };
            }"""
        )
        assert hud_metrics["scrollOverflow"] <= 0
        assert hud_metrics["search"]["width"] >= 120, hud_metrics["search"]
        assert hud_metrics["hud"]["bottom"] <= hud_metrics["canvas"]["top"] + 1
        assert not errors
    finally:
        page.close()


def _build_sales_fixture(tmp_path: Path):
    from linexcel.graph_store import build_graph
    from linexcel.lazy_store import build_index

    spec = importlib.util.spec_from_file_location(
        "linexcel_validation_workbooks",
        Path(__file__).resolve().parents[1] / "validation_workbooks.py",
    )
    assert spec and spec.loader
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)

    xlsx = tmp_path / "fy26_commercial_review.xlsx"
    index = tmp_path / "index.sqlite"
    hierarchy = tmp_path / "hierarchy.sqlite"
    xlsx.write_bytes(module.build_sales_workbook())
    build_index(xlsx, index)
    build_graph(index, hierarchy)
    return xlsx, index, hierarchy


def test_search_isolated_cell_from_overview_clears_loading_overlay(browser, tmp_path):
    """Searching a cell with 0 relationships from overview must remove the overlay."""
    xlsx, index, hierarchy = _build_sales_fixture(tmp_path)
    page = browser.new_page(viewport={"width": 1440, "height": 900})
    errors: list[str] = []
    page.on("pageerror", lambda err: errors.append(str(err)))
    _mount_workbook_with_overview(page, xlsx, index, hierarchy, "FY26 Commercial")

    try:
        page.goto("http://localhost/mounted/?lang=en")
        open_project(page, "p1")
        open_graph(page)

        playwright.expect(
            page.locator("#graph-build[aria-pressed=true]")
        ).to_be_visible()
        page.locator("#graph-search").fill("Summary!G15")
        page.locator('#graph-results [data-related="Summary!G15"]').click()

        playwright.expect(
            page.locator("#graph-neighborhood[aria-pressed=true]")
        ).to_be_visible()
        playwright.expect(page.locator("#graph-notice")).to_contain_text(
            "0 sources, 0 dependents shown. 1 node · depth 1."
        )
        playwright.expect(
            page.locator("#graph-canvas .graph-pending-overlay")
        ).to_have_count(0)
        card = page.locator("#graph-canvas .react-flow__node").first
        playwright.expect(card).to_be_visible()
        playwright.expect(card).to_contain_text("475000")
        assert not errors
    finally:
        page.close()


# The lowest card against what floats over the bottom of the canvas, each line
# of the status counted alone; then how far the buttons, the key, the map and
# the credit stand from the edges of the canvas.
BAND = """() => {
  const canvas = document.querySelector('#graph-canvas');
  const frame = canvas.getBoundingClientRect();
  const boxes = selector => [...canvas.querySelectorAll(selector)]
    .filter(element => element.checkVisibility())
    .map(element => element.getBoundingClientRect());
  const lines = boxes('.graph-status-panel .graph-docked-controls > *');
  const [buttons] = boxes('.react-flow__controls');
  const [credit] = boxes('.react-flow__attribution');
  const [map] = boxes('.react-flow__minimap');
  const lowest = Math.max(...boxes('.react-flow__node').map(card => card.bottom));
  const inset = (side, box) => box && Math.round(Math.abs(frame[side] - box[side]));
  return {
    gap: Math.round(Math.min(
      ...[...lines, map, buttons].filter(Boolean).map(box => box.top)) - lowest),
    bottoms: [buttons, lines.at(-1), credit].map(box => inset('bottom', box)),
    rights: [map, credit].filter(Boolean).map(box => inset('right', box)),
    lefts: inset('left', buttons),
  };
}"""


@pytest.mark.parametrize("language", ["en", "fr"])
@pytest.mark.parametrize("size", [(1440, 900), (824, 768)])
def test_the_cards_end_above_what_floats_over_the_bottom_of_the_graph(
    browser, tmp_path, size, language
):
    """Beside the record of a tablet the status stands above the zoom buttons,
    and the fit counted its height without its place: with the list open the
    fourth source of Summary!C10 was under it. The hint to zoom in, which comes
    once the view is framed, and a status of several lines covered more."""
    xlsx, index, hierarchy = _build_sales_fixture(tmp_path)
    page = browser.new_page(viewport={"width": size[0], "height": size[1]})
    errors: list[str] = []
    page.on("pageerror", lambda err: errors.append(str(err)))
    _mount_workbook_with_overview(page, xlsx, index, hierarchy, "FY26 Commercial")
    cards = "document.querySelectorAll('#graph-canvas .react-flow__node').length"

    def band():
        rest_camera(page)
        return page.evaluate(BAND)

    try:
        page.goto(f"http://localhost/mounted/?lang={language}")
        open_project(page, "p1")
        open_graph(page)
        page.locator("#graph-search").fill("Summary!C10")
        page.locator('#graph-results [data-related="Summary!C10"]').click()
        page.wait_for_function(f"() => {cards} === 5")
        found = {"closed": band()}
        page.locator("#graph-list > summary").click()
        found["open"] = band()
        # Nineteen cards: the map, and a status of several lines.
        page.locator("#graph-depth").evaluate(
            "input => { input.value = 5; input.dispatchEvent(new Event('change')); }"
        )
        page.wait_for_function(f"() => {cards} >= 15")
        found["deep, open"] = band()
        page.locator("#graph-list > summary").click()
        found["deep, closed"] = band()
        assert {name: state["gap"] >= 8 for name, state in found.items()} == (
            dict.fromkeys(found, True)
        ), found
        # One inset, 8 px: the buttons, the key and the credit end on one line,
        # the map on the edge of the credit. A narrow canvas has its buttons in
        # a row and the key above them.
        for state in found.values():
            buttons, key, credit = state["bottoms"]
            assert (buttons, credit, state["lefts"]) == (8, 8, 8), found
            assert set(state["rights"]) == {8}, found
            assert key == 8 if size[0] > 1100 else key > 8 + 32, found
        assert len(found["deep, open"]["rights"]) == 2, found
        assert not errors
    finally:
        page.close()


def test_the_fit_button_frames_the_view_as_the_page_does(browser, tmp_path):
    """Its options are those of the last drawing, made before the hint to zoom in
    came: the cards went under the status."""
    xlsx, index, hierarchy = _build_sales_fixture(tmp_path)
    page = browser.new_page(viewport={"width": 824, "height": 768})
    _mount_workbook_with_overview(page, xlsx, index, hierarchy, "FY26 Commercial")
    canvas = page.locator("#graph-canvas")
    try:
        page.goto("http://localhost/mounted/?lang=fr")
        open_project(page, "p1")
        open_graph(page)
        page.locator("#graph-search").fill("Summary!C10")
        page.locator('#graph-results [data-related="Summary!C10"]').click()
        page.locator("#graph-depth").evaluate(
            "input => { input.value = 5; input.dispatchEvent(new Event('change')); }"
        )
        page.wait_for_function(
            "() => document.querySelectorAll("
            "'#graph-canvas .react-flow__node').length >= 15"
        )
        playwright.expect(page.locator("#graph-readability")).to_be_visible()
        rest_camera(page)
        framed = canvas.evaluate("canvas => canvas._flow.getViewport()")
        canvas.evaluate("canvas => canvas._flow.zoom(2)")
        page.locator(".react-flow__controls-fitview").click()
        rest_camera(page)
        assert canvas.evaluate("canvas => canvas._flow.getViewport()") == framed
        assert page.evaluate(BAND)["gap"] >= 8
    finally:
        page.close()


# The room that is left beside the words of a field, in pixels: what an empty field asks
# for, or the line of a list that is chosen.
ROOM = """selector => {
  const field = document.querySelector(selector), style = getComputedStyle(field);
  const pen = document.createElement('canvas').getContext('2d');
  pen.font = style.font;
  const words = field.placeholder || field.selectedOptions[0].textContent;
  return Math.round(field.clientWidth - parseFloat(style.paddingLeft)
    - parseFloat(style.paddingRight) - pen.measureText(words).width);
}"""


@pytest.mark.parametrize("folded", [False, True])
@pytest.mark.parametrize("language", ["en", "fr"])
def test_the_fields_of_the_toolbar_show_their_words_whole(
    browser, tmp_path, language, folded
):
    """ "Choisir une feuille…" was cut in its list. With the sidebar folded the
    names of the buttons came back, longer in French, and cut the search field."""
    xlsx, index, hierarchy = _build_sales_fixture(tmp_path)
    page = browser.new_page(viewport={"width": 1440, "height": 900})
    _mount_workbook_with_overview(page, xlsx, index, hierarchy, "FY26 Commercial")
    try:
        page.goto(f"http://localhost/mounted/?lang={language}")
        open_project(page, "p1")
        open_graph(page)
        if folded:
            page.locator("#workspace-menu").click()
            page.wait_for_function(
                "() => document.querySelector('.graph-hud').clientWidth > 1400"
            )
        found = {"sheets": page.evaluate(ROOM, "#graph-sheet")}
        found["search, map"] = page.evaluate(ROOM, "#graph-search")
        # Around a cell the row also holds the depth: the field has the least room.
        page.locator("#graph-search").fill("Summary!C10")
        page.locator('#graph-results [data-related="Summary!C10"]').click()
        playwright.expect(page.locator("#graph-depth")).to_be_visible()
        found["search, cell"] = page.evaluate(ROOM, "#graph-search")
        assert min(found.values()) >= 0, found
    finally:
        page.close()


KEY = """() => [...document.querySelectorAll('.graph-legend > *')]
  .filter(key => key.checkVisibility()).map(key => key.textContent.trim())"""


@pytest.mark.parametrize(
    ("language", "sheets", "group", "roles", "status"),
    [
        (
            "en",
            ["Sheet", "→ Calculation dependency", "2+ Dependencies per link"],
            [
                "Group",
                "Rest of workbook",
                "→ Calculation dependency",
                "2+ Dependencies per link",
            ],
            ["Sources", "Center", "Dependents", "→ Calculation dependency"],
            "Workbook graph · 531 nodes · 5 links · 5 groups / cells",
        ),
        (
            "fr",
            ["Feuille", "→ Dépendance de calcul", "2+ Dépendances par lien"],
            [
                "Groupe",
                "Reste du classeur",
                "→ Dépendance de calcul",
                "2+ Dépendances par lien",
            ],
            ["Sources", "Centre", "Usages", "→ Dépendance de calcul"],
            "Graphe du classeur · 531 nœuds · 5 liens · 5 groupes / cellules",
        ),
    ],
)
def test_the_key_names_what_the_view_draws(
    browser, tmp_path, language, sheets, group, roles, status
):
    """Under the map of the sheets the key named sources, a centre and uses, which
    a map has not, and left out the bar on top of every sheet. The status told
    five weighted links where three carry a number: one dependency has none."""
    xlsx, index, hierarchy = _build_sales_fixture(tmp_path)
    page = browser.new_page(viewport={"width": 1440, "height": 900})
    errors: list[str] = []
    page.on("pageerror", lambda err: errors.append(str(err)))
    _mount_workbook_with_overview(page, xlsx, index, hierarchy, "FY26 Commercial")
    try:
        page.goto(f"http://localhost/mounted/?lang={language}")
        open_project(page, "p1")
        open_graph(page)
        page.locator("#graph-canvas .react-flow__node-sheet").first.wait_for()
        assert page.evaluate(KEY) == sheets
        playwright.expect(page.locator("#graph-notice")).to_have_text(status)
        weights = page.locator("#graph-canvas").evaluate(
            "canvas => canvas._flow.getEdges().map(edge => edge.weight)"
        )
        numbers = page.locator("#graph-canvas .react-flow__edge-text")
        assert sorted(weights) == [1, 1, 2, 11, 80]
        assert sorted(int(text) for text in numbers.all_text_contents()) == [2, 11, 80]
        # A small card, not a square: a plain one read as a box to tick.
        shape = page.locator("#graph-sheet-key").evaluate(
            """key => {
              const mark = getComputedStyle(key, '::before');
              return [parseFloat(mark.width) / parseFloat(mark.height),
                mark.boxShadow];
            }"""
        )
        assert shape[0] >= 1.4 and "inset" in shape[1], shape

        # In a sheet: groups of cells and the rest of the workbook, no sheet.
        page.locator("#graph-canvas").evaluate(
            """canvas => canvas._flow.select(canvas._flow.getNodes()
              .find(node => node.data.title === 'Sales').id)"""
        )
        page.locator("#graph-canvas .flow-card.outside").wait_for()
        assert page.evaluate(KEY) == group

        page.locator("#graph-search").fill("Summary!C10")
        page.locator('#graph-results [data-related="Summary!C10"]').click()
        page.locator("#graph-canvas .flow-card.focus").wait_for()
        assert page.evaluate(KEY) == roles
        assert not errors
    finally:
        page.close()


def test_clicking_cell_in_overview_group_keeps_group_while_search_exits(
    browser, tmp_path
):
    """Clicking a leaf card in an overview group keeps the group & breadcrumb;
    searching a cell from the same group still exits overview to neighborhood."""
    xlsx, index, hierarchy = _build_sales_fixture(tmp_path)
    page = browser.new_page(viewport={"width": 1440, "height": 900})
    errors: list[str] = []
    page.on("pageerror", lambda err: errors.append(str(err)))
    _mount_workbook_with_overview(page, xlsx, index, hierarchy, "FY26 Overview Group")

    def select_overview_card(predicate_js: str):
        page.evaluate(
            f"""() => {{
              const flow = document.querySelector('#graph-canvas')._flow;
              const target = (flow?.getNodes() || []).find({predicate_js});
              if (!target) throw new Error('Overview node not found');
              flow.select(target.id);
            }}"""
        )

    try:
        page.goto("http://localhost/mounted/?lang=en")
        open_project(page, "p1")
        open_graph(page)

        playwright.expect(
            page.locator("#graph-build[aria-pressed=true]")
        ).to_be_visible()
        page.wait_for_function(
            """() => (document.querySelector('#graph-canvas')._flow?.getNodes() || [])
              .some(n => n.data?.title === 'Summary')"""
        )
        # Drill down: Workbook -> Summary -> Input group -> B2 … G16 (33 cards).
        select_overview_card("n => n.data?.title === 'Summary'")
        page.wait_for_function(
            """() => (document.querySelector('#graph-canvas')._flow?.getNodes() || [])
              .some(n => n.data?.original?.level === 'sources')"""
        )
        select_overview_card("n => n.data?.original?.level === 'sources'")
        page.wait_for_function(
            """() => (document.querySelector('#graph-canvas')._flow?.getNodes() || [])
              .some(n => String(n.data?.title || '').includes('G16'))"""
        )
        select_overview_card("n => String(n.data?.title || '').includes('G16')")
        page.wait_for_function(
            """() => (document.querySelector('#graph-canvas')._flow?.getNodes() || [])
              .length >= 30"""
        )
        initial_count = page.locator("#graph-canvas .react-flow__node").count()
        assert initial_count == 33, initial_count
        playwright.expect(page.locator("#graph-breadcrumbs button")).to_have_count(4)

        # Click the displayed leaf cell Summary!G16 inside the group.
        select_overview_card("n => n.data?.original?.nodeId === 'Summary!G16'")

        # Reader opens beside the 33 cards; group and breadcrumbs stay mounted.
        preview = page.locator("#graph-preview")
        playwright.expect(preview).to_be_visible()
        playwright.expect(preview.locator(".graph-reader-heading h3")).to_contain_text(
            "Summary · G16"
        )
        playwright.expect(
            page.locator("#graph-build[aria-pressed=true]")
        ).to_be_visible()
        playwright.expect(page.locator("#graph-breadcrumbs")).to_be_visible()
        playwright.expect(page.locator("#graph-breadcrumbs button")).to_have_count(4)
        playwright.expect(
            page.locator("#graph-canvas .react-flow__node")
        ).to_have_count(initial_count)
        assert page.locator("#view-graph").evaluate(
            "el => el.classList.contains('hierarchy-view')"
        )

        # Searching that same cell from #graph-search still exits overview cleanly.
        page.locator("#graph-search").fill("Summary!G16")
        page.locator('#graph-results [data-related="Summary!G16"]').click()
        playwright.expect(
            page.locator("#graph-neighborhood[aria-pressed=true]")
        ).to_be_visible()
        playwright.expect(page.locator("#graph-breadcrumbs")).to_be_hidden()
        assert not page.locator("#view-graph").evaluate(
            "el => el.classList.contains('hierarchy-view')"
        )
        open_graph_depth(page)
        playwright.expect(page.locator("#graph-depth-plus")).to_be_enabled()
        assert not errors
    finally:
        page.close()
