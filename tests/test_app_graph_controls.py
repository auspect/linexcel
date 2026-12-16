"""Graph navigation follows the full sheet inventory and bounded API depth."""

import json
import os
from pathlib import Path
from urllib.parse import parse_qs, urlsplit

import pytest
from graph_test_helpers import (
    open_captures,
    open_graph_depth,
    open_graph_options,
    open_project,
    rest_camera,
    wait_until,
)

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


@pytest.fixture(params=[(1440, 900), (390, 844)])
def graph_app(browser, request):
    page = browser.new_page(
        viewport={"width": request.param[0], "height": request.param[1]}
    )
    sheets = ["Z first", *[f"Sheet {i:02}" for i in range(1, 31)]]
    nodes = [
        {
            "id": f"Z first!A{i}",
            "sheet": sheets[0],
            "cell": f"A{i}",
            "kind": "input",
            "value": i,
        }
        for i in range(1, 26)
    ]
    # Directions alternate: A3 is a sibling source of A2, not a source of A1.
    edges = [
        {
            "source": f"Z first!A{i if i % 2 else i + 1}",
            "target": f"Z first!A{i + 1 if i % 2 else i}",
        }
        for i in range(1, 25)
    ]
    project = {"id": "p", "name": "Graph controls", "revision": 1}
    graph = {
        "lazy": True,
        "nodes": nodes[:1],
        "edges": [],
        "meta": {"sheets": sheets, "nodeCount": 25},
    }
    errors, requests = [], []
    state = {"truncated": False, "lazy": True}
    page.on("pageerror", lambda error: errors.append(str(error)))

    def fulfill(route, body):
        route.fulfill(body=json.dumps(body), content_type="application/json")

    def handle(route):
        if (
            route.request.method == "POST"
            and route.request.url.endswith("/tasks")
            and route.request.post_data_json.get("operation") == "build_graph"
        ):
            route.fulfill(
                status=409,
                json={"error": {"message": "Overview unavailable in fixture"}},
            )
            return
        path = urlsplit(route.request.url).path
        params = parse_qs(urlsplit(route.request.url).query)
        requests.append((path, params))
        if path == "/":
            route.fulfill(
                body=APP.read_text(encoding="utf-8"), content_type="text/html"
            )
        elif path.endswith(("app-graph.js", "app-graph.css")):
            route.fulfill(
                body=(APP.parent / route.request.url.rsplit("/", 1)[-1]).read_text(
                    encoding="utf-8"
                ),
                content_type=(
                    "text/css"
                    if route.request.url.endswith(".css")
                    else "application/javascript"
                ),
            )
        elif path == "/api/config":
            fulfill(route, {})
        elif path == "/api/projects":
            fulfill(route, {"projects": [project]})
        elif path == "/api/projects/p":
            payload = (
                graph
                if state["lazy"]
                else {**graph, "lazy": False, "nodes": nodes, "edges": edges}
            )
            fulfill(route, {"project": project, "graph": payload, "tasks": []})
        elif path == "/api/projects/p/nodes":
            sheet = params.get("sheet", [sheets[0]])[0]
            kind = params.get("kind", [""])[0]
            selected = (
                []
                if kind == "cell"
                else [
                    {
                        "id": f"{sheet}!A1",
                        "sheet": sheet,
                        "cell": "A1",
                        "kind": "input",
                        "value": 27,
                    }
                ]
            )
            fulfill(route, {"nodes": selected, "pagination": {"total": len(selected)}})
        elif path == "/api/projects/p/neighborhood":
            center = params["nodeId"][0]
            if center.startswith("Z first!"):
                row = int(center.split("!A")[1])
                depth = int(params["depth"][0])
                selected = nodes[max(0, row - depth - 1) : min(25, row + depth)]
                ids = {n["id"] for n in selected}
                links = [e for e in edges if {e["source"], e["target"]} <= ids]
            else:
                selected = [
                    {
                        "id": center,
                        "sheet": center.split("!")[0],
                        "cell": "A1",
                        "kind": "input",
                        "value": 27,
                    }
                ]
                links = []
            fulfill(
                route,
                {
                    "nodes": selected,
                    "edges": links,
                    "pagination": {"truncated": state["truncated"]},
                },
            )
        elif path == "/api/projects/p/tasks":
            body = route.request.post_data_json
            assert body["operation"] == "evaluate"
            assert body["force"] is True
            fulfill(
                route,
                {
                    "task": {
                        "id": "targeted-evaluation",
                        "operation": "evaluate",
                        "nodeId": body["nodeId"],
                        "status": "succeeded",
                        "result": {"status": "unsupported"},
                    }
                },
            )
        else:
            fulfill(route, {})

    page.route("**/*", handle)
    page.goto("http://localhost/")
    open_project(page, "p")
    yield page, sheets, requests, errors, state
    page.close()


def test_sheet_picker_retains_complete_workbook_order_and_option_identity(graph_app):
    page, sheets, _, errors, _ = graph_app
    page.locator("#tab-graph").click()
    options = page.locator("#graph-sheet option:not([value=''])")
    assert options.all_text_contents() == sheets
    option = options.last.element_handle()
    open_graph_options(page)
    page.locator("#graph-reset").click()
    assert option.evaluate("el=>el.isConnected")
    open_graph_options(page)
    assert "31" in page.locator("#graph-sheet-inventory").inner_text()
    page.locator("#graph-sheet").select_option(sheets[-1])
    playwright.expect(page.locator(".graph-reader-heading h3")).to_contain_text(
        sheets[-1]
    )
    playwright.expect(page.locator("#graph-sheet-status")).to_contain_text(sheets[-1])
    playwright.expect(page.locator("#graph-notice")).to_contain_text(
        "Aucune relation indexée"
    )
    assert options.all_text_contents() == sheets
    assert not errors


def test_search_dismissal_focus_overlay_and_bidirectional_routes(graph_app):
    page, _, _, errors, _ = graph_app
    page.locator("#tab-graph").click()
    page.locator("#graph-search").fill("A1")
    page.locator("#graph-results [data-related]").first.wait_for()
    page.locator("#graph-search").press("Escape")
    assert not page.locator("#graph-results").inner_text()
    page.locator("#graph-search").fill("A2")
    page.locator("#graph-results [data-related]").first.wait_for()
    page.locator("#connection").click()
    assert not page.locator("#graph-results").inner_text()
    if page.locator("#graph-fullscreen").is_hidden():
        open_graph_options(page)
    page.locator("#graph-fullscreen").click()
    bounds = page.locator("#view-graph").bounding_box()
    assert bounds["x"] == 0 and bounds["y"] == 0
    assert bounds["width"] == page.viewport_size["width"]
    assert bounds["height"] == page.viewport_size["height"]
    page.keyboard.press("Escape")
    assert page.locator("#view-graph").get_attribute("aria-modal") is None
    page.locator("#graph-canvas").evaluate("""e=>e._flow.render(
      [{id:'a',title:'A'},{id:'b',title:'B'}],
      [{source:'a',target:'b'},{source:'b',target:'a'}])""")
    page.wait_for_function(
        "()=>document.querySelectorAll('.react-flow__edge-path').length===2"
    )
    rest_drawing(page)
    crossed = page.locator("#graph-canvas").evaluate("""e=>{
      const boxes=e._flow.getNodes().map(n=>({x:n.position.x,y:n.position.y}));
      return [...e.querySelectorAll('.react-flow__edge-path')].some(path=>{
        const length=path.getTotalLength();
        for(let i=1;i<100;i++){const p=path.getPointAtLength(length*i/100);
          if(boxes.some(b=>p.x>b.x+2&&p.x<b.x+230&&p.y>b.y+2&&p.y<b.y+102))return true;}
        return false;});} """)
    assert not crossed
    assert not errors


def test_large_fanout_stays_readable_and_opens_bounded_indexed_cells(graph_app):
    page, _, _, errors, _ = graph_app
    center = {
        "id": "Z first!A1",
        "kind": "cell",
        "sheet": "Z first",
        "cell": "A1",
        "value": 1,
        "formula": "=1",
    }
    source = {
        "id": "Ledger!J2:J249676",
        "kind": "range",
        "sheet": "Ledger",
        "cell_count": 249675,
    }
    members = [
        {
            "id": f"Forecast!D{i}",
            "kind": "cell",
            "sheet": "Forecast",
            "cell": f"D{i}",
            "formula": f"=SUM(Ledger!J2:J249676)+A{i}",
            "patternId": "copied",
            "patternMemberCount": 12483,
        }
        for i in range(2, 200)
    ]
    nodes = [center, source, *members]
    edges = [{"source": source["id"], "target": n["id"]} for n in [center, *members]]
    page.route(
        "**/api/projects/p/neighborhood?*",
        lambda route: route.fulfill(
            json={
                "nodes": nodes,
                "edges": edges,
                "depth": 3,
                "pagination": {"returned": 200, "limit": 200, "truncated": True},
            }
        ),
    )
    page.route(
        "**/api/projects/p/graph-view?*",
        lambda route: route.fulfill(
            json={
                "viewId": -1,
                "scopeNodeCount": 32,
                "meta": {"nodeCount": 12483, "edgeCount": 198},
                "breadcrumbs": [
                    {"viewId": 0, "label": "Classeur"},
                    {"viewId": -2, "label": "Forecast", "level": "sheet"},
                    {"viewId": -3, "label": "D2 … P12484", "level": "partition"},
                    {
                        "viewId": -4,
                        "label": "=SUMIFS(RC[-1])",
                        "level": "pattern",
                        "nodeCount": 12483,
                    },
                    {"viewId": -5, "label": "D2 … D1025", "level": "partition"},
                    {"viewId": -1, "label": "D2 … D33", "level": "partition"},
                ],
                "nodes": [
                    {
                        "id": str(i),
                        "nodeId": n["id"],
                        "kind": "cell",
                        "label": n["id"],
                        "internalEdges": 0,
                        "nodeCount": 1,
                    }
                    for i, n in enumerate(members[:32])
                ],
                "edges": [],
            }
        ),
    )
    page.locator("#tab-graph").click()
    page.wait_for_function(
        "()=>document.querySelector('#graph-canvas')._flow?.getNodes().length>0"
    )
    open_graph_depth(page)
    page.locator("#graph-depth").fill("3")
    page.locator("#graph-depth").dispatch_event("change")
    page.locator("#graph-options").evaluate("e=>e.open=false")
    page.wait_for_function(
        "()=>document.querySelector('#graph-canvas')._flow?.getNodes().some(n=>n.data.original.aggregate)"
    )
    page.locator(".react-flow__controls-fitview").click()
    rest_camera(page)
    data = page.locator("#graph-canvas").evaluate("""e=>{
      const flow=e._flow,group=flow.getNodes().find(n=>n.data.original.aggregate);
      return {cards:flow.getNodes().length,zoom:flow.getViewport().zoom,
        group:group.data.original,weights:flow.getEdges().map(e=>e.weight)};
    }""")
    assert data["cards"] == 3
    assert data["zoom"] >= 0.35
    assert len(data["group"]["members"]) == 198
    assert data["group"]["patternTotal"] == 12483
    assert sorted(data["weights"]) == [1, 198]
    assert "200" in page.locator("#graph-notice").text_content()
    page.locator("#graph-sheet").evaluate("e=>e.add(new Option('Forecast','Forecast'))")
    page.locator("#graph-canvas").evaluate(
        "(e,id)=>e._flow.select(id)", data["group"]["id"]
    )
    page.wait_for_function(
        "()=>document.querySelector('#graph-canvas')._flow?.getNodes().length===32"
    )
    assert page.locator("#graph-breadcrumbs button").nth(1).inner_text() == "Forecast"
    assert page.locator("#graph-breadcrumbs").text_content().endswith("D2 … D33")
    assert page.locator("#graph-sheet").input_value() == "Forecast"
    assert page.locator("#graph-breadcrumbs").evaluate(
        "e=>e.scrollWidth<=e.clientWidth"
    )
    page.locator("#graph-neighborhood").click()
    assert page.locator("#graph-sheet").input_value() == "Z first"
    assert not errors


def test_pan_keeps_text_nodes_and_translation_ignores_flow_owned_mutations(graph_app):
    page, _, _, errors, _ = graph_app
    page.locator("#ui-language").select_option("en")
    page.locator("#tab-graph").click()
    page.wait_for_function(
        "()=>document.querySelector('#graph-canvas')._flow?.getNodes().length===2"
    )
    rest_camera(page)
    result = page.evaluate("""async()=>{
      const frame=()=>new Promise(r=>requestAnimationFrame(r));
      const flow=document.querySelector('#graph-canvas')._flow;
      await flow.setViewport({...flow.getViewport(),zoom:.2});
      for(let i=0;i<3;i++)await frame();
      const hint=document.querySelector('#graph-readability');
      const before=hint.firstChild;
      for(let i=0;i<6;i++){flow.panBy({x:i%2?2:-2,y:0});await frame();}
      const preserved=!!before&&before===hint.firstChild;
      const original=document.createTreeWalker;let walks=0;
      document.createTreeWalker=function(...args){
        walks++;return original.apply(this,args)};
      const owned=document.createElement('span');owned.textContent='Recalculer';
      document.querySelector('.react-flow__viewport').append(owned);
      await frame();await frame();
      const ignored=walks===0&&owned.textContent==='Recalculer';owned.remove();
      const legacy=document.createElement('span');legacy.textContent='Recalculer';
      document.querySelector('.graph-docked-controls').append(legacy);
      await frame();await frame();
      const translated=walks>0&&legacy.textContent==='Recalculate';
      legacy.remove();document.createTreeWalker=original;
      return {preserved,ignored,translated};
    }""")
    assert result == {"preserved": True, "ignored": True, "translated": True}
    assert not errors


def test_neighborhood_list_reaches_the_same_indirect_cards_and_links(graph_app):
    page, _, _, errors, _ = graph_app
    page.locator("#ui-language").select_option("en")
    page.locator("#tab-graph").click()
    open_graph_depth(page)
    page.locator("#graph-depth-plus").click(click_count=2)
    page.wait_for_function("""() => document.querySelector('#graph-canvas')._flow
      ?.getNodes().some(node => node.id === 'Z first!A4')""")
    relationships = page.locator("#graph-list")
    page.keyboard.press("Escape")
    relationships.locator(":scope > summary").click()
    playwright.expect(
        relationships.locator('[data-graph-node="Z first!A4"]')
    ).to_be_visible()
    playwright.expect(
        relationships.locator("li").filter(has_text="Z first · A3 → Z first · A4")
    ).to_have_count(1)
    assert not errors


def test_the_relationship_list_never_translates_the_workbooks_own_words(graph_app):
    """A defined name "Modifier" holding "Entrée" read "Change" and "Input" in
    English: the list translated the workbook's names and values like the
    words of the interface."""
    page, _, _, errors, _ = graph_app
    center, cell, name = "Z first!A1", "Z first!A2", "name:*:Modifier"
    page.route(
        "**/api/projects/p/neighborhood?*",
        lambda route: route.fulfill(
            json={
                "nodes": [
                    {"id": center, "sheet": "Z first", "cell": "A1", "kind": "cell"},
                    {"id": cell, "sheet": "Z first", "cell": "A2", "kind": "cell"},
                    {"id": name, "name": "Modifier", "kind": "name", "value": "Entrée"},
                ],
                "edges": [
                    {"source": cell, "target": center},
                    {"source": name, "target": cell},
                ],
                "pagination": {"truncated": False},
            }
        ),
    )
    page.locator("#tab-graph").click()
    open_graph_depth(page)
    page.locator("#graph-depth-plus").click()
    page.wait_for_function(
        """id => document.querySelector('#graph-canvas')._flow
          ?.getNodes().some(node => node.id === id)""",
        arg=name,
    )
    page.keyboard.press("Escape")
    relationships = page.locator("#graph-list")
    relationships.locator(":scope > summary").click()
    card = relationships.locator(f'[data-graph-node="{name}"]')
    links = relationships.locator("li").filter(has_text="Modifier → Z first · A2")
    for language in ("en", "fr", "en"):
        page.locator("#ui-language").select_option(language)
        # The list is written again in the language chosen...
        heading = (
            "More cards in this view"
            if language == "en"
            else "Autres cartes dans cette vue"
        )
        playwright.expect(
            relationships.locator("h4").filter(has_text=heading)
        ).to_have_count(1)
        # ...with the workbook's own words as they are.
        playwright.expect(card.locator("strong")).to_have_text("Modifier")
        playwright.expect(card.locator("small")).to_have_text("Entrée")
        playwright.expect(links).to_have_count(1)
    assert not errors


def test_arrow_keys_move_a_selected_card_and_leave_the_camera(graph_app):
    """React Flow moves a selected card with the arrow keys and lets the event
    go on: the page then moved the camera by as much, so the card did not seem
    to move. A card that is not selected still pans the camera."""
    page, _, _, errors, _ = graph_app
    page.locator("#tab-graph").click()
    canvas = page.locator("#graph-canvas")
    card = canvas.locator('.react-flow__node[data-id="Z first!A2"]')
    card.press("Enter")
    playwright.expect(card.locator(".flow-card.is-selected.focus")).to_be_visible()
    rest_camera(page)
    read = """id => {const flow = document.querySelector('#graph-canvas')._flow;
      return {viewport: flow.getViewport(), position: flow.getNode(id).position}}"""
    before = page.evaluate(read, "Z first!A2")
    card.press("ArrowRight")
    page.wait_for_function(
        """x => document.querySelector('#graph-canvas')._flow
          .getNode('Z first!A2').position.x > x""",
        arg=before["position"]["x"],
    )
    moved = page.evaluate(read, "Z first!A2")
    assert moved["position"]["y"] == before["position"]["y"]
    assert moved["viewport"] == before["viewport"]
    # The arrow on a card that is not selected moves the camera, not the card.
    other = canvas.locator('.react-flow__node[data-id="Z first!A1"]')
    playwright.expect(other.locator(".is-selected")).to_have_count(0)
    other.press("ArrowLeft")
    page.wait_for_function(
        """x => document.querySelector('#graph-canvas')._flow.getViewport().x > x""",
        arg=moved["viewport"]["x"],
    )
    panned = page.evaluate(read, "Z first!A1")
    assert panned["viewport"]["x"] == moved["viewport"]["x"] + 40
    assert not errors


def rest_drawing(page):
    """Wait until the graph shows every card it was given, measured, and
    every link drawn between them: what a measure of the drawing reads."""
    page.wait_for_function(
        """()=>{
          const e=document.querySelector('#graph-canvas'),flow=e._flow;
          const cards=[...e.querySelectorAll('.react-flow__node')];
          return cards.length===flow.getNodes().length
            &&cards.every(card=>getComputedStyle(card).visibility!=='hidden')
            &&e.querySelectorAll('.react-flow__edge-path').length
              ===flow.getEdges().filter(edge=>!edge.hidden).length;
        }"""
    )


def test_small_neighborhood_uses_its_own_zoom_hint(graph_app):
    page, _, _, errors, _ = graph_app
    page.locator("#ui-language").select_option("en")
    page.locator("#tab-graph").click()
    page.locator("#graph-canvas .react-flow__node").first.wait_for()
    rest_camera(page)
    page.locator("#graph-canvas").evaluate(
        "e => e._flow.setViewport({x:0,y:0,zoom:.4})"
    )
    playwright.expect(page.locator("#graph-readability")).to_have_text(
        "Zoom in to read cards or use the relationship list below."
    )
    assert not errors


def test_phone_graph_options_stack_the_workbook_sheet_label(graph_app):
    page, _, _, errors, _ = graph_app
    if page.viewport_size["width"] != 390:
        pytest.skip("the options stack on a phone only")
    page.locator("#ui-language").select_option("en")
    page.locator("#tab-graph").click()
    open_graph_options(page)
    label = page.locator("label[for='graph-sheet']").bounding_box()
    select = page.locator("#graph-sheet").bounding_box()
    assert label and select
    assert label["y"] + label["height"] + 3 <= select["y"]
    assert select["height"] >= 44
    assert not errors


def test_the_two_arrows_of_a_circular_pair_run_on_separate_paths(graph_app):
    page, _, _, errors, _ = graph_app
    page.locator("#tab-graph").click()
    page.wait_for_function("() => document.querySelector('#graph-canvas')._flow")
    canvas = page.locator("#graph-canvas")
    canvas.evaluate("""e => {
      const nodes = ['A','B'].map(id => ({id, title:id}));
      const edges = [{source:'A',target:'B'},{source:'B',target:'A'}];
      e._flow.render(nodes,edges);
    }""")
    paths = canvas.locator(".react-flow__edge-path")
    playwright.expect(paths).to_have_count(2)
    assert paths.evaluate_all("""paths => {
      const midpoint = path => path.getPointAtLength(path.getTotalLength() / 2);
      const [a,b] = paths.map(midpoint);
      return Math.hypot(a.x-b.x,a.y-b.y) >= 20
        && paths.every(path => path.hasAttribute('marker-end'));
    }""")
    assert not errors


#: Links drawn, and the cycle among them. Dagre places the two cards of a
#: cycle in adjacent ranks, at different heights when one has other links,
#: or two ranks apart when a third card lies between them.
CYCLES = {
    "adjacent ranks at different heights": (
        [("A", "B"), ("B", "A"), ("A", "C"), ("A", "D"), ("A", "E")],
        ("A", "B"),
    ),
    "two ranks apart": ([("A", "B"), ("B", "C"), ("C", "A"), ("A", "C")], ("A", "C")),
}

# The closest two points of the two directions, and whether each starts and
# ends on the border of its cards, all in the graph's own coordinates.
MEASURE_CYCLE = """(e, [a, b]) => {
  const flow = e._flow, path = id => e.querySelector(`path[id="${CSS.escape(id)}"]`);
  const sample = element => {
    const length = element.getTotalLength();
    return Array.from({length: Math.ceil(length / 2) + 1},
      (_, i) => element.getPointAtLength(Math.min(length, 2 * i)));
  };
  const there = sample(path(`${a}>${b}`)), back = sample(path(`${b}>${a}`));
  let gap = Infinity;
  for (const p of there)
    for (const q of back) gap = Math.min(gap, Math.hypot(p.x - q.x, p.y - q.y));
  const border = (p, id) => {
    const c = flow.getNodeBounds(id);
    return p.x >= c.x1 - 1 && p.x <= c.x2 + 1 && p.y >= c.y1 - 1 && p.y <= c.y2 + 1
      && Math.min(Math.abs(p.x - c.x1), Math.abs(p.x - c.x2),
                  Math.abs(p.y - c.y1), Math.abs(p.y - c.y2)) <= 1;
  };
  const [ca, cb] = [flow.getNodeBounds(a), flow.getNodeBounds(b)];
  return {gap, aligned: ca.x1 === cb.x1 || ca.y1 === cb.y1,
    ends: [border(there[0], a), border(there.at(-1), b),
           border(back[0], b), border(back.at(-1), a)]};
}"""


@pytest.mark.parametrize("case", CYCLES)
def test_the_two_directions_of_a_cycle_stay_apart_from_card_to_card(graph_app, case):
    """Only the ends of a cycle were drawn apart, 4 px off the cards: between
    them both directions ran on one stroke, between two ranks at different
    heights and in the corridor above the cards."""
    page, _, _, errors, _ = graph_app
    page.locator("#tab-graph").click()
    page.wait_for_function("() => document.querySelector('#graph-canvas')._flow")
    links, cycle = CYCLES[case]
    canvas = page.locator("#graph-canvas")
    canvas.evaluate(
        """(e, links) => e._flow.render(
          [...new Set(links.flat())].map(id => ({id, title: id})),
          links.map(([source, target]) =>
            ({source, target, id: `${source}>${target}`})))""",
        links,
    )
    playwright.expect(canvas.locator(".react-flow__edge-path")).to_have_count(
        len(links)
    )
    measured = canvas.evaluate(MEASURE_CYCLE, list(cycle))
    if case.startswith("adjacent"):
        assert not measured["aligned"], "the case needs cards at different heights"
    assert measured["gap"] >= 20, measured
    assert measured["ends"] == [True] * 4, measured
    assert not errors


@pytest.mark.parametrize(
    "side,there,back",
    [
        # A loop left of one rank of a wide layout...
        (
            "left",
            [(0, 40), (-36, 40), (-36, 208), (0, 208)],
            [(0, 184), (-12, 184), (-12, 64), (0, 64)],
        ),
        # ...and above one rank of a tall one.
        (
            "top",
            [(40, 0), (40, -36), (208, -36), (208, 0)],
            [(184, 0), (184, -12), (64, -12), (64, 0)],
        ),
    ],
)
def test_a_cycle_within_one_rank_runs_apart_too(graph_app, side, there, back):
    """Dagre never puts the two cards of a cycle in one rank, yet layered()
    keeps a route for that case. Given it, the two directions run 24 px apart
    as well, and start and end on the border of their cards."""
    page, _, _, errors, _ = graph_app
    page.wait_for_function("() => window.LinexcelGraph?.separateReciprocalEdge")
    routes = page.evaluate(
        """side => {
          const loop = (from, to) => side === 'left'
            ? [{x: 0, y: from}, {x: -24, y: from}, {x: -24, y: to}, {x: 0, y: to}]
            : [{x: from, y: 0}, {x: from, y: -24}, {x: to, y: -24}, {x: to, y: 0}];
          return [[52, 196], [196, 52]].map(([from, to]) => {
            const edge = {}, points = loop(from, to);
            LinexcelGraph.separateReciprocalEdge(edge, points, side);
            return points.map(p => [p.x, p.y]);
          });
        }""",
        side,
    )
    assert routes == [[list(p) for p in there], [list(p) for p in back]]
    assert not errors


def test_a_count_is_moved_off_a_card_it_would_cover(graph_app):
    """A count clear of the other counts and links stayed where it was even
    when it covered a card: cards were looked at only once it had to move."""
    page, _, _, errors, _ = graph_app
    page.wait_for_function("() => window.LinexcelGraph?.placeEdgeLabels")
    point = page.evaluate("""() => {
      const card = (id, x, y) => ({id, position: {x, y}});
      // A detour under the cards whose middle, where the count goes, lies on C.
      const points = [{x: 232, y: 52}, {x: 266, y: 52}, {x: 266, y: 380},
                      {x: 566, y: 380}, {x: 566, y: 52}, {x: 600, y: 52}];
      const edge = {id: 'A>B', source: 'A', target: 'B', label: '42', data: {points}};
      LinexcelGraph.placeEdgeLabels(
        [card('A', 0, 0), card('B', 600, 0), card('C', 400, 330)], [edge]);
      return edge.data.labelPoint;
    }""")
    # The nearest place of its own link that covers no card.
    assert point == {"x": 566, "y": 298}
    assert not errors


def test_two_counts_into_one_card_of_a_phone_stack_stay_beside_the_cards(graph_app):
    """On a phone's stack the counts of two links into the same card met in
    the gap above it; the second was moved along its link into the corridor
    left of the cards, where a view framed on the cards may cut it."""
    page, _, _, errors, _ = graph_app
    page.wait_for_function("() => window.LinexcelGraph?.mount")
    page.evaluate("""() => {
      const host = document.createElement('div');
      host.id = 'stack-probe';
      host.style.cssText =
        'position:fixed;inset:0 auto auto 0;width:360px;height:640px;z-index:99';
      document.body.append(host);
      const flow = LinexcelGraph.mount(host, {compact: true, stack: true,
        toolbar: [], breadcrumbs: [], status: [], onSelect: () => {}});
      flow.render(['A', 'B', 'C'].map(id => ({id, title: id})), [
        {source: 'A', target: 'C', id: 'A>C', label: '12'},
        {source: 'B', target: 'C', id: 'B>C', label: '7'}]);
    }""")
    host = page.locator("#stack-probe")
    playwright.expect(host.locator(".react-flow__edge-textwrapper")).to_have_count(2)
    # Read counts and cards at once, under a camera at rest: a framing between
    # two reads moves one set of boxes and not the other.
    rest_camera(page, "#stack-probe")
    boxes, cards = host.evaluate(
        """host => {
          const box = e => {const r = e.getBoundingClientRect();
            return {x1: r.left, x2: r.right, y1: r.top, y2: r.bottom}};
          return [
            [...host.querySelectorAll('.react-flow__edge-textwrapper')].map(box),
            [...host.querySelectorAll('.react-flow__node')].map(box)];
        }"""
    )

    def meet(a, b):
        return (
            a["x1"] < b["x2"]
            and b["x1"] < a["x2"]
            and a["y1"] < b["y2"]
            and b["y1"] < a["y2"]
        )

    first, second = boxes
    assert not meet(first, second), boxes
    for box in boxes:
        assert not any(meet(box, card) for card in cards), (box, cards)
        # Beside the cards, never in the corridor of the links on their left.
        assert box["x1"] >= min(card["x1"] for card in cards) - 1, (box, cards)
    assert not errors


def test_search_escapes_canvas_clip_and_uniform_bus_labels_are_hidden(graph_app):
    page, _, _, errors, _ = graph_app
    page.locator("#tab-graph").click()
    matches = [
        {"id": f"Other!A{i}", "cell": f"A{i}", "sheet": "Other", "kind": "input"}
        for i in range(1, 21)
    ]
    page.route(
        "**/api/projects/p/nodes?*",
        lambda route: route.fulfill(
            json={"nodes": matches, "pagination": {"total": 20}}
        ),
    )
    page.locator("#graph-search").fill("Other")
    page.locator("#graph-results [data-related]").first.wait_for()
    assert page.locator("#graph-results").evaluate("e=>e.matches(':popover-open')")
    assert page.locator("#graph-results").evaluate("""e=>{
      const b=e.getBoundingClientRect();
      const hit=document.elementFromPoint(b.x+12,b.bottom-12);
      return hit?.closest('#graph-results')===e;
    }""")
    page.locator("#graph-search").press("Escape")
    assert not page.locator("#graph-results").evaluate("e=>e.matches(':popover-open')")
    page.locator("#graph-canvas").evaluate("""e=>{
      const cells=Array.from({length:32},(_,i)=>(
        {id:'c'+i,nodeId:'c'+i,title:'Cell '+i}));
      e._flow.render([...cells,{id:'rest',tone:'outside',title:'Rest'}],
        cells.flatMap(n=>[{source:n.id,target:'rest',weight:5},
          {source:'rest',target:n.id,weight:1}]));} """)
    assert page.locator("#graph-canvas").evaluate(
        "e=>e._flow.getEdges().every(edge=>[1,5].includes(edge.weight)&&!edge.label)"
    )
    page.wait_for_function(
        "()=>document.querySelectorAll('.react-flow__edge-text').length===2"
    )
    assert page.locator("#graph-canvas").evaluate("""e=>{
      const outside=e.querySelector('[data-id="rest"]').getBoundingClientRect();
      return [...e.querySelectorAll('.react-flow__edge-text')].every(label=>
        label.getBoundingClientRect().right<outside.left);
    }""")
    assert not errors


def test_fixed_workbook_neighborhood_matrix_has_readable_fit_and_clear_routes(
    graph_app,
):
    page, _, _, errors, _ = graph_app
    page.locator("#tab-graph").click()
    page.wait_for_function("()=>document.querySelector('#graph-canvas')._flow")
    cases = json.loads(
        (Path(__file__).parent / "fixtures/graph_layout_matrix.json").read_text()
    )
    for case in cases:
        page.locator("#graph-canvas").evaluate(
            """(e,c)=>{
          const g=LinexcelGraph.compressNeighborhood(c.nodes,c.edges,c.center);
          e._flow.render(g.nodes.map(n=>({...n,original:n,title:n.label||n.id,
            tone:n.id===c.center?'focus':''})),g.edges);
        }""",
            case,
        )
        rest_drawing(page)
        page.locator("#graph-canvas").evaluate("e=>e._flow.fit()")
        rest_camera(page)
        quality = page.locator("#graph-canvas").evaluate("""e=>{
          const f=e._flow,boxes=f.getNodes().map(n=>(
            {...f.getNodeBounds(n.id),id:n.id}));
          const paths=[...e.querySelectorAll('.react-flow__edge-path')];
          const crossings=paths.filter(path=>{
            const length=path.getTotalLength();
            for(let i=1;i<200;i++){const p=path.getPointAtLength(length*i/200);
              const hit=boxes.find(b=>p.x>b.x1+2&&p.x<b.x2-2&&
                p.y>b.y1+2&&p.y<b.y2-2);
              if(hit){path._crossing={id:hit.id,x:p.x,y:p.y};return true;}}
            return false;
          }).map(p=>({edge:p.closest('[data-id]')?.dataset.id,hit:p._crossing}));
          return {zoom:f.getViewport().zoom,crossings,nodes:f.getNodes().length};
        }""")
        floor = 0.45 if page.viewport_size["width"] >= 1000 else 0.10
        assert quality["zoom"] >= floor, (case["name"], quality)
        assert not quality["crossings"], (case["name"], quality)
    assert not errors


def test_copied_formula_chains_are_not_folded_into_siblings(graph_app):
    page, _, _, errors, _ = graph_app
    result = page.evaluate("""()=>{
      const nodes=Array.from({length:12},(_,i)=>(
        {id:'S!B'+(i+1),sheet:'S',cell:'B'+(i+1),kind:'cell',
          patternId:'running-total'}));
      const edges=nodes.slice(1).map((n,i)=>({source:nodes[i].id,target:n.id}));
      return LinexcelGraph.compressNeighborhood(nodes,edges,nodes[0].id);
    }""")
    assert len(result["nodes"]) == 12
    assert len(result["edges"]) == 11
    assert not errors


@pytest.mark.parametrize("lazy", [True, False])
def test_depth_stepper_follows_mixed_direction_paths_beyond_two_levels(graph_app, lazy):
    page, _, requests, errors, state = graph_app
    state["lazy"] = lazy
    open_project(page, "p")
    page.locator("#tab-graph").click()
    page.wait_for_function(
        "document.querySelector('#graph-canvas')._flow?.getNodes().length===2"
    )
    open_graph_depth(page)
    if page.viewport_size["width"] <= 650:
        for selector in ("#graph-depth-minus", "#graph-depth", "#graph-depth-plus"):
            box = page.locator(selector).bounding_box()
            assert box["width"] >= 44 and box["height"] >= 44
    page.locator("#graph-depth-plus").click()
    if page.viewport_size["width"] <= 650:
        # The phone sheet stays open so the depth can be stepped repeatedly.
        assert page.locator("#graph-options").evaluate("element => element.open")
    open_graph_depth(page)
    page.locator("#graph-depth-plus").click()
    page.wait_for_function(
        "document.querySelector('#graph-canvas')._flow?.getNodes().length===4"
    )
    canvas = page.locator("#graph-canvas")
    assert canvas.evaluate("el=>el._flow.getNodes().map(n=>n.id)") == [
        f"Z first!A{i}" for i in range(1, 5)
    ]
    assert canvas.evaluate("el=>el._flow.getNode('Z first!A3').data.tone==='context'")
    open_graph_options(page)
    assert page.locator("#graph-neutral-key").get_attribute("hidden") is None
    for depth, count in [(5, 6), (20, 21)]:
        open_graph_depth(page)
        page.locator("#graph-depth").fill(str(depth))
        page.locator("#graph-depth").press("Tab")
        page.wait_for_function(
            "n=>document.querySelector('#graph-canvas')._flow?.getNodes().length===n",
            arg=count,
        )
        assert f"profondeur {depth}" in page.locator("#graph-notice").inner_text()
    assert page.locator("#graph-depth-plus").is_disabled()
    open_graph_depth(page)
    page.locator("#graph-depth-minus").click()
    assert page.locator("#graph-depth").input_value() == "19"
    if lazy:
        assert any(params.get("depth") == ["20"] for _, params in requests)
    assert not errors


def test_server_budget_truncation_remains_visible_when_missing_nodes_are_not_sent(
    graph_app,
):
    page, _, _, errors, state = graph_app
    state["truncated"] = True
    # Opening the workbook asked for the neighborhood already: ask again.
    page.goto("http://localhost/?project=p")
    page.locator("#tab-graph").click()
    playwright.expect(page.locator("#graph-notice")).to_contain_text(
        "Limite d’affichage atteinte"
    )
    open_captures(page)
    assert page.locator("#graph-notice").is_hidden()
    assert not errors


def test_pending_depth_keeps_the_previous_view_truthfully_labelled(graph_app):
    page, _, _, errors, _ = graph_app
    page.locator("#tab-graph").click()
    page.wait_for_function(
        "document.querySelector('#graph-canvas')._flow?.getNodes().length===2"
    )
    held = []

    def delay_third(route):
        params = parse_qs(urlsplit(route.request.url).query)
        if params["depth"] == ["3"]:
            held.append(route)
        else:
            route.fallback()

    page.route("**/api/projects/p/neighborhood?*", delay_third)
    open_graph_depth(page)
    page.locator("#graph-depth").fill("3")
    page.locator("#graph-depth").press("Tab")
    wait_until(page, lambda: held)
    open_graph_options(page)
    page.locator("#graph-reset").click()
    assert "profondeur 1" in page.locator("#graph-notice").inner_text()
    assert "profondeur 3" in page.locator("#graph-depth-help").inner_text()
    held.pop().fulfill(
        content_type="application/json",
        body=json.dumps(
            {
                "nodes": [
                    {
                        "id": f"Z first!A{i}",
                        "sheet": "Z first",
                        "cell": f"A{i}",
                        "kind": "input",
                        "value": i,
                    }
                    for i in range(1, 5)
                ],
                "edges": [
                    {"source": "Z first!A1", "target": "Z first!A2"},
                    {"source": "Z first!A3", "target": "Z first!A2"},
                    {"source": "Z first!A3", "target": "Z first!A4"},
                ],
            }
        ),
    )
    playwright.expect(page.locator("#graph-notice")).to_contain_text("profondeur 3")
    assert "Chargement" not in page.locator("#graph-depth-help").inner_text()
    assert not errors


def test_depth_failure_stops_loading_and_retains_previous_graph(graph_app):
    page, _, _, errors, _ = graph_app
    page.locator("#tab-graph").click()
    page.wait_for_function(
        "document.querySelector('#graph-canvas')._flow?.getNodes().length===2"
    )

    def reject_third(route):
        params = parse_qs(urlsplit(route.request.url).query)
        if params["depth"] == ["3"]:
            route.fulfill(
                status=503,
                content_type="application/json",
                body=json.dumps({"error": {"message": "Index indisponible"}}),
            )
        else:
            route.fallback()

    page.route("**/api/projects/p/neighborhood?*", reject_third)
    open_graph_depth(page)
    page.locator("#graph-depth").fill("3")
    page.locator("#graph-depth").press("Tab")
    playwright.expect(page.locator("#graph-depth-help")).to_contain_text(
        "Index indisponible"
    )
    assert "Chargement" not in page.locator("#graph-depth-help").inner_text()
    assert "profondeur 1" in page.locator("#graph-notice").inner_text()
    assert page.locator("#message").inner_text() == ""
    open_captures(page)
    assert page.locator("#graph-depth-help").is_hidden()
    page.locator("#tab-graph").click()
    open_graph_depth(page)
    page.locator("#graph-depth").fill("1")
    page.locator("#graph-depth").press("Tab")
    playwright.expect(page.locator("#graph-depth-help")).not_to_contain_text(
        "Index indisponible"
    )
    assert not errors


def test_lazy_range_in_another_node_page_cannot_invent_neighborhood_edges(graph_app):
    page, _, _, errors, _ = graph_app
    input_node = {
        "id": "QRA!H2",
        "sheet": "QRA",
        "cell": "H2",
        "row": 2,
        "column": 8,
        "kind": "input",
        "value": "[qra.xlsm]QRA",
    }
    formula_node = {
        "id": "QRA!H3",
        "sheet": "QRA",
        "cell": "H3",
        "row": 3,
        "column": 8,
        "kind": "cell",
        "formula": '=MID(H2,FIND("]",H2)+1,100)',
    }
    off_page_range = {
        "id": "QRA!A1:XFD1048576",
        "sheet": "QRA",
        "kind": "range",
        "bounds": [1, 1, 1048576, 16384],
        "reference": "A1:XFD1048576",
    }
    foreign_input = {
        "id": "QRA!Z1",
        "sheet": "QRA",
        "cell": "Z1",
        "row": 1,
        "column": 26,
        "kind": "input",
        "value": 99,
    }
    link = {"source": "QRA!H2", "target": "QRA!H3"}
    graph = {
        "lazy": True,
        "nodes": [input_node, formula_node, off_page_range, foreign_input],
        "edges": [{"source": "QRA!Z1", "target": "QRA!H3"}],
        "meta": {"sheets": ["QRA"], "nodeCount": 4},
    }
    neighborhood = {
        "nodes": [input_node, formula_node],
        "edges": [link],
        "pagination": {"limit": 200, "returned": 2, "truncated": False},
    }
    page.route(
        "**/api/projects/p",
        lambda route: route.fulfill(
            json={
                "project": {"id": "p", "name": "QRA range", "revision": 1},
                "graph": graph,
                "tasks": [],
            }
        ),
    )
    held = []

    def load_neighborhood(route):
        if not held and "QRA" in route.request.url:
            held.append(route)
        else:
            route.fulfill(json=neighborhood)

    page.route("**/api/projects/p/neighborhood?*", load_neighborhood)
    open_project(page, "p")
    canvas = page.locator("#graph-canvas")
    wait_until(page, lambda: held)
    assert len(held) == 1
    pending_notice = page.locator("#graph-notice").inner_text()
    held[0].fulfill(json=neighborhood)
    assert "source(s)" not in pending_notice
    assert "usage(s)" not in pending_notice
    assert "Aucune relation indexée" not in pending_notice
    page.wait_for_function(
        "document.querySelector('#graph-canvas')._flow?.getNodes().length===2"
    )

    def assert_exact_neighborhood():
        # Selecting a new center keeps the previous canvas while its request loads.
        playwright.expect(page.locator("#graph-notice")).to_contain_text("2 nœuds")
        assert set(canvas.evaluate("el=>el._flow.getNodes().map(n=>n.id)")) == {
            "QRA!H2",
            "QRA!H3",
        }
        assert canvas.evaluate(
            "el=>el._flow.getEdges().map(e=>({source:e.source,target:e.target}))"
        ) == [link]
        assert (
            canvas.evaluate(
                "el=>el._flow.getEdges().filter(e=>e.className==='membership').length"
            )
            == 0
        )
        assert "2 nœuds" in page.locator("#graph-notice").inner_text()
        assert off_page_range["id"] not in page.locator("#graph").inner_text()
        assert foreign_input["id"] not in page.locator("#graph").inner_text()

    assert_exact_neighborhood()
    assert "1 source(s), 0 usage(s)" in page.locator("#graph-notice").inner_text()
    page.locator("#graph-list summary").click()
    page.locator("#graph [data-graph-node='QRA!H2']").click()
    playwright.expect(page.locator(".graph-reader-heading h3")).to_contain_text("H2")
    assert_exact_neighborhood()
    assert "0 source(s), 1 usage(s)" in page.locator("#graph-notice").inner_text()
    open_graph_depth(page)
    page.locator("#graph-depth").fill("20")
    page.locator("#graph-depth").press("Tab")
    playwright.expect(page.locator("#graph-notice")).to_contain_text("profondeur 20")
    assert_exact_neighborhood()
    assert not errors


def test_pending_overlay_leaves_the_search_and_sheet_picker_readable(graph_app):
    page, _, _, errors, _ = graph_app
    page.locator("#tab-graph").click()
    page.wait_for_function(
        "document.querySelector('#graph-canvas')._flow?.getNodes().length===2"
    )
    # The message the app adds to the canvas while a neighbourhood loads, with
    # the text a large workbook showed for minutes.
    page.locator("#graph-canvas").evaluate("""host => {
      const overlay = document.createElement('p');
      overlay.className = 'graph-pending-overlay';
      overlay.setAttribute('role', 'status');
      overlay.textContent = 'Cover!A4 · Chargement des relations…';
      host.appendChild(overlay);
    }""")
    overlay = page.locator(".graph-pending-overlay")
    playwright.expect(overlay).to_be_visible()
    # A large workbook keeps this message up for a long time. At the top of the
    # canvas it hid the cell search and the sheet picker.
    boxes = page.evaluate("""() => {
      const box = e => { const r = e.getBoundingClientRect();
        return {x: r.x, y: r.y, right: r.right, bottom: r.bottom,
          visible: r.width > 0}; };
      return {overlay: box(document.querySelector('.graph-pending-overlay')),
        canvas: box(document.getElementById('graph-canvas')),
        controls: ['graph-search', 'graph-sheet', 'graph-build']
          .map(id => document.getElementById(id)).filter(Boolean).map(box)
          .filter(b => b.visible)};
    }""")
    overlay_box, canvas = boxes["overlay"], boxes["canvas"]
    assert boxes["controls"]
    for control in boxes["controls"]:
        apart = (
            control["right"] <= overlay_box["x"]
            or control["x"] >= overlay_box["right"]
            or control["bottom"] <= overlay_box["y"]
            or control["y"] >= overlay_box["bottom"]
        )
        assert apart, (control, overlay_box)
    assert canvas["x"] <= overlay_box["x"] and overlay_box["right"] <= canvas["right"]
    assert not errors


def test_sheet_groups_say_what_they_hold_and_how_they_are_ordered(graph_app):
    page, _, _, errors, _ = graph_app

    def card(view, label, count):
        return {
            "id": str(view),
            "viewId": view,
            "kind": "group",
            "level": "sheets",
            "label": label,
            "internalEdges": 10,
            "nodeCount": count,
        }

    page.route(
        "**/api/projects/p/graph-view?*",
        lambda route: route.fulfill(
            json={
                "viewId": 0,
                "scopeNodeCount": 125365,
                "meta": {"nodeCount": 125365, "edgeCount": 275986},
                "breadcrumbs": [
                    {"viewId": 0, "label": "Classeur"},
                    {"viewId": -9, "label": "∅ … CORSIA", "level": "sheets"},
                ],
                "nodes": [
                    card(-2, "∅ … A4.1.5", 35128),
                    card(-3, "A4.1.6 … CORSIA", 34903),
                ],
                "edges": [{"source": "-2", "target": "-3", "weight": 372}],
            }
        ),
    )
    page.locator("#tab-graph").click()
    page.wait_for_function(
        "document.querySelector('#graph-canvas')._flow?.getNodes().length===2"
    )
    page.route(
        "**/api/projects/p/tasks",
        lambda route: route.fulfill(
            json={
                "task": {
                    "id": "overview",
                    "operation": "build_graph",
                    "status": "succeeded",
                    "result": {},
                }
            }
        ),
    )
    page.evaluate("document.getElementById('graph-build').click()")
    page.wait_for_function(
        """() => document.querySelector('#graph-canvas')._flow?.getNodes()
          .some(n => n.data.original.level === 'sheets')"""
    )
    cards = page.locator("#graph-canvas").evaluate(
        "e=>e._flow.getNodes().map(n=>[n.data.kindLabel,n.data.title])"
    )
    assert cards == [
        ["Groupe de feuilles, de A à Z", "Sans feuille … A4.1.5"],
        ["Groupe de feuilles, de A à Z", "A4.1.6 … CORSIA"],
    ]
    notice = page.locator("#graph-notice")
    playwright.expect(notice).to_contain_text(
        "Feuilles regroupées par ordre alphabétique"
    )
    assert "Sans feuille … CORSIA" in page.locator("#graph-breadcrumbs").text_content()
    page.locator("#ui-language").select_option("en")
    playwright.expect(notice).to_contain_text("Sheets are grouped in alphabetical")
    cards = page.locator("#graph-canvas").evaluate(
        "e=>e._flow.getNodes().map(n=>[n.data.kindLabel,n.data.title])"
    )
    assert cards[0] == ["Sheet group, A to Z", "No sheet … A4.1.5"]
    assert not errors


def test_open_options_float_without_stretching_the_toolbar(graph_app):
    page, _, _, errors, _ = graph_app
    page.locator("#tab-graph").click()
    page.wait_for_function(
        "document.querySelector('#graph-canvas')._flow?.getNodes().length===2"
    )
    measure = """() => { const box = e => { const r = e.getBoundingClientRect();
        return {x: r.x, y: r.y, right: r.right, bottom: r.bottom, height: r.height}; };
      const flow = document.getElementById('graph-canvas')._flow;
      const body = document.querySelector('#graph-options[open] > .graph-options-body');
      return {hud: box(document.querySelector('.graph-hud .graph-docked-controls')),
        summary: box(document.querySelector('#graph-options > summary')),
        body: body && box(body), canvas: box(document.getElementById('graph-canvas')),
        zoom: flow.getViewport().zoom}; }"""
    closed = page.evaluate(measure)
    page.locator("#graph-options > summary").click()
    playwright.expect(page.locator("#graph-focus")).to_be_visible()
    opened = page.evaluate(measure)
    if page.viewport_size["width"] > 650:
        # In the toolbar row the open panel made it some 390 px tall, covered the
        # top of the graph and shrank the area "Focus centre" fits into.
        assert abs(opened["hud"]["height"] - closed["hud"]["height"]) <= 1
        assert abs(opened["summary"]["x"] - closed["summary"]["x"]) <= 1
        body, hud = opened["body"], opened["hud"]
        assert hud["x"] <= body["x"] and body["right"] <= hud["right"]
        assert body["y"] >= opened["summary"]["bottom"]
    page.locator("#graph-focus").click()
    # The click closes the panel and frames the centre; a frame may frame it
    # again once the panel is closed. Measure the camera once it is at rest.
    playwright.expect(page.locator("#graph-options")).to_have_js_property("open", False)
    rest_camera(page)
    focused = page.evaluate(measure)
    # The centre stays readable: the fit is not computed under an open panel.
    assert focused["zoom"] >= min(closed["zoom"], 0.5)
    assert not errors


def test_cards_with_the_same_links_keep_the_order_their_links_were_given(graph_app):
    """Cards of one layer that have the same links can be drawn in any order
    without adding a crossing, so the layout library is free to choose. Dagre
    1 kept the order in which the server lists the sources of a cell; with
    Dagre 3 they came out last to first: Errors!B12 read B8 down to B2. The
    order of the links decides, down a column on a wide canvas and along a
    row on a tall one, whatever the order of the nodes and of their ids."""
    page, _, _, errors, _ = graph_app
    page.locator("#tab-graph").click()
    # The page draws its own neighbourhood first: drawn after it, the cases
    # below are not replaced by it.
    page.wait_for_function(
        "()=>document.querySelector('#graph-canvas')._flow?.getNodes().length===2"
    )
    sources = ["Summary!C8", "name:*:RebateRate", "Assumptions!D8", "Summary!C6"]
    case = {
        "center": "Total!C1",
        "nodes": [
            {"id": node, "kind": "input" if node != "Total!C1" else "cell"}
            for node in [*sorted(sources), "Total!C1"]
        ],
        "edges": [{"source": node, "target": "Total!C1"} for node in sources],
    }
    page.locator("#graph-canvas").evaluate(
        """(e,c)=>{
      const g=LinexcelGraph.compressNeighborhood(c.nodes,c.edges,c.center);
      e._flow.render(g.nodes.map(n=>({...n,original:n,title:n.label||n.id,
        tone:n.id===c.center?'focus':''})),g.edges);
    }""",
        case,
    )
    # The layout is computed as the cards are given: they are placed now.
    page.wait_for_function(
        """ids=>ids.every(id=>document.querySelector('#graph-canvas')._flow
          .getNode(id))""",
        arg=sources,
    )
    boxes = page.locator("#graph-canvas").evaluate(
        "e=>e._flow.getNodes().map(n=>({...e._flow.getNodeBounds(n.id),id:n.id}))"
    )
    cards = {box["id"]: box for box in boxes}
    assert set(sources) <= set(cards), sorted(cards)
    in_a_column = len({round(cards[node]["x1"]) for node in sources}) == 1
    axis = "y1" if in_a_column else "x1"
    drawn = sorted(sources, key=lambda node: cards[node][axis])
    assert drawn == sources, {node: round(cards[node][axis]) for node in sources}
    assert not errors


def test_graph_keeps_light_colors_and_keyboard_selection_in_dark_mode(graph_app):
    page, _, _, errors, _ = graph_app
    page.emulate_media(color_scheme="dark")
    page.locator("#tab-graph").click()
    canvas = page.locator("#graph-canvas")
    playwright.expect(canvas.locator(".react-flow__background")).to_have_css(
        "background-color", "rgba(0, 0, 0, 0)"
    )
    playwright.expect(canvas.locator(".react-flow__controls-zoomout")).to_have_css(
        "display", "flex"
    )
    # Small graphs (and phones) omit the minimap; desktop graphs with >= 15 nodes
    # render a light-themed minimap even when the OS prefers dark mode.
    playwright.expect(canvas.locator(".react-flow__minimap")).to_have_count(0)

    # SVG edges are excluded from the keyboard Tab order while keeping light stroke.
    edge = canvas.locator(".react-flow__edge").first
    assert edge.get_attribute("tabindex") is None
    playwright.expect(edge.locator(".react-flow__edge-path")).to_have_css(
        "stroke", "rgb(116, 140, 128)"
    )

    card = canvas.locator('.react-flow__node[data-id="Z first!A2"]')
    selected = card.locator(".flow-card.is-selected")
    card.press("Enter")
    playwright.expect(selected).to_be_visible()
    # Activating a card with the keyboard follows the same path as a click.
    reader = page.locator(".graph-reader-heading h3")
    playwright.expect(reader).to_have_text("Z first · A2")
    # Opening a card draws its neighbourhood again around it, selected. Escape
    # pressed before that drawing would be undone by it.
    playwright.expect(card.locator(".flow-card.focus")).to_be_visible()
    rest_camera(page)
    card.press("Escape")
    playwright.expect(selected).to_have_count(0)
    canvas.locator('.react-flow__node[data-id="Z first!A1"]').press("Space")
    playwright.expect(reader).to_have_text("Z first · A1")

    if page.viewport_size["width"] > 650:
        canvas.evaluate(
            """e => {
              const nodes = Array.from({length: 16}, (_, i) => ({
                id: `S!A${i + 1}`, title: `S · A${i + 1}`, kindLabel: 'Formula',
                tone: i === 0 ? 'focus' : 'source',
              }));
              const edges = nodes.slice(1).map(n => ({source: n.id, target: 'S!A1'}));
              e._flow.render(
                nodes, edges, {language: 'fr', selected: 'S!A1', fit: true}
              );
            }"""
        )
        minimap = canvas.locator(".react-flow__minimap")
        playwright.expect(minimap).to_have_css("background-color", "rgb(255, 255, 255)")
        playwright.expect(minimap).to_have_css("bottom", "0px")
        playwright.expect(minimap).to_have_css("right", "0px")
    assert not errors


@pytest.mark.parametrize("color_scheme", ["light", "dark"])
@pytest.mark.parametrize("language", ["en", "fr"])
def test_fit_view_frames_a_neighbourhood_where_react_flow_12_did(
    graph_app, color_scheme, language
):
    """Positions, framing and light colours stay consistent across themes/locales."""
    page, _, _, errors, _ = graph_app
    page.emulate_media(color_scheme=color_scheme)
    page.locator("#ui-language").select_option(language)
    page.locator("#tab-graph").click()
    page.wait_for_function("()=>document.querySelector('#graph-canvas')._flow")
    page.locator("#graph-canvas").evaluate(
        """(e,language)=>{
          const range=language==='en'?'Range':'Plage';
          const formula=language==='en'?'Formula':'Formule';
          e._flow.render(
          [
            {id:'Sales!J6:J45',title:'Sales!J6:J45',kindLabel:range,tone:'source'},
            {id:'Summary!C6',title:'Summary · C6',kindLabel:formula,tone:'focus'},
            {id:'Summary!C10',title:'Summary · C10',kindLabel:formula,tone:'usage'},
            {id:'Summary!C7',title:'Summary · C7',kindLabel:formula,tone:'usage'},
            {id:'Summary!C9',title:'Summary · C9',kindLabel:formula,tone:'usage'},
          ],
          [
            {source:'Sales!J6:J45',target:'Summary!C6'},
            {source:'Summary!C6',target:'Summary!C10'},
            {source:'Summary!C6',target:'Summary!C7'},
            {source:'Summary!C6',target:'Summary!C9'},
          ],
          {language});
          e._flow.fit();
        }""",
        language,
    )
    wide = page.viewport_size["width"] > 650
    page.wait_for_function(
        "() => document.querySelectorAll('#graph-canvas .react-flow__node')"
        ".length === 5"
    )
    rest_camera(page)
    result = page.locator("#graph-canvas").evaluate(
        """e=>({
          canvas:{width:e.clientWidth,height:e.clientHeight},
          viewport:e._flow.getViewport(),
          nodes:e._flow.getNodes().map(n=>({id:n.id,x:n.position.x,y:n.position.y})),
          bounds:e._flow.getNodes().map(n=>e._flow.getNodeBounds(n.id,true)),
          cards:[...e.querySelectorAll('.flow-card')].map(card=>{
            const style=getComputedStyle(card),bar=/ (-?4)px 0px 0px 0px inset$/;
            return [style.backgroundColor,Number(bar.exec(style.boxShadow)?.[1]||0)]}),
          minimapCount:e.querySelectorAll('.react-flow__minimap').length,
        })"""
    )
    assert result["canvas"]["width"] == (761 if wide else 390)
    assert result["canvas"]["height"] > (500 if wide else 180)
    assert result["viewport"]["zoom"] >= (0.6 if wide else 0.25)
    for box in result["bounds"]:
        assert box["x1"] >= -1 and box["y1"] >= -1, box
        assert box["x2"] <= result["canvas"]["width"] + 1, box
        assert box["y2"] <= result["canvas"]["height"] + 1, box
    if not wide:
        # A phone reads the same flow downwards: source, cell, then its uses.
        at = {node["id"]: node for node in result["nodes"]}
        uses = {at[f"Summary!{cell}"]["y"] for cell in ("C10", "C7", "C9")}
        assert at["Sales!J6:J45"]["y"] < at["Summary!C6"]["y"] < min(uses)
        assert len(uses) == 1
    assert not wide or result["nodes"] == [
        {"id": "Sales!J6:J45", "x": 30, "y": 154},
        {"id": "Summary!C6", "x": 332, "y": 154},
        {"id": "Summary!C10", "x": 634, "y": 30},
        {"id": "Summary!C7", "x": 634, "y": 154},
        {"id": "Summary!C9", "x": 634, "y": 278},
    ]
    # The page is designed for a light theme, whatever the system prefers. A role
    # is told by a bar on one edge; the only filled card is the selected cell.
    assert result["cards"] == [
        ["rgb(255, 255, 255)", 4],
        ["rgb(20, 91, 75)", 0],
        ["rgb(255, 255, 255)", -4],
        ["rgb(255, 255, 255)", -4],
        ["rgb(255, 255, 255)", -4],
    ]
    assert result["minimapCount"] == 0
    assert not errors


def test_a_view_asked_before_react_flow_is_ready_is_framed_when_it_is(graph_app):
    """React Flow calls onInit from setTimeout(..., 1); the graph asks for its
    framing in an animation frame. When that frame came first, the framing found
    no instance and the camera stayed at 0, 0 and zoom 1: on a phone, from the
    Nodes tab, and in CI after a language switch in the library search.
    Delaying those timeouts makes the frame come first every time; without the
    fix the phone case always fails and the desktop case usually does, unless a
    later resize happens to frame the view again."""
    page, _, _, errors, _ = graph_app
    page.add_init_script(
        """(()=>{
          const original=window.setTimeout;
          window.setTimeout=function(callback,delay,...rest){
            return original.call(this,callback,delay===1?60:delay,...rest);
          };
        })()"""
    )
    page.reload()
    open_project(page, "p")
    page.locator("#tab-graph").click()
    page.wait_for_function(
        """()=>{
          const e=document.querySelector('#graph-canvas');
          return e?._flow&&e.querySelectorAll('.react-flow__node').length>0;
        }"""
    )
    rest_camera(page)
    canvas = page.locator("#graph-canvas")
    framed = canvas.evaluate("e=>e._flow.getViewport()")
    # The view is the one an explicit framing gives, not just any other view.
    canvas.evaluate("e=>e._flow.fit()")
    rest_camera(page)
    expected = canvas.evaluate("e=>e._flow.getViewport()")
    assert expected != {"x": 0, "y": 0, "zoom": 1}
    assert framed == pytest.approx(expected)
    assert not errors


def test_graph_controls_keep_their_layout_and_hover_colour(graph_app):
    """The library's stylesheet moved into a cascade layer: the page's rules now win."""
    page, _, _, errors, _ = graph_app
    page.locator("#tab-graph").click()
    canvas = page.locator("#graph-canvas")
    zoom_in = canvas.locator(".react-flow__controls-zoomin")
    playwright.expect(zoom_in).to_have_css("display", "flex")
    playwright.expect(zoom_in).to_have_css("color", "rgb(56, 74, 68)")
    zoom_in.hover()
    playwright.expect(zoom_in).to_have_css("color", "rgb(20, 36, 31)")
    if page.viewport_size["width"] <= 650:
        # In a row on a phone: a divider to the right, none below.
        playwright.expect(zoom_in).to_have_css("border-bottom-width", "0px")
        playwright.expect(zoom_in).to_have_css("border-right-width", "1px")
        playwright.expect(zoom_in).to_have_css(
            "border-right-color", "rgb(223, 229, 226)"
        )
    else:
        playwright.expect(zoom_in).to_have_css("border-bottom-width", "1px")
        playwright.expect(zoom_in).to_have_css("border-right-width", "0px")
    assert not errors


def test_a_click_on_the_empty_canvas_clears_the_selection_despite_a_wobble(graph_app):
    page, _, _, errors, _ = graph_app
    page.locator("#tab-graph").click()
    canvas = page.locator("#graph-canvas")
    card = canvas.locator('.react-flow__node[data-id="Z first!A2"]')
    selected = card.locator(".flow-card.is-selected")
    card.press("Enter")
    playwright.expect(selected).to_be_visible()
    # A point of the canvas where nothing but its background is drawn.
    point = canvas.evaluate(
        """e=>{
          const box=e.getBoundingClientRect();
          for(let y=box.top+8;y<box.bottom-8;y+=12)
            for(let x=box.left+8;x<box.right-8;x+=12)
              if(document.elementFromPoint(x,y)?.classList.contains('react-flow__pane')
                &&document.elementFromPoint(x+1,y+1)?.classList.contains('react-flow__pane'))
                return [x,y];
          return null;
        }"""
    )
    assert point, "no free point on the canvas"
    page.mouse.move(*point)
    page.mouse.down()
    page.mouse.move(point[0] + 1, point[1])
    page.mouse.up()
    playwright.expect(selected).to_have_count(0)
    assert not errors


def test_a_count_is_drawn_clear_of_other_counts_and_of_other_links(graph_app):
    page, _, _, errors, _ = graph_app
    page.locator("#tab-graph").click()
    page.wait_for_function("document.querySelector('#graph-canvas')._flow")
    canvas = page.locator("#graph-canvas")
    canvas.evaluate("""el=>el._flow.render(
        [{id:'a'},{id:'b'},{id:'c'}],
        [{source:'a',target:'b',id:'one',label:'11'},
         {source:'c',target:'b',id:'other',label:'1'}]
    )""")
    labels = canvas.locator(".react-flow__edge-text")
    playwright.expect(labels).to_have_count(2)
    assert labels.evaluate_all("""([a,b])=>{
      a=a.getBoundingClientRect(); b=b.getBoundingClientRect();
      return a.right<=b.left || b.right<=a.left || a.bottom<=b.top || b.bottom<=a.top;
    }""")
    canvas.evaluate("""el=>el._flow.render(
        [{id:'a'},{id:'b'},{id:'c'}],
        [{source:'a',target:'b',id:'weighted',label:'11'},
         {source:'c',target:'b',id:'unlabelled'}]
    )""")
    playwright.expect(labels).to_have_count(1)
    assert canvas.evaluate("""el=>{
      const box = el.querySelector('.react-flow__edge-text').getBoundingClientRect();
      const path = el.querySelector('path[id="unlabelled"]');
      const transform = path.getScreenCTM();
      const length = path.getTotalLength();
      for (let i=0; i<=100; i++){
        const p=path.getPointAtLength(length*i/100).matrixTransform(transform);
        if (p.x>box.left && p.x<box.right && p.y>box.top && p.y<box.bottom)
          return false;
      }
      return true;
    }""")
    assert not errors
