"""Lazy browser navigation keeps the reader and canvas usable during I/O."""

import os
import time
from dataclasses import dataclass, field
from pathlib import Path
from urllib.parse import parse_qs, urlsplit

import pytest
from graph_test_helpers import (
    NO_HIGHLIGHTS,
    open_cell_list,
    open_graph,
    open_project,
    tap_graph_node,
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


@dataclass
class Navigation:
    page: object
    nodes: list[dict]
    requests: list = field(default_factory=list)
    errors: list[str] = field(default_factory=list)
    tasks: dict = field(default_factory=dict)
    evaluations: list[dict] = field(default_factory=list)
    held: list = field(default_factory=list)
    delayed_nodes: set = field(default_factory=set)
    rejected_nodes: set = field(default_factory=set)
    held_evaluations: set = field(default_factory=set)
    saved_evaluation: dict | None = None
    hold_saved_result: bool = False
    reject_saved_result: bool = False
    finish_calculations: bool = False
    patterns: list[dict] = field(default_factory=list)

    def neighborhood(self, node_id):
        return {
            "nodes": self.nodes,
            "formulaPatterns": self.patterns,
            "edges": [
                {"source": "Source!A1", "target": "Calc!B1"},
                {"source": "Source!A1", "target": "Calc!B2"},
                {"source": "Source!A1", "target": "Calc!B3"},
                {"source": "Calc!B1", "target": "Calc!B2"},
                {"source": "Calc!B1", "target": "Calc!B3"},
                {"source": "Calc!B2", "target": "Calc!B3"},
            ],
            "pagination": {"limit": 200, "returned": 4, "truncated": False},
            "coverage": {"center": node_id, "depth": 1},
        }

    def route(self, route):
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
        url = urlsplit(route.request.url)
        path = url.path.removeprefix("/mounted/")
        query = parse_qs(url.query, keep_blank_values=True)
        self.requests.append((route.request.method, path, query))
        if not path:
            route.fulfill(body=APP.read_text("utf-8"), content_type="text/html")
            return
        if path.endswith(("app-graph.js", "app-graph.css")):
            route.fulfill(
                body=(APP.parent / route.request.url.rsplit("/", 1)[-1]).read_text(
                    "utf-8"
                ),
                content_type=(
                    "text/css"
                    if route.request.url.endswith(".css")
                    else "application/javascript"
                ),
            )
            return
        project = {"id": "p", "name": "Lazy navigation", "revision": 1}
        if path == "api/config":
            data = {"limits": {"memoryMb": 2048, "uploadMb": 64}}
        elif path == "api/projects":
            data = {"projects": [project]}
        elif path == "api/projects/p":
            data = {
                "project": project,
                "graph": {
                    "lazy": True,
                    "nodes": self.nodes,
                    "edges": [],
                    "formulaPatterns": self.patterns,
                    "meta": {"sheets": ["Source", "Calc"], "nodeCount": 1000000},
                    "pagination": {"offset": 0, "limit": 200, "total": 1000000},
                },
                "tasks": [
                    {
                        "id": "saved-doc",
                        "operation": "document",
                        "nodeId": "Calc!B1",
                        "status": "succeeded",
                        "resultAvailable": True,
                    },
                    *([self.saved_evaluation] if self.saved_evaluation else []),
                ],
            }
        elif path == "api/projects/p/neighborhood":
            node_id = query["nodeId"][0]
            data = self.neighborhood(node_id)
            if node_id in self.delayed_nodes:
                self.held.append((route, data, "neighborhood", node_id))
                return
            if node_id in self.rejected_nodes:
                route.fulfill(
                    status=503, json={"error": {"message": "Links unavailable"}}
                )
                return
        elif path == "api/projects/p/nodes":
            text = query.get("q", [""])[0].casefold()
            sheet = query.get("sheet", [""])[0]
            matches = [
                n
                for n in self.nodes
                if (not sheet or n["sheet"] == sheet)
                and (not text or text in n["id"].casefold())
            ]
            data = {
                "nodes": matches,
                "pagination": {"offset": 0, "limit": 200, "total": len(matches)},
            }
        elif path == "api/projects/p/tasks":
            body = route.request.post_data_json
            assert body["operation"] == "evaluate", (
                "Navigation must not start global/AI work"
            )
            assert isinstance(body["force"], bool), (
                "Access requests a new targeted calculation"
            )
            self.evaluations.append(body)
            task = {
                "id": f"evaluate-{len(self.evaluations)}",
                "operation": "evaluate",
                "nodeId": body["nodeId"],
                "status": "queued",
                "createdAt": f"2026-10-12T10:00:{len(self.evaluations):02}Z",
                "resultAvailable": False,
            }
            self.tasks[task["id"]] = task
            data = {"task": task}
            if body["nodeId"] in self.held_evaluations:
                self.held.append((route, data, "evaluate", body["nodeId"]))
                return
        elif path == "api/tasks/saved-doc":
            data = {
                "task": {
                    "id": "saved-doc",
                    "operation": "document",
                    "nodeId": "Calc!B1",
                    "status": "succeeded",
                    "resultAvailable": True,
                    "result": {"markdown": "Stored node explanation", "language": "fr"},
                }
            }
            if self.hold_saved_result:
                self.held.append((route, data, "saved_result", "Calc!B1"))
                return
            if self.reject_saved_result:
                route.fulfill(
                    status=503, json={"error": {"message": "Saved result unavailable"}}
                )
                return
        elif path.endswith("/cancel"):
            task = self.tasks[path.split("/")[-2]]
            task["status"] = "cancelled"
            data = {"task": task}
        elif path.startswith("api/tasks/evaluate-"):
            task = self.tasks[path.rsplit("/", 1)[1]]
            if self.finish_calculations:
                task = {
                    **task,
                    "status": "succeeded",
                    "resultAvailable": True,
                    "result": {
                        "status": "completed",
                        "nodeId": task["nodeId"],
                        "value": 12,
                        "steps": [
                            {
                                "nodeId": task["nodeId"],
                                "evaluationStatus": "calculated",
                                "calculatedValue": 12,
                                "formula": "=A1+1",
                            }
                        ],
                    },
                }
                self.tasks[task["id"]] = task
            data = {"task": task}
        elif path.endswith("/highlights"):
            data = NO_HIGHLIGHTS
        else:
            raise AssertionError(path)
        route.fulfill(json=data)

    def release(self, kind, node_id):
        index = next(
            i
            for i, (_, _, k, node) in enumerate(self.held)
            if k == kind and node == node_id
        )
        route, data, _, _ = self.held.pop(index)
        route.fulfill(json=data)

    def reject(self, kind, node_id, message):
        index = next(
            i
            for i, (_, _, k, node) in enumerate(self.held)
            if k == kind and node == node_id
        )
        route, _, _, _ = self.held.pop(index)
        route.fulfill(status=503, json={"error": {"message": message}})

    def tap(self, node_id):
        visible = self.page.locator("#graph-canvas").evaluate(
            """(e,id)=>{const p=e._flow.getNodePoint(id);
            return p.x>=0&&p.y>=0&&p.x<=e.clientWidth&&p.y<=e.clientHeight}""",
            node_id,
        )
        alternative = self.page.locator(f'#graph [data-graph-node="{node_id}"]')
        if not visible and alternative.count():
            # The accessible relationship list selects an offscreen neighbour
            # without changing the camera before a potentially failed request.
            details = self.page.locator("#graph-list")
            if not details.evaluate("e=>e.open"):
                details.locator(":scope > summary").click()
            alternative.first.click()
        else:
            tap_graph_node(self.page, node_id)

    def remember_canvas(self):
        canvas = self.page.locator("#graph-canvas")
        camera = "e=>JSON.stringify(e._flow.getViewport())"
        # The zoom button and the arrow key move the camera on a later frame:
        # read it only once each move has been applied.
        for move in (
            lambda: self.page.locator(".react-flow__controls-zoomin").click(),
            lambda: (canvas.focus(), self.page.keyboard.press("ArrowRight")),
        ):
            before = canvas.evaluate(camera)
            move()
            self.page.wait_for_function(
                "before=>JSON.stringify(document.querySelector('#graph-canvas')"
                "._flow.getViewport())!==before",
                arg=before,
            )
        self.settle_canvas()
        return canvas.evaluate(
            """element => {
                const cy=element._flow; window.navigationCanvas=cy;
                return {zoom:cy.getViewport().zoom,pan:cy.getViewport(),
                    positions:cy.getNodes().map(n=>({id:n.id,position:n.position}))};
            }"""
        )

    def settle_canvas(self):
        """Wait until the camera has not moved for ten frames in a row."""
        self.page.locator("#graph-canvas").evaluate(
            """e=>new Promise(done=>{let last='',still=0;const step=()=>{
              const now=JSON.stringify(e._flow.getViewport());
              still=now===last?still+1:0;last=now;
              still>=10?done():requestAnimationFrame(step)};step()})"""
        )

    def assert_canvas(self, remembered):
        canvas = self.page.locator("#graph-canvas")
        self.settle_canvas()
        assert canvas.evaluate("e=>e._flow===window.navigationCanvas")
        assert (
            canvas.evaluate(
                """e=>({zoom:e._flow.getViewport().zoom,pan:e._flow.getViewport(),
                positions:e._flow.getNodes().map(n=>({id:n.id,position:n.position}))})"""
            )
            == remembered
        )

    def settle(self):
        """Wait until the page has started what it was going to start.

        The page delays an automatic calculation by 180 ms. A fixed pause
        in the test is too short on a slow machine. This waits inside the
        page, behind the timers it has already set, then until the server
        has seen nothing new for a moment.
        """
        self.page.evaluate(
            """()=>new Promise(done=>setTimeout(()=>requestAnimationFrame(
              ()=>requestAnimationFrame(done)),300))"""
        )
        seen, quiet = None, 0
        while quiet < 6:
            now = [(t["nodeId"], t["status"]) for t in self.tasks.values()]
            quiet = quiet + 1 if now == seen else 0
            seen = now
            self.page.wait_for_timeout(50)
        return seen

    def kept_calculations(self):
        """Cells whose calculation the page started and did not cancel.

        The page cancels the automatic calculation of a cell when the user
        moves on, and waits 180 ms before it starts one. A fast run leaves a
        cell before that and nothing starts; on a slow machine the
        calculation starts and is cancelled. Both are right, so a test reads
        what was kept, once the page has been quiet for half a second.
        """
        seen = self.settle()
        return [node for node, status in seen if status != "cancelled"]

    def assert_bounded(self):
        for _, path, query in self.requests:
            assert not path.endswith(("/export", "/graph-view", "/graph"))
            if path.endswith(("/neighborhood", "/nodes")):
                assert int(query["limit"][0]) <= 200
        assert not self.errors


@pytest.fixture(params=[(1440, 900)])
def navigation(browser, request):
    page = browser.new_page(
        viewport={"width": request.param[0], "height": request.param[1]}
    )
    page.set_default_timeout(5000)
    # A persisted preference from the old interface cannot disable access-triggered
    # calculation after migration to the always-lazy policy.
    page.add_init_script("localStorage.setItem('linexcel-manual-recalculation','true')")
    nodes = [
        {
            "id": "Source!A1",
            "sheet": "Source",
            "cell": "A1",
            "kind": "input",
            "value": 10,
            "valueSource": "file",
        },
        *[
            {
                "id": f"Calc!B{i}",
                "sheet": "Calc",
                "cell": f"B{i}",
                "kind": "cell",
                "formula": "='Source'!A1+1" if i == 1 else f"=B{i - 1}+1",
                "cachedValue": 10 + i,
                "valueSource": "file",
            }
            for i in range(1, 4)
        ],
    ]
    app = Navigation(page, nodes)
    page.on("pageerror", lambda error: app.errors.append(str(error)))
    page.route("**/*", app.route)
    page.goto("http://localhost/mounted/")
    open_project(page, "p")
    open_cell_list(page)
    page.locator("#node-list [data-node='Source!A1']").click()
    playwright.expect(page.locator(".graph-reader-heading h3")).to_contain_text("A1")
    open_graph(page)
    page.wait_for_function(
        "document.querySelector('#graph-canvas')._flow?.getNodes().length===4"
    )
    yield app
    for route, data, _, _ in app.held:
        try:
            route.fulfill(json=data)
        except playwright.Error:
            pass
    page.close()


def test_completed_calculation_preserves_open_inspector_pattern(navigation):
    app = navigation
    page = app.page
    app.patterns = [
        {
            "id": "copied",
            "sheet": "Calc",
            "signature": "=RC[-1]+1",
            "memberCount": 2,
            "memberIds": ["Calc!B1", "Calc!B2"],
            "ranges": ["B1:B2"],
        }
    ]
    for node in app.nodes[1:3]:
        node["patternId"] = "copied"
    open_cell_list(page)
    open_project(page, "p")
    open_cell_list(page)
    page.locator('[data-node="Calc!B1"]').click()
    page.wait_for_function(
        "()=>document.querySelector('#graph-recalculate').ariaDisabled === 'true'"
    )
    page.locator(".inspector-evidence > summary").click()
    page.locator(".pattern-card summary").click()
    app.finish_calculations = True
    page.wait_for_function(
        "()=>document.querySelector('#graph-recalculate').ariaDisabled !== 'true'"
    )
    assert page.locator(".inspector-evidence").evaluate("e=>e.open")
    assert page.locator(".pattern-card details").evaluate("e=>e.open")
    page.locator('.pattern-card [data-related="Calc!B2"]').click()
    playwright.expect(page.locator(".graph-reader-heading h3")).to_contain_text("B2")
    assert not page.locator(".inspector-evidence").evaluate("e=>e.open")
    app.assert_bounded()


def test_old_manual_preference_cannot_block_calculation_behind_saved_reply(navigation):
    app = navigation
    app.hold_saved_result = True
    app.page.reload()  # The reader of the landing view reads it first.
    app.page.locator(".graph-reader-heading h3").wait_for()
    app.tap("Calc!B1")
    playwright.expect(app.page.locator(".graph-reader-heading h3")).to_contain_text(
        "B1"
    )
    # The reader commits before the asynchronous saved-result request starts.
    deadline = time.monotonic() + 5
    while (
        not any(k == "saved_result" for _, _, k, _ in app.held)
        and time.monotonic() < deadline
    ):
        app.page.wait_for_timeout(10)
    assert any(k == "saved_result" for _, _, k, _ in app.held)
    app.page.wait_for_function(
        "document.querySelector('#graph-recalculate').ariaDisabled === 'true'"
    )
    app.settle()
    assert [x["nodeId"] for x in app.evaluations] == ["Calc!B1"]
    app.release("saved_result", "Calc!B1")
    app.assert_bounded()


def test_first_graph_visit_does_not_calculate_an_unselected_formula(navigation):
    app = navigation
    open_cell_list(app.page)
    open_project(app.page, "p")
    open_graph(app.page)
    app.settle()
    assert app.evaluations == []
    # Workbook navigation is structural; automatic evaluation requires an
    # explicit formula access through a card, search, grid, list or deep link.
    app.assert_bounded()


def test_saved_reply_error_does_not_block_calculation_or_next_node(navigation):
    app = navigation
    app.reject_saved_result = True
    app.page.reload()  # The reader of the landing view reads it first.
    app.page.locator(".graph-reader-heading h3").wait_for()
    app.tap("Calc!B1")
    playwright.expect(app.page.locator(".graph-reader-heading h3")).to_contain_text(
        "B1"
    )
    app.page.wait_for_function(
        "document.querySelector('#graph-recalculate').ariaDisabled === 'true'"
    )
    app.settle()
    assert app.evaluations[-1]["nodeId"] == "Calc!B1"
    playwright.expect(
        app.page.locator("#graph-preview .node-access-error")
    ).to_contain_text("Saved result unavailable")
    assert app.page.locator("#message").inner_text() == ""
    app.tap("Calc!B2")
    playwright.expect(app.page.locator(".graph-reader-heading h3")).to_contain_text(
        "B2"
    )
    app.page.wait_for_function(
        "document.querySelector('#graph-recalculate').ariaDisabled === 'true'"
    )
    app.settle()
    assert [x["nodeId"] for x in app.evaluations] == ["Calc!B1", "Calc!B2"]
    app.assert_bounded()


def test_poll_recalculation_and_return_to_graph_keep_camera(navigation):
    app = navigation
    app.tap("Calc!B2")
    playwright.expect(app.page.locator(".graph-reader-heading h3")).to_contain_text(
        "B2"
    )
    app.page.wait_for_function(
        "document.querySelector('#graph-recalculate').ariaDisabled === 'true'"
    )
    remembered = app.remember_canvas()
    app.finish_calculations = True
    playwright.expect(app.page.locator("#graph-calculation-steps")).to_contain_text(
        "12", timeout=7000
    )
    app.assert_canvas(remembered)
    app.page.locator("#tab-health").click()
    open_graph(app.page)
    app.assert_canvas(remembered)
    app.assert_bounded()


def test_known_node_opens_while_its_neighbors_wait_and_latest_click_wins(navigation):
    app = navigation
    # The landing view already read the neighbours of B1, its first formula.
    app.delayed_nodes.update({"Calc!B3", "Calc!B2"})
    app.tap("Calc!B3")
    heading = app.page.locator(".graph-reader-heading h3")
    playwright.expect(heading).to_contain_text("B3")
    app.page.wait_for_function(
        "document.querySelector('#graph-recalculate').ariaDisabled === 'true'"
    )
    app.settle()
    assert app.evaluations[-1]["nodeId"] == "Calc!B3"
    assert any(
        node == "Calc!B3" for _, _, kind, node in app.held if kind == "neighborhood"
    )
    app.tap("Calc!B2")
    playwright.expect(heading).to_contain_text("B2")
    app.page.wait_for_function(
        "document.querySelector('#graph-recalculate').ariaDisabled === 'true'"
    )
    app.tap("Calc!B1")
    playwright.expect(heading).to_contain_text("B1")
    app.page.wait_for_function(
        "document.querySelector('#graph-recalculate').ariaDisabled === 'true'"
    )
    app.release("neighborhood", "Calc!B2")
    app.release("neighborhood", "Calc!B3")
    playwright.expect(heading).to_contain_text("B1")
    # B1, the last click, is the only calculation that stays, and it was
    # started once.
    assert app.kept_calculations() == ["Calc!B1"]
    started = [x["nodeId"] for x in app.evaluations]
    assert started[0] == "Calc!B3" and started.count("Calc!B1") == 1, started
    app.assert_bounded()


def test_neighborhood_error_keeps_known_cell_and_navigation_available(navigation):
    app = navigation
    app.rejected_nodes.add("Calc!B2")
    before_size = app.page.locator("#graph-canvas").bounding_box()
    remembered = app.remember_canvas()
    app.tap("Calc!B2")
    heading = app.page.locator(".graph-reader-heading h3")
    playwright.expect(heading).to_contain_text("B2")
    # The local graph notice accounts for the failed fetch, while the known
    # source/cache and calculation remain available in the new cell's reader.
    playwright.expect(app.page.locator("#view-graph")).to_contain_text(
        "Links unavailable"
    )
    assert "12" in app.page.locator("#graph-panel-calculation").inner_text()
    after_size = app.page.locator("#graph-canvas").bounding_box()
    if before_size["height"] != after_size["height"]:
        # Opening the accessible fallback list consumes canvas height. The
        # resize fit keeps cards visible while retaining the canvas and layout.
        assert app.page.locator("#graph-canvas").evaluate(
            "e=>e._flow===window.navigationCanvas"
        )
        assert (
            app.page.locator("#graph-canvas").evaluate(
                "e=>e._flow.getNodes().map(n=>({id:n.id,position:n.position}))"
            )
            == remembered["positions"]
        )
    else:
        app.assert_canvas(remembered)
    app.tap("Calc!B3")
    playwright.expect(heading).to_contain_text("B3")
    app.page.wait_for_function(
        "document.querySelector('#graph-recalculate').ariaDisabled === 'true'"
    )
    app.settle()
    assert app.evaluations[-1]["nodeId"] == "Calc!B3"
    app.assert_bounded()


def test_history_restores_previous_camera_and_recalculates_access(navigation):
    app = navigation
    with app.page.expect_request(
        lambda r: r.method == "POST" and r.url.endswith("/tasks")
    ):
        app.tap("Calc!B2")
    heading = app.page.locator(".graph-reader-heading h3")
    playwright.expect(heading).to_contain_text("B2")
    app.page.wait_for_function(
        "document.querySelector('#graph-recalculate').ariaDisabled === 'true'"
    )
    remembered = app.remember_canvas()
    app.tap("Calc!B3")
    playwright.expect(heading).to_contain_text("B3")
    app.page.wait_for_function(
        "document.querySelector('#graph-recalculate').ariaDisabled === 'true'"
    )
    app.page.locator(".react-flow__controls-zoomout").click()
    app.page.locator("#graph-back").click()
    playwright.expect(heading).to_contain_text("B2")
    app.assert_canvas(remembered)
    app.page.wait_for_function(
        "document.querySelector('#graph-recalculate').ariaDisabled === 'true'"
    )
    # Coming back calculates B2 again, and only that calculation stays.
    assert app.kept_calculations() == ["Calc!B2"]
    assert [x["nodeId"] for x in app.evaluations].count("Calc!B2") == 2
    app.assert_bounded()


def test_cached_access_and_failed_manual_refresh_keep_navigation_available(
    navigation,
):
    app = navigation
    source = "='Source'!A1+1"
    app.nodes[1].update(sourceFormula=source)
    app.saved_evaluation = {
        "id": "old-completed-calculation",
        "operation": "evaluate",
        "nodeId": "Calc!B1",
        "status": "succeeded",
        "resultAvailable": True,
        "createdAt": "2026-10-10T10:00:00Z",
        "finishedAt": "2026-10-10T10:00:01Z",
        "result": {
            "status": "completed",
            "value": 999,
            "comparison": "different",
            "steps": [
                {
                    "nodeId": "Calc!B1",
                    "formula": source,
                    "evaluationStatus": "calculated",
                    "calculatedValue": 999,
                }
            ],
        },
    }
    # Reopen through the UI so the saved completed task is a genuine project
    # payload, not an injected browser variable or a synthetic render call.
    open_cell_list(app.page)
    open_project(app.page, "p")
    open_cell_list(app.page)
    app.page.locator("#node-list [data-node='Source!A1']").click()
    open_graph(app.page)
    app.page.wait_for_function(
        "document.querySelector('#graph-canvas')._flow?.getNodes().length===4"
    )
    app.held_evaluations.add("Calc!B1")
    app.rejected_nodes.add("Calc!B1")
    app.tap("Calc!B1")
    reader = app.page.locator("#graph-panel-calculation")
    result_card = reader.locator(".inspector-values span").nth(1)
    result = result_card
    playwright.expect(
        app.page.locator("#graph-preview .graph-reader-heading .formula")
    ).to_contain_text(source)
    playwright.expect(reader.locator(".inspector-values span").first).to_contain_text(
        "11"
    )
    playwright.expect(result).to_contain_text("999")
    app.settle()
    assert app.evaluations == []
    playwright.expect(app.page.locator("#graph-calculation-steps")).to_contain_text(
        "999"
    )
    playwright.expect(reader.locator(".node-access-error")).to_contain_text(
        "Links unavailable"
    )
    app.page.locator("#graph-recalculate").click()
    playwright.expect(result).to_contain_text("Envoi du recalcul…")
    assert app.evaluations[0]["force"] is True
    app.reject("evaluate", "Calc!B1", "Compute submission unavailable")
    playwright.expect(result).to_contain_text("Recalcul non abouti")
    playwright.expect(reader).to_contain_text("Compute submission unavailable")
    assert app.page.locator("#message").inner_text() == ""
    app.tap("Calc!B2")
    playwright.expect(app.page.locator(".graph-reader-heading h3")).to_contain_text(
        "B2"
    )
    app.page.wait_for_function(
        "document.querySelector('#graph-recalculate').ariaDisabled === 'true'"
    )
    app.settle()
    assert [x["nodeId"] for x in app.evaluations] == ["Calc!B1", "Calc!B2"]
    app.assert_bounded()


@pytest.mark.parametrize("tab", ["nodes", "graph"])
def test_deep_link_access_automatically_calculates_without_forcing(navigation, tab):
    app = navigation
    with app.page.expect_response(
        lambda r: (
            r.request.method == "POST"
            and r.url.endswith("/tasks")
            and r.request.post_data_json.get("operation") == "evaluate"
        )
    ):
        app.page.goto(f"http://localhost/mounted/?project=p&node=Calc!B2&tab={tab}")
    assert [r["nodeId"] for r in app.evaluations] == ["Calc!B2"]
    assert app.evaluations[0]["force"] is False
    shown = {"nodes": "#graph-list-mode", "graph": "#graph-neighborhood"}[tab]
    assert app.page.locator(shown).get_attribute("aria-pressed") == "true"
    playwright.expect(app.page.locator(".graph-reader-heading h3")).to_contain_text(
        "B2"
    )
    assert not app.errors
