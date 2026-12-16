"""Browser contracts for bounded uploads and server-backed workbook exploration."""

import json
import os
import time
from pathlib import Path
from urllib.parse import parse_qs, urlsplit

import pytest
from graph_test_helpers import (
    NO_HIGHLIGHTS,
    open_captures,
    open_cell_list,
    open_graph,
    open_graph_depth,
    open_graph_options,
    open_project,
    open_workbook_ai,
    open_workbooks,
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


def serve_asset(route):
    path = urlsplit(route.request.url).path
    if path == "/mounted/":
        route.fulfill(body=APP.read_text(encoding="utf-8"), content_type="text/html")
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
    else:
        return False
    return True


@pytest.mark.parametrize("viewport", [(1440, 900), (390, 844)])
def test_upload_chunks_resume_after_lost_acknowledgement(browser, viewport):
    page = browser.new_page(viewport={"width": viewport[0], "height": viewport[1]})
    page.add_init_script(
        "FileReader.prototype.readAsDataURL = () => {throw Error('whole file read')}"
    )
    workbook, reference = b"0123456789abcdefghij", b"ref"
    state = {"id": "upload-1", "chunkBytes": 8, "files": []}
    chunks, manifests = [], []
    completed = False
    project = {"id": "large", "name": "Large workbook"}

    def handle(route):
        nonlocal completed
        if serve_asset(route):
            return
        path = urlsplit(route.request.url).path.removeprefix("/mounted/api/")
        if path == "config":
            body = {"uploads": {"chunkBytes": 8}, "limits": {"uploadMb": 256}}
        elif path == "projects":
            body = {"projects": [project] if completed else []}
        elif path == "uploads":
            manifest = route.request.post_data_json
            manifests.append(manifest)
            state["files"] = [
                {**item, "received": 0}
                for item in [manifest["workbook"], *manifest["references"]]
            ]
            body = {"upload": state}
        elif "/files/" in path:
            index = int(path.rsplit("/", 1)[-1])
            offset = int(route.request.headers["x-upload-offset"])
            data = route.request.post_data_buffer
            assert data == [workbook, reference][index][offset : offset + 8]
            assert len(data) <= 8
            assert offset == state["files"][index]["received"]
            chunks.append((index, offset, len(data)))
            state["files"][index]["received"] += len(data)
            if index == 0 and offset == 8:
                route.abort("connectionreset")
                return
            body = {"upload": state}
        elif path == "uploads/upload-1":
            assert not completed  # Completed sessions are no longer upload resources.
            body = {"upload": state}
        elif path == "uploads/upload-1/complete":
            assert [f["received"] for f in state["files"]] == [20, 3]
            if not completed:
                completed = True
                route.abort("connectionreset")  # The server committed the project.
                return
            completed = True
            body = {"project": project}
        elif path == "projects/large":
            body = {"project": project, "graph": None, "tasks": []}
        elif path.endswith("/highlights"):
            body = NO_HIGHLIGHTS
        elif path.endswith("/data"):
            body = {"available": False}
        else:
            raise AssertionError(path)
        route.fulfill(body=json.dumps(body), content_type="application/json")

    page.route("**/*", handle)
    try:
        page.goto("http://localhost/mounted/")
        open_workbooks(page, importing=True)
        page.locator("#workbook").set_input_files(
            {
                "name": "large.xlsx",
                "mimeType": "application/octet-stream",
                "buffer": workbook,
            }
        )
        page.locator("#references").set_input_files(
            {
                "name": "ref.xlsx",
                "mimeType": "application/octet-stream",
                "buffer": reference,
            }
        )
        page.locator("#import-button").click()
        page.get_by_text(
            "Envoi interrompu. Réessayez pour reprendre", exact=False
        ).wait_for()
        with page.expect_request("**/uploads/upload-1/complete"):
            page.locator("#import-button").click()
        page.wait_for_function("!document.querySelector('#import-button').disabled")
        page.locator("#import-button").click()
        page.locator("#project-title").get_by_text("Large workbook").wait_for()
        assert len(manifests) == 1
        assert manifests[0]["workbook"] == {"name": "large.xlsx", "size": 20}
        assert chunks == [(0, 0, 8), (0, 8, 8), (0, 16, 4), (1, 0, 3)]
        assert page.evaluate("document.documentElement.scrollWidth <= innerWidth")
    finally:
        page.close()


@pytest.mark.parametrize("viewport", [(1440, 900), (390, 844)])
def test_lazy_pages_search_neighborhood_and_scoped_notices(browser, viewport):
    page = browser.new_page(viewport={"width": viewport[0], "height": viewport[1]})
    errors, requests = [], []
    page.on("pageerror", lambda error: errors.append(str(error)))
    project = {"id": "large", "name": "Large workbook"}
    all_nodes = [
        {
            "id": f"Data!A{i}",
            "sheet": "Data",
            "cell": f"A{i}",
            "kind": "input",
            "value": i,
        }
        for i in range(1, 402)
    ]
    all_nodes[399].update(
        patternId="copied",
        patternMemberCount=250,
        context={
            "nearbyLabels": [
                {"cell": "B400", "text": "0123456789abcdef" * 12, "position": "left"}
            ]
        },
    )

    def graph_response(items, offset=0, limit=200, total=None):
        return {
            "lazy": True,
            "nodes": items,
            "edges": [],
            "formulaPatterns": [
                {
                    "id": "copied",
                    "sheet": "Data",
                    "memberCount": 250,
                    "membersTruncated": True,
                    "ranges": ["A400:A419"],
                    "memberIds": ["Data!A400"],
                }
            ],
            "pagination": {"offset": offset, "limit": limit, "total": total or 401},
            "meta": {
                "sheets": ["Data", "Empty"],
                "nodeCount": 401,
                "edgeCount": 0,
                "sheetNodeCounts": {"Data": 401, "Empty": 0},
            },
        }

    def handle(route):
        if serve_asset(route):
            return
        url = urlsplit(route.request.url)
        path = url.path.removeprefix("/mounted/api/")
        query = parse_qs(url.query)
        requests.append((path, query))
        if path == "config":
            body = {}
        elif path == "projects":
            body = {"projects": [project]}
        elif path == "projects/large":
            body = {
                "project": project,
                "graph": graph_response(all_nodes[:200]),
                "tasks": [],
            }
        elif path == "projects/large/nodes":
            offset, limit = (
                int(query.get("offset", [0])[0]),
                int(query.get("limit", [200])[0]),
            )
            q = query.get("q", [""])[0].lower()
            filtered = [n for n in all_nodes if q in n["id"].lower()]
            body = graph_response(
                filtered[offset : offset + limit], offset, limit, len(filtered)
            )
        elif path == "projects/large/tasks":
            route.fulfill(
                status=409,
                json={"error": {"message": "Overview unavailable in fixture"}},
            )
            return
        elif path == "projects/large/neighborhood":
            node_id = query["nodeId"][0]
            body = graph_response([n for n in all_nodes if n["id"] == node_id], total=1)
        elif path.endswith("/highlights"):
            body = NO_HIGHLIGHTS
        elif path.endswith("/data"):
            body = {"available": False}
        else:
            raise AssertionError(path)
        route.fulfill(body=json.dumps(body), content_type="application/json")

    page.route("**/*", handle)
    try:
        page.goto("http://localhost/mounted/")
        open_project(page, "large")
        open_cell_list(page)
        page.locator("[data-node='Data!A1']").wait_for()
        assert page.locator("[data-node]").count() == 200
        assert "401 nœuds" in page.locator("#stats").inner_text()
        page.locator("#node-next").click()
        page.locator("[data-node='Data!A201']").wait_for()
        assert page.locator("[data-node='Data!A1']").count() == 0
        page.locator("#node-next").click()
        page.locator("[data-node='Data!A401']").wait_for()
        assert page.locator("[data-node]").count() == 1
        assert page.locator("#node-next").is_disabled()
        page.locator("#search").fill("A400")
        page.locator("[data-node='Data!A400']").click()
        page.locator(".graph-reader-heading h3").get_by_text("Data · A400").wait_for()
        page.locator(".inspector-evidence > summary").click()
        assert "Plages de l’échantillon :" in page.locator(".pattern-card").inner_text()
        page.get_by_text("Repères dans la feuille", exact=True).click()
        context_label = page.locator(
            "#graph-preview details[open] li span[data-no-i18n]"
        )
        assert context_label.is_visible()
        assert context_label.inner_text() == "0123456789abcdef" * 12
        assert page.evaluate("document.documentElement.scrollWidth <= innerWidth")
        label_box = context_label.bounding_box()
        detail_box = page.locator("#graph-preview").bounding_box()
        assert label_box["x"] >= detail_box["x"]
        assert label_box["x"] + label_box["width"] <= (
            detail_box["x"] + detail_box["width"]
        )
        open_graph(page)
        assert "Data!A400" in page.locator("#graph-notice").inner_text()
        open_graph_options(page)
        assert page.locator("#graph-lazy-notice").is_visible()
        page.locator("#graph-search").fill("A401")
        page.locator("#graph-results [data-related='Data!A401']").click()
        page.locator("#graph-preview h3").get_by_text("Data · A401").wait_for()
        open_graph_depth(page)
        page.locator("#graph-depth").fill("2")
        page.locator("#graph-depth").press("Tab")
        page.wait_for_function(
            "document.querySelector('#graph-notice').textContent"
            ".includes('profondeur 2')"
        )
        for name in ["data", "health"]:
            page.locator(f"[data-tab='{name}']").click()
            assert not page.locator("#graph-lazy-notice").is_visible()
            assert (
                page.locator("#workspace-content > [role=tabpanel]:visible").count()
                == 1
            )
            assert page.evaluate("document.documentElement.scrollWidth <= innerWidth")
        assert sum(path == "projects/large" for path, _ in requests) == 1
        assert all(int(q.get("limit", [200])[0]) <= 200 for _, q in requests)
        assert not errors
    finally:
        page.close()


def test_local_path_import_does_not_read_or_upload_file(browser):
    page = browser.new_page(viewport={"width": 390, "height": 844})
    imports = []
    project = {"id": "local", "name": "Server workbook"}

    def handle(route):
        if serve_asset(route):
            return
        path = urlsplit(route.request.url).path.removeprefix("/mounted/api/")
        if path == "config":
            body = {"uploads": {"localImport": True}}
        elif path == "projects":
            body = {"projects": [project] if imports else []}
        elif path == "projects/local" and route.request.method == "POST":
            imports.append(route.request.post_data_json)
            body = {"project": project}
        elif path == "projects/local":
            body = {"project": project, "graph": None, "tasks": []}
        elif path.endswith("/highlights"):
            body = NO_HIGHLIGHTS
        elif path.endswith("/data"):
            body = {"available": False}
        else:
            raise AssertionError(path)
        route.fulfill(body=json.dumps(body), content_type="application/json")

    page.route("**/*", handle)
    try:
        page.goto("http://localhost/mounted/")
        open_workbooks(page, importing=True)
        page.locator("#import-source").select_option("local")
        page.locator("#local-path").fill(r"C:\corpus\large.xlsx")
        page.locator("#local-references").fill(
            "C:\\corpus\\ref.xlsx\nC:\\corpus\\other.xlsx"
        )
        page.locator("#import-button").click()
        page.locator("#project-title").get_by_text("Server workbook").wait_for()
        assert imports[0]["path"] == r"C:\corpus\large.xlsx"
        assert imports[0]["references"] == [
            r"C:\corpus\ref.xlsx",
            r"C:\corpus\other.xlsx",
        ]
        assert page.evaluate("document.documentElement.scrollWidth <= innerWidth")
    finally:
        page.close()


@pytest.mark.parametrize("viewport", [(1440, 900), (390, 844)])
@pytest.mark.parametrize("sampled", [False, True])
def test_results_and_capture_images_load_on_demand(browser, viewport, sampled):
    page = browser.new_page(viewport={"width": viewport[0], "height": viewport[1]})
    requests, errors = [], []
    page.on("pageerror", lambda error: errors.append(str(error)))
    project = {"id": "p", "name": "Partial workbook"}
    node = {"id": "Data!A1", "sheet": "Data", "kind": "input", "value": 42}
    tasks = [
        {"id": "calc", "operation": "evaluate", "nodeId": "Data!A1"},
        {"id": "capture", "operation": "capture"},
        {"id": "overview", "operation": "document", "options": {"language": "fr"}},
    ]
    for task in tasks:
        task.update(status="succeeded", resultAvailable=True, result=None)
    results = {
        "calc": {
            "status": "completed",
            "value": 42,
            "steps": [{"nodeId": "Data!A1", "evaluationStatus": "input"}],
            "stepsPagination": {
                "offset": 0,
                "limit": 200,
                "total": 10000,
                "hasMore": True,
            },
        },
        "overview": {"markdown": "Aperçu enregistré.", "language": "fr"},
        "capture": {
            "screenshots": [
                {
                    "sheet": "Data",
                    "url": "api/projects/p/captures/capture/0",
                    "thumbnailUrl": "api/projects/p/captures/capture/0?thumbnail=1",
                }
            ],
        },
    }
    if sampled:
        results["calc"].update(stepTotal=10000, omittedSteps=9999)
        results["calc"]["steps"][0]["dependenciesOmitted"] = 9999

    def handle(route):
        if serve_asset(route):
            return
        url = urlsplit(route.request.url)
        path = url.path.removeprefix("/mounted/api/")
        requests.append(path + ("?" + url.query if url.query else ""))
        if path == "config":
            body = {}
        elif path == "projects":
            body = {"projects": [project]}
        elif path == "projects/p":
            body = {
                "project": project,
                "tasks": tasks,
                "graph": {"nodes": [node], "edges": [], "meta": {"status": "partial"}},
            }
        elif path.startswith("tasks/"):
            task_id = path.split("/")[1]
            body = {
                "task": {
                    **next(t for t in tasks if t["id"] == task_id),
                    "result": results[task_id],
                }
            }
        elif path.startswith("projects/p/captures/"):
            route.fulfill(
                body="<svg xmlns='http://www.w3.org/2000/svg' width='10' height='10'/>",
                content_type="image/svg+xml",
            )
            return
        elif path.endswith("/highlights"):
            body = NO_HIGHLIGHTS
        elif path.endswith("/data"):
            body = {"available": False}
        else:
            raise AssertionError(path)
        route.fulfill(body=json.dumps(body), content_type="application/json")

    page.route("**/*", handle)
    try:
        page.goto("http://localhost/mounted/")
        open_project(page, "p")
        open_cell_list(page)
        page.locator("[data-node='Data!A1']").wait_for()
        # No more than the cell of the reader: neither images nor AI text.
        assert not {"tasks/capture", "tasks/overview"} & set(requests)
        assert page.locator("#index-status").is_hidden()
        page.locator("#tab-health").click()
        assert page.locator("#index-status").is_visible()
        open_cell_list(page)
        page.locator("[data-node='Data!A1']").click()
        page.locator("#graph-calculation-steps .calculation-evidence > summary").click()
        page.locator("#graph-calculation-steps").get_by_text(
            "Dépendances affichées sous forme d’échantillon"
            if sampled
            else "Aperçu des dépendances limité",
            exact=False,
        ).wait_for()
        assert "10000" in page.locator("#graph-calculation-steps").inner_text()
        if sampled:
            assert "9999" in page.locator("#graph-calculation-steps").inner_text()
            assert (
                "toutes les étapes"
                not in page.locator("#graph-calculation-steps").inner_text()
            )
        assert "tasks/capture" not in requests
        open_captures(page)
        page.locator("#capture-selected img").wait_for()
        assert (
            page.locator("#capture-selected img")
            .get_attribute("src")
            .endswith("/capture/0")
        )
        assert (
            page.locator("#capture-thumb-0")
            .get_attribute("src")
            .endswith("?thumbnail=1")
        )
        assert requests.count("tasks/capture") == 1
        assert "tasks/overview" not in requests
        open_workbook_ai(page)
        page.locator("#workbook-ai").get_by_text("Aperçu enregistré.").wait_for()
        assert requests.count("tasks/overview") == 1
        open_captures(page)
        assert requests.count("tasks/capture") == 1
        assert page.evaluate("document.documentElement.scrollWidth <= innerWidth")
        assert not errors
    finally:
        page.close()


def test_pending_result_cannot_evaluate_same_address_in_another_project(browser):
    page = browser.new_page()
    delayed, operations = [], []
    projects = [{"id": name, "name": name} for name in ("first", "second")]
    node = {"id": "Data!A1", "sheet": "Data", "formula": "=1+1", "kind": "cell"}
    saved = {
        "id": "saved",
        "nodeId": node["id"],
        "operation": "evaluate",
        "status": "succeeded",
        "resultAvailable": True,
        "result": None,
    }

    def handle(route):
        if serve_asset(route):
            return
        path = urlsplit(route.request.url).path.removeprefix("/mounted/api/")
        if path == "config":
            body = {}
        elif path == "projects":
            body = {"projects": projects}
        elif path in ("projects/first", "projects/second"):
            project = next(p for p in projects if path.endswith(p["id"]))
            body = {
                "project": project,
                "graph": {"nodes": [node], "edges": []},
                "tasks": [saved] if project["id"] == "first" else [],
            }
        elif path == "tasks/saved":
            delayed.append(route)
            return
        elif path.endswith("/tasks"):
            payload = route.request.post_data_json
            assert payload["operation"] == "evaluate"
            assert payload["force"] is False
            operations.append((path, payload))
            body = {
                "task": {
                    "id": path.split("/")[1] + "-new",
                    "nodeId": node["id"],
                    "operation": "evaluate",
                    "status": "succeeded",
                    "result": {
                        "status": "completed",
                        "value": 2 if "second" in path else 700,
                    },
                }
            }
        elif path.endswith("/highlights"):
            body = NO_HIGHLIGHTS
        elif path.endswith("/data"):
            body = {"available": False}
        else:
            raise AssertionError(path)
        route.fulfill(body=json.dumps(body), content_type="application/json")

    page.route("**/*", handle)
    try:
        page.goto("http://localhost/mounted/")
        with page.expect_request("**/tasks/saved"):
            open_project(page, "first")
        open_cell_list(page)
        page.locator("[data-node='Data!A1']").click()
        # The debounced calculation starts while the saved GET is still pending.
        page.wait_for_timeout(250)
        assert operations == []
        open_project(page, "second")
        open_cell_list(page)
        page.locator("#project-title").get_by_text("second", exact=True).wait_for()
        with page.expect_response("**/projects/second/tasks"):
            page.locator("[data-node='Data!A1']").click()
        with page.expect_response("**/tasks/saved"):
            delayed[0].fulfill(
                body=json.dumps(
                    {"task": {**saved, "result": {"status": "completed", "value": 999}}}
                ),
                content_type="application/json",
            )
        page.evaluate(
            "()=>new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))"
        )
        assert [path for path, _ in operations] == [
            "projects/second/tasks",
        ]
        assert (
            "Résultat Linexcel · 2"
            in page.locator("#graph-preview .inspector-values").inner_text()
        )
    finally:
        page.close()


@pytest.mark.parametrize("viewport", [(1440, 900), (390, 844)])
def test_server_hierarchy_and_automatic_calculation_keep_navigation_coherent(
    browser, viewport, tmp_path
):
    from openpyxl import Workbook

    from linexcel.graph_store import build_graph, generation, read_view
    from linexcel.lazy_store import build_index, graph_neighborhood, graph_page

    book = Workbook()
    book.active.title = "Data"
    for i in range(1, 205):
        book.active.cell(i, 1, i)
    sheet = book.create_sheet("Result")
    sheet["B1"] = "=Data!A1+Data!A204"
    sheet["B2"] = "=B1*2"
    source, index, artifact = [
        tmp_path / name for name in ("book.xlsx", "index.sqlite", "hierarchy.sqlite")
    ]
    book.save(source)
    build_index(source, index)
    build_graph(index, artifact)
    page = browser.new_page(viewport={"width": viewport[0], "height": viewport[1]})
    page.add_init_script("localStorage.setItem('linexcel-manual-recalculation','true')")
    errors, operations, requests = [], [], []
    page.on("pageerror", lambda error: errors.append(str(error)))
    project = {"id": "p", "name": "Structure without calculation"}
    tasks = []
    fail_view, delay_build = False, False

    def handle(route):
        if serve_asset(route):
            return
        url = urlsplit(route.request.url)
        path, query = url.path.removeprefix("/mounted/api/"), parse_qs(url.query)
        requests.append(path)
        if path == "config":
            body = {}
        elif path == "projects":
            body = {"projects": [project]}
        elif path == "projects/p":
            body = {"project": project, "tasks": tasks, "graph": graph_page(index)}
        elif path == "projects/p/nodes":
            body = graph_page(index, query=query.get("q", [None])[0])
        elif path == "projects/p/graph-view":
            if fail_view:
                route.fulfill(status=409, json={"message": "Structure modifiée"})
                return
            body = read_view(
                artifact,
                generation(index),
                view=int(query.get("view", ["0"])[0]),
                node_id=query.get("nodeId", [None])[0],
            )
        elif path == "projects/p/neighborhood":
            body = graph_neighborhood(index, query["nodeId"][0])
        elif path == "projects/p/tasks":
            request = route.request.post_data_json
            operations.append(request)
            task = {
                "id": str(len(operations)),
                "operation": request["operation"],
                "nodeId": request.get("nodeId"),
                "status": "running"
                if delay_build and request["operation"] == "build_graph"
                else "succeeded",
                "result": {
                    "status": "completed",
                    "value": 410 if request.get("nodeId") == "Result!B2" else 205,
                },
            }
            tasks.append(task)
            body = {"task": task}
        elif path.startswith("tasks/"):
            task = next(t for t in tasks if t["id"] == path.split("/")[1])
            if path.endswith("/cancel"):
                task["status"] = "cancelled"
            body = {"task": task}
        elif path.endswith("/highlights"):
            body = NO_HIGHLIGHTS
        elif path.endswith("/data"):
            body = {"available": False}
        else:
            raise AssertionError(path)
        route.fulfill(json=body)

    page.route("**/*", handle)
    try:
        page.goto("http://localhost/mounted/")
        open_project(page, "p")
        open_cell_list(page)
        page.locator("#search").fill("no-such-cell")
        page.wait_for_function(
            "document.querySelectorAll('#node-list [data-node]').length===0"
        )
        page.locator("#graph-build").click()
        page.wait_for_function(
            "document.querySelector('#graph-canvas')._flow?.getNodes().length===2"
        )
        assert page.locator(".react-flow__minimap").count() == 0
        assert len(operations) == 1 and operations[0]["operation"] == "build_graph"
        assert not any(op["operation"] == "evaluate" for op in operations)
        assert operations[0]["budget"]["seconds"] == 3600
        assert not any("/structure" in r for r in requests)
        page.evaluate("""()=>{const f=document.querySelector('#graph-canvas')._flow;
          f.getNodes().filter(n=>n.data.title.startsWith('Result')).forEach(n=>f.select(n.id));}""")
        page.wait_for_function(
            "document.querySelector('#graph-breadcrumbs [aria-current]')"
            ".textContent==='Result'"
        )
        assert page.locator(".react-flow__node-formulaGroup").count() >= 1
        page.locator("#graph-search").fill("Result!B1")
        page.locator('#graph-results [data-related="Result!B1"]').click()
        playwright.expect(page.locator(".graph-reader-heading h3")).to_contain_text(
            "B1"
        )
        playwright.expect(
            page.locator("#graph-preview .inspector-values")
        ).to_contain_text("205")
        assert operations[-1]["operation"] == "evaluate"
        assert operations[-1]["force"] is False
        # The view set below is the one the recalculation must keep: set it
        # once the reader's growth has framed the cards again, not before.
        rest_camera(page)
        page.evaluate("""()=>{window.savedGraph=document.querySelector('#graph-canvas')._flow;
          window.savedGraph.setViewport({zoom:.8,x:123,y:234});}""")
        count = len(operations)
        page.locator("#graph-recalculate").click()
        wait_until(page, lambda: len(operations) == count + 1)
        assert operations[-1]["force"] is True
        assert operations[-1]["budget"]["seconds"] == 120
        assert page.evaluate(
            "document.querySelector('#graph-canvas')._flow===window.savedGraph"
        )
        assert page.evaluate("window.savedGraph.getViewport()") == {
            "x": 123,
            "y": 234,
            "zoom": 0.8,
        }
        page.locator("#graph-search").fill("Result!B2")
        page.locator('#graph-results [data-related="Result!B2"]').click()
        playwright.expect(
            page.locator("#graph-preview .inspector-values")
        ).to_contain_text("410")
        assert (
            operations[-1]["nodeId"] == "Result!B2" and operations[-1]["force"] is False
        )
        count = len(operations)
        page.locator("#graph-search").fill("Result!B1")
        page.locator('#graph-results [data-related="Result!B1"]').click()
        playwright.expect(
            page.locator("#graph-preview .inspector-values")
        ).to_contain_text("205")
        page.wait_for_timeout(250)
        assert len(operations) == count
        for name in ["data", "health"]:
            page.locator(f"#tab-{name}").click()
            assert page.locator("#graph-build-status").is_hidden()
            assert page.evaluate("document.documentElement.scrollWidth <= innerWidth")
        open_graph(page)
        # Searching a cell from the overview already landed in its neighborhood.
        assert page.locator("#graph-neighborhood[aria-pressed=true]").is_visible()
        fail_view = True
        page.locator("#graph-build").click()
        playwright.expect(page.locator("#graph-build-status")).to_contain_text(
            "Structure modifiée"
        )
        playwright.expect(page.locator("#graph-build")).to_be_enabled()
        fail_view, delay_build = False, True
        page.locator("#graph-build").click()
        page.locator("#graph-build-cancel").click()
        playwright.expect(page.locator("#graph-build")).to_be_enabled()
        assert tasks[-1]["status"] == "cancelled"
        assert not errors
    finally:
        page.close()


@pytest.mark.parametrize("viewport", [(1440, 900), (390, 844)])
def test_reload_resume_verifies_content_before_sending_remaining_chunks(
    browser, viewport
):
    page = browser.new_page(viewport={"width": viewport[0], "height": viewport[1]})
    content = b"0123456789abcdef"
    upload = {
        "id": "resume",
        "chunkBytes": 8,
        "files": [{"name": "same.xlsx", "size": 16, "received": 0}],
    }
    manifests, sent, held = [], [], []
    hold = True
    project = {"id": "p", "name": "Resumed"}

    def handle(route):
        if serve_asset(route):
            return
        path = urlsplit(route.request.url).path.removeprefix("/mounted/api/")
        if path == "config":
            body = {"uploads": {"chunkBytes": 8}}
        elif path == "projects":
            body = {"projects": []}
        elif path == "uploads" and route.request.method == "POST":
            manifests.append(route.request.post_data_json)
            body = {"upload": upload}
        elif path == "uploads/resume":
            body = {"upload": upload}
        elif path.startswith("uploads/resume/files/"):
            offset = int(route.request.headers["x-upload-offset"])
            if hold and offset == 8:
                held.append(route)
                return
            sent.append((offset, route.request.post_data_buffer))
            upload["files"][0]["received"] = offset + len(
                route.request.post_data_buffer
            )
            body = {"upload": upload}
        elif path == "uploads/resume/complete":
            body = {
                "project": project,
                "task": {"id": "import", "operation": "import", "status": "succeeded"},
            }
        elif path == "projects/p":
            body = {
                "project": project,
                "graph": {"nodes": [], "edges": [], "meta": {}},
                "tasks": [],
            }
        else:
            body = {}
        route.fulfill(json=body)

    page.route("**/*", handle)
    try:
        page.goto("http://localhost/mounted/")
        open_workbooks(page, importing=True)
        page.locator("#workbook").set_input_files(
            {
                "name": "same.xlsx",
                "mimeType": "application/octet-stream",
                "buffer": content,
            }
        )
        page.locator("#import-button").click()
        deadline = time.monotonic() + 5
        while not held and time.monotonic() < deadline:
            page.wait_for_timeout(10)
        assert held
        page.reload()
        hold = False
        open_workbooks(page, importing=True)
        assert page.locator("#upload-resume").is_visible()
        # Identical name and size cannot substitute different file contents.
        page.locator("#workbook").set_input_files(
            {
                "name": "same.xlsx",
                "mimeType": "application/octet-stream",
                "buffer": b"x" * 16,
            }
        )
        page.locator("#import-button").click()
        page.locator("#message").filter(has_text="diffèrent").wait_for()
        assert len(manifests) == 1 and len(sent) == 1
        page.locator("#workbook").set_input_files(
            {
                "name": "same.xlsx",
                "mimeType": "application/octet-stream",
                "buffer": content,
            }
        )
        page.locator("#import-button").click()
        page.locator("#project-title").get_by_text("Resumed", exact=True).wait_for()
        assert sent == [(0, content[:8]), (8, content[8:])]
        assert len(manifests) == 1
        assert (
            page.evaluate("localStorage.getItem('linexcel-upload:/mounted/')") is None
        )
    finally:
        for route in held:
            try:
                route.abort()
            except playwright.Error:
                pass
        page.close()


@pytest.mark.parametrize("viewport", [(1440, 900), (390, 844)])
def test_selection_survives_delayed_workbook_overview_after_import(
    browser, viewport, tmp_path
):
    from openpyxl import Workbook

    from linexcel.graph_store import build_graph, generation, read_view
    from linexcel.lazy_store import build_index, graph_neighborhood, graph_page

    book = Workbook()
    book.active.title = "Sales"
    book.active["J10"] = 100
    summary = book.create_sheet("Summary")
    summary["C10"] = "=Sales!J10*2"
    source, index, artifact = [
        tmp_path / name for name in ("book.xlsx", "index.sqlite", "hierarchy.sqlite")
    ]
    book.save(source)
    build_index(source, index)
    build_graph(index, artifact)
    page = browser.new_page(viewport={"width": viewport[0], "height": viewport[1]})
    errors, graph_view_requests = [], []
    page.on("pageerror", lambda error: errors.append(str(error)))
    project = {"id": "p", "name": "Delayed overview", "revision": 1}
    tasks = []
    build_state = {"done": False, "polled_done": False, "hold_post": False}
    held_posts = []

    def handle(route):
        if serve_asset(route):
            return
        url = urlsplit(route.request.url)
        path, query = url.path.removeprefix("/mounted/api/"), parse_qs(url.query)
        if path == "config":
            body = {}
        elif path == "projects":
            body = {"projects": [project]}
        elif path == "projects/p":
            body = {"project": project, "tasks": tasks, "graph": graph_page(index)}
        elif path == "projects/p/nodes":
            body = graph_page(index, query=query.get("q", [None])[0])
        elif path == "projects/p/graph-view":
            graph_view_requests.append(query)
            body = read_view(
                artifact,
                generation(index),
                view=int(query.get("view", ["0"])[0]),
                node_id=query.get("nodeId", [None])[0],
            )
        elif path == "projects/p/neighborhood":
            body = graph_neighborhood(index, query["nodeId"][0])
        elif path == "projects/p/tasks":
            payload = route.request.post_data_json
            if payload["operation"] == "build_graph":
                task = {
                    "id": f"build-{len(tasks) + 1}",
                    "operation": "build_graph",
                    "status": "succeeded" if build_state["done"] else "running",
                }
                tasks.append(task)
                if build_state["hold_post"]:
                    held_posts.append((route, {"task": task}))
                    return
                body = {"task": task}
            elif payload["operation"] == "evaluate":
                task = {
                    "id": f"eval-{len(tasks) + 1}",
                    "operation": "evaluate",
                    "nodeId": payload["nodeId"],
                    "status": "succeeded",
                    "resultAvailable": True,
                    "result": {
                        "status": "completed",
                        "nodeId": payload["nodeId"],
                        "value": 200,
                        "comparison": "unknown",
                        "steps": [
                            {
                                "nodeId": payload["nodeId"],
                                "formula": "=Sales!J10*2",
                                "evaluationStatus": "calculated",
                                "calculatedValue": 200,
                                "cachedValue": None,
                                "dependencies": ["Sales!J10"],
                            },
                            {
                                "nodeId": "Sales!J10",
                                "evaluationStatus": "input",
                                "cachedValue": 100,
                            },
                        ],
                    },
                }
                tasks.append(task)
                body = {"task": task}
            else:
                raise AssertionError(payload)
        elif path.startswith("tasks/"):
            task_id = path.split("/")[1]
            task = next(t for t in tasks if t["id"] == task_id)
            if task["operation"] == "build_graph" and build_state["done"]:
                task["status"] = "succeeded"
                build_state["polled_done"] = True
            body = {"task": task}
        elif path.endswith("/highlights"):
            body = NO_HIGHLIGHTS
        elif path.endswith("/data"):
            body = {"available": False}
        else:
            raise AssertionError(path)
        route.fulfill(json=body)

    page.route("**/*", handle)
    try:
        page.goto("http://localhost/mounted/?lang=en")
        open_project(page, "p")
        open_graph(page)
        # Overview is running on the server; select Summary!C10 before it finishes.
        page.locator("#graph-search").fill("Summary!C10")
        page.locator("#graph-results [data-related='Summary!C10']").click()
        page.locator("#graph-calculation-steps .step-card").first.wait_for()
        playwright.expect(page.locator("#graph-preview")).to_contain_text(
            "Selected cell · Summary!C10"
        )
        playwright.expect(page.locator("#graph-preview")).to_contain_text(
            "Linexcel result · 200"
        )
        # Now let build_graph finish on the server and wait for the poll cycle.
        build_state["done"] = True
        deadline = time.monotonic() + 6
        while not build_state["polled_done"] and time.monotonic() < deadline:
            page.wait_for_timeout(100)
        assert build_state["polled_done"]
        playwright.expect(page.locator("#graph-preview")).to_be_visible()
        playwright.expect(
            page.locator("#graph-calculation-steps .step-card").first
        ).to_be_visible()
        playwright.expect(page.locator("#graph-preview")).to_contain_text(
            "Selected cell · Summary!C10"
        )
        playwright.expect(page.locator("#graph-preview")).to_contain_text(
            "Linexcel result · 200"
        )
        assert page.locator("#graph-neighborhood[aria-pressed=true]").is_visible()
        assert graph_view_requests == []
        # Second race: POST build_graph is in flight when selecting another cell.
        build_state["done"] = False
        build_state["polled_done"] = False
        build_state["hold_post"] = True
        page.locator("#graph-build").click()
        deadline = time.monotonic() + 5
        while not held_posts and time.monotonic() < deadline:
            page.wait_for_timeout(50)
        assert held_posts
        page.locator("#graph-search").fill("Sales!J10")
        page.locator("#graph-results [data-related='Sales!J10']").click()
        playwright.expect(page.locator("#graph-preview")).to_contain_text(
            "Selected cell · Sales!J10"
        )
        build_state["hold_post"] = False
        held_route, held_body = held_posts.pop(0)
        held_route.fulfill(json=held_body)
        playwright.expect(page.locator("#graph-preview")).to_be_visible()
        playwright.expect(page.locator("#graph-preview")).to_contain_text(
            "Selected cell · Sales!J10"
        )
        assert page.locator("#graph-neighborhood[aria-pressed=true]").is_visible()
        assert graph_view_requests == []
        # The superseded build_graph task is still listed and tracked in Operations.
        page.locator("#tab-health").click()
        build_cards = page.locator("#task-list .task").filter(
            has_text="Graph construction"
        )
        playwright.expect(build_cards).to_have_count(2)
        playwright.expect(build_cards.first).to_contain_text("Running")
        build_state["done"] = True
        deadline = time.monotonic() + 6
        while not build_state["polled_done"] and time.monotonic() < deadline:
            page.wait_for_timeout(100)
        assert build_state["polled_done"]
        playwright.expect(build_cards.first).to_contain_text("Completed")
        open_graph(page)
        assert page.locator("#graph-preview").is_visible()
        playwright.expect(page.locator("#graph-preview")).to_contain_text(
            "Selected cell · Sales!J10"
        )
        assert page.locator("#graph-neighborhood[aria-pressed=true]").is_visible()
        assert graph_view_requests == []
        # Explicitly requesting Overview afterwards still opens the workbook overview.
        page.locator("#graph-build").click()
        playwright.expect(page.locator("#graph-notice")).to_contain_text(
            "Workbook graph ·"
        )
        assert page.locator("#graph-build[aria-pressed=true]").is_visible()
        assert not errors
    finally:
        for held_route, _ in held_posts:
            try:
                held_route.abort()
            except playwright.Error:
                pass
        page.close()
