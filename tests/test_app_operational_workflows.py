"""Reviewable user journeys across local sessions, data and portable reports."""

import pytest
import test_app_viewer_regressions as serve_tests
from graph_test_helpers import (
    open_captures,
    open_cell_list,
    open_graph_options,
    open_neighborhood,
    open_project,
    open_settings,
)

app = serve_tests.app
browser = serve_tests.browser


def test_first_real_content_is_near_the_top(app):
    page, _, errors, _, _ = app
    open_cell_list(page)
    page.wait_for_function(
        "document.querySelector('#node-list [data-node]')"
        "?.getBoundingClientRect().top < innerHeight * 0.6"
    )
    assert not errors


@pytest.mark.parametrize("app", [(824, 768)], indirect=True)
def test_index_panel_covers_the_page_and_escape_gives_it_back(app):
    """Up to 1100 px the Index panel covers the page; the page behind is inert,
    Escape closes the panel and focus returns to the button that opened it."""
    page, _, errors, _, _ = app
    open_cell_list(page)
    index = page.locator("#workspace-menu")
    assert page.locator("#rail-index").is_hidden()
    index.click()
    assert page.locator("#rail-index").is_visible()
    assert page.locator("main").evaluate("e=>e.inert")
    # Focus is on another control of the rail when Escape is pressed.
    page.locator("#tab-graph").focus()
    assert not index.evaluate("e=>e===document.activeElement")
    page.keyboard.press("Escape")
    assert page.locator("#rail-index").is_hidden()
    assert not page.locator("main").evaluate("e=>e.inert")
    assert index.evaluate("e=>e===document.activeElement")
    assert not errors


def test_readable_focal_graph(app):
    page, _, errors, _, _ = app
    open_neighborhood(page)
    page.locator("#graph-sheet").select_option("Second")
    page.wait_for_function(
        "document.querySelector('#graph-canvas')._flow?.getNodes().length===2"
    )
    open_graph_options(page)
    page.locator("#graph-focus").click()
    page.wait_for_function(
        "document.querySelector('#graph-canvas')._flow.getViewport().zoom>0"
    )
    metrics = page.locator("#graph-canvas").evaluate("""e=>{
      const cy=e._flow,n=cy.getNode('Second!A2'),p=cy.getNodePoint(n.id);
      return {font:15*cy.getViewport().zoom,x:p.x,y:p.y,
        width:document.querySelector('#graph-canvas').clientWidth,height:document.querySelector('#graph-canvas').clientHeight,hostWidth:e.clientWidth,hostHeight:e.clientHeight};
    }""")
    assert metrics["font"] > 0
    assert 0 < metrics["x"] < metrics["width"]
    assert 0 < metrics["y"] < metrics["height"]
    assert page.locator("#graph-canvas").evaluate("""e=>e._flow.getNodes().every(n=>{
      const b=e._flow.getNodeBounds(n.id,true);
      return b.x1>=0&&b.y1>=0&&b.x2<=e.clientWidth&&b.y2<=e.clientHeight;
    })""")
    assert abs(metrics["width"] - metrics["hostWidth"]) <= 2
    assert abs(metrics["height"] - metrics["hostHeight"]) <= 2
    assert not errors


def test_report_explicit_selection_budget_and_download(app):
    page, requests, errors, _, fulfill = app
    submissions = []

    def submit(route):
        submissions.append(route.request.post_data_json)
        fulfill(
            route,
            {
                "task": {
                    "id": "report-1",
                    "operation": "export_html",
                    "status": "succeeded",
                }
            },
        )

    page.route("**/api/projects/p/tasks", submit)
    page.locator("#report-open").click()
    assert page.locator("#report-generate").is_disabled()
    for cell in ("First!A1", "First!A1", "Second!A2"):  # The same cell counts once.
        page.locator("#report-reference").fill(cell)
        page.keyboard.press("Enter")
        page.locator("#report-cells").get_by_text(cell, exact=True).wait_for()
        page.wait_for_function(
            "document.querySelector('#report-reference').value === ''"
        )
    assert page.locator("#report-count").inner_text() == "2"
    page.locator("#report-language").select_option("en")
    page.locator("#report-generate").click()
    page.locator("#report-download").wait_for()
    assert submissions == [
        {
            "operation": "export_html",
            "options": {
                "nodeIds": ["First!A1", "Second!A2"],
                "captureIds": [],
                "language": "en",
            },
            "budget": {"seconds": 3600, "memoryMb": 1024},
        }
    ]
    assert (
        page.locator("#report-download").get_attribute("href")
        == "api/tasks/report-1/artifact"
    )
    page.keyboard.press("Escape")
    assert not page.locator("#report-dialog").evaluate("e=>e.open")
    assert not errors


def test_data_understand_and_return_preserves_cell_and_scroll(app):
    page, _, errors, _, fulfill = app
    page.route(
        "**/api/projects/p/data",
        lambda route: fulfill(
            route,
            {
                "available": True,
                "presentationAvailable": True,
                "sourceSha256": "a" * 64,
                "sheets": [
                    {
                        "sheet": "First",
                        "url": "/api/projects/p/datasette/source/first",
                        "rowCount": 80,
                        "cellCount": 80,
                    }
                ],
            },
        ),
    )
    page.route(
        "**/api/projects/p/data/presentation?*",
        lambda route: fulfill(
            route,
            {
                "sheet": "First",
                "sourceSha256": "a" * 64,
                "window": {"row": 1, "column": 1, "rows": 60, "columns": 20},
                "extent": {"rows": 80, "columns": 20},
                "defaults": {"columnWidth": 64, "rowHeight": 20},
                "cells": [
                    {
                        "address": "A1",
                        "row": 1,
                        "column": 1,
                        "value": 1,
                        "display": "1",
                        "numberFormat": "General",
                    }
                ],
            },
        ),
    )
    page.locator("#tab-data").click()
    page.locator("[data-cell='A1']").click()
    page.locator("#excel-window").evaluate("e=>{e.scrollLeft=170;e.scrollTop=100}")
    saved = page.locator("#excel-window").evaluate("e=>[e.scrollLeft,e.scrollTop]")
    page.locator("#excel-understand").click()
    page.locator("#view-graph").wait_for()
    assert "First · A1" in page.locator("#graph-preview").inner_text()
    page.locator("#data-return").click()
    page.locator("#view-data").wait_for()
    assert (
        page.locator("#excel-window").evaluate("e=>[e.scrollLeft,e.scrollTop]") == saved
    )
    assert page.locator("[data-cell='A1']").evaluate("e=>e===document.activeElement")
    assert page.locator("#data-sheet").input_value() == "0"
    assert not errors


def test_session_fragment_consumed_and_health_never_generates(app):
    page, requests, errors, _, fulfill = app
    session = []
    page.route(
        "**/api/session",
        lambda route: (
            session.append(route.request.post_data_json),
            fulfill(route, {"authenticated": True}),
        ),
    )
    page.goto("http://localhost/#session=review-only-bootstrap")
    open_cell_list(page)
    page.locator("[data-node='First!A1']").wait_for()
    assert session == [{"token": "review-only-bootstrap"}]
    assert "#" not in page.url
    page.route(
        "**/api/health",
        lambda route: fulfill(
            route,
            {
                "checks": {
                    "storage": {
                        "status": "ready",
                        "usedBytes": 1024,
                        "quotaBytes": 200 * 2**30,
                    },
                    "ai": {"status": "disabled", "visionCapability": "not_probed"},
                    "libreoffice": {
                        "status": "unavailable",
                        "code": "executable_missing",
                    },
                },
                "generationRequested": False,
            },
        ),
    )
    open_settings(page, "health")
    page.locator("#health-check").click()
    page.locator("#health-status").get_by_text("Stockage", exact=True).wait_for()
    assert "PATH" in page.locator("#health-status").inner_text()
    assert "non testée" in page.locator("#health-status").inner_text()
    # In the unit of the storage line and of the memory field.
    assert "< 0,1 Go sur 200 Go" in page.locator("#health-status").inner_text()
    # The graph of the workbook may be built; nothing is calculated or generated.
    started = [sent["operation"] for path, sent in requests if path.endswith("/tasks")]
    assert set(started) <= {"build_graph"}
    assert not errors


def test_current_capability_registry_is_localized_without_legacy_refusals(app):
    from linexcel.capabilities import capability_registry

    page, _, errors, _, fulfill = app
    registry = capability_registry()
    registry["features"][0]["limitations"].append("future_unknown_capability_limit")
    page.route(
        "**/api/projects/p",
        lambda route: fulfill(
            route,
            {
                "project": {"id": "p", "name": "Current capabilities", "revision": 2},
                "graph": {"nodes": [], "edges": [], "meta": {"capabilities": registry}},
                "tasks": [],
            },
        ),
    )
    open_project(page, "p")
    page.locator("#tab-health").click()
    text = page.locator("#diagnostics").inner_text()
    assert "définitions calculées statiques" in text
    assert "plages, noms, tableaux et formules" in text
    assert "INDIRECT et OFFSET résolus" in text
    assert "équivalence complète" in text
    assert "formules, plages et dates externes non calculées" not in text
    assert "future_unknown_capability_limit" not in text
    assert (
        "future_unknown_capability_limit" in page.locator("#diagnostics").text_content()
    )
    page.locator("#diagnostics details").filter(
        has=page.locator("summary", has_text="Limites documentées")
    ).first.locator(":scope > summary").click()
    assert "Régions de données vides" in page.locator("#diagnostics").inner_text()
    page.locator("#ui-language").select_option("en")
    assert "static computed definitions" in page.locator("#diagnostics").inner_text()
    assert "Recorded UTC clock" in page.locator("#diagnostics").inner_text()
    # A limit starts with a capital, as in French.
    limits = page.locator("#diagnostics .diagnostic-sheet li").all_text_contents()
    assert "Empty data regions" in limits, limits
    assert all(limit[0].isupper() for limit in limits), limits
    assert (
        "parity with native Excel is not established"
        in page.locator("#diagnostics").inner_text()
    )
    assert not errors


def test_import_completion_poll_reloads_completed_capture_gallery(app):
    """Import refresh must not replace visible capture evidence with summaries."""
    import base64

    from vision_helpers import image_bytes

    page, _, errors, _, fulfill = app
    completed = False
    capture_reads = []
    encoded = base64.b64encode(image_bytes()).decode()
    task_id = "c" * 32
    project = {"id": "p", "name": "Import and capture", "revision": 2}
    graph = {
        "nodes": [
            {
                "id": "First!A1",
                "sheet": "First",
                "cell": "A1",
                "kind": "input",
                "value": 1,
            }
        ],
        "edges": [],
        "meta": {"sheets": ["First"]},
    }

    def project_reply(route):
        fulfill(
            route,
            {
                "project": project,
                "graph": graph,
                "tasks": [
                    {
                        "id": "import-poll",
                        "operation": "import",
                        "status": "succeeded" if completed else "running",
                        "createdAt": 1,
                    },
                    {
                        "id": task_id,
                        "operation": "capture",
                        "status": "succeeded" if completed else "running",
                        "createdAt": 2,
                        "resultAvailable": completed,
                    },
                ],
            },
        )

    def task_reply(route):
        nonlocal completed
        completed = True
        if route.request.url.endswith(task_id):
            capture_reads.append(route.request.url)
            fulfill(
                route,
                {
                    "task": {
                        "id": task_id,
                        "operation": "capture",
                        "status": "succeeded",
                        "createdAt": 2,
                        "resultAvailable": True,
                        "result": {
                            "screenshots": [
                                {
                                    "sheet": "First",
                                    "data": "data:image/png;base64," + encoded,
                                }
                            ]
                        },
                    }
                },
            )
        else:
            fulfill(
                route,
                {
                    "task": {
                        "id": "import-poll",
                        "operation": "import",
                        "status": "succeeded",
                        "createdAt": 1,
                    }
                },
            )

    page.route("**/api/projects/p", project_reply)
    page.route("**/api/tasks/import-poll", task_reply)
    page.route("**/api/tasks/" + task_id, task_reply)
    open_project(page, "p")
    open_captures(page)
    page.locator("#capture-selected figure img").wait_for(timeout=10000)
    page.wait_for_function(
        "document.querySelector('#capture-selected figure img').naturalWidth>0"
    )
    assert len(capture_reads) >= 2
    assert not errors
