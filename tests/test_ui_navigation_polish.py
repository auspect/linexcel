"""Primary commands stay reachable, and changing cells starts a fresh reader."""

import pytest
import test_app_captures_browser as capture_tests
import test_app_viewer_regressions as serve_tests
from graph_test_helpers import (
    close_graph_options,
    open_captures,
    open_cell_list,
    open_graph,
    open_graph_options,
    open_neighborhood,
    open_project,
    open_workbook_ai,
)

app = serve_tests.app
browser = serve_tests.browser


def test_serve_compact_primary_commands_and_one_row_depth(app):
    page, _, errors, _, _ = app
    open_neighborhood(page)
    page.wait_for_function("document.querySelector('#graph-canvas')._flow != null")
    open_graph_options(page)
    assert page.locator("#graph-sheet").is_visible()
    assert page.locator("#graph-reset").is_visible()
    page.locator("#graph-options > summary").focus()
    page.keyboard.press("Enter")
    assert page.locator("#graph-reset").is_hidden()
    toolbar = page.locator(".graph-hud").bounding_box()
    bounds = page.locator("#graph-canvas").bounding_box()
    assert toolbar["y"] < 170
    assert bounds["height"] > 150
    assert bounds["y"] < 220
    assert page.locator(".react-flow__minimap").count() == 0
    assert page.locator(".react-flow__controls-zoomin").is_visible()
    assert page.evaluate("document.documentElement.scrollWidth <= innerWidth")
    assert not errors


def test_serve_workbook_and_macro_guidance_are_distinct(app):
    page, requests, errors, _, fulfill = app
    page.locator("#project-title").get_by_text("Navigation", exact=True).wait_for()
    open_cell_list(page)
    policy = page.locator("#calculation-policy")
    assert "Calcul à la sélection" in policy.inner_text()
    project = {"id": "p", "name": "Static VBA", "revision": 2}
    graph = {
        "nodes": [
            {
                "id": "vp:M.Run",
                "kind": "vba",
                "label": "M.Run",
                "code": "Sub Run()\nEnd Sub",
            }
        ],
        "edges": [],
        "meta": {"macroOnly": True, "sheets": []},
    }
    page.route(
        "**/api/projects/p",
        lambda route: fulfill(
            route,
            {
                "project": project,
                "graph": graph,
                "tasks": [],
            },
        ),
    )
    open_project(page, "p")
    page.locator("#project-title").get_by_text("Static VBA", exact=True).wait_for()
    assert "Lecture statique du VBA" in policy.inner_text()
    assert "Aucune macro exécutée" in policy.inner_text()
    assert "cellule recalculée" in policy.inner_text()
    open_graph(page)
    assert page.locator("#graph-sheet").is_hidden()
    assert (
        page.locator("#graph-search").get_attribute("placeholder")
        == "Procédure, module ou appel…"
    )
    assert (
        "procédure sélectionnée"
        in page.locator(".graph-reader-heading").text_content().lower()
    )
    assert page.locator("#graph-tab-calculation").inner_text() == "Source VBA"
    assert "Sub Run()" in page.locator("#graph-panel-calculation").inner_text()
    assert "cellules de la feuille" not in page.locator("#graph-notice").inner_text()
    assert "Non disponible" not in page.locator("#graph-canvas").evaluate(
        "e => e._flow.getNodes().map(n=>n.data.title).join(' ')"
    )
    assert page.locator("#graph-recalculate").is_hidden()
    assert all(
        body["operation"] == "build_graph"
        for endpoint, body in requests
        if endpoint.endswith("/tasks")
    )
    assert not errors


@pytest.mark.parametrize("suffix", ["xlam", "xla"])
@pytest.mark.parametrize("language", ["fr", "en"])
def test_macro_options_keep_static_scope_in_both_languages(app, suffix, language):
    page, requests, errors, _, fulfill = app
    procedures = [
        {
            "id": "vp:M.Run",
            "kind": "vba",
            "label": "M.Run",
            "code": "Sub Run()\nCall Other\nEnd Sub",
        },
        {
            "id": "vp:M.Other",
            "kind": "vba",
            "label": "M.Other",
            "code": "Sub Other()\nEnd Sub",
        },
    ]
    edges = [
        {"source": "vp:M.Run", "target": "vp:M.Other", "kind": "call", "approx": True}
    ]
    graph = {
        "lazy": True,
        "nodes": procedures,
        "edges": edges,
        "meta": {"macroOnly": True, "sheets": [], "nodeCount": 2},
    }
    page.route(
        "**/api/projects/p",
        lambda route: fulfill(
            route,
            {
                "project": {"id": "p", "name": f"Static.{suffix}", "revision": 2},
                "graph": graph,
                "tasks": [],
            },
        ),
    )
    page.route(
        "**/api/projects/p/neighborhood?*",
        lambda route: fulfill(
            route,
            {
                "nodes": procedures,
                "edges": edges,
            },
        ),
    )
    open_project(page, "p")
    page.locator("#project-title").get_by_text(
        f"Static.{suffix}", exact=True
    ).wait_for()
    page.locator("#ui-language").select_option(language)
    open_graph(page)
    page.wait_for_function(
        "document.querySelector('#graph-canvas')._flow?.getNodes().length===2"
    )
    page.locator("#graph-options > summary").click()
    options = page.locator("#graph-options")
    assert page.locator("#graph-sheet-inventory").is_hidden()
    assert page.locator("#graph-range-key").is_hidden()
    text = options.inner_text().lower()
    assert "cellule" not in text and "feuille" not in text
    assert "cell" not in text and "sheet" not in text
    assert (
        "relation vba statique" if language == "fr" else "static vba relationship"
    ) in page.locator("#graph-edge-key").inner_text().lower()
    assert ("sans exécution" if language == "fr" else "without execution") in text
    assert ("procédure" if language == "fr" else "procedure") in page.locator(
        "#graph-lazy-notice"
    ).inner_text().lower()
    assert page.evaluate("""() => [...document.querySelectorAll(
      '#graph-options button,#graph-options input')]
      .filter(e=>e.getClientRects().length).every(e=>{
        const r=e.getBoundingClientRect();return r.left>=0&&r.right<=innerWidth+1;
      })""")
    options.scroll_into_view_if_needed()
    assert all(
        body["operation"] == "build_graph"
        for endpoint, body in requests
        if endpoint.endswith("/tasks")
    )
    assert not errors


@pytest.mark.parametrize("language", ["fr", "en"])
def test_macro_graph_dynamic_guidance_covers_literal_empty_and_hierarchy(app, language):
    page, requests, errors, _, fulfill = app
    literal = {
        "id": "vba-ref:literal",
        "kind": "opaque",
        "label": "implicit_active_workbook:?!A1",
        "referenceType": "vba_literal_unresolved_context",
    }
    graph = {
        "lazy": True,
        "nodes": [literal],
        "edges": [],
        "meta": {"macroOnly": True, "sheets": [], "nodeCount": 1},
    }
    page.route(
        "**/api/projects/p",
        lambda route: fulfill(
            route,
            {
                "project": {"id": "p", "name": "Literal VBA", "revision": 2},
                "graph": graph,
                "tasks": [],
            },
        ),
    )
    page.route(
        "**/api/projects/p/neighborhood?*",
        lambda route: fulfill(route, {"nodes": [literal], "edges": []}),
    )
    open_project(page, "p")
    page.locator("#project-title").get_by_text("Literal VBA", exact=True).wait_for()
    page.locator("#ui-language").select_option(language)
    open_neighborhood(page)
    page.wait_for_function("!document.querySelector('.graph-pending-overlay')")
    assert (
        "nœud sélectionné" if language == "fr" else "selected node"
    ) in page.locator(".graph-reader-heading").text_content().lower()
    assert (
        "relation indexée pour cette cellule"
        not in page.locator("#graph-notice").inner_text()
    )
    close_graph_options(page)
    page.locator("#graph-list > summary").click()
    assert (
        "relations statiques" if language == "fr" else "static source relationships"
    ) in page.locator("#graph .graph-direction").inner_text().lower()
    open_graph_options(page)
    page.locator("#graph-build").click()
    page.wait_for_function(
        "document.querySelector('#graph-build').ariaPressed === 'true'"
    )
    text = page.locator("#graph-notice").inner_text().lower()
    assert ("graphe vba statique" if language == "fr" else "static vba graph") in text
    assert "plage" not in text and "range" not in text
    assert "cell" not in page.locator("#graph-build-status").inner_text().lower()
    graph["nodes"] = []
    open_project(page, "p")
    page.wait_for_function(
        "document.querySelector('#graph-build').ariaPressed === 'true'"
    )
    playwright_text = "hiérarchie vba" if language == "fr" else "vba hierarchy"
    page.wait_for_function(
        "t=>document.querySelector('#graph-notice').textContent.toLowerCase().includes(t)",
        arg=playwright_text,
    )
    assert "cell" not in page.locator("#graph-preview").inner_text().lower()
    assert all(
        body["operation"] == "build_graph"
        for endpoint, body in requests
        if endpoint.endswith("/tasks")
    )
    assert not errors


@pytest.mark.parametrize("size", [(1440, 900)])
def test_local_pixel_result_does_not_claim_model_generation(browser, size):
    page = browser.new_page(viewport={"width": size[0], "height": size[1]})
    capture = capture_tests._capture("image", result=capture_tests._images("Data"))
    observation = {
        "id": "observation",
        "operation": "describe_capture",
        "status": "succeeded",
        "options": {"captureTaskId": "image", "captureIndex": 0, "language": "fr"},
        "result": {
            "markdown": "Capture uniforme : aucune chaîne de texte lisible.",
            "observationOrigin": "deterministic_pixels",
            "model": None,
            "configuredModel": "MiniMax-M3",
            "language": "fr",
            "usage": {
                "inputTokens": 0,
                "outputTokens": 0,
                "totalTokens": 0,
                "estimated": False,
            },
            "sources": {"captureTaskId": "image", "captureIndex": 0},
        },
    }
    try:
        _, errors = capture_tests._route_app(
            page,
            [{"id": "p", "name": "Pixels"}],
            {"p": [capture, observation]},
            lambda *_: None,
            config={
                "ai": {
                    "available": True,
                    "model": "MiniMax-M3",
                    "visionModel": "MiniMax-M3",
                    "specializedReview": True,
                },
            },
        )
        open_workbook_ai(page)
        assert (
            "Deux appels texte"
            in page.locator("#workbook-ai .ai-review-policy").inner_text()
        )
        open_captures(page)
        root = page.locator("#capture-ai")
        assert root.locator(".badge").first.inner_text() == "Contrôle pixel local"
        assert "aucun appel IA" in root.locator(".ai-result-origin").inner_text()
        assert "Modèle prévu : MiniMax-M3" in root.inner_text()
        assert "Comptage fourni par le modèle" not in root.inner_text()
        assert "Total : 0" in root.locator(".token-usage").inner_text()
        assert root.locator(".ai-review-policy").count() == 0
        root.scroll_into_view_if_needed()
        assert not errors
    finally:
        page.close()
