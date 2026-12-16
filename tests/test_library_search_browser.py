"""API-driven browser contracts for the no-AI library search view."""

import json
import os
from pathlib import Path

import pytest
from test_app_browser import APP
from test_library_search_transitions import live_library as live_library
from test_library_search_transitions import open_search as open_live_search

playwright = pytest.importorskip("playwright.sync_api")
CAPTURE_DIR = (
    Path(os.environ["M3_CAPTURE_DIR"]) if os.environ.get("M3_CAPTURE_DIR") else None
)
VIEWPORTS = [(1440, 900), (390, 844)]
STATES = [
    "found",
    "empty",
    "capped",
    "header_capped",
    "catalog_failed",
    "boundary",
    "ambiguous",
    "pinned",
]


@pytest.fixture(scope="module")
def browser():
    with playwright.sync_playwright() as driver:
        instance = driver.chromium.launch(
            channel=os.environ.get("LINEXCEL_BROWSER_CHANNEL") or None
        )
        yield instance
        instance.close()


@pytest.mark.parametrize("state", STATES)
@pytest.mark.parametrize("viewport", VIEWPORTS)
def test_library_search_states_are_traced_and_accessible(browser, state, viewport):
    page = browser.new_page(viewport={"width": viewport[0], "height": viewport[1]})
    page.set_default_timeout(6000)
    errors = []
    requests = []
    page.on("pageerror", lambda error: errors.append(error.stack or str(error)))
    project_id = "a" * 32
    revision = {
        "projectId": project_id,
        "sha256": "1" * 64,
        "id": f"{project_id}:{'1' * 64}",
    }
    second_revision = {
        "projectId": "b" * 32,
        "sha256": "2" * 64,
        "id": f"{'b' * 32}:{'2' * 64}",
    }
    hits = (
        []
        if state == "empty"
        else [
            {
                "kind": "cell",
                "filename": "same.xlsx",
                "revision": revision,
                "sheet": "S",
                "address": "A1",
                "value": '<img src=x onerror="window.injected=true">',
                "valueProvenance": "saved_input",
                "labels": [
                    {
                        "text": "Declared",
                        "role": "table_column",
                        "method": "table_column",
                        "sheet": "S",
                        "cell": "A1",
                    },
                    {
                        "text": "Inferred",
                        "role": "column",
                        "method": "header_band",
                        "certainty": "heuristic",
                        "sheet": "S",
                        "cell": "A2",
                    },
                ],
                "formula": "=1+2",
                "handle": "lx1.test",
            }
        ]
    )
    if state == "found":
        hits.append({**hits[0], "revision": second_revision, "handle": "lx1.other"})
    boundary_reason = {
        "found": "input_constant",
        "boundary": "macro",
        "ambiguous": "ambiguous_external",
        "pinned": "unresolved_external",
    }.get(state)
    caps = (
        ["entries_per_workbook"]
        if state == "capped"
        else ["header_scan_cells"]
        if state == "header_capped"
        else ["catalog_build_failed"]
        if state == "catalog_failed"
        else []
    )
    search_trace = {
        "schemaVersion": "linexcel.search.v1",
        "tool": "search_catalog",
        "terms": ["cafe"],
        "normalization": "NFD fold; word tokens; AND",
        "scope": {"project": None, "revision": None, "kinds": ["cell"]},
        "revisions": [revision, None],
        "generation": "generation-1",
        "backend": "fts5",
        "counts": {"eligibleEntries": 10, "matched": len(hits), "returned": len(hits)},
        "capsHit": caps,
        "durationMs": 12,
        "complete": not caps,
    }
    status = {
        "buildState": {"status": "ready"},
        "stale": False,
        "revisions": [
            {"projectId": project_id, "filename": "same.xlsx", "revision": revision},
            {
                "projectId": second_revision["projectId"],
                "filename": "same.xlsx",
                "revision": second_revision,
            },
        ],
    }
    link = {
        "id": "link-1",
        "filename": "reader.xlsx",
        "relationshipPath": "reader.xlsx",
        "reference": "'[reader.xlsx]S'!A1",
        "sourceRevision": revision,
        "sourceNode": "S!A1",
        "status": "ambiguous" if state == "ambiguous" else "pinned",
        "pin": {"projectId": project_id, "sha256": revision["sha256"]}
        if state == "pinned"
        else None,
        "stalePin": state == "pinned",
        "targetRevision": None,
        "candidates": [
            {
                "id": revision["id"],
                "projectId": project_id,
                "sha256": revision["sha256"],
            }
        ],
    }
    link_payload = {"links": [link] if state in {"ambiguous", "pinned"} else []}
    long_node_value = "long-node-value-" * 20
    lineage = {
        "nodes": [
            {
                "id": "node-1",
                "filename": "same.xlsx",
                "projectId": project_id,
                "revision": revision,
                "sheet": "S",
                "address": "A1",
                "kind": "input",
                "value": "source-value",
            },
            {
                "id": "node-2",
                "filename": "reader.xlsx",
                "projectId": second_revision["projectId"],
                "revision": second_revision,
                "sheet": "T",
                "address": "B2",
                "kind": "formula",
                "value": long_node_value if state == "found" else "derived-value",
            },
        ],
        "edges": [{"source": "node-2", "target": "node-1", "kind": "cell_reference"}],
        "boundaries": [{"nodeId": "node-1", "reason": boundary_reason}]
        if boundary_reason
        else [],
        "coverage": {
            "complete": boundary_reason == "input_constant",
            "exhaustive": True,
            "boundaries": [boundary_reason] if boundary_reason else [],
            "capsHit": [],
            "nodesReturned": 2,
            "edgesReturned": 1,
        },
        "trace": {
            "schemaVersion": "linexcel.lineage.v1",
            "direction": "upstream",
            "generation": "generation-1",
            "revisions": [revision],
            "counts": {"nodes": 2, "edges": 1},
            "durationMs": 8,
            "capsHit": [],
            "complete": boundary_reason == "input_constant",
        },
    }

    def handle(route):
        url = route.request.url
        if url.endswith(("app-graph.js", "app-graph.css")):
            asset = APP.parent / url.rsplit("/", 1)[-1]
            route.fulfill(
                body=asset.read_text(encoding="utf-8"),
                content_type="text/css"
                if asset.suffix == ".css"
                else "application/javascript",
            )
            return
        path = url.split("/mounted/", 1)[-1]
        requests.append((route.request.method, path))
        if not path:
            route.fulfill(
                body=APP.read_text(encoding="utf-8"), content_type="text/html"
            )
            return
        if path == "api/config":
            body = {
                "limits": {"memoryMb": 1024, "uploadMb": 64, "retentionDays": 7},
                "uploads": {"chunkBytes": 8388608},
            }
        elif path == "api/projects":
            body = {
                "projects": [
                    {
                        "id": project_id,
                        "name": "same.xlsx",
                        "filename": "same.xlsx",
                        "workbookRevision": revision,
                    }
                ]
            }
        elif path == "api/library/attachments":
            body = {"attachments": []}
        elif path.startswith("api/library/status"):
            body = status
        elif path.startswith("api/library/links"):
            body = link_payload
        elif path.startswith("api/library/search"):
            body = {
                "results": hits,
                "generation": "generation-1",
                "pagination": {
                    "offset": 0,
                    "limit": 50,
                    "matched": len(hits),
                    "hasMore": False,
                },
                "coverage": {"complete": not caps, "capsHit": caps},
                "trace": search_trace,
            }
        elif path.startswith("api/library/lineage"):
            direction = path.partition("?")[2]
            if "direction=downstream" in direction:
                lineage["trace"]["direction"] = "downstream"
            else:
                lineage["trace"]["direction"] = "upstream"
            body = lineage
        elif path.startswith("api/library/pins") and route.request.method == "POST":
            assert route.request.post_data_json["targetProject"] == project_id
            link.update(
                status="pinned",
                pin={"projectId": project_id, "sha256": revision["sha256"]},
                stalePin=False,
            )
            body = {"link": link}
        else:
            route.fulfill(status=404, json={"message": "unknown route"})
            return
        route.fulfill(body=json.dumps(body), content_type="application/json")

    page.route("**/*", handle)
    try:
        page.goto("http://localhost/mounted/")
        try:
            page.wait_for_function(
                "document.querySelector('#connection')?.dataset.state === 'ok'",
                timeout=6000,
            )
        except Exception as cause:
            raise AssertionError(
                f"mock server status did not become ready; requests={requests}; "
                f"errors={errors}; "
                f"connection={page.locator('#connection').inner_text()}"
            ) from cause
        page.locator(".library-search-trigger").click()
        assert page.locator(".library-file-picker span:first-child").evaluate(
            """element => {
              const style = getComputedStyle(element, '::after');
              return style.content === '"·"' && parseFloat(style.marginInlineEnd) > 0;
            }"""
        )
        page.locator("#library-search-query").fill("café")
        page.get_by_role("button", name="Rechercher", exact=True).last.click()
        if hits:
            page.get_by_role(
                "button", name="Afficher la piste pour same.xlsx S!A1"
            ).first.click()
            try:
                page.locator(".library-verdict").wait_for(timeout=2500)
            except Exception as cause:
                raise AssertionError(
                    f"lineage did not render; requests={requests}; errors={errors}; "
                    f"page={page.locator('#library-search-view').inner_text()}"
                ) from cause
        else:
            page.locator(".library-empty").first.wait_for()
        if state in {"ambiguous", "pinned"}:
            page.locator(".library-link").get_by_text(
                "reader.xlsx", exact=False
            ).wait_for()
        if state == "ambiguous":
            target = page.get_by_label("Révision cible pour link-1")
            target.select_option(f"{project_id}:{revision['sha256']}")
            page.get_by_role("button", name="Épingler cette cible", exact=True).click()
            try:
                page.locator(".library-link > div").get_by_text(
                    "cible choisie", exact=True
                ).wait_for()
            except Exception as cause:
                raise AssertionError(
                    f"pin did not render; requests={requests}; errors={errors}; "
                    f"links={page.locator('.library-links').inner_text()}"
                ) from cause
        if state == "pinned":
            page.get_by_text("épingle périmée", exact=False).wait_for()
        if state == "capped":
            page.get_by_text("Résultats partiels", exact=False).wait_for()
            page.get_by_text(
                "limite d’entrées du classeur", exact=False
            ).first.wait_for()
        if state == "header_capped":
            page.get_by_text("Résultats partiels", exact=False).wait_for()
            page.get_by_text(
                "analyse des cellules d’en-tête limitée", exact=False
            ).first.wait_for()
        if state == "catalog_failed":
            page.get_by_text("Résultats partiels", exact=False).wait_for()
            page.get_by_text(
                "la construction du catalogue a échoué", exact=False
            ).first.wait_for()
        if state == "empty":
            page.locator(".library-trace-summary a").click()
            page.locator(".library-trace-last").get_by_text(
                "ne prouve pas l’absence"
            ).wait_for()
        if state == "boundary":
            page.locator(".library-graph-canvas .flow-card.boundary").get_by_text(
                "macro non exécutée", exact=False
            ).wait_for()
        if state == "found":
            page.get_by_text("Inféré · heuristique").first.wait_for()
            page.get_by_text("Origine de la valeur", exact=False).first.wait_for()
            page.locator(".library-revision-group").get_by_text(
                "Formule", exact=False
            ).wait_for()
            graph_counts = page.locator(".library-graph-counts").inner_text()
            assert "1 liaison affichée représentant 1 dépendance" in graph_counts
            assert "0 relation interne regroupée" in graph_counts
            assert "0 lien synthétique" in graph_counts
            page.locator("#ui-language").select_option("en")
            english_counts = page.locator(".library-graph-counts").inner_text()
            assert "0 internal relationships grouped" in english_counts
            assert "0 synthetic links" in english_counts
            page.locator("#ui-language").select_option("fr")
            # Changing the language remounts the graph: its cards are drawn one
            # animation frame later and fitted one frame after that.
            page.wait_for_function(
                """() => {
                  const canvas = document.querySelector('.library-graph-canvas');
                  if (!canvas) return false;
                  const zoom = canvas.querySelector(
                    '.react-flow__controls button[aria-label="Agrandir"]'
                  );
                  return !!zoom
                    && canvas.querySelectorAll('.react-flow__node').length > 0
                    && canvas.querySelector('.react-flow__viewport').style.transform
                      !== 'translate(0px, 0px) scale(1)';
                }"""
            )
            assert (
                page.locator(".library-graph-canvas .react-flow__minimap").count() == 0
            )
            assert (
                page.locator(".library-graph-canvas .flow-card.is-selected").count()
                == 0
            )
            if viewport[0] == 390:
                zoom = page.locator(
                    ".library-graph-canvas .react-flow__controls"
                ).get_by_role("button", name="Agrandir")
                for _ in range(3):
                    zoom.click()
                label = page.locator(
                    ".library-graph-canvas .react-flow__edge-text"
                ).first.bounding_box()
                card = page.locator(
                    ".library-graph-canvas .flow-card"
                ).first.bounding_box()
                assert label["x"] + label["width"] / 2 < card["x"] + 100
            assert page.locator(".library-trace-last.is-incomplete").count() == 0
            page.locator(".library-accessible-graph").get_by_text(
                "source-value", exact=False
            ).wait_for()
            page.locator(".library-revision-navigation button").filter(
                has_text="reader.xlsx"
            ).click()
            long_value_card = page.locator(
                '.library-graph-canvas .flow-card[title*="long-node-value-"]'
            )
            assert long_node_value in long_value_card.get_attribute("title")
            value = long_value_card.locator(".flow-value")
            assert (
                value.evaluate("element => getComputedStyle(element).textOverflow")
                == "ellipsis"
            )
            assert long_value_card.evaluate(
                "element => element.scrollWidth <= element.clientWidth"
            )
            assert page.locator(".library-result").count() == 2
            assert page.locator("#library-search-view img").count() == 0
            assert (
                page.locator("#library-search-view")
                .get_by_text('<img src=x onerror="window.injected=true">')
                .count()
                == 2
            )
            page.get_by_label("Sens").select_option("downstream")
            page.wait_for_function(
                """document.querySelector('.library-trace-summary')
                  .innerText.includes('En aval')"""
            )
            assert any(
                "direction=downstream" in path
                for _, path in requests
                if "library/lineage" in path
            )
            assert (
                page.locator(".library-result").nth(0).inner_text()
                != page.locator(".library-result").nth(1).inner_text()
            )
        assert page.evaluate(
            "document.documentElement.scrollWidth <= window.innerWidth"
        ), page.evaluate(
            """() => [...document.querySelectorAll("body *")]
              .filter((element) =>
                element.getBoundingClientRect().right > innerWidth + 1)
              .slice(0, 10)
              .map((element) => ({
                tag: element.tagName,
                className: element.className,
                right: element.getBoundingClientRect().right,
                text: element.innerText?.slice(0, 80),
              }))"""
        )
        if viewport[0] == 390:
            height = page.locator(".library-search-form-row button").evaluate(
                "(el) => el.getBoundingClientRect().height"
            )
            assert round(height) >= 44
        summary = page.locator(".library-trace-summary")
        assert page.evaluate(
            """() => Boolean(document.querySelector('.library-trace-summary')
              .compareDocumentPosition(document.querySelector('.library-search-controls')
              ) & Node.DOCUMENT_POSITION_FOLLOWING)"""
        )
        assert summary.locator("a").is_visible()
        if viewport[0] == 390:
            page.locator(".library-advanced > summary").click()
            main = page.locator(".workspace > main")
            assert (
                summary.evaluate("element => getComputedStyle(element).position")
                != "sticky"
            )
            main.evaluate(
                """main => {
                  const filter = document.querySelector('.library-kind-filter');
                  main.scrollTop += filter.getBoundingClientRect().top
                    - main.getBoundingClientRect().top - 8;
                }"""
            )
            summary_box = summary.bounding_box()
            filter_box = page.locator(".library-kind-filter").bounding_box()
            assert summary_box["y"] + summary_box["height"] <= filter_box["y"] or (
                summary_box["y"] >= filter_box["y"] + filter_box["height"]
            )
            assert page.locator(".library-kind-filter input").first.is_visible()
            page.locator(".library-advanced > summary").click()
            main.evaluate("(element) => element.scrollTo(0, 0)")
        if viewport[0] == 1440:
            assert page.evaluate(
                """() => window.scrollY === 0
                  && document.documentElement.scrollHeight <= innerHeight
                  && document.querySelector('header.top')
                    .getBoundingClientRect().top >= 0"""
            )
        assert not any("/ai/" in path for _, path in requests)
        assert errors == []
        if CAPTURE_DIR:
            CAPTURE_DIR.mkdir(parents=True, exist_ok=True)
            prefix = f"{state}-{viewport[0]}x{viewport[1]}"
            page.locator(".workspace > main").evaluate("(el) => el.scrollTo(0, 0)")
            page.screenshot(path=str(CAPTURE_DIR / f"{prefix}-overview.png"))
            for section in (".library-lineage", ".library-links", ".library-trace"):
                page.evaluate(
                    """(selector) => {
                      const main = document.querySelector(".workspace > main");
                      const target = document.querySelector(selector);
                      main.scrollTop += target.getBoundingClientRect().top
                        - main.getBoundingClientRect().top - 60;
                    }""",
                    section,
                )
                if section == ".library-lineage":
                    heading_top = page.locator("#library-lineage-heading").evaluate(
                        "(el) => el.getBoundingClientRect().top"
                    )
                    assert heading_top >= 48
                page.screenshot(
                    path=str(
                        CAPTURE_DIR
                        / f"{prefix}-{section.removeprefix('.library-')}.png"
                    )
                )
    finally:
        page.close()


@pytest.mark.parametrize("width", [390, 1440])
def test_workspace_menu_recovers_from_library_search(browser, live_library, width):
    _, url, _ = live_library
    page = open_live_search(browser, url, width)
    menu = page.locator("#workspace-menu")
    sidebar = page.locator("#workspace-sidebar")
    main = page.locator(".workspace > main")
    header = page.locator("header.top")
    try:
        menu.click()
        playwright.expect(menu).to_have_attribute("aria-expanded", "true")
        playwright.expect(sidebar).to_be_visible()
        bounds = sidebar.bounding_box()
        assert bounds and bounds["width"] > 0 and bounds["height"] > 0
        assert sidebar.get_by_text("Espaces de travail", exact=True).is_visible()
        if CAPTURE_DIR:
            CAPTURE_DIR.mkdir(parents=True, exist_ok=True)
            page.screenshot(path=str(CAPTURE_DIR / f"workspace-menu-{width}.png"))
        close = page.locator("#workspace-close")
        playwright.expect(close).to_be_visible()
        close.click()
        playwright.expect(menu).to_have_attribute("aria-expanded", "false")
        assert sidebar.is_hidden()
        assert not main.evaluate("element => element.inert")
        assert not header.evaluate("element => element.inert")
        playwright.expect(menu).to_be_focused()

        menu.click()
        page.keyboard.press("Escape")
        playwright.expect(menu).to_have_attribute("aria-expanded", "false")
        assert sidebar.is_hidden()
        assert not main.evaluate("element => element.inert")
        assert not header.evaluate("element => element.inert")
        playwright.expect(menu).to_be_focused()
    finally:
        page.close()


def test_collapsed_desktop_sidebar_state_resets_when_leaving_search(
    browser, live_library
):
    _, url, _ = live_library
    page = browser.new_page(viewport={"width": 1440, "height": 900})
    page.add_init_script("localStorage.setItem('linexcel-sidebar-collapsed', 'true')")
    page.goto(url)
    errors = []
    page.on("pageerror", lambda error: errors.append(str(error)))
    page.locator("#connection[data-state=ok]").wait_for(state="attached")
    page.locator(".library-search-trigger").click()
    menu = page.locator("#workspace-menu")
    sidebar = page.locator("#workspace-sidebar")
    assert sidebar.is_hidden()
    menu.click()
    playwright.expect(menu).to_have_attribute("aria-expanded", "true")
    assert sidebar.is_visible()
    assert "menu-open" in page.locator(".workspace").get_attribute("class")
    page.locator(".library-search-trigger").click()
    assert not errors, errors
    playwright.expect(menu).to_have_attribute("aria-expanded", "false")
    assert sidebar.is_hidden()
    assert not sidebar.evaluate("element => element.classList.contains('is-open')")
    assert not page.locator(".workspace").evaluate(
        "element => element.classList.contains('menu-open')"
    )
    menu.click()
    playwright.expect(menu).to_have_attribute("aria-expanded", "true")
    assert sidebar.is_visible()
    bounds = sidebar.bounding_box()
    assert bounds and bounds["width"] > 0 and bounds["height"] > 0
    assert not errors
    page.close()


def test_expanded_desktop_sidebar_is_announced_after_leaving_search(
    browser, live_library
):
    _, url, _ = live_library
    page = browser.new_page(viewport={"width": 1440, "height": 900})
    page.add_init_script("localStorage.setItem('linexcel-sidebar-collapsed', 'false')")
    page.goto(url)
    errors = []
    page.on("pageerror", lambda error: errors.append(str(error)))
    page.locator("#connection[data-state=ok]").wait_for(state="attached")
    page.locator(".library-search-trigger").click()
    menu = page.locator("#workspace-menu")
    sidebar = page.locator("#workspace-sidebar")
    menu.click()
    playwright.expect(menu).to_have_attribute("aria-expanded", "true")
    page.locator(".library-search-trigger").click()
    assert sidebar.is_visible()
    playwright.expect(menu).to_have_attribute("aria-expanded", "true")
    assert not errors, errors
    page.close()


def test_pin_unpin_and_direction_changes_replace_the_lineage_verdict(browser):
    page = browser.new_page(viewport={"width": 390, "height": 844})
    page.set_default_timeout(6000)
    project_id = "a" * 32
    revision = {
        "projectId": project_id,
        "sha256": "1" * 64,
        "id": f"{project_id}:{'1' * 64}",
    }
    pinned = {"value": True}
    requests = []
    link = {
        "id": "link-1",
        "bookKey": "target.xlsx",
        "filename": "target.xlsx",
        "relationshipPath": "target.xlsx",
        "reference": "'[target.xlsx]Sheet'!A1",
        "sourceRevision": revision,
        "sourceNode": "Sheet!A1",
        "status": "pinned",
        "pin": {"projectId": project_id, "sha256": revision["sha256"]},
        "targetRevision": revision,
        "candidates": [
            {
                "id": revision["id"],
                "projectId": project_id,
                "sha256": revision["sha256"],
            }
        ],
        "stalePin": False,
    }

    def handle(route):
        url = route.request.url
        if url.endswith(("app-graph.js", "app-graph.css")):
            asset = APP.parent / url.rsplit("/", 1)[-1]
            route.fulfill(
                body=asset.read_text(encoding="utf-8"),
                content_type="text/css"
                if asset.suffix == ".css"
                else "application/javascript",
            )
            return
        path = url.split("/mounted/", 1)[-1]
        requests.append((route.request.method, path))
        if not path:
            route.fulfill(
                body=APP.read_text(encoding="utf-8"), content_type="text/html"
            )
            return
        if path == "api/config":
            body = {
                "limits": {"memoryMb": 1024, "uploadMb": 64, "retentionDays": 7},
                "uploads": {"chunkBytes": 8388608},
            }
        elif path == "api/projects":
            body = {
                "projects": [
                    {"id": project_id, "name": "demo.xlsx", "filename": "demo.xlsx"}
                ]
            }
        elif path == "api/library/attachments":
            body = {"attachments": []}
        elif path.startswith("api/library/status"):
            body = {
                "buildState": {"status": "ready"},
                "stale": False,
                "revisions": [
                    {
                        "projectId": project_id,
                        "filename": "demo.xlsx",
                        "revision": revision,
                    }
                ],
            }
        elif path.startswith("api/library/links"):
            body = {
                "generation": "generation-1",
                "links": [
                    {
                        **link,
                        "status": "pinned" if pinned["value"] else "ambiguous",
                        "pin": link["pin"] if pinned["value"] else None,
                    }
                ],
                "pagination": {
                    "offset": 0,
                    "limit": 50,
                    "matched": 1,
                    "hasMore": False,
                },
                "coverage": {"complete": True, "capsHit": []},
            }
        elif path.startswith("api/library/search"):
            body = {
                "generation": "generation-1",
                "results": [
                    {
                        "kind": "cell",
                        "filename": "demo.xlsx",
                        "revision": revision,
                        "sheet": "Sheet",
                        "address": "A1",
                        "value": 7,
                        "valueProvenance": "saved_input",
                        "handle": "lx1.root",
                    }
                ],
                "pagination": {
                    "offset": 0,
                    "limit": 50,
                    "matched": 1,
                    "hasMore": False,
                },
                "coverage": {"complete": True, "capsHit": []},
                "trace": {
                    "schemaVersion": "linexcel.search.v1",
                    "tool": "search_catalog",
                    "terms": ["7"],
                    "normalization": (
                        "NFD, casefold, remove combining marks; word tokens; AND"
                    ),
                    "scope": {"kinds": ["cell"]},
                    "revisions": [revision],
                    "generation": "generation-1",
                    "backend": "fts5",
                    "counts": {"eligibleEntries": 1, "matched": 1, "returned": 1},
                    "durationMs": 1,
                    "complete": True,
                    "capsHit": [],
                },
            }
        elif path.startswith("api/library/lineage"):
            direction = "downstream" if "direction=downstream" in path else "upstream"
            is_complete = pinned["value"]
            body = {
                "nodes": [
                    {
                        "id": "n1",
                        "filename": "demo.xlsx",
                        "projectId": project_id,
                        "revision": revision,
                        "sheet": "Sheet",
                        "address": "A1",
                        "kind": "input",
                        "value": 7,
                        "valueProvenance": "saved_input",
                    }
                ],
                "edges": [],
                "boundaries": []
                if is_complete
                else [
                    {
                        "node": "n1",
                        "reason": "ambiguous_external",
                        "relationshipPath": "target.xlsx",
                    }
                ],
                "coverage": {
                    "complete": is_complete,
                    "exhaustive": True,
                    "boundaries": [] if is_complete else ["ambiguous_external"],
                    "capsHit": [],
                },
                "trace": {
                    "schemaVersion": "linexcel.lineage.v1",
                    "tool": "directed_lineage",
                    "direction": direction,
                    "generation": "generation-1",
                    "revisions": [revision],
                    "limits": {"depth": 20},
                    "counts": {"nodes": 1, "edges": 0},
                    "complete": is_complete,
                    "exhaustive": True,
                    "capsHit": [],
                },
            }
        elif path.startswith("api/library/pins/") and route.request.method == "DELETE":
            pinned["value"] = False
            body = {"link": {**link, "status": "ambiguous", "pin": None}}
        else:
            route.fulfill(status=404, json={"message": "unknown route"})
            return
        route.fulfill(body=json.dumps(body), content_type="application/json")

    page.route("**/*", handle)
    try:
        page.goto("http://localhost/mounted/")
        page.wait_for_function(
            "document.querySelector('#connection')?.dataset.state === 'ok'"
        )
        page.locator(".library-search-trigger").click()
        page.locator("#library-search-query").fill("7")
        page.get_by_role("button", name="Rechercher", exact=True).last.click()
        page.get_by_role(
            "button", name="Afficher la piste pour demo.xlsx Sheet!A1"
        ).click()
        page.locator(".library-verdict.is-complete").wait_for()
        page.get_by_role("button", name="Retirer l’épingle").click()
        page.locator(".library-verdict.is-incomplete").wait_for()
        assert page.locator(".library-verdict.is-complete").count() == 0
        page.get_by_label("Sens").select_option("downstream")
        playwright.expect(page.locator(".library-trace-summary")).to_contain_text(
            "En aval"
        )
        assert any(
            "direction=downstream" in path
            for _, path in requests
            if "library/lineage" in path
        )
    finally:
        page.close()


def test_failed_search_clears_previous_result_and_records_error(browser):
    page = browser.new_page(viewport={"width": 390, "height": 844})
    page.set_default_timeout(6000)
    project_id = "a" * 32
    revision = {
        "projectId": project_id,
        "sha256": "1" * 64,
        "id": f"{project_id}:{'1' * 64}",
    }

    def handle(route):
        url = route.request.url
        if url.endswith(("app-graph.js", "app-graph.css")):
            asset = APP.parent / url.rsplit("/", 1)[-1]
            route.fulfill(
                body=asset.read_text(encoding="utf-8"),
                content_type="text/css"
                if asset.suffix == ".css"
                else "application/javascript",
            )
            return
        path = url.split("/mounted/", 1)[-1]
        if not path:
            route.fulfill(
                body=APP.read_text(encoding="utf-8"), content_type="text/html"
            )
            return
        if path == "api/config":
            body = {
                "limits": {"memoryMb": 1024, "uploadMb": 64, "retentionDays": 7},
                "uploads": {"chunkBytes": 8388608},
            }
        elif path == "api/projects":
            body = {"projects": []}
        elif path == "api/library/attachments":
            body = {"attachments": []}
        elif path.startswith("api/library/status"):
            body = {"buildState": {"status": "ready"}, "stale": False, "revisions": []}
        elif path.startswith("api/library/links"):
            body = {
                "links": [],
                "pagination": {
                    "offset": 0,
                    "limit": 50,
                    "matched": 0,
                    "hasMore": False,
                },
                "coverage": {"complete": True, "capsHit": []},
            }
        elif path.startswith("api/library/search") and "q=fail" in path:
            route.fulfill(
                status=400, json={"error": {"message": "Query exceeds query_chars"}}
            )
            return
        elif path.startswith("api/library/search"):
            body = {
                "generation": "generation-1",
                "results": [
                    {
                        "kind": "cell",
                        "filename": "demo.xlsx",
                        "revision": revision,
                        "sheet": "Sheet",
                        "address": "A1",
                        "value": 7,
                        "valueProvenance": "saved_input",
                        "handle": "lx1.root",
                    }
                ],
                "pagination": {
                    "offset": 0,
                    "limit": 50,
                    "matched": 1,
                    "hasMore": False,
                },
                "coverage": {"complete": True, "capsHit": []},
                "trace": {
                    "schemaVersion": "linexcel.search.v1",
                    "tool": "search_catalog",
                    "terms": ["ok"],
                    "normalization": (
                        "NFD, casefold, remove combining marks; word tokens; AND"
                    ),
                    "scope": {"kinds": ["cell"]},
                    "revisions": [revision],
                    "generation": "generation-1",
                    "backend": "fts5",
                    "counts": {"eligibleEntries": 1, "matched": 1, "returned": 1},
                    "durationMs": 1,
                    "complete": True,
                    "capsHit": [],
                },
            }
        else:
            route.fulfill(status=404, json={"message": "unknown route"})
            return
        route.fulfill(body=json.dumps(body), content_type="application/json")

    page.route("**/*", handle)
    try:
        page.goto("http://localhost/mounted/")
        page.wait_for_function(
            "document.querySelector('#connection')?.dataset.state === 'ok'"
        )
        page.locator(".library-search-trigger").click()
        query = page.locator("#library-search-query")
        query.fill("ok")
        page.get_by_role("button", name="Rechercher", exact=True).last.click()
        page.get_by_text("demo.xlsx", exact=False).wait_for()
        query.fill("fail")
        assert page.locator(".library-result").count() == 0
        page.get_by_role("button", name="Rechercher", exact=True).last.click()
        page.get_by_role("alert").get_by_text(
            "requête est trop longue", exact=False
        ).wait_for()
        assert page.locator(".library-result").count() == 0
        assert "Échec" in page.locator(".library-trace-summary").inner_text()
    finally:
        page.close()


def test_failed_scoped_import_is_cleaned_through_attachment_route(browser):
    page = browser.new_page(viewport={"width": 390, "height": 844})
    page.set_default_timeout(6000)
    removed = []

    def handle(route):
        url = route.request.url
        if url.endswith(("app-graph.js", "app-graph.css")):
            asset = APP.parent / url.rsplit("/", 1)[-1]
            route.fulfill(
                body=asset.read_text(encoding="utf-8"),
                content_type="text/css"
                if asset.suffix == ".css"
                else "application/javascript",
            )
            return
        path = url.split("/mounted/", 1)[-1]
        if not path:
            route.fulfill(
                body=APP.read_text(encoding="utf-8"), content_type="text/html"
            )
            return
        if path == "api/config":
            body = {
                "limits": {"memoryMb": 1024, "uploadMb": 64, "retentionDays": 7},
                "uploads": {"chunkBytes": 8388608},
            }
        elif path == "api/projects":
            body = {"projects": []}
        elif path == "api/library/attachments":
            body = {"attachments": []}
        elif path.startswith("api/library/status"):
            body = {"buildState": {"status": "ready"}, "stale": False, "revisions": []}
        elif path.startswith("api/library/links"):
            body = {
                "links": [],
                "pagination": {
                    "offset": 0,
                    "limit": 50,
                    "matched": 0,
                    "hasMore": False,
                },
                "coverage": {"complete": True, "capsHit": []},
            }
        elif path == "api/uploads" and route.request.method == "POST":
            body = {"upload": {"id": "upload-1", "chunkBytes": 8388608}}
        elif path.startswith("api/uploads/upload-1/files/"):
            route.fulfill(status=200, json={"upload": {"id": "upload-1"}})
            return
        elif path == "api/uploads/upload-1/complete":
            body = {
                "project": {
                    "id": "c" * 32,
                    "filename": "broken.xlsx",
                    "searchScopeId": "upload-1",
                },
                "task": {
                    "id": "task-1",
                    "status": "failed",
                    "error": {"message": "File is not a zip file"},
                },
            }
        elif (
            path == "api/library/attachments/upload-1"
            and route.request.method == "DELETE"
        ):
            removed.append(path)
            body = {}
        else:
            route.fulfill(status=404, json={"message": "unknown route"})
            return
        route.fulfill(body=json.dumps(body), content_type="application/json")

    page.route("**/*", handle)
    try:
        page.goto("http://localhost/mounted/")
        page.wait_for_function(
            "document.querySelector('#connection')?.dataset.state === 'ok'"
        )
        page.locator(".library-search-trigger").click()
        page.locator(".library-advanced > summary").click()
        page.locator("#library-attach-file").set_input_files(
            {
                "name": "broken.xlsx",
                "mimeType": (
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                ),
                "buffer": b"PK\x03\x04broken",
            }
        )
        page.get_by_role("alert").get_by_text("endommagé", exact=False).wait_for()
        assert removed == ["api/library/attachments/upload-1"]
        assert "Excel" in page.locator(".library-trace-summary").inner_text()
    finally:
        page.close()


def test_scoped_attachment_waits_for_catalog_before_loading_links(browser):
    page = browser.new_page(viewport={"width": 390, "height": 844})
    page.set_default_timeout(6000)
    project_id = "a" * 32
    revision = {
        "projectId": project_id,
        "sha256": "1" * 64,
        "id": f"{project_id}:{'1' * 64}",
    }
    scoped_status_calls = {"count": 0}
    scoped_link_calls = {"pending": 0, "ready": 0}
    requests = []

    def handle(route):
        url = route.request.url
        if url.endswith(("app-graph.js", "app-graph.css")):
            asset = APP.parent / url.rsplit("/", 1)[-1]
            route.fulfill(
                body=asset.read_text(encoding="utf-8"),
                content_type="text/css"
                if asset.suffix == ".css"
                else "application/javascript",
            )
            return
        path = url.split("/mounted/", 1)[-1]
        requests.append((route.request.method, path))
        if not path:
            route.fulfill(
                body=APP.read_text(encoding="utf-8"), content_type="text/html"
            )
            return
        if path == "api/config":
            body = {
                "limits": {"memoryMb": 1024, "uploadMb": 64, "retentionDays": 7},
                "uploads": {"chunkBytes": 8388608},
            }
        elif path == "api/projects":
            body = {"projects": []}
        elif path == "api/library/attachments":
            body = {"attachments": []}
        elif path.startswith("api/library/status"):
            if "scope=scope-1" not in path:
                body = {"buildState": {"status": "ready"}, "revisions": []}
            else:
                scoped_status_calls["count"] += 1
                state = "building" if scoped_status_calls["count"] < 5 else "ready"
                body = {
                    "buildState": {"status": state, "scope": "scope-1"},
                    "stale": state == "building",
                    "revisions": [
                        {
                            "projectId": project_id,
                            "filename": "attached.xlsx",
                            "revision": revision,
                        }
                    ],
                    "coverage": {
                        "complete": state == "ready",
                        "capsHit": []
                        if state == "ready"
                        else ["catalog_refresh_pending"],
                    },
                }
        elif path.startswith("api/library/links"):
            if "scope=scope-1" in path and scoped_status_calls["count"] < 5:
                scoped_link_calls["pending"] += 1
                route.fulfill(
                    status=409,
                    json={"error": {"message": "Catalog building; retry lookup"}},
                )
                return
            if "scope=scope-1" in path:
                scoped_link_calls["ready"] += 1
            body = {
                "links": [],
                "pagination": {"offset": 0, "limit": 50, "hasMore": False},
                "coverage": {"complete": True, "capsHit": []},
            }
        elif path == "api/uploads" and route.request.method == "POST":
            body = {"upload": {"id": "upload-1", "chunkBytes": 8388608}}
        elif path.startswith("api/uploads/upload-1/files/"):
            route.fulfill(status=200, json={"upload": {"id": "upload-1"}})
            return
        elif path == "api/uploads/upload-1/complete":
            body = {
                "project": {
                    "id": project_id,
                    "filename": "attached.xlsx",
                    "searchScopeId": "scope-1",
                    "searchScopeExpiresAt": 2000000000,
                },
                "task": {"id": "task-1", "status": "succeeded"},
            }
        else:
            route.fulfill(status=404, json={"message": "unknown route"})
            return
        route.fulfill(body=json.dumps(body), content_type="application/json")

    page.route("**/*", handle)
    try:
        page.goto("http://localhost/mounted/")
        page.wait_for_function(
            "document.querySelector('#connection')?.dataset.state === 'ok'"
        )
        page.locator(".library-search-trigger").click()
        page.locator(".library-advanced > summary").click()
        page.locator("#library-attach-file").set_input_files(
            {
                "name": "attached.xlsx",
                "mimeType": (
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                ),
                "buffer": b"PK\x03\x04test",
            }
        )
        page.locator(".library-attachment-actions button").first.wait_for()
        # While status reports "building", links must stay deferred and never fetch.
        playwright.expect(page.locator(".library-catalog-state")).to_contain_text(
            "Mise à jour en cours", timeout=15000
        )
        playwright.expect(page.locator(".library-links")).to_contain_text(
            "Les liens apparaîtront lorsque l’indexation sera terminée.",
            timeout=15000,
        )
        # Wait for the actual ready UI state rather than a fixed wall-clock loop.
        playwright.expect(page.locator(".library-catalog-state")).to_contain_text(
            "À jour", timeout=25000
        )
        playwright.expect(page.locator(".library-links")).to_contain_text(
            "Aucun lien dans cette portée.", timeout=25000
        )
        assert scoped_status_calls["count"] >= 5
        assert scoped_link_calls == {"pending": 0, "ready": 1}
        assert not any(
            method == "DELETE" and "api/library/attachments/scope-1" in path
            for method, path in requests
        )
        assert page.locator(".library-attachment-actions button").count() == 2
        assert page.get_by_role("alert").count() == 0
    finally:
        page.close()


def test_library_lineage_minimap_drag_pans_large_desktop_graph(browser):
    """Desktop graphs with 15+ nodes render the MiniMap and support dragging it."""
    page = browser.new_page(viewport={"width": 1440, "height": 900})
    page.set_default_timeout(6000)
    errors = []
    page.on("pageerror", lambda error: errors.append(error.stack or str(error)))
    revisions = [
        {
            "projectId": f"{index:032x}",
            "sha256": f"{index + 1:064x}",
            "id": f"{index:032x}:{index + 1:064x}",
        }
        for index in range(1, 17)
    ]
    nodes = [
        {
            "id": f"node-{index}",
            "filename": f"book-{index:02d}.xlsx",
            "projectId": rev["projectId"],
            "revision": rev,
            "sheet": "S",
            "address": f"A{index}",
            "kind": "input" if index == 1 else "formula",
            "value": index * 10,
        }
        for index, rev in enumerate(revisions, start=1)
    ]
    edges = [
        {
            "source": f"node-{index + 1}",
            "target": f"node-{index}",
            "kind": "cell_reference",
        }
        for index in range(1, len(nodes))
    ]
    hit = {
        "kind": "cell",
        "filename": "book-16.xlsx",
        "revision": revisions[-1],
        "sheet": "S",
        "address": "A16",
        "value": 160,
        "valueProvenance": "saved_cache",
        "labels": [],
        "formula": "=A15+10",
        "handle": "lx1.large",
    }

    def handle(route):
        url = route.request.url
        if url.endswith(("app-graph.js", "app-graph.css")):
            asset = APP.parent / url.rsplit("/", 1)[-1]
            route.fulfill(
                body=asset.read_text(encoding="utf-8"),
                content_type="text/css"
                if asset.suffix == ".css"
                else "application/javascript",
            )
            return
        path = url.split("/mounted/", 1)[-1]
        if not path:
            route.fulfill(
                body=APP.read_text(encoding="utf-8"), content_type="text/html"
            )
            return
        if path == "api/config":
            body = {
                "limits": {"memoryMb": 1024, "uploadMb": 64, "retentionDays": 7},
                "uploads": {"chunkBytes": 8388608},
            }
        elif path == "api/projects":
            body = {"projects": []}
        elif path == "api/library/attachments":
            body = {"attachments": []}
        elif path.startswith("api/library/status"):
            body = {
                "buildState": {"status": "ready"},
                "stale": False,
                "revisions": [
                    {
                        "projectId": rev["projectId"],
                        "filename": f"book-{index:02d}.xlsx",
                        "revision": rev,
                    }
                    for index, rev in enumerate(revisions, start=1)
                ],
            }
        elif path.startswith("api/library/links"):
            body = {"links": []}
        elif path.startswith("api/library/search"):
            body = {
                "results": [hit],
                "generation": "generation-large",
                "pagination": {
                    "offset": 0,
                    "limit": 50,
                    "matched": 1,
                    "hasMore": False,
                },
                "coverage": {"complete": True, "capsHit": []},
                "trace": {
                    "schemaVersion": "linexcel.search.v1",
                    "tool": "search_catalog",
                    "terms": ["book"],
                    "normalization": "NFD fold; word tokens; AND",
                    "scope": {"project": None, "revision": None, "kinds": ["cell"]},
                    "revisions": revisions,
                    "generation": "generation-large",
                    "backend": "fts5",
                    "counts": {"eligibleEntries": 16, "matched": 1, "returned": 1},
                    "capsHit": [],
                    "durationMs": 5,
                    "complete": True,
                },
            }
        elif path.startswith("api/library/lineage"):
            body = {
                "nodes": nodes,
                "edges": edges,
                "boundaries": [{"nodeId": "node-1", "reason": "input_constant"}],
                "coverage": {
                    "complete": True,
                    "exhaustive": True,
                    "boundaries": ["input_constant"],
                    "capsHit": [],
                    "nodesReturned": len(nodes),
                    "edgesReturned": len(edges),
                },
                "trace": {
                    "schemaVersion": "linexcel.lineage.v1",
                    "direction": "upstream",
                    "generation": "generation-large",
                    "revisions": revisions,
                    "counts": {"nodes": len(nodes), "edges": len(edges)},
                    "durationMs": 6,
                    "capsHit": [],
                    "complete": True,
                },
            }
        else:
            route.fulfill(status=404, json={"message": "unknown route"})
            return
        route.fulfill(body=json.dumps(body), content_type="application/json")

    page.route("**/*", handle)
    try:
        page.goto("http://localhost/mounted/")
        page.wait_for_function(
            "document.querySelector('#connection')?.dataset.state === 'ok'"
        )
        page.locator(".library-search-trigger").click()
        page.locator("#library-search-query").fill("book")
        page.get_by_role("button", name="Rechercher", exact=True).last.click()
        page.get_by_role(
            "button", name="Afficher la piste pour book-16.xlsx S!A16"
        ).first.click()
        page.locator(".library-verdict").wait_for()
        page.wait_for_function(
            """() => {
              const canvas = document.querySelector('.library-graph-canvas');
              const minimap = canvas?.querySelector('.react-flow__minimap');
              if (!minimap) return false;
              const drawn = minimap.querySelectorAll(
                '.react-flow__minimap-node'
              ).length;
              return minimap.querySelector('title')?.textContent === 'Carte du graphe'
                && drawn === 16
                && drawn === canvas.querySelectorAll('.react-flow__node').length
                && canvas.querySelector('.react-flow__viewport').style.transform
                  !== 'translate(0px, 0px) scale(1)';
            }"""
        )
        minimap = page.locator(".library-graph-canvas .react-flow__minimap")
        minimap_box = minimap.bounding_box()
        for node in minimap.locator(".react-flow__minimap-node").all():
            node_box = node.bounding_box()
            assert node_box["x"] >= minimap_box["x"]
            assert node_box["x"] + node_box["width"] <= (
                minimap_box["x"] + minimap_box["width"] + 1
            )
            assert node_box["y"] >= minimap_box["y"]
            assert node_box["y"] + node_box["height"] <= (
                minimap_box["y"] + minimap_box["height"] + 1
            )
        zoom = page.locator(".library-graph-canvas .react-flow__controls").get_by_role(
            "button", name="Agrandir"
        )
        for _ in range(3):
            zoom.click()
        svg = minimap.locator("svg")
        drag_state = svg.evaluate(
            """element => {
              const path = element.querySelector('.react-flow__minimap-mask');
              const match = [...path.getAttribute('d').matchAll(
                /M([-\\d.]+),([-\\d.]+)h([-\\d.]+)v([-\\d.]+)/g
              )][1];
              const point = element.createSVGPoint();
              point.x = Number(match[1]) + Number(match[3]) / 2;
              point.y = Number(match[2]) + Number(match[4]) / 2;
              const center = point.matrixTransform(element.getScreenCTM());
              return {
                x: center.x,
                y: center.y,
                maskX: Number(match[1]),
                svgWidth: element.getBoundingClientRect().width,
                viewBoxWidth: element.viewBox.baseVal.width,
              };
            }"""
        )
        page.mouse.move(drag_state["x"], drag_state["y"])
        page.mouse.down()
        page.mouse.move(drag_state["x"] + 20, drag_state["y"], steps=4)
        page.mouse.up()
        after_mask_x = svg.evaluate(
            """element => Number([...element.querySelector(
              '.react-flow__minimap-mask'
            ).getAttribute('d').matchAll(/M([-\\d.]+),([-\\d.]+)h/g)][1][1])"""
        )
        moved_pixels = (
            (after_mask_x - drag_state["maskX"])
            * drag_state["svgWidth"]
            / drag_state["viewBoxWidth"]
        )
        assert 15 <= moved_pixels <= 25, moved_pixels
        assert errors == []
    finally:
        page.close()
