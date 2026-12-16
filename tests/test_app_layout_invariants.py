"""Layout invariants of the application, on a real imported workbook.

At 1440x900, 824x768 and 390x844, for Welcome, the rail, the workbook dialog,
each settings section and each view in each of its states, every visible button,
link, field, select, summary and tab can be hit at its centre: the element found
there is the control or one of its descendants. The document never scrolls
sideways, and outside a phone it is never taller than the viewport. On a phone
every such control is at least 44 px wide and 44 px tall.
"""

import base64
import json
import os
import threading
from socketserver import ThreadingMixIn
from wsgiref.simple_server import WSGIRequestHandler, WSGIServer, make_server

import pytest
from conftest import build_lineage_workbook
from graph_test_helpers import open_rail, open_workbooks
from test_web import request, wait
from test_web import workbook as small_workbook

from linexcel.web import create_app

playwright = pytest.importorskip("playwright.sync_api")

VIEWPORTS = {"desktop": (1440, 900), "tablet": (824, 768), "phone": (390, 844)}
# Each view, and the control that opens each of its states.
VIEWS = {
    "graph": ["#graph-neighborhood", "#graph-build", "#graph-list-mode"],
    "data": ["#pane-grid", "#pane-captures"],
    "health": [None],
}
SECTIONS = ["limits", "ai", "backup", "health"]

# (viewport, state, control) -> reason. One line each.
EXCEPTIONS = {
    (
        "phone",
        f"graph {mode}",
        'a "React Flow attribution"',
    ): "the link the library asks to keep"
    for mode in VIEWS["graph"]
}

# Visible controls of a scope, each scrolled into view and probed at its centre.
PROBE = """([scope, phone]) => {
  const root = document.querySelector(scope);
  const selector = 'button,a[href],input:not([type=hidden]):not([type=file]),'
    + 'select,textarea,summary,[role=tab]';
  const name = e => {
    if (e.id) return e.tagName.toLowerCase() + '#' + e.id;
    const label = (e.getAttribute('aria-label') || e.textContent || e.value || '')
      .trim().replace(/\\s+/g, ' ').slice(0, 40);
    const kind = [...e.classList].slice(0, 2).map(c => '.' + c).join('');
    return e.tagName.toLowerCase() + kind + ' "' + label + '"';
  };
  const problems = [];
  let checked = 0;
  for (const control of root.querySelectorAll(selector)) {
    if (!control.checkVisibility({opacityProperty: true, visibilityProperty: true}))
      continue;
    let box = control.getBoundingClientRect();
    // Visually hidden on purpose (skip links, screen-reader labels).
    if (box.width <= 2 || box.height <= 2) continue;
    checked += 1;
    control.scrollIntoView({block: 'center', inline: 'center'});
    box = control.getBoundingClientRect();
    const x = box.left + box.width / 2, y = box.top + box.height / 2;
    const found = document.elementFromPoint(x, y);
    if (!found || !(found === control || control.contains(found)))
      problems.push([name(control), 'covered by ' + (found ? name(found) : 'nothing')]);
    if (phone && (box.width < 44 || box.height < 44))
      problems.push([name(control),
        'smaller than 44 px: ' + Math.round(box.width) + 'x' + Math.round(box.height)]);
  }
  const overflow = document.documentElement.scrollWidth - innerWidth;
  if (overflow > 0)
    problems.push(['document', 'overflows sideways by ' + overflow + ' px']);
  // On a desktop each panel scrolls on its own: the page itself never does.
  const taller = document.documentElement.scrollHeight - innerHeight;
  if (!phone && taller > 0)
    problems.push(['document', 'taller than the viewport by ' + taller + ' px']);
  return {problems, checked};
}"""


@pytest.fixture(scope="module")
def browser():
    with playwright.sync_playwright() as driver:
        instance = driver.chromium.launch(
            channel=os.environ.get("LINEXCEL_BROWSER_CHANNEL") or None
        )
        yield instance
        instance.close()


@pytest.fixture(scope="module")
def live_app(tmp_path_factory):
    app = create_app(
        tmp_path_factory.mktemp("layout") / "data", resolve_user=lambda env: "alice"
    )

    class Server(ThreadingMixIn, WSGIServer):
        daemon_threads = True

    class Handler(WSGIRequestHandler):
        def log_message(self, *args):
            pass

    server = make_server(
        "127.0.0.1", 0, app, server_class=Server, handler_class=Handler
    )
    thread = threading.Thread(target=server.serve_forever, daemon=True)
    thread.start()
    workbook = {
        "name": "lineage.xlsx",
        "data": base64.b64encode(build_lineage_workbook()).decode(),
    }
    # An operator's sidebar holds several workspaces, one with a long name:
    # with the import form open it is taller than a desktop screen.
    for name in (
        "Revue trimestrielle consolidée du groupe, avec un nom assez long pour "
        "occuper plusieurs lignes de la barre latérale",
        "Budget",
        "Prévisions",
        "Trésorerie",
    ):
        code, body, _ = request(
            app, "POST", "/api/projects", {"workbook": small_workbook(), "name": name}
        )
        assert code == 200, body
        assert wait(app.store, json.loads(body)["task"]["id"])["status"] == "succeeded"
    code, body, _ = request(app, "POST", "/api/projects", {"workbook": workbook})
    assert code == 200, body
    imported = json.loads(body)
    assert wait(app.store, imported["task"]["id"])["status"] == "succeeded"
    yield f"http://127.0.0.1:{server.server_port}", imported["project"]["id"]
    server.shutdown()
    thread.join(5)
    server.server_close()
    app.close()


def _page(browser, live_app, viewport, language="fr"):
    url, project = live_app
    width, height = VIEWPORTS[viewport]
    page = browser.new_page(viewport={"width": width, "height": height})
    errors = []
    page.on("pageerror", lambda error: errors.append(str(error)))
    page.goto(f"{url}/?project={project}&lang={language}")
    page.locator("#project-title").get_by_text("lineage").wait_for()
    page.locator("#connection[data-state='ok']").wait_for(state="attached")
    return page, errors


def _settle(page):
    page.evaluate(
        "() => new Promise(r => requestAnimationFrame(() => requestAnimationFrame(r)))"
    )
    page.wait_for_timeout(250)  # Transitions of 150-240 ms end before probing.


def _problems(page, viewport, state, scope):
    _settle(page)
    found = page.evaluate(PROBE, [scope, viewport == "phone"])
    assert found["checked"] >= 3, (viewport, state)  # The probe saw the state.
    return {
        (viewport, state, control): problem
        for control, problem in found["problems"]
        if (viewport, state, control) not in EXCEPTIONS
    }


@pytest.mark.parametrize("viewport", list(VIEWPORTS))
def test_welcome_rail_workbooks_and_settings_controls_can_be_hit(
    browser, live_app, viewport
):
    page, errors = _page(browser, live_app, viewport)
    try:
        problems = {}
        open_rail(page)
        problems |= _problems(page, viewport, "rail", "#workspace-sidebar")
        page.locator("#tab-graph").click()  # A narrow rail closes on a choice.
        problems |= _problems(page, viewport, "header", "header.top")
        open_workbooks(page, importing=True)
        problems |= _problems(page, viewport, "workbooks", "#workbooks")
        page.locator("#workbooks-close").click()
        page.locator("#settings-open").click()
        for section in SECTIONS:
            page.locator(f"#settings [data-settings='{section}']").click()
            page.locator(f"#settings-{section}").wait_for()
            if section == "health":
                page.locator("#health-check").click()
                page.locator("#health-status p").first.wait_for()
            problems |= _problems(page, viewport, f"settings {section}", "#settings")
        page.evaluate("localStorage.removeItem('linexcel-project')")
        page.goto(live_app[0])
        page.locator("#welcome-projects button").first.wait_for()
        problems |= _problems(page, viewport, "welcome", "body")
        assert problems == {}
        assert errors == []
    finally:
        page.close()


@pytest.mark.parametrize("language", ["fr", "en"])
@pytest.mark.parametrize("viewport", list(VIEWPORTS))
def test_every_view_of_a_workbook_keeps_its_controls_reachable(
    browser, live_app, viewport, language
):
    page, errors = _page(browser, live_app, viewport, language)
    try:
        problems = {}
        for view, states in VIEWS.items():
            page.locator(f"#tab-{view}").click()
            page.locator(f"#view-{view}").wait_for()
            for opener in states:
                if opener:
                    page.locator(opener).click()
                    playwright.expect(page.locator(opener)).to_have_attribute(
                        "aria-pressed", "true"
                    )
                if opener in {"#graph-neighborhood", "#graph-build"}:
                    page.locator("#graph-canvas .react-flow__node").first.wait_for()
                state = f"{view} {opener}" if opener else view
                problems |= _problems(page, viewport, state, "body")
        # A calculated cell, with a step and the evidence open.
        page.locator("#tab-graph").click()
        page.locator("#graph-neighborhood").click()
        page.locator("#graph-search").fill("Summary!B2")
        page.locator("#graph-results [data-related='Summary!B2']").click()
        step = page.locator("#graph-calculation-steps .step-card")
        step.first.wait_for()
        step.first.locator("summary").click()
        page.locator(".inspector-evidence > summary").click()
        problems |= _problems(page, viewport, "calculated cell", "#graph-preview")
        page.locator("#graph-add-report").click()
        page.locator("#report-open").click()
        page.locator("#report-cells li").wait_for()
        problems |= _problems(page, viewport, "report", "#report-dialog")
        assert problems == {}
        assert errors == []
    finally:
        page.close()
