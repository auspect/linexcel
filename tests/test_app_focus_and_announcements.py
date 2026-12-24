"""What the lineage view tells someone who does not see it change, and where
it leaves the keyboard.

The page draws a part again when its content changes. Three things follow for
a keyboard and for a screen reader, and each is held here:

- the control that holds the focus stays the same element, or the focus goes
  to a named place, never to the top of the page;
- what changes away from the focus (the results of a search, the cell chosen,
  what a recalculation found) is said once in `#announcer`;
- a part that did not change is not written again: its text is not read twice,
  and the English page translates what changed, not the whole page.

Counts and states only, never a duration.
"""

import json
import re

import pytest
import test_app_layout_invariants as layout
from test_app_short_windows import open_cell

playwright = pytest.importorskip("playwright.sync_api")
browser = layout.browser
live_app = layout.live_app

WATCHED = "{childList: true, characterData: true, subtree: true}"
# Everything `#announcer` was given, in order.
LISTEN = f"""() => {{
  window.__said = [];
  const region = document.querySelector('#announcer');
  new MutationObserver(() => {{
    if (region.textContent) window.__said.push(region.textContent);
  }}).observe(region, {WATCHED});
}}"""
# How many times the status of the connection was written.
COUNT_WRITES = f"""() => {{
  window.__walks = [];
  window.__written = 0;
  new MutationObserver(records => {{ window.__written += records.length; }})
    .observe(document.querySelector('#connection'), {WATCHED});
}}"""
# Each walk of text nodes the page starts, by its root.
COUNT_WALKS = """
  window.__walks = [];
  const walker = document.createTreeWalker.bind(document);
  document.createTreeWalker = (root, ...rest) => {
    window.__walks.push(root === document.body ? 'page' : root.nodeName);
    return walker(root, ...rest);
  };
"""
FOCUS = "document.activeElement.id || document.activeElement.tagName"
# WCAG contrast of two CSS colours.
CONTRAST = """([first, second]) => {
  const light = colour => colour.match(/[0-9.]+/g).slice(0, 3)
    .map(c => c / 255)
    .map(c => c <= 0.03928 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4)
    .reduce((sum, c, i) => sum + c * [0.2126, 0.7152, 0.0722][i], 0);
  const [a, b] = [light(first), light(second)].sort((x, y) => y - x);
  return (a + 0.05) / (b + 0.05);
}"""
# The colour of the edge of a field and of the page around it.
EDGE = """selector => {
  const field = document.querySelector(selector);
  let around = field.parentElement;
  while (getComputedStyle(around).backgroundColor === 'rgba(0, 0, 0, 0)')
    around = around.parentElement;
  return [
    getComputedStyle(field).borderTopColor,
    getComputedStyle(around).backgroundColor,
  ];
}"""
# What a Windows contrast theme draws where a tint or an inset bar was.
MARKS = """() => {
  const style = (selector, pseudo) =>
    getComputedStyle(document.querySelector(selector), pseudo);
  const icon = style('#graph-fullscreen', '::before');
  const search = document.querySelector('#graph-search');
  search.focus();
  return {
    view: [style('#tab-graph', '::after').content,
      style('#tab-graph', '::after').width],
    other: style('#tab-health', '::after').content,
    segment: [style('#graph-neighborhood', '::after').content,
      style('#graph-neighborhood', '::after').height],
    tab: style('#graph-tab-calculation', '::after').content,
    icon: [icon.forcedColorAdjust,
      icon.backgroundColor !== style('#graph-fullscreen').backgroundColor],
    focus: [getComputedStyle(search).outlineStyle,
      getComputedStyle(search).outlineWidth],
  };
}"""
# The names of the fields of Datasette's filter, and the colours of its button.
FILTER = """form => {
  const fields = '.filter-row select, .filter-row input[type=text]';
  const submit = getComputedStyle(form.querySelector('input[type=submit]'));
  return {
    names: [...form.querySelectorAll(fields)]
      .filter(field => !field.closest('.small-screen-only'))
      .map(field => field.getAttribute('aria-label')
        || (field.labels?.[0]?.textContent ?? '')),
    colours: [submit.color, submit.backgroundColor],
    language: document.documentElement.lang,
  };
}"""
# Whether the welcome card or the line that says a workbook opens was ever shown.
WATCH_OPENING = """
  window.__seen = {welcome: false, opening: false};
  const shown = selector => !!document.querySelector(selector)?.checkVisibility();
  const look = () => {
    if (shown('#welcome')) window.__seen.welcome = true;
    if (shown('.opening-status')) window.__seen.opening = true;
    if (!document.body?.classList.contains('workspace-active'))
      requestAnimationFrame(look);
  };
  requestAnimationFrame(look);
"""


def _said(page, words):
    page.wait_for_function(
        "words => window.__said.some(text => text.includes(words))", arg=words
    )
    return page.evaluate("window.__said")


def _is_config(response):
    return response.url.endswith("/api/config")


def test_a_search_says_what_it_found_and_a_chosen_result_takes_the_focus(
    browser, live_app
):
    page, errors = open_cell(browser, live_app)
    try:
        page.evaluate(LISTEN)
        page.locator("#graph-search").fill("Summary")
        result = page.locator("#graph-results [data-related='Summary!B1']")
        result.wait_for()
        footer = page.locator("#graph-results > p.help").inner_text()
        assert footer.startswith("3 / 3 résultats"), footer
        assert _said(page, "résultats")[-1] == footer
        page.locator("#graph-search").fill("zzzz")
        nothing = "Aucun nœud correspondant."
        assert _said(page, nothing)[-1] == nothing

        page.locator("#graph-search").fill("Summary")
        result.focus()
        page.keyboard.press("Enter")
        title = page.locator("#graph-reader-title")
        playwright.expect(title).to_be_focused()
        playwright.expect(title).to_contain_text("B1")
        said = _said(page, "Cellule sélectionnée")
        assert "Cellule sélectionnée · Summary!B1" in said
        assert errors == []
    finally:
        page.close()


def test_recalculate_keeps_the_focus_and_says_what_it_found(browser, live_app):
    page, errors = open_cell(browser, live_app)
    button = "document.querySelector('#graph-recalculate')"
    try:
        page.evaluate(LISTEN)
        page.evaluate(f"window.__button = {button}")
        page.locator("#graph-recalculate").focus()
        page.keyboard.press("Enter")
        # What the page said from the press on: that it calculates, then, once,
        # what it found. The result of the calculation the page started by
        # itself when the cell was opened may have been said just before.
        page.wait_for_function(
            """started => window.__said.slice(window.__said.indexOf(started) + 1)
              .some(text => text.includes('Résultat Linexcel'))""",
            arg="Recalcul en cours…",
        )
        said = page.evaluate("window.__said")
        after = said[said.index("Recalcul en cours…") + 1 :]
        assert len(after) == 1, said
        assert after[0].startswith("Summary!B2 · Résultat Linexcel : "), said
        # The same button, still focused, usable again, and never `disabled`:
        # a disabled button drops the focus to the top of the page.
        page.wait_for_function(f"() => !{button}.hasAttribute('aria-disabled')")
        assert page.evaluate(
            f"document.activeElement === window.__button"
            f" && window.__button === {button} && !window.__button.disabled"
        )
        assert errors == []
    finally:
        page.close()


def test_the_actions_of_a_record_come_before_its_tabs_and_its_rows_are_one_stop(
    browser, live_app
):
    page, errors = open_cell(browser, live_app)
    try:
        # The list that stands for the graph follows the canvas, before the record.
        order = page.locator("#graph-canvas, #graph-list, #graph-preview")
        assert order.evaluate_all("all => all.map(element => element.id)") == [
            "graph-canvas",
            "graph-list",
            "graph-preview",
        ]
        page.locator("#graph-reader-title").focus()
        stops = []
        for _ in range(5):
            page.keyboard.press("Tab")
            stops.append(page.evaluate(FOCUS))
        assert stops == [
            "graph-recalculate",
            "graph-copy",
            "graph-add-report",
            "graph-tab-calculation",
            "graph-panel-calculation",
        ]

        rows = page.locator(".step-list > .step-card > summary")
        assert rows.count() >= 50
        assert page.locator(".step-list summary[tabindex='0']").count() == 1
        rows.first.focus()
        page.keyboard.press("ArrowDown")
        playwright.expect(rows.nth(1)).to_be_focused()
        page.keyboard.press("End")
        playwright.expect(rows.last).to_be_focused()
        page.keyboard.press("Home")
        playwright.expect(rows.first).to_be_focused()
        page.keyboard.press("Tab")
        assert page.evaluate("!document.activeElement.closest('.step-list')")
        page.keyboard.press("Shift+Tab")
        playwright.expect(rows.first).to_be_focused()
        assert errors == []
    finally:
        page.close()


def test_a_record_names_what_excel_names_and_keeps_an_address_whole(browser, live_app):
    page, errors = open_cell(browser, live_app, language="en")
    try:
        page.locator("#graph-search").fill("Summary!B3")
        page.locator("#graph-results [data-related='Summary!B3']").click()
        playwright.expect(page.locator("#graph-reader-title")).to_contain_text("B3")
        # The rows of this cell, once its own calculation has answered.
        page.locator("#graph-calculation-steps .step-card").first.wait_for()
        names = page.locator(".step-list > .step-card > summary strong")
        playwright.expect(names.filter(has_text="TargetRate")).to_have_count(1)
        text = page.locator("#graph-preview").inner_text()
        assert "TargetRate" in text and "name:*:" not in text
        # WCAG 1.4.12: the spacing a reader may set must not cut an address.
        page.add_style_tag(
            content="* { line-height: 1.5 !important;"
            " letter-spacing: 0.12em !important; word-spacing: 0.16em !important; }"
        )
        cut = names.evaluate_all(
            "all => all.filter(e => e.scrollWidth > e.clientWidth + 1)"
            ".map(e => e.textContent)"
        )
        assert cut == []
        assert errors == []
    finally:
        page.close()


def test_the_english_page_translates_what_changed_and_the_french_page_nothing(
    browser, live_app
):
    url, project = live_app
    for language, button in [("en", "Recalculate"), ("fr", "Recalculer")]:
        page = browser.new_page(viewport={"width": 1440, "height": 900})
        try:
            page.add_init_script(COUNT_WALKS)
            page.goto(f"{url}/?project={project}&node=Summary!B2&lang={language}")
            rows = page.locator("#graph-calculation-steps .step-card")
            rows.first.wait_for()
            page.evaluate("window.__walks = []")
            page.locator("#graph-search").fill("Summary!B1")
            page.locator("#graph-results [data-related='Summary!B1']").click()
            title = page.locator("#graph-reader-title")
            playwright.expect(title).to_contain_text("B1")
            rows.first.wait_for()
            playwright.expect(page.locator("#graph-recalculate")).to_have_text(button)
            walks = page.evaluate("window.__walks")
            # Never the whole page again. In French, the source, no walk at all.
            assert "page" not in walks, walks
            assert bool(walks) == (language == "en"), walks
        finally:
            page.close()


def test_an_idle_page_writes_nothing_and_a_hidden_one_asks_nothing(browser, live_app):
    url, project = live_app
    page = browser.new_page(viewport={"width": 1440, "height": 900})
    asked = []
    page.on(
        "request",
        lambda request: asked.append(request.url) if _is_config(request) else None,
    )
    try:
        page.clock.install()
        page.add_init_script(COUNT_WALKS)
        page.goto(f"{url}/?project={project}&node=Summary!B2&lang=en")
        page.locator("#graph-calculation-steps .step-card").first.wait_for()
        status = page.locator("#connection")
        playwright.expect(status).to_have_text("Server connected")
        page.evaluate(COUNT_WRITES)
        # Three checks of the connection, each answered: the status keeps its text.
        for _ in range(3):
            with page.expect_response(_is_config):
                page.clock.run_for(2000)
        assert page.evaluate("[window.__written, window.__walks.length]") == [0, 0]

        # A tab that is not shown asks nothing; shown again, it asks at once.
        page.evaluate(
            "Object.defineProperty(document, 'hidden',"
            " {configurable: true, get: () => true})"
        )
        before = len(asked)
        page.clock.run_for(10000)
        page.evaluate("1")
        assert len(asked) == before
        with page.expect_response(_is_config):
            page.evaluate(
                "delete document.hidden;"
                " document.dispatchEvent(new Event('visibilitychange'))"
            )
    finally:
        page.close()


def test_a_view_or_a_menu_that_closes_leaves_the_focus_on_a_named_control(
    browser, live_app
):
    page, errors = open_cell(browser, live_app)
    try:
        # Escape in the menu of actions: back to its button.
        actions = page.locator("#project-utilities > summary")
        actions.click()
        page.locator("#backup").focus()
        page.keyboard.press("Escape")
        playwright.expect(actions).to_be_focused()
        assert page.evaluate("!document.querySelector('#project-utilities').open")

        # A control of the Health view opens the lineage view: the focus follows.
        page.locator("#tab-health").click()
        explore = page.locator("[data-explore-sheet]").first
        sheet = explore.get_attribute("data-explore-sheet")
        explore.focus()
        page.keyboard.press("Enter")
        playwright.expect(page.locator("#sheet-filter")).to_be_focused()
        playwright.expect(page.locator("#sheet-filter")).to_have_value(sheet)
        assert errors == []
    finally:
        page.close()


# The lines of a JSON preview that take several rows, and those whose rows
# after the first start left of the first one.
FOLDED = """preview => {
  const lines = [...preview.querySelectorAll('.json-line')].map(line => {
    const text = document.createRange();
    text.selectNodeContents(line);
    const rows = new Map();
    for (const box of text.getClientRects()) {
      if (box.width < 1) continue;
      const row = Math.round(box.top);
      rows.set(row, Math.min(rows.get(row) ?? Infinity, box.left));
    }
    const indent = /^ */.exec(line.textContent)[0].length;
    const letter = parseFloat(getComputedStyle(line).fontSize) * 0.5;
    const [first, ...next] = [...rows.entries()].sort((a, b) => a[0] - b[0])
      .map(([, left]) => left);
    return {text: line.textContent, next, start: first + indent * letter};
  });
  const folded = lines.filter(line => line.next.length);
  return {
    lines: folded.length,
    outside: folded.filter(line => line.next.some(left => left < line.start))
      .map(line => line.text),
  };
}"""


def test_the_health_view_can_be_read_with_the_keyboard_and_hit_with_a_pointer(
    browser, live_app
):
    page, errors = open_cell(browser, live_app)
    try:
        page.locator("#tab-health").click()
        page.locator("#task-list details > summary").first.click()
        preview = page.locator("#task-list pre.json-preview").first
        preview.wait_for()
        # A preview that scrolls takes the focus, or a keyboard cannot reach its end.
        preview.focus()
        playwright.expect(preview).to_be_focused()
        assert preview.get_attribute("aria-label") == "Aperçu JSON"
        # A value too long for the panel goes on inside its own indentation: it
        # started again at the left edge, as if it were another level.
        preview.evaluate("element => { element.style.width = '150px'; }")
        folded = preview.evaluate(FOLDED)
        assert folded["lines"] >= 3 and folded["outside"] == [], folded
        assert isinstance(json.loads(preview.text_content()), dict)
        # WCAG 2.5.8: a disclosure is a target of 24 px at least.
        short = page.locator("#view-health summary").evaluate_all(
            "all => all.filter(e => e.checkVisibility()"
            " && e.getBoundingClientRect().height < 24)"
            ".map(e => e.textContent.trim().slice(0, 40))"
        )
        assert short == []
        assert errors == []
    finally:
        page.close()


def test_the_edge_of_a_field_can_be_seen(browser, live_app):
    """WCAG 1.4.11: 3:1 between the edge of a field and the page around it."""
    page, errors = open_cell(browser, live_app)
    try:
        for field in ["#graph-search", "#graph-sheet", ".graph-depth-control"]:
            colours = page.evaluate(EDGE, field)
            assert page.evaluate(CONTRAST, colours) >= 3, (field, colours)
        assert errors == []
    finally:
        page.close()


def test_a_contrast_theme_keeps_what_tints_and_inset_bars_told(browser, live_app):
    """A Windows contrast theme removes backgrounds and shadows: the chosen
    view, segment and tab keep a bar, an icon drawn as a mask its shape, and a
    field its focus ring."""
    page, errors = open_cell(browser, live_app, forced_colors="active")
    try:
        assert page.evaluate(MARKS) == {
            "view": ['""', "4px"],
            "other": "none",
            "segment": ['""', "3px"],
            "tab": '""',
            "icon": ["none", True],
            "focus": ["solid", "2px"],
        }
        assert errors == []
    finally:
        page.close()


def test_a_refused_import_says_so_until_the_dialog_closes(browser, live_app):
    page, errors = open_cell(browser, live_app)
    try:
        page.locator("#workbook-switch").click()
        status = page.locator("#upload-status")
        playwright.expect(status).to_have_text("Import structurel terminé.")
        page.locator("#import-button").click()
        playwright.expect(page.locator("#message")).to_have_text(
            "Sélectionnez un classeur principal."
        )
        # Not the completion of the workbook that is open, beside a refusal.
        playwright.expect(status).to_have_text("Import non terminé.")
        playwright.expect(page.locator("[data-file-pick='workbook']")).to_be_focused()
        page.locator("#workbooks-close").click()
        page.locator("#workbook-switch").click()
        playwright.expect(status).to_have_text("Import structurel terminé.")
        assert errors == []
    finally:
        page.close()


def test_a_card_or_a_row_chosen_with_the_keyboard_keeps_the_focus(browser, live_app):
    """The list that stands for the graph and the list of cells are drawn again
    when a cell is chosen in them: the focus stays on what was chosen."""
    page, errors = open_cell(browser, live_app)
    title = page.locator("#graph-reader-title")
    try:
        page.locator("#graph-search").fill("Summary!B3")
        page.locator("#graph-results [data-related='Summary!B3']").click()
        playwright.expect(title).to_contain_text("B3")
        page.locator("#graph-list > summary").click()
        page.locator("#graph [data-graph-node='Summary!B1']").first.focus()
        page.keyboard.press("Enter")
        playwright.expect(title).to_contain_text("B1")
        centre = page.locator("#graph .graph-node.center")
        playwright.expect(centre).to_be_focused()
        assert centre.get_attribute("data-graph-node") == "Summary!B1"

        page.locator("#graph-list-mode").click()
        page.locator("#search").fill("Summary")
        row = page.locator("#node-list [data-node='Summary!B2']")
        row.focus()
        page.keyboard.press("Enter")
        playwright.expect(title).to_contain_text("B2")
        playwright.expect(row).to_be_focused()
        playwright.expect(row).to_have_class(re.compile("selected"))
        assert errors == []
    finally:
        page.close()


def test_a_running_operation_can_be_cancelled_with_the_keyboard(browser, live_app):
    """While an operation runs the page asks for its progress every two
    seconds. The list of operations is written again when the progress
    changed, and only then; the Cancel button keeps the focus either way."""
    url, project = live_app
    running = {
        "id": "f" * 32,
        "projectId": project,
        "operation": "capture",
        "status": "running",
        "createdAt": 1,
    }
    progress = {"phase": "running", "fraction": 0.1}

    def with_a_running_operation(route):
        response = route.fetch()
        body = response.json()
        body["tasks"].append({**running, "progress": dict(progress)})
        route.fulfill(response=response, json=body)

    def its_progress(route):
        route.fulfill(json={"task": {**running, "progress": dict(progress)}})

    asked = re.compile(rf"/api/tasks/{running['id']}$")
    page = browser.new_page(viewport={"width": 1440, "height": 900})
    errors = []
    page.on("pageerror", lambda error: errors.append(str(error)))
    page.route(re.compile(rf"/api/projects/{project}$"), with_a_running_operation)
    page.route(asked, its_progress)
    try:
        page.clock.install()
        page.goto(f"{url}/?project={project}&node=Summary!B2")
        page.locator("#graph-calculation-steps .step-card").first.wait_for()
        page.locator("#tab-health").click()
        page.locator("#task-list details > summary").first.click()
        cancel = page.locator(f"#task-list [data-cancel='{running['id']}']")
        cancel.focus()
        page.evaluate("window.__cancel = document.activeElement")

        with page.expect_response(asked):
            page.clock.run_for(2000)
        page.evaluate("1")
        # Nothing changed: the same button, not a copy of it.
        assert page.evaluate("document.activeElement === window.__cancel")

        progress["fraction"] = 0.6
        with page.expect_response(asked):
            page.clock.run_for(2000)
        bar = page.locator("#task-list progress")
        playwright.expect(bar).to_have_attribute("value", "0.6")
        playwright.expect(cancel).to_be_focused()
        assert page.evaluate("document.activeElement !== window.__cancel")
        # The result that was open is still open.
        assert page.locator("#task-list details[open]").count() == 1
        assert errors == []
    finally:
        page.close()


@pytest.mark.parametrize(
    ("language", "names"),
    [
        ("fr", ["Colonne à filtrer", "Comparaison", "Valeur à comparer"]),
        ("en", ["Column to filter", "Comparison", "Value to compare"]),
    ],
)
def test_the_data_view_names_its_filter_fields_and_its_buttons_can_be_read(
    browser, live_app, language, names
):
    page, errors = open_cell(browser, live_app, language=language)
    try:
        page.locator("#tab-data").click()
        page.locator("#data-mode").select_option("datasette")
        form = page.frame_locator("#data-frame").locator("form.filters")
        form.locator("input[type=submit]").first.wait_for()
        found = form.evaluate(FILTER)
        assert found["names"][:3] == names
        assert all(found["names"]) and found["language"] == language, found
        # WCAG 1.4.3: 4.5:1 for text. Datasette's own blue gave 3.97:1.
        assert page.evaluate(CONTRAST, found["colours"]) >= 4.5, found
        assert errors == []
    finally:
        page.close()


def test_a_browser_that_has_a_workbook_to_open_is_not_shown_the_welcome_card(
    browser, live_app
):
    """The static page drew the welcome card, then the workspace in its place:
    the largest move of the load, and an invitation to import a workbook while
    one was opening."""
    url, project = live_app
    page = browser.new_page(viewport={"width": 1440, "height": 900})
    try:
        page.add_init_script(WATCH_OPENING)
        page.goto(f"{url}/?project={project}")
        page.locator("#workspace-content").wait_for()
        assert page.evaluate("window.__seen") == {"welcome": False, "opening": True}
        playwright.expect(page.locator(".opening-status")).to_be_hidden()

        # No workbook to open: the welcome card, at once.
        page.evaluate("localStorage.removeItem('linexcel-project')")
        page.goto(url)
        playwright.expect(page.locator("#welcome")).to_be_visible()
        playwright.expect(page.locator(".opening-status")).to_be_hidden()
        assert not page.evaluate("document.body.classList.contains('opening')")
    finally:
        page.close()
