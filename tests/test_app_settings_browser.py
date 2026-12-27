"""Sidebar storage and limits line, and the settings dialog, as a user meets them."""

import json
import os
from pathlib import Path

import pytest
from graph_test_helpers import (
    close_workbooks,
    french_words,
    open_captures,
    open_cell_list,
    open_project,
    open_rail,
    open_workbooks,
)

playwright = pytest.importorskip("playwright.sync_api")
APP = Path(__file__).parents[1] / "src/linexcel/assets/app.html"
DESKTOP = (1440, 900)


@pytest.fixture(scope="module")
def browser():
    with playwright.sync_playwright() as driver:
        instance = driver.chromium.launch(
            channel=os.environ.get("LINEXCEL_BROWSER_CHANNEL") or None
        )
        yield instance
        instance.close()


def _config(**limits):
    """A server with unusual numbers: 9 GiB ceiling, 25 min, 45 s, 4.5 GiB."""
    return {
        "session": {"localProfile": True, "required": False},
        "uploads": {"chunkBytes": 8388608, "localImport": True},
        "ai": {"available": False, "languages": ["en", "fr", "de"]},
        "limits": {
            "memoryMb": 9216,
            "uploadMb": 256,
            "retentionDays": None,
            "storageMb": 141312,
            "storageUsedMb": 1946,
            "maxSeconds": 3600,
            "defaults": {"longSeconds": 1500, "seconds": 45, "memoryMb": 4608},
            **limits,
        },
    }


class Server:
    """The application's HTTP API as a route: records what the page submits."""

    def __init__(self, page, config):
        self.page, self.config = page, config
        self.projects = [{"id": "p", "name": "Budget review", "revision": 1}]
        self.tasks, self.submitted, self.errors = {}, [], []
        self.requested = []  # API paths, in order.
        self.task_status = "succeeded"
        page.on("pageerror", lambda error: self.errors.append(str(error)))
        page.route("**/*", self.handle)

    def json(self, route, body, status=200):
        route.fulfill(
            status=status, body=json.dumps(body), content_type="application/json"
        )

    def task(self, operation, status=None):
        task = {
            "id": f"t{len(self.tasks)}",
            "operation": operation,
            "status": status or self.task_status,
            "result": {"screenshots": []}
            if operation == "capture"
            else {"status": "completed", "value": 3},
        }
        self.tasks[task["id"]] = task
        return task

    def handle(self, route):
        request = route.request
        url = request.url
        if url.endswith(("app-graph.js", "app-graph.css")):
            name = url.rsplit("/", 1)[-1]
            route.fulfill(
                body=(APP.parent / name).read_text(encoding="utf-8"),
                content_type="text/css" if name.endswith(".css") else "text/javascript",
            )
            return
        path = url.split("/mounted/", 1)[-1].split("?", 1)[0]
        if not path:
            route.fulfill(
                body=APP.read_text(encoding="utf-8"), content_type="text/html"
            )
            return
        path = path.removeprefix("api/")
        method = request.method
        self.requested.append(path)
        if path == "config":
            return self.json(route, self.config)
        if path == "projects":
            return self.json(route, {"projects": self.projects})
        if path == "health":
            return self.json(
                route,
                {"checks": {"formualizer": {"status": "ready", "version": "0.14"}}},
            )
        if path == "projects/local" and method == "POST":
            body = request.post_data_json
            self.submitted.append({"operation": "import", **body})
            project = {"id": "p2", "name": body.get("name") or "Local", "revision": 1}
            self.projects.insert(0, project)
            return self.json(
                route,
                {"project": project, "task": self.task("import", status="running")},
            )
        if (
            path.startswith("projects/")
            and path.endswith("/tasks")
            and method == "POST"
        ):
            body = request.post_data_json
            if body["operation"] == "build_graph":
                return self.json(route, {"error": {"message": "No overview"}}, 409)
            self.submitted.append(body)
            return self.json(route, {"task": self.task(body["operation"])})
        if path.startswith("projects/") and path.count("/") == 1:
            project_id = path.split("/")[1]
            if method == "DELETE":
                self.projects = [p for p in self.projects if p["id"] != project_id]
                self.config["limits"]["storageUsedMb"] = 614
                return self.json(route, {"deleted": True})
            project = next(p for p in self.projects if p["id"] == project_id)
            tasks = [t for t in self.tasks.values() if t["operation"] == "import"]
            return self.json(
                route,
                {
                    "project": project,
                    "tasks": tasks,
                    "graph": {
                        "nodes": [
                            {
                                "id": "Data!A1",
                                "sheet": "Data",
                                "value": 1,
                                "kind": "input",
                            },
                            {
                                "id": "Data!B1",
                                "sheet": "Data",
                                "cell": "B1",
                                "formula": "=A1+2",
                                "kind": "formula",
                            },
                        ],
                        "edges": [{"source": "Data!A1", "target": "Data!B1"}],
                        "meta": {"sheets": ["Data"]},
                    },
                },
            )
        if path.startswith("tasks/"):
            return self.json(route, {"task": self.tasks[path.split("/")[1]]})
        return self.json(route, {})


def _open(browser, viewport=DESKTOP, lang="fr", config=None, project=True):
    page = browser.new_page(viewport={"width": viewport[0], "height": viewport[1]})
    server = Server(page, config or _config())
    page.goto(f"http://localhost/mounted/?lang={lang}")
    page.locator("#connection[data-state='ok']").wait_for(state="attached")
    if project:
        open_project(page, "p")
        page.locator("#project-title").get_by_text("Budget review").wait_for()
    return page, server


def _open_limits_line(page):
    """Show the import form, where the limits line sits above "Importer"."""
    open_workbooks(page, importing=True)
    page.locator("#limits-edit").scroll_into_view_if_needed()


def _open_settings(page):
    close_workbooks(page)
    page.locator("#settings-open").click()
    dialog = page.get_by_role("dialog", name="Réglages", exact=True)
    playwright.expect(dialog).to_be_visible()
    return dialog


def _close_settings(page):
    page.locator("#settings-done").click()
    playwright.expect(page.locator("#settings")).to_be_hidden()


def _wait_for(page, condition, seconds=10):
    """Wait for what the server received; the page runs while Playwright waits."""
    for _ in range(seconds * 10):
        if condition():
            return
        page.wait_for_timeout(100)
    raise AssertionError("condition not met")


def _start_capture(page):
    close_workbooks(page)
    open_captures(page)
    page.locator("#capture").click()


def _select_formula(page):
    open_cell_list(page)
    page.locator("[data-node='Data!B1']").click()


def test_limit_fields_show_server_defaults_in_their_units_and_budgets_convert_them(
    browser,
):
    page, server = _open(browser)
    try:
        _open_limits_line(page)
        line = page.locator(".limits-line")
        # The two limits an import obeys, by name.
        playwright.expect(line).to_contain_text(
            "Limites de l’import : 25 min · 4,5 Go de mémoire"
        )
        page.locator("#limits-edit").click()
        playwright.expect(page.locator("#settings-limits-state")).to_have_text(
            "25 min · 45 s · 4,5 Go"
        )
        assert page.locator("#limit-long-minutes").input_value() == "25"
        assert page.locator("#limit-targeted-seconds").input_value() == "45"
        assert page.locator("#limit-memory-gb").input_value() == "4.5"
        playwright.expect(page.locator("#settings-limits")).to_contain_text(
            "Plafond du serveur : 9 Go (option --memory-mb 9216). Conseillé : 4,5 Go."
        )
        _close_settings(page)
        _start_capture(page)
        _select_formula(page)  # The selection starts its calculation after 180 ms.
        _wait_for(page, lambda: len(server.submitted) == 2)
        budgets = {s["operation"]: s["budget"] for s in server.submitted}
        assert budgets == {
            "capture": {"seconds": 1500, "memoryMb": 4608},
            "evaluate": {"seconds": 45, "memoryMb": 4608},
        }

        _open_limits_line(page)
        page.locator("#limits-edit").click()
        page.locator("#limit-long-minutes").fill("40")
        page.locator("#limit-targeted-seconds").fill("90")
        page.locator("#limit-memory-gb").fill("6")
        _close_settings(page)
        playwright.expect(line).to_contain_text(
            "Limites de l’import : 40 min · 6 Go de mémoire"
        )
        playwright.expect(page.locator("#settings-limits-state")).to_have_text(
            "40 min · 90 s · 6 Go"
        )
        page.locator("#import-source").select_option("local")
        page.locator("#local-path").fill("C:\\data\\big.xlsx")
        page.locator("#project-name").fill("Big")
        page.locator("#import-button").click()
        page.locator("#project-title").get_by_text("Big").wait_for()
        # The new workspace may calculate its selected formula as soon as it
        # opens: the import is not always the last thing submitted.
        imports = [s for s in server.submitted if s["operation"] == "import"]
        assert [s["budget"] for s in imports] == [{"seconds": 2400, "memoryMb": 6144}]
        assert server.errors == []
    finally:
        page.close()


def test_advised_values_come_back_after_an_out_of_range_value(browser):
    page, server = _open(browser)
    try:
        dialog = _open_settings(page)
        page.locator("#limit-long-minutes").fill("7")
        page.locator("#limit-memory-gb").fill("12")
        page.locator("#limit-memory-gb").press("Tab")
        error = dialog.locator("#limit-memory-gb-error")
        playwright.expect(error).to_have_text(
            "« Mémoire par opération » : choisissez une valeur de 0,5 à 9 Go "
            "dans Réglages › Limites par opération."
        )
        assert page.locator("#limit-memory-gb").get_attribute("aria-invalid") == "true"

        page.get_by_role("button", name="Rétablir les valeurs conseillées").click()
        assert page.locator("#limit-long-minutes").input_value() == "25"
        assert page.locator("#limit-targeted-seconds").input_value() == "45"
        assert page.locator("#limit-memory-gb").input_value() == "4.5"
        playwright.expect(error).to_be_hidden()
        _close_settings(page)
        _start_capture(page)
        _wait_for(page, lambda: len(server.submitted) == 1)
        assert server.submitted[-1]["budget"] == {"seconds": 1500, "memoryMb": 4608}
        assert server.errors == []
    finally:
        page.close()


def test_storage_line_follows_an_import_that_ends_and_a_deletion(browser):
    page, server = _open(browser)
    try:
        open_workbooks(page)
        storage = page.locator("#storage")
        playwright.expect(storage).to_contain_text("Stockage local")
        playwright.expect(storage).to_contain_text("1,9 Go sur 138 Go")
        meter = page.get_by_role("meter", name="Stockage local")
        assert meter.get_attribute("aria-valuetext") == "1,9 Go sur 138 Go"
        assert meter.get_attribute("aria-valuenow") == "1"

        # An import that ends grows the storage; the page follows on its own.
        _open_limits_line(page)
        page.locator("#import-source").select_option("local")
        page.locator("#local-path").fill("C:\\data\\big.xlsx")
        page.locator("#project-name").fill("Big")
        page.locator("#import-button").click()
        page.locator("#project-title").get_by_text("Big").wait_for()
        server.config["limits"]["storageUsedMb"] = 12288
        server.tasks["t0"]["status"] = "succeeded"
        playwright.expect(storage).to_contain_text("12 Go sur 138 Go", timeout=8000)

        # A deletion frees it again, without a reload.
        page.on("dialog", lambda dialog: dialog.accept())
        page.locator(".project-utilities > summary").click()
        page.locator("#delete").click()
        playwright.expect(storage).to_contain_text("0,6 Go sur 138 Go")
        assert server.errors == []
    finally:
        page.close()


def test_an_idle_workspace_only_checks_the_connection(browser):
    # The heartbeat is the configuration request, which the server answers
    # without measuring storage or opening a workbook index. The workspace
    # list, which opens every index, is not asked again.
    page, server = _open(browser)
    try:
        playwright.expect(page.locator("#storage")).to_contain_text("1,9 Go sur 138 Go")
        server.requested.clear()
        # Two heartbeats, however long the machine takes to send them.
        _wait_for(page, lambda: len(server.requested) >= 2)
        assert set(server.requested) == {"config"}, server.requested
        playwright.expect(page.locator("#connection")).to_have_attribute(
            "data-state", "ok"
        )
        assert server.errors == []
    finally:
        page.close()


def test_a_memory_ceiling_that_is_not_whole_hundredths_of_a_gb_is_accepted(browser):
    # 192 MiB reads 0.188 GB in the field, which converts back to 193 MiB.
    config = _config(memoryMb=192)
    config["limits"]["defaults"]["memoryMb"] = 192
    page, server = _open(browser, config=config)
    try:
        _start_capture(page)
        _wait_for(page, lambda: len(server.submitted) == 1)
        assert server.submitted[0]["budget"]["memoryMb"] == 192
        assert page.locator("#message").inner_text() == ""
        assert page.locator("#limit-memory-gb-error").is_hidden()
        assert server.errors == []
    finally:
        page.close()


def test_done_refuses_an_invalid_limit_and_closing_puts_the_last_valid_value_back(
    browser,
):
    page, server = _open(browser)
    try:
        dialog = _open_settings(page)
        seconds, memory = (
            page.locator("#limit-targeted-seconds"),
            page.locator("#limit-memory-gb"),
        )
        seconds.fill("90")
        seconds.press("Tab")  # A valid value, now the field's last valid one.
        seconds.fill("100000")
        memory.fill("99")
        page.locator("#settings-done").click()
        # Still open: the errors show and focus is on the first invalid field.
        playwright.expect(dialog).to_be_visible()
        playwright.expect(page.locator("#limit-targeted-seconds-error")).to_have_text(
            "« Recalcul ciblé » : choisissez une valeur de 1 à 3 600 s "
            "dans Réglages › Limites par opération."
        )
        playwright.expect(page.locator("#limit-memory-gb-error")).to_be_visible()
        playwright.expect(seconds).to_be_focused()
        state = page.locator("#settings-limits-state")
        playwright.expect(state).to_have_text("25 min · 90 s · 4,5 Go")

        # Escape closes and puts each invalid field back to its last valid value.
        page.keyboard.press("Escape")
        playwright.expect(dialog).to_be_hidden()
        _open_limits_line(page)
        line = page.locator(".limits-line")
        kept = "Limites de l’import : 25 min · 4,5 Go de mémoire"
        playwright.expect(line).to_contain_text(kept)
        playwright.expect(state).to_have_text("25 min · 90 s · 4,5 Go")

        # So does the close button.
        page.locator("#limits-edit").click()
        playwright.expect(page.locator("#limit-targeted-seconds-error")).to_be_hidden()
        page.locator("#limit-long-minutes").fill("0")
        page.locator("#settings-close").click()
        playwright.expect(dialog).to_be_hidden()
        playwright.expect(line).to_contain_text(kept)
        playwright.expect(state).to_have_text("25 min · 90 s · 4,5 Go")
        # The dialog is hidden before its close event has put the value back.
        playwright.expect(page.locator("#limit-long-minutes")).to_have_value("25")

        _start_capture(page)
        _wait_for(page, lambda: len(server.submitted) == 1)
        assert server.submitted[0]["budget"] == {"seconds": 1500, "memoryMb": 4608}
        assert server.errors == []
    finally:
        page.close()


def test_a_long_operation_can_be_given_less_than_a_minute_but_not_zero(browser):
    """The server accepts a long operation from one second, and an import
    with a short budget publishes what it read. The field is in minutes:
    half a minute is 30 s. Zero is refused, with the range."""
    page, server = _open(browser)
    try:
        dialog = _open_settings(page)
        field = page.locator("#limit-long-minutes")
        field.fill("0")
        field.press("Tab")
        playwright.expect(dialog.locator("#limit-long-minutes-error")).to_have_text(
            "« Opérations longues » : choisissez une valeur de 1 s à 60 min "
            "dans Réglages › Limites par opération."
        )
        field.fill("0.5")
        field.press("Tab")
        playwright.expect(dialog.locator("#limit-long-minutes-error")).to_be_hidden()
        _close_settings(page)
        _start_capture(page)
        _wait_for(page, lambda: len(server.submitted) == 1)
        assert server.submitted[0]["budget"]["seconds"] == 30
        assert server.errors == []
    finally:
        page.close()


RUNTIME_LIMITS = {
    "fr": (
        "Réglages",
        "Budget demandé : 4608 Mio par opération ; 45 s par recalcul ciblé ; "
        "1500 s par import, graphe, capture ou rapport. Plafond mémoire serveur : "
        "9216 Mio ; import : 256 Mio ; stockage : 1946 / 141312 Mio utilisés.",
        "25 min · 45 s · 4,5 Go",
    ),
    "en": (
        "Settings",
        "Requested budget: 4608 MiB per operation; 45 s per targeted "
        "recalculation; 1500 s per import, graph, capture or report. Server "
        "memory limit: 9216 MiB; import: 256 MiB; storage: 1946 / 141312 MiB used.",
        "25 min · 45 s · 4.5 GB",
    ),
}


@pytest.mark.parametrize("lang", ["fr", "en"])
def test_a_value_typed_key_by_key_and_escaped_gives_back_the_kept_one(browser, lang):
    """25 min typed over as 999, a key at a time: 9 is valid on the way, 99
    and 999 are past the 60 min ceiling. Each valid keystroke was kept, so
    Escape put back 9 instead of 25, and the budget line of Diagnostics read
    "—" while the field was invalid, in MiB in French too."""
    name, line, summary = RUNTIME_LIMITS[lang]
    page, server = _open(browser, lang=lang)
    try:
        page.locator("#tab-health").click()
        runtime = page.locator("#runtime-limits")
        playwright.expect(runtime).to_have_text(line)
        unit = "Mio" if lang == "fr" else "MiB"
        playwright.expect(
            runtime.locator(".keep-together", has_text=f"4608 {unit}")
        ).to_have_css("white-space", "nowrap")

        page.locator("#settings-open").click()
        dialog = page.get_by_role("dialog", name=name, exact=True)
        playwright.expect(dialog).to_be_visible()
        field = page.locator("#limit-long-minutes")
        field.select_text()
        field.press_sequentially("999")
        playwright.expect(field).to_have_value("999")
        # While the field is being typed in, the next operations would still
        # receive the kept budget: so says the line.
        playwright.expect(runtime).to_have_text(line)
        playwright.expect(page.locator("#settings-limits-state")).to_have_text(summary)

        page.keyboard.press("Escape")
        playwright.expect(dialog).to_be_hidden()
        playwright.expect(field).to_have_value("25")
        playwright.expect(page.locator("#settings-limits-state")).to_have_text(summary)
        playwright.expect(runtime).to_have_text(line)
        _start_capture(page)
        _wait_for(page, lambda: len(server.submitted) == 1)
        assert server.submitted[0]["budget"] == {"seconds": 1500, "memoryMb": 4608}
        assert server.errors == []
    finally:
        page.close()


@pytest.mark.parametrize("viewport", [DESKTOP])
def test_settings_open_from_both_entries_close_with_escape_and_return_focus(
    browser, viewport
):
    page, _ = _open(browser, viewport=viewport)
    try:
        # Plain buttons: with aria-haspopup, Windows UI Automation offered only
        # Expand on them in Edge, and a programmatic click was refused.
        for opener in ("#settings-open", "#limits-edit"):
            assert page.locator(opener).get_attribute("aria-haspopup") is None
        dialog = _open_settings(page)
        playwright.expect(page.locator("#settings-limits")).to_be_visible()
        for section, pane in [
            ("Documentation IA", "#settings-ai"),
            ("Sauvegarde et récupération", "#settings-backup"),
            ("Disponibilité des fonctions", "#settings-health"),
            ("Limites par opération", "#settings-limits"),
        ]:
            dialog.locator(f"[data-settings][aria-controls='{pane[1:]}']").click()
            playwright.expect(page.locator(pane)).to_be_visible()
            playwright.expect(page.locator(pane)).to_contain_text(section)
        page.keyboard.press("Escape")
        playwright.expect(dialog).to_be_hidden()
        assert page.evaluate("document.activeElement.id") == "settings-open"

        _open_limits_line(page)
        page.locator("#limits-edit").click()
        playwright.expect(dialog).to_be_visible()
        playwright.expect(page.locator("#settings-limits")).to_be_visible()
        assert (
            dialog.locator("[aria-controls='settings-limits']").get_attribute(
                "aria-current"
            )
            == "true"
        )
        page.keyboard.press("Escape")
        playwright.expect(dialog).to_be_hidden()
        assert page.evaluate("document.activeElement.id") == "limits-edit"
    finally:
        page.close()


def test_every_settings_control_shows_a_focus_ring(browser):
    page, _ = _open(browser)
    try:
        _open_settings(page)
        # Two field errors make the limits section taller than the dialog body.
        page.locator("#limit-targeted-seconds").fill("100000")
        page.locator("#limit-memory-gb").fill("0.3")
        page.locator("#limit-memory-gb").press("Tab")
        # Read the focused style itself, not a frame of its transition.
        page.add_style_tag(content="*{transition:none!important}")
        problems = page.evaluate("""async () => {
          const problems = [];
          const dialog = document.querySelector('#settings');
          // How far the ring reaches beyond the box: outline or shadow spread.
          const reach = style => {
            let far = style.outlineStyle === 'none' ? 0
              : parseFloat(style.outlineWidth)
                + Math.max(0, parseFloat(style.outlineOffset));
            for (const shadow of style.boxShadow.split(/,(?![^(]*\\))/)) {
              if (shadow.includes('inset')) continue;
              const numbers = (shadow.match(/-?[\\d.]+(?=px)/g) || []).map(Number);
              const [x = 0, y = 0, , spread = 0] = numbers;
              far = Math.max(far, Math.max(Math.abs(x), Math.abs(y)) + spread);
            }
            return far;
          };
          const clipper = e => {
            for (let a = e.parentElement; a; a = a.parentElement)
              if (getComputedStyle(a).overflowY !== 'visible') return a;
          };
          for (const section of dialog.querySelectorAll('[data-settings]')) {
            section.click();
            const controls = [...dialog.querySelectorAll('button,input,select')]
              .filter(e => e.checkVisibility() && !e.disabled && e.tabIndex >= 0);
            for (const control of controls) {
              const name = control.id || control.textContent.trim();
              control.blur();
              const resting = getComputedStyle(control).boxShadow;
              control.focus({focusVisible: true});
              const style = getComputedStyle(control);
              if (style.outlineStyle === 'none' && style.boxShadow === resting) {
                problems.push([name, 'no ring']);
                continue;
              }
              // The ring must not be cut by the scrolling body that holds it.
              const far = reach(style), box = control.getBoundingClientRect();
              const area = clipper(control), edge = area.getBoundingClientRect();
              const top = edge.top + area.clientTop;
              const left = edge.left + area.clientLeft;
              if (box.top - far < top - 0.5
                  || box.bottom + far > top + area.clientHeight + 0.5
                  || box.left - far < left - 0.5
                  || box.right + far > left + area.clientWidth + 0.5)
                problems.push([name, 'ring cut by ' + (area.id || area.className)]);
            }
          }
          return problems;
        }""")
        assert problems == []
    finally:
        page.close()


def test_backup_restores_through_the_styled_picker(browser, tmp_path):
    page, server = _open(browser)
    backup = tmp_path / "budget-backup.zip"
    backup.write_bytes(b"PK\x05\x06" + bytes(18))
    restored = []

    def restore(route):
        restored.append(route.request.method)
        server.projects.insert(0, {"id": "p3", "name": "Restored", "revision": 1})
        server.json(route, {"project": server.projects[0]})

    page.route("**/api/projects/restore", restore)
    try:
        _open_settings(page)
        page.locator("[aria-controls='settings-backup']").click()
        pane = page.locator("#settings-backup")
        playwright.expect(pane.locator("#restore-file-name")).to_have_text(
            "Aucun fichier choisi"
        )
        # The native picker stays out of sight; the styled button opens it.
        native = pane.locator("input[type=file]")
        assert native.evaluate("e => getComputedStyle(e).opacity") == "0"
        with page.expect_file_chooser() as chooser:
            pane.get_by_role("button", name="+ Choisir un fichier .zip").click()
        chooser.value.set_files(backup)
        playwright.expect(pane.locator("#restore-file-name")).to_have_text(
            "budget-backup.zip"
        )
        pane.get_by_role("button", name="Restaurer l’espace").click()
        page.locator("#project-title").get_by_text("Restored").wait_for()
        assert restored == ["POST"]
        playwright.expect(page.locator("#settings")).to_be_hidden()
        assert server.errors == []
    finally:
        page.close()


def test_documentation_languages_are_named(browser):
    page, _ = _open(browser)
    try:
        _open_settings(page)
        page.locator("[aria-controls='settings-ai']").click()
        options = page.locator("#ai-language option").all_inner_texts()
        assert options == ["English", "Français", "Deutsch"]
        assert page.locator("#ai-language").input_value() == "fr"
    finally:
        page.close()


def test_the_documentation_follows_the_interface_until_a_language_is_chosen(browser):
    """It was asked for in French whatever the interface spoke, and the AI tab gave
    the code of the language, "document language fr"."""
    page, server = _open(browser, lang="en")
    language = page.locator("#ai-language")
    try:
        playwright.expect(language).to_have_value("en")
        _select_formula(page)
        page.locator("#graph-tab-ai").click()
        panel = page.locator("#graph-ai")
        playwright.expect(panel).to_contain_text("Document language: English")
        page.locator("#ui-language").select_option("fr")
        playwright.expect(language).to_have_value("fr")
        playwright.expect(panel).to_contain_text("Langue du document : Français")
        # A choice holds, whatever the interface speaks after it.
        _open_settings(page)
        page.locator("[aria-controls='settings-ai']").click()
        language.select_option("de")
        _close_settings(page)
        playwright.expect(panel).to_contain_text("Langue du document : Deutsch")
        page.locator("#ui-language").select_option("en")
        playwright.expect(panel).to_contain_text("Document language: Deutsch")
        playwright.expect(language).to_have_value("de")
        assert server.errors == []
    finally:
        page.close()


@pytest.mark.parametrize(
    ("lang", "notice"),
    [
        ("fr", "Les réglages s’appliquent aux prochaines opérations."),
        ("en", "Settings apply to the next operations."),
    ],
)
def test_the_notice_on_settings_stands_beside_settings_only(browser, lang, notice):
    """It stayed under the restoration of a backup and the check of the server,
    which hold no setting."""
    page, server = _open(browser, lang=lang)
    try:
        page.locator("#settings-open").click()
        said, done = page.get_by_text(notice), page.locator("#settings-done")
        right = []
        for section in ("limits", "backup", "ai", "health", "limits"):
            page.locator(f"[data-settings='{section}']").click()
            playwright.expect(page.locator(f"#settings-{section}")).to_be_visible()
            shown = section in {"limits", "ai"}
            playwright.expect(said).to_be_visible(visible=shown)
            right.append(done.evaluate("e => e.getBoundingClientRect().right"))
        # The button does not move when the sentence leaves.
        assert len(set(right)) == 1, right
        assert server.errors == []
    finally:
        page.close()


def test_lines_built_from_numbers_follow_a_language_switch(browser):
    page, server = _open(browser, lang="en")
    try:
        _open_limits_line(page)
        playwright.expect(page.locator(".limits-line")).to_contain_text(
            "Import limits: 25 min · 4.5 GB of memory"
        )
        playwright.expect(page.locator("#connection")).to_have_text("Server connected")
        page.locator("#ui-language").select_option("fr")
        playwright.expect(page.locator(".limits-line")).to_contain_text(
            "Limites de l’import : 25 min · 4,5 Go de mémoire"
        )
        # At once: the header must not wait for the next two-second poll to
        # leave the previous language.
        playwright.expect(page.locator("#connection")).to_have_text(
            "Serveur connecté", timeout=250
        )
        playwright.expect(page.locator("#storage")).to_contain_text("1,9 Go sur 138 Go")
        _open_settings(page)
        page.locator("[aria-controls='settings-ai']").click()
        playwright.expect(page.locator("#ai-service")).to_have_text(
            "Service indisponible · Documentation : — · Vision : —"
        )
        playwright.expect(page.locator("#settings-ai-state")).to_have_text(
            "Service indisponible"
        )
        playwright.expect(page.locator("#restore-file-name")).to_have_text(
            "Aucun fichier choisi"
        )
        assert server.errors == []
    finally:
        page.close()


def _visible_text(page, selector):
    return page.locator(selector).inner_text()


@pytest.mark.parametrize("viewport", [DESKTOP])
def test_english_sidebar_and_settings_show_no_french(browser, viewport):
    page, server = _open(browser, viewport=viewport, lang="en")
    try:
        _open_limits_line(page)
        texts = {"workbooks": _visible_text(page, "#workbooks")}
        close_workbooks(page)
        open_rail(page)
        texts["rail"] = _visible_text(page, "#workspace-sidebar")
        page.locator("#tab-graph").click()
        page.locator("#settings-open").click()
        dialog = page.get_by_role("dialog", name="Settings", exact=True)
        playwright.expect(dialog).to_be_visible()
        page.locator("#limit-memory-gb").fill("99")
        page.locator("#limit-memory-gb").press("Tab")
        for pane in (
            "settings-limits",
            "settings-ai",
            "settings-backup",
            "settings-health",
        ):
            dialog.locator(f"[aria-controls='{pane}']").click()
            if pane == "settings-health":
                dialog.locator("#health-check").click()
                dialog.locator("#health-status p").wait_for()
            texts[pane] = _visible_text(page, "#settings")
        # Language names are written in their own language on purpose.
        found = {
            name: french_words(text.replace("Français", ""))
            for name, text in texts.items()
        }
        assert found == {name: [] for name in texts}, texts
        assert "Import limits: 25 min · 4.5 GB of memory" in texts["workbooks"]
        assert "25 min · 45 s · 4.5 GB" in texts["settings-limits"]
        assert "1.9 GB of 138 GB" in texts["workbooks"]
        assert (
            "“Memory per operation”: choose a value from 0.5 to 9 GB"
            in (texts["settings-limits"])
        )
        assert (
            "Server ceiling: 9 GB (option --memory-mb 9216)" in texts["settings-limits"]
        )
        assert server.errors == []
    finally:
        page.close()


@pytest.mark.parametrize("viewport", [DESKTOP])
def test_sidebar_upload_limit_uses_the_french_unit(browser, viewport):
    page, server = _open(browser, viewport=viewport, lang="fr")
    try:
        open_workbooks(page)
        retention = page.locator("#retention")
        playwright.expect(retention).to_be_visible()
        mb = server.config["limits"]["uploadMb"]
        playwright.expect(retention).to_contain_text(f"{mb} Mio")
        playwright.expect(
            retention.locator(".keep-together", has_text=f"{mb} Mio")
        ).to_have_css("white-space", "nowrap")
        assert server.errors == []
    finally:
        page.close()


@pytest.mark.parametrize(
    ("lang", "expected"),
    [
        ("en", "Invalid or incomplete backup"),
        ("fr", "Sauvegarde invalide ou incomplète"),
    ],
)
def test_broken_backup_error_reads_in_both_languages(browser, lang, expected):
    """English server errors read natively in English and translate to French."""
    page, server = _open(browser, lang=lang)
    try:
        page.route(
            "**/api/projects/restore",
            lambda route: route.fulfill(
                status=400,
                json={"error": {"message": "Invalid or incomplete backup"}},
            ),
        )
        page.locator("#settings-open").click()
        page.locator("[data-settings='backup']").click()
        page.locator("#restore-file").set_input_files(
            {
                "name": "broken.zip",
                "mimeType": "application/zip",
                "buffer": b"not-a-zip",
            }
        )
        page.locator("#restore-workspace").click()
        playwright.expect(page.locator("#restore-status")).to_have_text(expected)
        assert server.errors == []
    finally:
        page.close()
