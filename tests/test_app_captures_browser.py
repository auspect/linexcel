"""Saved capture loading stays local, recoverable and inert across navigation."""

import json
import os
from pathlib import Path
from urllib.parse import urlsplit

import pytest
from graph_test_helpers import (
    close_settings,
    french_words,
    open_captures,
    open_project,
    open_settings,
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


def _capture(task_id, **extra):
    return {
        "id": task_id,
        "operation": "capture",
        "status": "succeeded",
        "resultAvailable": True,
        **extra,
    }


def _images(sheet):
    return {"screenshots": [{"sheet": sheet, "url": f"images/{sheet}.svg"}]}


def _route_app(page, projects, tasks_by_project, task_result, config=None):
    requests, errors = [], []
    page.on("pageerror", lambda error: errors.append(str(error)))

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
        url = urlsplit(route.request.url)
        if url.path == "/mounted/":
            route.fulfill(
                body=APP.read_text(encoding="utf-8"), content_type="text/html"
            )
            return
        if url.path.endswith(("app-graph.js", "app-graph.css")):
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
            return
        if "/images/" in url.path:
            if url.path.endswith("/Missing.svg"):
                route.fulfill(status=404, body="Image not found")
                return
            route.fulfill(
                body=(
                    "<svg xmlns='http://www.w3.org/2000/svg' width='100' height='100'/>"
                ),
                content_type="image/svg+xml",
            )
            return
        path = url.path.removeprefix("/mounted/api/")
        requests.append(path)
        assert route.request.method == "GET"  # Tab navigation never starts work.
        if path == "config":
            data = config or {}
        elif path == "projects":
            data = {"projects": projects}
        elif path.startswith("projects/"):
            project = next(p for p in projects if p["id"] == path.split("/")[1])
            data = {
                "project": project,
                "tasks": tasks_by_project[project["id"]],
                "graph": {
                    "nodes": [
                        {"id": "Data!A1", "sheet": "Data", "value": 42, "kind": "input"}
                    ],
                    "edges": [],
                    "meta": {"sheets": ["Data"]},
                },
            }
        elif path.startswith("tasks/"):
            task_result(route, path.split("/")[1])
            return
        else:
            raise AssertionError(path)
        route.fulfill(body=json.dumps(data), content_type="application/json")

    page.route("**/*", handle)
    page.goto("http://localhost/mounted/")
    open_project(page, projects[0]["id"])
    page.locator("#project-title").get_by_text(
        projects[0]["name"], exact=True
    ).wait_for()
    return requests, errors


@pytest.mark.parametrize("viewport", [(1440, 900)])
def test_capture_tab_renders_while_loading_and_finds_older_nonempty_result(
    browser, viewport
):
    page = browser.new_page(viewport={"width": viewport[0], "height": viewport[1]})
    pending = []
    tasks = [_capture("old", createdAt=1), _capture("empty", createdAt=2)]

    def result(route, task_id):
        if task_id == "empty":
            pending.append(route)
        else:
            route.fulfill(json={"task": {**tasks[0], "result": _images("Older")}})

    try:
        requests, errors = _route_app(
            page, [{"id": "p", "name": "Workbook"}], {"p": tasks}, result
        )
        page.locator("#tab-graph").click()
        open_captures(page)
        page.locator("#capture-load-status").wait_for()
        assert page.locator("#sheet-captures").is_visible()
        assert page.locator("#view-graph").is_hidden()
        assert page.locator("#pane-captures").get_attribute("aria-pressed") == "true"
        assert len(pending) == 1
        pending[0].fulfill(json={"task": {**tasks[1], "result": {"screenshots": []}}})
        page.locator("#capture-selected h3").get_by_text("Older", exact=True).wait_for()
        # The connection check asks for the configuration every two seconds;
        # on a slow page one falls between the two results.
        assert [path for path in requests if path != "config"][-2:] == [
            "tasks/empty",
            "tasks/old",
        ]
        assert (
            "dernières images disponibles"
            in page.locator("#capture-results").inner_text()
        )
        assert page.locator("#capture-load-status").count() == 0
        assert page.locator("#capture-selected img").is_visible()
        assert page.evaluate("document.documentElement.scrollWidth <= innerWidth")
        assert errors == []
    finally:
        page.close()


@pytest.mark.parametrize("malformed", [None, "not an array", {"sheet": "Data"}])
def test_malformed_saved_capture_result_falls_back_without_breaking_tabs(
    browser, malformed
):
    page = browser.new_page()
    tasks = [_capture("old", createdAt=1), _capture("bad", createdAt=2)]

    def result(route, task_id):
        task = next(t for t in tasks if t["id"] == task_id)
        route.fulfill(
            json={
                "task": {
                    **task,
                    "result": {"screenshots": malformed}
                    if task_id == "bad"
                    else _images("Older"),
                }
            }
        )

    try:
        _, errors = _route_app(
            page, [{"id": "p", "name": "Workbook"}], {"p": tasks}, result
        )
        open_captures(page)
        page.locator("#capture-selected h3").get_by_text("Older", exact=True).wait_for()
        assert "illisible" in page.locator("#capture-load-error").inner_text()
        assert page.locator("#capture-retry").is_visible()
        page.locator("#tab-graph").click()
        assert page.locator("#view-graph").is_visible()
        assert page.locator("#capture-load-error").is_hidden()
        assert errors == []
    finally:
        page.close()


@pytest.mark.parametrize("viewport", [(1440, 900)])
@pytest.mark.parametrize("navigate", [False, True])
def test_capture_result_failure_is_local_and_retryable_after_navigation(
    browser, viewport, navigate
):
    page = browser.new_page(viewport={"width": viewport[0], "height": viewport[1]})
    pending, attempts = [], []
    task = _capture("saved")

    def result(route, task_id):
        attempts.append(task_id)
        if len(attempts) == 1:
            pending.append(route)
        else:
            route.fulfill(json={"task": {**task, "result": _images("Recovered")}})

    try:
        _, errors = _route_app(
            page, [{"id": "p", "name": "Workbook"}], {"p": [task]}, result
        )
        open_captures(page)
        page.locator("#capture-load-status").wait_for()
        if navigate:
            page.locator("#tab-graph").click()
        pending[0].fulfill(
            status=500, json={"error": {"message": "Capture unavailable"}}
        )
        page.wait_for_function("document.querySelector('#capture-load-error') !== null")
        assert page.locator("#message").inner_text() == ""
        if navigate:
            assert page.locator("#view-graph").is_visible()
            assert page.locator("#capture-load-error").is_hidden()
            open_captures(page)
        else:
            assert page.locator("#sheet-captures").is_visible()
            assert page.locator("#capture-load-error").is_visible()
            page.locator("#capture-retry").click()
        page.locator("#capture-selected h3").get_by_text(
            "Recovered", exact=True
        ).wait_for()
        assert attempts == ["saved", "saved"]
        assert page.locator("#capture-load-error").count() == 0
        assert errors == []
    finally:
        page.close()


def test_pending_capture_from_another_project_cannot_replace_current_gallery(browser):
    page = browser.new_page()
    pending = []
    old = _capture("old")
    new = _capture("new", result=_images("Current"))

    def result(route, task_id):
        assert task_id == "old"
        pending.append(route)

    try:
        _, errors = _route_app(
            page,
            [{"id": "p", "name": "Old workbook"}, {"id": "p2", "name": "New workbook"}],
            {"p": [old], "p2": [new]},
            result,
        )
        open_captures(page)
        page.locator("#capture-load-status").wait_for()
        open_project(page, "p2")
        page.locator("#capture-selected h3").get_by_text(
            "Current", exact=True
        ).wait_for()
        pending[0].fulfill(json={"task": {**old, "result": _images("Stale")}})
        page.wait_for_function(
            "document.querySelector('#capture-load-status') === null"
        )
        assert page.locator("#capture-selected h3").first.inner_text() == "Current"
        assert "Stale" not in page.locator("#capture-results").inner_text()
        assert errors == []
    finally:
        page.close()


def test_invalid_image_entries_and_base64_do_not_interrupt_application(browser):
    page = browser.new_page()
    task = _capture(
        "bad-image",
        result={
            "screenshots": [
                {"sheet": "Broken", "data": "data:image/png;base64,%%%%"},
                None,
            ]
        },
    )

    def result(route, task_id):
        raise AssertionError(task_id)

    try:
        _, errors = _route_app(
            page, [{"id": "p", "name": "Workbook"}], {"p": [task]}, result
        )
        open_captures(page)
        assert "Image indisponible" in page.locator("#capture-selected").inner_text()
        page.locator("#capture-next").click()
        assert "Capture 2 / 2" in page.locator("#capture-selected").inner_text()
        assert "Image indisponible" in page.locator("#capture-selected").inner_text()
        page.locator("#tab-graph").click()
        assert page.locator("#view-graph").is_visible()
        assert errors == []
    finally:
        page.close()


def test_missing_capture_image_has_visible_error_and_keeps_navigation(browser):
    page = browser.new_page()
    task = _capture("missing-image", result=_images("Missing"))

    def result(route, task_id):
        raise AssertionError(task_id)

    try:
        _, errors = _route_app(
            page, [{"id": "p", "name": "Workbook"}], {"p": [task]}, result
        )
        open_captures(page)
        page.locator("#capture-image-error").wait_for()
        assert "Image indisponible" in page.locator("#capture-image-error").inner_text()
        assert page.locator("#capture-selected figure img").is_hidden()
        page.locator("#tab-graph").click()
        assert page.locator("#view-graph").is_visible()
        assert page.locator("#capture-image-error").is_hidden()
        assert errors == []
    finally:
        page.close()


def test_capture_search_reads_only_one_cache_sized_batch_then_can_continue(browser):
    page = browser.new_page()
    tasks = [_capture(str(i), createdAt=i) for i in range(13)]

    def result(route, task_id):
        task = next(t for t in tasks if t["id"] == task_id)
        route.fulfill(
            json={
                "task": {
                    **task,
                    "result": _images("Oldest")
                    if task_id == "0"
                    else {"screenshots": []},
                }
            }
        )

    try:
        requests, errors = _route_app(
            page, [{"id": "p", "name": "Workbook"}], {"p": tasks}, result
        )
        open_captures(page)
        page.locator("#capture-older").wait_for()
        assert len([r for r in requests if r.startswith("tasks/")]) == 12
        page.locator("#capture-older").click()
        page.locator("#capture-selected h3").get_by_text(
            "Oldest", exact=True
        ).wait_for()
        assert len([r for r in requests if r.startswith("tasks/")]) == 13
        page.locator("#tab-graph").click()
        open_captures(page)
        page.locator("#capture-selected h3").get_by_text(
            "Oldest", exact=True
        ).wait_for()
        assert len([r for r in requests if r.startswith("tasks/")]) == 13
        assert page.locator("#capture-older").count() == 0
        assert errors == []
    finally:
        page.close()


def test_new_completed_capture_is_loaded_after_cached_gallery_reentry(browser):
    page = browser.new_page()
    old = _capture("old", createdAt=1, result=_images("Old gallery"))
    queued = {"id": "new", "operation": "capture", "status": "queued", "createdAt": 2}
    saved = {**queued, "status": "succeeded", "resultAvailable": True, "finishedAt": 3}
    reads = []

    def result(route, task_id):
        raise AssertionError(task_id)

    try:
        _, errors = _route_app(
            page, [{"id": "p", "name": "Workbook"}], {"p": [old]}, result
        )
        open_captures(page)
        page.locator("#capture-selected h3").get_by_text(
            "Old gallery", exact=True
        ).wait_for()
        page.route(
            "**/mounted/api/projects/p/tasks",
            lambda route: route.fulfill(json={"task": queued}),
        )

        def read_new(route):
            reads.append(route.request.method)
            task = (
                saved
                if len(reads) == 1
                else {**saved, "result": _images("New gallery")}
            )
            route.fulfill(json={"task": task})

        page.route("**/mounted/api/tasks/new", read_new)
        page.locator("#capture").click()
        playwright.expect(page.locator("#capture")).to_be_disabled()
        playwright.expect(page.locator("#capture")).to_be_enabled()
        assert reads == ["GET"]  # Completion metadata contains no image result.
        page.locator("#tab-graph").click()
        open_captures(page)
        page.locator("#capture-selected h3").get_by_text(
            "New gallery", exact=True
        ).wait_for()
        assert reads == ["GET", "GET"]
        assert errors == []
    finally:
        page.close()


IMAGE = "document.querySelector('#capture-selected figure img')"


def test_a_capture_drawn_twice_before_its_image_loads_keeps_its_scroll(browser):
    """A capture drawn again gets its scroll back once its image has loaded. A
    second redraw before that load read zero from the image not yet loaded,
    and the capture went back to its top: two operations that ended a few
    milliseconds apart were enough."""
    page = browser.new_page()
    capture = _capture("shots", result=_images("Data"))
    running = {"id": "busy", "operation": "export_html", "status": "running"}
    blank = "<svg xmlns='http://www.w3.org/2000/svg' width='100' height='100'/>"
    checks, held, holding = [], [], [False]

    def progress(route, task_id):
        # A step further at each check: the page draws its operations again.
        checks.append(task_id)
        task = {**running, "progress": {"fraction": len(checks) / 10}}
        route.fulfill(json={"task": task})

    def image(route):
        if holding[0]:
            held.append(route)
        else:
            # Asked again at each redraw, as the images of the server are.
            route.fulfill(
                body=blank,
                content_type="image/svg+xml",
                headers={"Cache-Control": "no-store"},
            )

    try:
        page.clock.install()
        _, errors = _route_app(
            page, [{"id": "p", "name": "Workbook"}], {"p": [capture, running]}, progress
        )
        page.route("**/images/**", image)
        open_captures(page)
        page.wait_for_function(
            "() => document.querySelector('#capture-selected figure img')"
            ".naturalWidth > 0"
        )
        page.add_style_tag(
            content="#capture-selected figure{max-height:100px}"
            "#capture-selected figure img{min-height:1000px}"
        )
        page.wait_for_function(
            """() => {
                const figure = document.querySelector('#capture-selected figure');
                figure.scrollTop = 250;
                return figure.scrollTop === 250;
            }"""
        )
        holding[0] = True
        for _ in range(2):
            # A check of the operation that runs, and the redraw that follows.
            page.evaluate(f"{IMAGE}.dataset.drawn = 'before'")
            page.clock.run_for(2000)
            page.wait_for_function(f"() => !{IMAGE}.dataset.drawn")
        # The image of both redraws is still on its way.
        wait_until(page, lambda: len(held) >= 1)
        assert page.evaluate(f"{IMAGE}.complete") is False
        holding[0] = False
        for route in held:
            route.fulfill(body=blank, content_type="image/svg+xml")
        page.wait_for_function(
            "() => document.querySelector('#capture-selected figure').scrollTop === 250"
        )
        assert checks == ["busy", "busy"]
        assert errors == []
    finally:
        page.close()


def _limits(server_memory, default_memory):
    return {
        "limits": {
            "memoryMb": server_memory,
            "uploadMb": 256,
            "storageMb": 150000,
            "storageUsedMb": 161,
            "maxSeconds": 3600,
            "defaults": {
                "longSeconds": 3600,
                "seconds": 120,
                "memoryMb": default_memory,
            },
        }
    }


@pytest.mark.parametrize(
    ("server_memory", "initial_memory", "user_memory"),
    [(256, 256, 256), (768, 768, 512), (16384, 8192, 512)],
)
def test_capture_uses_user_memory_without_raising_it_after_server_default(
    browser, server_memory, initial_memory, user_memory
):
    page = browser.new_page()
    submitted = []

    def unexpected_result(route, task_id):
        raise AssertionError(task_id)

    try:
        _, errors = _route_app(
            page,
            [{"id": "p", "name": "Memory budget"}],
            {"p": []},
            unexpected_result,
            config=_limits(server_memory, initial_memory),
        )
        memory = page.locator("#limit-memory-gb")  # GiB in the field, MiB sent.
        assert memory.input_value() == f"{initial_memory / 1024:g}"
        assert memory.get_attribute("max") == f"{server_memory / 1024:g}"
        open_settings(page, "limits")
        memory.fill(f"{user_memory / 1024:g}")
        close_settings(page)

        def capture(route):
            submitted.append(route.request.post_data_json)
            route.fulfill(
                json={
                    "task": {
                        "id": "capture-user-budget",
                        "operation": "capture",
                        "status": "succeeded",
                        "result": {"screenshots": []},
                    }
                }
            )

        page.route("**/mounted/api/projects/p/tasks", capture)
        open_captures(page)
        page.locator("#capture").click()
        playwright.expect(page.locator("#capture-results")).to_contain_text(
            "aucune image"
        )
        assert len(submitted) == 1
        assert submitted[0]["operation"] == "capture"
        assert submitted[0]["budget"]["memoryMb"] == user_memory
        assert memory.input_value() == f"{user_memory / 1024:g}"
        assert errors == []
    finally:
        page.close()


def test_limit_inputs_show_server_defaults_and_capture_runs_long(browser):
    page = browser.new_page()
    submitted = []

    def unexpected_result(route, task_id):
        raise AssertionError(task_id)

    try:
        _, errors = _route_app(
            page,
            [{"id": "p", "name": "Large workbook"}],
            {"p": []},
            unexpected_result,
            config=_limits(16384, 8192),
        )
        # Minutes, seconds and GiB: 3600 s, 120 s, 8192 of 16384 MiB.
        assert page.locator("#limit-long-minutes").input_value() == "60"
        assert page.locator("#limit-long-minutes").get_attribute("max") == "60"
        assert page.locator("#limit-targeted-seconds").input_value() == "120"
        assert page.locator("#limit-targeted-seconds").get_attribute("max") == "3600"
        assert page.locator("#limit-memory-gb").input_value() == "8"
        assert page.locator("#limit-memory-gb").get_attribute("max") == "16"

        def capture(route):
            submitted.append(route.request.post_data_json)
            route.fulfill(
                json={
                    "task": {
                        "id": "capture-long",
                        "operation": "capture",
                        "status": "succeeded",
                        "result": {"screenshots": []},
                    }
                }
            )

        page.route("**/mounted/api/projects/p/tasks", capture)
        open_captures(page)
        page.locator("#capture").click()
        playwright.expect(page.locator("#capture-results")).to_contain_text(
            "aucune image"
        )
        assert submitted[0]["budget"] == {"seconds": 3600, "memoryMb": 8192}
        page.locator("#tab-health").click()
        playwright.expect(page.locator("#runtime-limits")).to_contain_text(
            "161 / 150000 Mio"
        )
        assert errors == []
    finally:
        page.close()


def test_limit_failures_read_in_english(browser):
    from linexcel.web import WebConfig
    from linexcel.web_limits import (
        STORAGE_BACKUP,
        STORAGE_DATA_VIEW,
        STORAGE_REFUSED,
        STORAGE_TRANSFER,
        limit_message,
        storage_quota_message,
    )

    config = WebConfig(Path("unused"), total_memory_mb=16384, max_storage_mb=4096)
    failures = [
        limit_message("timeout", config, operation="capture", seconds=3600),
        limit_message("timeout", config, operation="import", seconds=900),
        limit_message("timeout", config, operation="evaluate", seconds=120),
        limit_message("timeout", config, operation="document", seconds=600),
        limit_message("memory_limit", config, memory_mb=4608),
        limit_message("memory_limit", config, memory_mb=16384),
        limit_message("storage_limit", config),
        storage_quota_message(4096, STORAGE_REFUSED),
        storage_quota_message(4096, STORAGE_TRANSFER),
        storage_quota_message(4096, STORAGE_BACKUP),
        storage_quota_message(4096, STORAGE_DATA_VIEW),
    ]
    tasks = [
        {
            "id": f"failed-{index}",
            "operation": "capture",
            "status": "failed",
            "error": {"kind": "limit", "message": message},
        }
        for index, message in enumerate(failures)
    ]
    page = browser.new_page()

    def unexpected_result(route, task_id):
        raise AssertionError(task_id)

    try:
        _, errors = _route_app(
            page,
            [{"id": "p", "name": "Limits"}],
            {"p": tasks},
            unexpected_result,
            config=_limits(16384, 8192),
        )
        page.locator("#ui-language").select_option("en")
        page.locator("#tab-health").click()
        notices = page.locator("#task-list .notice.error")
        playwright.expect(notices).to_have_count(len(failures))
        text = "\n".join(notices.all_inner_texts())
        for english in (
            "Time limit of 3600 s reached, the longest allowed.",
            "Raise “Long operations” in Settings › Operation limits (up to 60 min)",
            "Raise “Targeted recalculation” in Settings › Operation limits "
            "(up to 3600 s)",
            "Raise “Maximum duration” in Settings › AI documentation (up to 3600 s)",
            "Memory budget of 4.5 GB (4608 MiB) reached. Raise “Memory per operation”",
            "up to the server ceiling of 16 GB",
            "Memory budget of 16 GB (16384 MiB) reached, equal to the server ceiling.",
            "a --memory-mb value larger than 16384",
            "(4096 MiB, workbooks, indexes and views included): the operation was "
            "stopped and its result was not kept.",
            "the operation could not start.",
            "the transfer was interrupted.",
            "the backup or restore could not start.",
            "the data view preparation could not start.",
            "a larger --max-storage-mb value",
        ):
            assert english in text, english
        assert french_words(text) == [], text
        # The Captures tab joins the last failure to its date in one line: the
        # sentence must be translated before it is joined.
        open_captures(page)
        playwright.expect(page.locator("#sheet-captures .notice")).to_contain_text(
            "Delete workbooks or restart the server"
        )
        shown = page.locator("#sheet-captures").inner_text()
        assert french_words(shown) == [], shown
        assert errors == []
    finally:
        page.close()


@pytest.mark.parametrize("status", ["failed", "succeeded"])
def test_the_last_capture_reads_as_an_error_only_when_it_failed(browser, status):
    """Operations shows a failed capture in red; the Captures tab must agree."""
    task = {"id": "last", "operation": "capture", "status": status, "finishedAt": 1}
    if status == "failed":
        task["error"] = {
            "kind": "memory_limit",
            "message": "Budget mémoire de 1 Go (1024 Mio) atteint, égal au plafond "
            "du serveur.",
        }
    else:
        task["result"] = {"screenshots": []}
    page = browser.new_page()

    def unexpected_result(route, task_id):
        raise AssertionError(task_id)

    try:
        _, errors = _route_app(
            page, [{"id": "p", "name": "Captures"}], {"p": [task]}, unexpected_result
        )
        open_captures(page)
        notice = page.locator("#capture-results > .notice").first
        playwright.expect(notice).to_contain_text(
            "Budget mémoire" if status == "failed" else "Terminée"
        )
        assert ("error" in notice.get_attribute("class").split()) == (
            status == "failed"
        )
        assert errors == []
    finally:
        page.close()


def test_limit_failures_read_in_french(browser):
    """English server limit failures translate to French in the French UI."""
    from linexcel.web import WebConfig
    from linexcel.web_limits import (
        STORAGE_BACKUP,
        STORAGE_DATA_VIEW,
        STORAGE_REFUSED,
        STORAGE_TRANSFER,
        limit_message,
        storage_quota_message,
    )

    config = WebConfig(Path("unused"), total_memory_mb=16384, max_storage_mb=4096)
    failures = [
        limit_message("timeout", config, operation="capture", seconds=3600),
        limit_message("timeout", config, operation="import", seconds=900),
        limit_message("timeout", config, operation="evaluate", seconds=120),
        limit_message("timeout", config, operation="document", seconds=600),
        limit_message("memory_limit", config, memory_mb=4608),
        limit_message("memory_limit", config, memory_mb=16384),
        limit_message("storage_limit", config),
        storage_quota_message(4096, STORAGE_REFUSED),
        storage_quota_message(4096, STORAGE_TRANSFER),
        storage_quota_message(4096, STORAGE_BACKUP),
        storage_quota_message(4096, STORAGE_DATA_VIEW),
    ]
    tasks = [
        {
            "id": f"failed-{index}",
            "operation": "capture",
            "status": "failed",
            "error": {"kind": "limit", "message": message},
        }
        for index, message in enumerate(failures)
    ]
    page = browser.new_page()

    def unexpected_result(route, task_id):
        raise AssertionError(task_id)

    try:
        _, errors = _route_app(
            page,
            [{"id": "p", "name": "Limits"}],
            {"p": tasks},
            unexpected_result,
            config=_limits(16384, 8192),
        )
        page.locator("#tab-health").click()
        notices = page.locator("#task-list .notice.error")
        playwright.expect(notices).to_have_count(len(failures))
        text = "\n".join(notices.all_inner_texts())
        for french in (
            "Durée maximale de 3600 s atteinte, la plus longue permise.",
            "Augmentez « Opérations longues » dans Réglages › Limites par opération "
            "(au plus 60 min)",
            "Augmentez « Recalcul ciblé » dans Réglages › Limites par opération "
            "(au plus 3600 s)",
            "Augmentez « Durée maximale » dans Réglages › Documentation IA "
            "(au plus 3600 s)",
            "Budget mémoire de 4,5 Go (4608 Mio) atteint. Augmentez « Mémoire par "
            "opération »",
            "plafond du serveur de 16 Go",
            "Budget mémoire de 16 Go (16384 Mio) atteint, égal au plafond du serveur.",
            "--memory-mb plus grande que 16384",
            "(4096 Mio, classeurs, index et vues compris) : l’opération a été arrêtée "
            "et son résultat n’a pas été conservé.",
            "l’opération n’a pas pu démarrer.",
            "le transfert a été interrompu.",
            "la sauvegarde ou la restauration n’a pas pu démarrer.",
            "la préparation de la vue des données n’a pas pu démarrer.",
            "--max-storage-mb plus grande",
        ):
            assert french in text, french
        assert "Server storage quota" not in text
        assert "Time limit of" not in text
        assert "Memory budget of" not in text
        open_captures(page)
        playwright.expect(page.locator("#sheet-captures .notice")).to_contain_text(
            "Supprimez des classeurs ou relancez le serveur"
        )
        assert errors == []
    finally:
        page.close()
