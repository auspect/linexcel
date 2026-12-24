"""Web contracts: isolated work, private ownership, restart and honest failures."""

from __future__ import annotations

import base64
import io
import json
import os
import sys
import threading
import time
from pathlib import Path

import pytest
from openpyxl import Workbook

from linexcel.web import APIError, TaskStore, WebConfig, create_app


def workbook():
    book = Workbook()
    book.active["A1"] = 6
    book.active["B1"] = "=A1*7"
    stream = io.BytesIO()
    book.save(stream)
    return {
        "name": "example.xlsx",
        "data": base64.b64encode(stream.getvalue()).decode(),
    }


def request(app, method, path, body=None, user="alice", **extra):
    data = json.dumps(body).encode() if body is not None else b""
    env = {
        "REQUEST_METHOD": method,
        "PATH_INFO": path,
        "SCRIPT_NAME": "",
        "CONTENT_TYPE": "application/json",
        "CONTENT_LENGTH": str(len(data)),
        "wsgi.input": io.BytesIO(data),
        "wsgi.url_scheme": "http",
        "HTTP_HOST": "127.0.0.1:8765",
        "user": user,
    }
    env.update(extra)
    response = []
    payload = b"".join(
        app(env, lambda status, headers: response.extend([status, headers]))
    )
    return int(response[0].split()[0]), payload, dict(response[1])


def wait(store, task_id):
    # A worker takes over 20 s to start and end when the machine is busy.
    deadline = time.monotonic() + 90
    while time.monotonic() < deadline:
        with store.lock:
            task = store.tasks[task_id]
            if task["status"] in {"succeeded", "failed", "cancelled"}:
                return store.get_task(task["owner"], task_id)
        time.sleep(0.02)
    raise AssertionError("Task did not terminate")


@pytest.fixture
def app(tmp_path):
    app = create_app(tmp_path, resolve_user=lambda env: env.get("user"))
    yield app
    app.close()


@pytest.mark.parametrize("arena_limit", [None, "7", "0"])
def test_worker_arena_default_preserves_parent_settings(
    app, tmp_path, monkeypatch, arena_limit
):
    if arena_limit is None:
        monkeypatch.delenv("MALLOC_ARENA_MAX", raising=False)
    else:
        monkeypatch.setenv("MALLOC_ARENA_MAX", arena_limit)
    root = tmp_path / "worker"
    root.mkdir()
    seen = []

    def capture_worker(command, *, env, **kwargs):
        seen.append(env.get("MALLOC_ARENA_MAX"))
        raise RuntimeError("worker launch intercepted")

    monkeypatch.setattr("linexcel._process_budget.subprocess.Popen", capture_worker)
    task = {
        "operation": "import",
        "nodeId": None,
        "budget": {"memoryMb": 512, "seconds": 60, "tokens": 16000},
    }
    with pytest.raises(RuntimeError, match="worker launch intercepted"):
        app.store._worker(task, root, threading.Event())
    expected = "2" if arena_limit is None and sys.platform == "linux" else arena_limit
    assert seen == [expected]
    assert os.environ.get("MALLOC_ARENA_MAX") == arena_limit


def test_full_import_evaluate_reconnect_export_and_delete(app):
    code, body, _ = request(app, "POST", "/api/projects", {"workbook": workbook()})
    assert code == 200
    imported = json.loads(body)
    project = imported["project"]["id"]
    task = wait(app.store, imported["task"]["id"])
    assert task["status"] == "succeeded", task
    code, body, _ = request(app, "GET", f"/api/projects/{project}")
    graph = json.loads(body)["graph"]
    assert graph["meta"]["evaluated"] is False
    assert next(n for n in graph["nodes"] if n["id"] == "Sheet!B1")["value"] is None
    code, body, _ = request(
        app,
        "POST",
        f"/api/projects/{project}/tasks",
        {
            "operation": "evaluate",
            "nodeId": "Sheet!B1",
        },
    )
    assert code == 200
    task_id = json.loads(body)["task"]["id"]
    task = wait(app.store, task_id)
    assert task["status"] == "succeeded", task
    assert task["result"]["value"] == 42
    assert task["result"]["comparison"] == "unknown"
    _, body, _ = request(
        app,
        "POST",
        f"/api/projects/{project}/tasks",
        {
            "operation": "evaluate",
            "nodeId": "Sheet!B1",
        },
    )
    assert json.loads(body)["task"]["id"] == task_id
    _, body, _ = request(
        app,
        "POST",
        f"/api/projects/{project}/tasks",
        {"operation": "evaluate", "nodeId": "Sheet!B1", "force": True},
    )
    forced_id = json.loads(body)["task"]["id"]
    assert forced_id != task_id
    assert wait(app.store, forced_id)["result"]["value"] == 42
    _, body, _ = request(app, "GET", f"/api/projects/{project}/export")
    exported = json.loads(body)
    assert exported["export"]["scope"] == "complete"
    assert exported["graph"]["nodes"] == graph["nodes"]
    assert exported["graph"]["edges"] == graph["edges"]
    assert exported["graph"]["meta"] == graph["meta"]
    assert (
        next(t for t in exported["tasks"] if t["id"] == task_id)["result"]["value"]
        == 42
    )
    assert request(app, "DELETE", f"/api/projects/{project}")[0] == 200
    assert request(app, "GET", f"/api/tasks/{task_id}")[0] == 404


def test_users_cannot_access_projects_tasks_or_exports(app):
    _, body, _ = request(app, "POST", "/api/projects", {"workbook": workbook()})
    imported = json.loads(body)
    project, task_id = imported["project"]["id"], imported["task"]["id"]
    wait(app.store, task_id)
    for method, path in [
        ("GET", f"/api/projects/{project}"),
        ("GET", f"/api/projects/{project}/export"),
        ("DELETE", f"/api/projects/{project}"),
        ("GET", f"/api/tasks/{task_id}"),
        ("POST", f"/api/tasks/{task_id}/cancel"),
    ]:
        assert request(app, method, path, user="bob")[0] == 404
    assert request(app, "GET", "/api/projects", user=None)[0] == 401
    assert json.loads(request(app, "GET", "/api/projects", user="bob")[1]) == {
        "projects": []
    }


def test_restart_reuses_latest_calculation_regardless_of_directory_order(
    tmp_path, monkeypatch
):
    from pathlib import Path

    config = WebConfig(tmp_path)
    first = TaskStore(config)
    try:
        created = first.create("alice", {"workbook": workbook()})
        wait(first, created["task"]["id"])
        project = created["project"]["id"]
        older = first.submit("alice", project, "evaluate", "Sheet!B1", {})
        assert wait(first, older["id"])["status"] == "succeeded"
        newer = first.submit("alice", project, "evaluate", "Sheet!B1", {}, force=True)
        assert wait(first, newer["id"])["status"] == "succeeded"
    finally:
        first.close()

    original_glob = Path.glob

    def newest_files_first(directory, pattern, **kwargs):
        paths = list(original_glob(directory, pattern, **kwargs))
        if pattern == "tasks/*/task.json":
            paths.sort(
                key=lambda path: json.loads(path.read_text("utf-8"))["createdAt"],
                reverse=True,
            )
        return iter(paths)

    monkeypatch.setattr(Path, "glob", newest_files_first)
    recovered = TaskStore(config)
    try:
        reused = recovered.submit("alice", project, "evaluate", "Sheet!B1", {})
        assert reused["id"] == newer["id"]
        assert reused["createdAt"] > older["createdAt"]
    finally:
        recovered.close()


def test_unsupported_evaluation_is_retryable_without_force(app, monkeypatch):
    imported = app.store.create("alice", {"workbook": workbook()})
    assert wait(app.store, imported["task"]["id"])["status"] == "succeeded"
    project = imported["project"]["id"]
    outcomes = iter(
        [
            {
                "status": "unsupported",
                "value": None,
                "diagnostics": ["closure refused"],
            },
            {"status": "completed", "value": 42, "steps": []},
        ]
    )
    monkeypatch.setattr(
        app.store, "_worker", lambda task, root, event: {"result": next(outcomes)}
    )
    refused = app.store.submit("alice", project, "evaluate", "Sheet!B1", {})
    assert wait(app.store, refused["id"])["result"]["status"] == "unsupported"
    retried = app.store.submit("alice", project, "evaluate", "Sheet!B1", {})
    assert retried["id"] != refused["id"]
    assert wait(app.store, retried["id"])["result"]["value"] == 42
    assert (
        app.store.submit("alice", project, "evaluate", "Sheet!B1", {})["id"]
        == retried["id"]
    )


@pytest.mark.parametrize("latest_outcome", ["failed", "unsupported"])
def test_latest_unsuccessful_evaluation_never_falls_back_to_an_older_value(
    app, monkeypatch, latest_outcome
):
    imported = app.store.create("alice", {"workbook": workbook()})
    assert wait(app.store, imported["task"]["id"])["status"] == "succeeded"
    project = imported["project"]["id"]
    latest = (
        {"error": {"kind": "timeout", "message": "target budget exceeded"}}
        if latest_outcome == "failed"
        else {"result": {"status": "unsupported", "value": None}}
    )
    outcomes = iter(
        [
            {"result": {"status": "completed", "value": 11}},
            latest,
            {"result": {"status": "completed", "value": 42}},
        ]
    )
    monkeypatch.setattr(app.store, "_worker", lambda task, root, event: next(outcomes))
    older = app.store.submit("alice", project, "evaluate", "Sheet!B1", {})
    assert wait(app.store, older["id"])["result"]["value"] == 11
    unsuccessful = app.store.submit(
        "alice", project, "evaluate", "Sheet!B1", {}, force=True
    )
    finished = wait(app.store, unsuccessful["id"])
    assert (
        finished["status"] == "failed"
        if latest_outcome == "failed"
        else finished["result"]["status"] == "unsupported"
    )
    retried = app.store.submit("alice", project, "evaluate", "Sheet!B1", {})
    assert retried["id"] not in {older["id"], unsuccessful["id"]}
    assert wait(app.store, retried["id"])["result"]["value"] == 42
    assert app.store.get_task("alice", older["id"])["result"]["value"] == 11


def test_force_joins_active_work_but_keeps_nodes_and_projects_independent(
    tmp_path, monkeypatch
):
    from concurrent.futures import ThreadPoolExecutor

    store = TaskStore(WebConfig(tmp_path, max_workers=1))
    entered, release = threading.Event(), threading.Event()
    try:
        created = [store.create("alice", {"workbook": workbook()}) for _ in range(2)]
        for item in created:
            assert wait(store, item["task"]["id"])["status"] == "succeeded"
        project, other_project = [item["project"]["id"] for item in created]
        calls = []

        def worker(task, root, event):
            calls.append((task["projectId"], task["nodeId"]))
            entered.set()
            assert release.wait(5)
            return {
                "result": {"nodeId": task["nodeId"], "status": "completed", "value": 42}
            }

        monkeypatch.setattr(store, "_worker", worker)
        running = store.submit("alice", project, "evaluate", "Sheet!B1", {}, force=True)
        assert entered.wait(2)
        with ThreadPoolExecutor(max_workers=4) as callers:
            joined = list(
                callers.map(
                    lambda _: store.submit(
                        "alice", project, "evaluate", "Sheet!B1", {}, force=True
                    ),
                    range(4),
                )
            )
        assert {task["id"] for task in joined} == {running["id"]}
        queued = store.submit("alice", project, "evaluate", "Sheet!A1", {}, force=True)
        assert queued["status"] == "queued"
        assert (
            store.submit("alice", project, "evaluate", "Sheet!A1", {}, force=True)["id"]
            == queued["id"]
        )
        other = store.submit(
            "alice", other_project, "evaluate", "Sheet!B1", {}, force=True
        )
        assert len({running["id"], queued["id"], other["id"]}) == 3
        release.set()
        for task in (running, queued, other):
            assert wait(store, task["id"])["status"] == "succeeded"
        assert calls == [
            (project, "Sheet!B1"),
            (project, "Sheet!A1"),
            (other_project, "Sheet!B1"),
        ]
        with pytest.raises(APIError):
            store.get_task("bob", running["id"])
        fresh = store.submit("alice", project, "evaluate", "Sheet!B1", {}, force=True)
        assert fresh["id"] != running["id"]
        assert wait(store, fresh["id"])["status"] == "succeeded"
    finally:
        release.set()
        store.close()


def test_an_evaluation_with_cancellation_requested_is_not_joined(app, monkeypatch):
    imported = app.store.create("alice", {"workbook": workbook()})
    assert wait(app.store, imported["task"]["id"])["status"] == "succeeded"
    project = imported["project"]["id"]
    entered, release = threading.Event(), threading.Event()

    def worker(task, root, event):
        entered.set()
        assert release.wait(5)
        return {"result": {"status": "completed", "value": 42}}

    monkeypatch.setattr(app.store, "_worker", worker)
    try:
        old = app.store.submit("alice", project, "evaluate", "Sheet!B1", {}, force=True)
        assert entered.wait(2)
        app.store.cancel("alice", old["id"])
        new = app.store.submit("alice", project, "evaluate", "Sheet!B1", {}, force=True)
        assert new["id"] != old["id"]
    finally:
        release.set()
    assert wait(app.store, old["id"])["status"] == "cancelled"
    assert wait(app.store, new["id"])["result"]["value"] == 42


def test_refused_formula_and_excel_error_do_not_block_other_nodes(app):
    book = Workbook()
    book.active["A1"] = "=1/0"
    book.active["B1"] = "=IFERROR(A1,42)"
    book.active["C1"] = '=INDIRECT("D"&RAND())'
    book.active["D1"] = 9
    book.active["E1"] = "=2+3"
    stream = io.BytesIO()
    book.save(stream)
    imported = app.store.create(
        "alice",
        {
            "workbook": {
                "name": "mixed.xlsx",
                "data": base64.b64encode(stream.getvalue()).decode(),
            }
        },
    )
    assert wait(app.store, imported["task"]["id"])["status"] == "succeeded"
    project = imported["project"]["id"]
    original = app.store.snapshot("alice", project)["graph"]

    def evaluate(node):
        task = app.store.submit("alice", project, "evaluate", node, {}, force=True)
        finished = wait(app.store, task["id"])
        assert finished["status"] == "succeeded", finished
        return finished["result"]

    error = evaluate("Sheet!A1")
    assert error["status"] == "completed"
    assert error["value"] == "#DIV/0!" and error["valueKind"] == "error"
    guarded = evaluate("Sheet!B1")
    assert guarded["status"] == "completed" and guarded["value"] == 42
    assert {step["nodeId"] for step in guarded["steps"]} == {"Sheet!A1", "Sheet!B1"}
    assert all(
        step["calculatedProvenance"] == "targeted_recalculation"
        for step in guarded["steps"]
    )
    refused = evaluate("Sheet!C1")
    assert refused["status"] == "unsupported"
    assert refused["coverage"]["status"] == "not_evaluated"
    healthy = evaluate("Sheet!E1")
    assert healthy["status"] == "completed" and healthy["value"] == 5
    assert [step["nodeId"] for step in healthy["steps"]] == ["Sheet!E1"]
    assert healthy["coverage"]["formulaCells"] == 1
    assert app.store.snapshot("alice", project)["graph"] == original


def test_graph_asset_is_packaged_mounted_and_allowlisted(tmp_path):
    from pathlib import Path

    from linexcel import web

    app = create_app(
        tmp_path, mount_path="/tools/linexcel", resolve_user=lambda env: env.get("user")
    )
    expected = (Path(web.__file__).parent / "assets" / "app-graph.js").read_bytes()
    try:
        for path, script_name in [
            ("/tools/linexcel/assets/app-graph.js", ""),
            ("/assets/app-graph.js", "/tools/linexcel"),
        ]:
            code, body, headers = request(app, "GET", path, SCRIPT_NAME=script_name)
            assert code == 200 and body == expected
            assert headers["Content-Type"].startswith("text/javascript")
            assert int(headers["Content-Length"]) == len(expected)
            code, body, headers = request(app, "HEAD", path, SCRIPT_NAME=script_name)
            assert code == 200 and body == b""
            assert int(headers["Content-Length"]) == len(expected)
        for path in [
            "/tools/linexcel/assets/../web.py",
            "/tools/linexcel/assets/app.html",
            "/tools/linexcel/assets/unknown.js",
            "/assets/app-graph.js",
        ]:
            assert request(app, "GET", path)[0] == 404
        assert (
            request(app, "GET", "/tools/linexcel/assets/app-graph.js", user=None)[0]
            == 401
        )
        assert request(app, "POST", "/tools/linexcel/assets/app-graph.js", {})[0] == 404
    finally:
        app.close()


def test_graph_bundle_is_sent_once_then_revalidated(tmp_path):
    """A browser keeps the bundle and asks whether it changed: it is not sent
    again on each page load. The page and the API, which can hold workbook
    content, stay out of every cache."""
    app = create_app(tmp_path, resolve_user=lambda env: env.get("user"))
    try:
        for name in ["app-graph.js", "app-graph.css"]:
            code, body, headers = request(app, "GET", f"/assets/{name}")
            assert code == 200 and body
            assert headers["Cache-Control"] == "no-cache"
            etag = headers["ETag"]
            for sent in [etag, f"W/{etag}", f'"other", {etag}', "*"]:
                code, again, headers = request(
                    app, "GET", f"/assets/{name}", HTTP_IF_NONE_MATCH=sent
                )
                assert (code, again) == (304, b""), sent
                assert headers["ETag"] == etag
                assert headers["Cache-Control"] == "no-cache"
            code, again, _ = request(
                app, "GET", f"/assets/{name}", HTTP_IF_NONE_MATCH='"other"'
            )
            assert code == 200 and again == body
        css = request(app, "GET", "/assets/app-graph.css")[2]["ETag"]
        assert css != request(app, "GET", "/assets/app-graph.js")[2]["ETag"]
        for path in ["/", "/api/config"]:
            code, _, headers = request(app, "GET", path, HTTP_IF_NONE_MATCH="*")
            assert code == 200 and headers["Cache-Control"] == "no-store"
            assert "ETag" not in headers
    finally:
        app.close()


def test_uploaded_reference_change_never_reuses_old_calculation(app):
    main = Workbook()
    main.active["B1"] = "='[reference.xlsx]Sheet'!A1*2"
    stream = io.BytesIO()
    main.save(stream)
    primary = {
        "name": "main.xlsx",
        "data": base64.b64encode(stream.getvalue()).decode(),
    }
    revisions = []
    for value in (4, 9):
        reference = Workbook()
        reference.active["A1"] = value
        stream = io.BytesIO()
        reference.save(stream)
        body = {
            "workbook": primary,
            "references": [
                {
                    "name": "reference.xlsx",
                    "data": base64.b64encode(stream.getvalue()).decode(),
                }
            ],
        }
        imported = app.store.create("owner", body)
        assert wait(app.store, imported["task"]["id"])["status"] == "succeeded"
        project = imported["project"]
        assert project["name"] == "main.xlsx"
        revisions.append(project["revision"])
        task = app.store.submit("owner", project["id"], "evaluate", "Sheet!B1", {})
        completed = wait(app.store, task["id"])
        assert completed["status"] == "succeeded", completed
        assert completed["result"]["value"] == value * 2
        assert completed["patternId"].startswith("formula-sha256:")
    assert revisions[0] != revisions[1]


def test_mount_and_local_cookie(tmp_path):
    app = create_app(tmp_path, mount_path="/tools/linexcel")
    try:
        assert request(app, "GET", "/tools/linexcel")[0] == 303
        assert request(app, "GET", "", SCRIPT_NAME="/tools/linexcel")[0] == 303
        code, page, headers = request(app, "GET", "/tools/linexcel/")
        assert code == 200 and b"Linexcel" in page
        assert "HttpOnly; SameSite=Strict" in headers["Set-Cookie"]
        assert (
            request(app, "GET", "/api/config", SCRIPT_NAME="/tools/linexcel")[0] == 200
        )
        assert request(app, "GET", "/elsewhere/")[0] == 404
        assert (
            request(
                app,
                "POST",
                "/tools/linexcel/api/projects",
                {},
                HTTP_ORIGIN="https://attacker.example",
            )[0]
            == 403
        )
        assert (
            request(
                app,
                "POST",
                "/tools/linexcel/api/projects",
                {},
                CONTENT_TYPE="text/plain",
            )[0]
            == 415
        )
    finally:
        app.close()


def test_invalid_inputs_are_rejected_before_task_submission(app):
    for body in [
        [],
        {"workbook": {"name": "../bad.xlsx", "data": "UEs="}},
        {"workbook": workbook(), "budget": {"seconds": float("nan")}},
        {"workbook": workbook(), "budget": {"memoryMb": 4096}},
        {"workbook": workbook(), "references": [workbook()]},
        # A name Windows cannot hold is refused as it arrives, with a 400: a
        # reference is written under its own name, where Windows failed the
        # write with a 500.
        {"workbook": {**workbook(), "name": "budget?.xlsx"}},
        {"workbook": workbook(), "references": [{**workbook(), "name": "a?.xlsx"}]},
    ]:
        assert request(app, "POST", "/api/projects", body)[0] == 400
    assert app.store.tasks == {}
    # No half-written workspace stays behind, whoever asked.
    assert not list(app.store.root.glob("*/projects/*"))


@pytest.mark.parametrize("failure", ["reference", "import"])
def test_a_workspace_that_fails_to_be_created_leaves_no_directory(
    app, monkeypatch, failure
):
    """A full disk while the files are written, or an import that cannot be
    queued: the request fails and no half-written workspace stays behind."""
    store = app.store
    if failure == "reference":
        write_bytes = Path.write_bytes

        def full_disk(path, data):
            if path.parent.name == "references":
                raise OSError(28, "No space left on device")
            return write_bytes(path, data)

        monkeypatch.setattr(Path, "write_bytes", full_disk)
        expected = OSError
    else:

        def refused(*args, **kwargs):
            raise APIError(429, "Trop d’opérations en attente")

        monkeypatch.setattr(store, "submit", refused)
        expected = APIError
    reference = {**workbook(), "name": "reference.xlsx"}
    with pytest.raises(expected):
        store.create("owner", {"workbook": workbook(), "references": [reference]})
    projects = store.root / "owner" / "projects"
    assert not projects.exists() or not any(projects.iterdir())
    assert store.tasks == {}
    assert store.list_projects("owner") == []


@pytest.mark.parametrize(
    "name,valid",
    [
        ("book.xlsx", True),
        ("BOOK.XLSM", True),
        ("a.b.c.xla", True),
        ("add in.xlam", True),
        ("book.xls", False),
        ("book.xlsx.exe", False),
        (".xlsx", False),
        ("x" * 177 + ".xla", False),
        ("x" * 176 + ".xla", True),
        ("." * 170 + "x.xlsx", False),
        ("sub/book.xlsx", False),
        ("sub\\book.xlsx", False),
        ("C:book.xlsx", False),
        ("book\n.xlsx", False),
        ("book.xlsx ", False),
        ("CON.xlsx", False),
        ("con.2026.xlsx", False),
        ("NUL .xlsx", False),
        ("LPT¹.xlsx", False),
        ("COM0.xlsx", False),
        ("COM10.xlsx", True),
        ("CONIN$.xlsx", False),
        ("CONSOLE.xlsx", True),
        # The other characters Windows refuses in a file name, and DEL.
        ("budget?.xlsx", False),
        ("a<b.xlsx", False),
        ("a>b.xlsx", False),
        ('a"b.xlsx', False),
        ("a|b.xlsx", False),
        ("a*b.xlsx", False),
        ("book\x7f.xlsx", False),
        ("budget (v2) #1 & co, ¿€.xlsx", True),
        ("book.xlſx", False),
        ("", False),
        (None, False),
        (["book.xlsx"], False),
    ],
)
def test_workbook_filenames_are_checked_without_a_backtracking_pattern(name, valid):
    if valid:
        assert TaskStore._filename(name) == name
    else:
        with pytest.raises(APIError) as error:
            TaskStore._filename(name)
        assert error.value.status == 400


def test_the_ai_cache_key_stays_on_the_server_and_still_serves_after_a_restart(
    tmp_path, monkeypatch
):
    """A cache key is derived from the provider credential: nobody is handed one."""
    import hashlib
    import zipfile
    from dataclasses import replace

    from linexcel.web_backup import backup, restore

    def documented(*args):
        return {"result": {"markdown": "Documented."}}

    app = create_app(
        tmp_path,
        resolve_user=lambda env: env.get("user"),
        ai_enabled=True,
        ai_api_key="first-credential",
    )
    store, config = app.store, app.store.config
    # The directory of the person the requests below come from.
    owner = hashlib.sha256(b"alice").hexdigest()
    try:
        created = store.create(owner, {"workbook": workbook()})
        wait(store, created["task"]["id"])
        project = created["project"]["id"]
        monkeypatch.setattr(store, "_worker", documented)
        first = store.submit(owner, project, "document", None, {})
        assert wait(store, first["id"])["status"] == "succeeded"
        # The cache works, and results are not shared between credentials.
        assert store.submit(owner, project, "document", None, {})["id"] == first["id"]
        store.config = replace(config, ai_api_key="second-credential")
        second = store.submit(owner, project, "document", None, {})
        assert wait(store, second["id"])["status"] == "succeeded"
        assert second["id"] != first["id"]

        # No answer to a client carries a key.
        assert "aiCacheKey" not in first and "aiCacheKey" not in second
        for path in (
            f"/api/tasks/{first['id']}",
            f"/api/projects/{project}",
            f"/api/projects/{project}/export",
        ):
            code, body, _ = request(app, "GET", path)
            assert code == 200, path
            assert first["id"].encode() in body, path
            assert b"aiCacheKey" not in body, path

        # Neither does a backup, and a key written into an archive is dropped.
        archive = backup(store, owner, project)
        try:
            with zipfile.ZipFile(archive) as zf:
                assert b"aiCacheKey" not in zf.read("manifest.json")
                members = {i.filename: zf.read(i) for i in zf.infolist()}
            manifest = json.loads(members.pop("manifest.json"))
            documents = [t for t in manifest["tasks"] if t["operation"] == "document"]
            assert len(documents) == 2
            for task in documents:
                task["aiCacheKey"] = "planted"
            with zipfile.ZipFile(archive, "w") as zf:
                zf.writestr("manifest.json", json.dumps(manifest))
                for name, data in members.items():
                    zf.writestr(name, data)
            restored = restore(store, "bob", archive)
            wait(store, restored["task"]["id"])
        finally:
            archive.unlink(missing_ok=True)
        restored_path = store.project_path("bob", restored["project"]["id"])
        manifests = list(restored_path.glob("tasks/*/task.json"))
        assert len(manifests) >= 2
        assert not any(b"planted" in path.read_bytes() for path in manifests)
    finally:
        app.close()

    # The key is kept where the server looks it up: after a restart the same
    # request with the same credential is still answered from the cache.
    reopened = TaskStore(replace(config, ai_api_key="second-credential"))
    try:
        monkeypatch.setattr(reopened, "_worker", documented)
        again = reopened.submit(owner, project, "document", None, {})
        assert again["id"] == second["id"]
    finally:
        reopened.close()


def test_inside_refuses_every_way_out_of_its_directory(tmp_path):
    from linexcel.web import inside

    bases = [tmp_path / "projects"]
    if os.name == "nt":
        # The store works under an extended-length root on Windows.
        bases.append(Path("\\\\?\\" + str(tmp_path / "projects")))
    for base in bases:
        assert inside(base, "a" * 32) == base / ("a" * 32)
        assert inside(base, "book.xlsx") == base / "book.xlsx"
        for escape in (
            "..",
            ".",
            "",
            "../elsewhere",
            "x/../../elsewhere",
            "../projects-evil/x",
            str(tmp_path / "elsewhere"),
        ):
            with pytest.raises(APIError) as error:
                inside(base, escape)
            assert error.value.status == 404, escape


def test_project_and_capture_paths_stay_inside_the_owner_directory(app):
    created = app.store.create("owner", {"workbook": workbook()})
    project = created["project"]["id"]
    wait(app.store, created["task"]["id"])
    projects = app.store.root / "owner" / "projects"
    assert app.store.project_path("owner", project) == projects / project
    for identifier in ("..", "../" + project, project + "/..", project.upper(), ""):
        with pytest.raises(APIError) as error:
            app.store.project_path("owner", identifier)
        assert error.value.status == 404
    for hostile in ("../" + project, project + "/..", "..", ""):
        with pytest.raises(APIError) as error:
            app.store.capture_path("owner", project, hostile, 0)
        assert error.value.status == 404


def test_a_task_record_with_a_hostile_id_cannot_point_outside_its_project(
    app, tmp_path_factory
):
    """The second line: the first one, the check of the identifier, is skipped here.

    No request can create such a record. If one existed all the same, the
    files it names outside the project must stay out of reach.
    """
    store = app.store
    created = store.create("owner", {"workbook": workbook()})
    project = created["project"]["id"]
    wait(store, created["task"]["id"])
    # A directory outside the data directory, holding the four file names
    # the store reads. An absolute path replaces what it is joined to.
    outside = tmp_path_factory.mktemp("outside")
    (outside / "result-data.json").write_text("{}", "utf-8")
    (outside / "result-preview.json").write_text('{"planted": true}', "utf-8")
    (outside / "investigation.html").write_text("<p>outside</p>", "utf-8")
    (outside / "0.png").write_bytes(b"outside")
    hostile = str(outside)
    record = {
        "id": hostile,
        "owner": "owner",
        "projectId": project,
        "status": "succeeded",
        "resultAvailable": True,
    }
    with store.lock:
        store.tasks[hostile] = record
    shots = {"screenshots": [{}]}
    try:
        for operation, result, read in (
            ("evaluate", shots, lambda: store.task_export("owner", hostile)),
            # A stored result is read back from its preview by every answer
            # that shows the task, the task's own and a workspace's alike.
            ("evaluate", None, lambda: store.get_task("owner", hostile)),
            ("evaluate", None, lambda: store.public(record)),
            ("export_html", shots, lambda: store.task_artifact("owner", hostile)),
            (
                "capture",
                shots,
                lambda: store.capture_path("owner", project, hostile, 0),
            ),
        ):
            record.update(operation=operation, result=result)
            with pytest.raises(APIError) as error:
                read()
            assert error.value.status == 404, operation
    finally:
        with store.lock:
            del store.tasks[hostile]


def test_timeout_preserves_previous_graph_and_diagnostic(app, monkeypatch):
    imported = app.store.create("owner", {"workbook": workbook()})
    project = imported["project"]["id"]
    wait(app.store, imported["task"]["id"])
    before = app.store.snapshot("owner", project)["graph"]
    # Exercise timeout persistence independently of native RSS startup races.
    # Real memory enforcement and monitor failures have separate coverage.
    monkeypatch.setattr(
        "linexcel._process_budget.MemoryMonitor.exceeded", lambda *_: False
    )
    task = app.store.submit(
        "owner", project, "evaluate", "Sheet!B1", {"seconds": 0.001}
    )
    failed = wait(app.store, task["id"])
    assert failed["status"] == "failed"
    assert failed["error"]["kind"] == "timeout"
    assert app.store.snapshot("owner", project)["graph"] == before


def test_global_memory_admission_and_cancellation(tmp_path, monkeypatch):
    entered, release = threading.Event(), threading.Event()
    store = TaskStore(WebConfig(tmp_path, total_memory_mb=512, max_workers=2))

    def worker(task, root, event):
        entered.set()
        while not release.wait(0.01) and not event.is_set():
            pass
        return {"result": {"nodes": [], "edges": [], "meta": {}}}

    monkeypatch.setattr(store, "_worker", worker)
    try:
        first = store.create("owner", {"workbook": workbook()})["task"]
        assert entered.wait(2)
        second = store.create("owner", {"workbook": workbook()})["task"]
        assert store.tasks[second["id"]]["status"] == "queued"
        assert store.used_memory == 512
        store.cancel("owner", second["id"])
        assert wait(store, second["id"])["status"] == "cancelled"
        release.set()
        assert wait(store, first["id"])["status"] == "succeeded"
    finally:
        release.set()
        store.close()


def test_persistent_results_and_single_coordinator(tmp_path):
    store = TaskStore(WebConfig(tmp_path))
    try:
        with pytest.raises(RuntimeError, match="coordinator"):
            TaskStore(WebConfig(tmp_path))
        created = store.create("owner", {"workbook": workbook()})
        task_id = created["task"]["id"]
        assert wait(store, task_id)["status"] == "succeeded"
    finally:
        store.close()
    restored = TaskStore(WebConfig(tmp_path))
    try:
        assert restored.get_task("owner", task_id)["status"] == "succeeded"
        path = restored.project_path("owner", created["project"]["id"])
        (path / "workbook.xlsx").write_bytes(b"modified")
        with pytest.raises(APIError, match="Sources modifiées"):
            restored.submit("owner", created["project"]["id"], "import", None, {})
    finally:
        restored.close()


def test_failed_result_write_releases_worker_capacity(tmp_path, monkeypatch):
    import linexcel.web as web

    original = web._write

    def fail_final_task(path, value):
        if path.name == "task.json" and value.get("status") == "succeeded":
            raise OSError("Disk full")
        return original(path, value)

    monkeypatch.setattr(web, "_write", fail_final_task)
    store = TaskStore(WebConfig(tmp_path))
    try:
        created = store.create("owner", {"workbook": workbook()})
        task = wait(store, created["task"]["id"])
        assert task["status"] == "failed"
        assert task["error"]["kind"] == "persistence_error"
        assert store.used_memory == 0
        assert store.snapshot("owner", created["project"]["id"])["graph"]
    finally:
        store.close()


def test_terminal_status_waits_for_final_publication(app, monkeypatch):
    import linexcel.web as web

    imported = app.store.create("alice", {"workbook": workbook()})
    assert wait(app.store, imported["task"]["id"])["status"] == "succeeded"
    project = imported["project"]["id"]
    finalizing, release = threading.Event(), threading.Event()
    condition = app.store.capacity

    class PublicationBarrier:
        """Pause the worker at its final publication, with the lock free."""

        entries = 0

        def __enter__(self):
            if threading.current_thread() is not threading.main_thread():
                self.entries += 1
                if self.entries == 2:
                    finalizing.set()
                    assert release.wait(5)
            return condition.__enter__()

        def __exit__(self, *args):
            return condition.__exit__(*args)

        def __getattr__(self, name):
            return getattr(condition, name)

    original_write = web._write

    def fail_terminal_write(path, value):
        if path.name == "task.json" and value.get("status") == "succeeded":
            raise OSError("Disk full at final publication")
        return original_write(path, value)

    monkeypatch.setattr(app.store, "capacity", PublicationBarrier())
    monkeypatch.setattr(web, "_write", fail_terminal_write)
    monkeypatch.setattr(
        app.store,
        "_worker",
        lambda task, root, event: {"result": {"status": "completed", "value": 42}},
    )
    try:
        task = app.store.submit("alice", project, "evaluate", "Sheet!B1", {})
        assert finalizing.wait(2)
        assert app.store.get_task("alice", task["id"])["status"] == "running"
    finally:
        release.set()
    finished = wait(app.store, task["id"])
    assert finished["status"] == "failed"
    assert finished["error"]["kind"] == "persistence_error"
    assert app.store.used_memory == 0


@pytest.mark.skipif(os.name != "nt", reason="Windows legacy MAX_PATH regression")
def test_nested_windows_data_directory(tmp_path):
    store = TaskStore(WebConfig(tmp_path / ("nested-" * 12)))
    try:
        imported = store.create("a" * 64, {"workbook": workbook()})
        task = wait(store, imported["task"]["id"])
        assert task["status"] == "succeeded", task
        assert store.snapshot("a" * 64, imported["project"]["id"])["graph"]
    finally:
        store.close()


@pytest.mark.skipif(os.name != "nt", reason="an open file can be deleted elsewhere")
def test_a_task_keeps_its_outcome_when_its_scratch_is_released_a_moment_late(app):
    """Windows can still hold a file of a stopped worker for a moment after
    the worker is gone, and a scanner can open a file that was just written.
    The cleanup of the task then met a sharing violation, and the task ended
    as a persistence error whatever had happened to it: on a CI runner, an
    import stopped by the storage quota lost its reason that way."""
    from linexcel.lazy_store import INDEX_FILENAME

    code, body, _ = request(app, "POST", "/api/projects", {"workbook": workbook()})
    assert code == 200, body
    created = json.loads(body)
    task_id = created["task"]["id"]
    with app.store.lock:
        owner = app.store.tasks[task_id]["owner"]
    root = app.store.project_path(owner, created["project"]["id"]) / "tasks" / task_id
    request_file = root / "request.json"
    held = root / f"{INDEX_FILENAME}.held.building"

    def hold():
        # Scratch of the kind an interrupted import leaves, open elsewhere from
        # before the worker starts until a moment after the cleanup has begun.
        # The cleanup removes request.json first.
        deadline = time.monotonic() + 20
        while not request_file.exists() and time.monotonic() < deadline:
            time.sleep(0.002)
        with held.open("wb") as stream:
            stream.write(b"x")
            stream.flush()
            while request_file.exists() and time.monotonic() < deadline:
                time.sleep(0.002)
            time.sleep(0.3)

    holder = threading.Thread(target=hold)
    holder.start()
    try:
        task = wait(app.store, task_id)
    finally:
        holder.join()
    assert task["status"] == "succeeded", task.get("error")
    assert not held.exists()
