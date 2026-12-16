"""The HTTP coordinator serves bounded disk-index views, never a full graph."""

import base64
import io
import json
import threading
import time

import pytest
from openpyxl import Workbook

from linexcel.lazy_store import INDEX_FILENAME
from linexcel.web import create_app


def call(app, method, path, body=None, query="", user="alice"):
    data = json.dumps(body or {}).encode()
    response = []
    result = b"".join(
        app(
            {
                "REQUEST_METHOD": method,
                "PATH_INFO": path,
                "QUERY_STRING": query,
                "CONTENT_TYPE": "application/json",
                "CONTENT_LENGTH": str(len(data)),
                "wsgi.input": io.BytesIO(data),
                "user": user,
            },
            lambda status, headers: response.append(status),
        )
    )
    return int(response[0].split()[0]), json.loads(result)


def finish(store, task_id):
    deadline = time.monotonic() + 30
    while time.monotonic() < deadline:
        task = store.get_task(task_owner(store, task_id), task_id)
        if task["status"] in {"failed", "succeeded", "cancelled"}:
            assert task["status"] == "succeeded", task
            return task
        time.sleep(0.02)
    pytest.fail("worker did not finish")


def task_owner(store, task_id):
    return store.tasks[task_id]["owner"]


@pytest.fixture
def indexed(tmp_path):
    book = Workbook()
    for row in range(1, 451):
        book.active.cell(row, 1, row)
    book.active["B450"] = "=A450*2"
    stream = io.BytesIO()
    book.save(stream)
    app = create_app(tmp_path, resolve_user=lambda env: env.get("user"))
    try:
        code, imported = call(
            app,
            "POST",
            "/api/projects",
            {
                "workbook": {
                    "name": "pages.xlsx",
                    "data": base64.b64encode(stream.getvalue()).decode(),
                }
            },
        )
        assert code == 200
        finish(app.store, imported["task"]["id"])
        yield app, imported["project"]["id"]
    finally:
        app.close()


def test_complete_structure_pages_are_read_only_and_snapshot_scoped(indexed):
    app, project = indexed
    base = f"/api/projects/{project}/structure"
    original_tasks = set(app.store.tasks)
    nodes, snapshot = [], ""
    for offset in range(0, 451, 200):
        code, page = call(
            app, "GET", base, query=f"offset={offset}&snapshot={snapshot}"
        )
        assert code == 200
        snapshot = page["snapshot"]
        nodes.extend(page["nodes"])
        assert len(page["nodes"]) <= 200
        assert page["pagination"]["hasMore"] == (offset < 400)
    assert len({node["id"] for node in nodes}) == 451
    assert all(set(node) == {"id", "kind", "sheet"} for node in nodes)
    code, page = call(app, "GET", base, query=f"part=edges&snapshot={snapshot}")
    assert code == 200
    assert page["edges"] == [
        {"source": "Sheet!A450", "target": "Sheet!B450", "kind": "dep"}
    ]
    assert not page["pagination"]["hasMore"]
    assert set(app.store.tasks) == original_tasks  # No calculation was submitted.
    assert call(app, "GET", base, query="snapshot=stale")[0] == 409
    assert call(app, "GET", base, query="part=invalid")[0] == 400
    assert call(app, "GET", base, user="bob")[0] == 404


def test_pages_search_detail_neighborhood_and_unloaded_evaluation(indexed):
    app, project = indexed
    base = f"/api/projects/{project}"
    code, snapshot = call(app, "GET", base)
    assert code == 200
    graph = snapshot["graph"]
    assert graph["lazy"] and graph["pagination"]["total"] == 451
    assert len(graph["nodes"]) <= 200
    assert all(n["id"] != "Sheet!B450" for n in graph["nodes"])
    code, page = call(app, "GET", base + "/nodes", query="offset=400&limit=100")
    assert code == 200 and len(page["nodes"]) == 51
    code, found = call(app, "GET", base + "/nodes", query="q=B450&limit=20")
    assert code == 200 and [n["id"] for n in found["nodes"]] == ["Sheet!B450"]
    code, node = call(app, "GET", base + "/node", query="nodeId=Sheet%21B450")
    assert code == 200 and node["node"]["formula"] == "=A450*2"
    code, around = call(app, "GET", base + "/neighborhood", query="nodeId=Sheet%21B450")
    assert code == 200
    assert {n["id"] for n in around["nodes"]} == {"Sheet!B450", "Sheet!A450"}
    code, submitted = call(
        app,
        "POST",
        base + "/tasks",
        {
            "operation": "evaluate",
            "nodeId": "Sheet!B450",
        },
    )
    assert code == 200
    assert finish(app.store, submitted["task"]["id"])["result"]["value"] == 900
    owner = task_owner(app.store, submitted["task"]["id"])
    root = app.store.project_path(owner, project)
    assert (root / INDEX_FILENAME).is_file() and not (root / "graph.json").exists()
    assert app.store.tasks[submitted["task"]["id"]]["result"] is None
    _, reconnected = call(app, "GET", base)
    assert all(t["result"] is None for t in reconnected["tasks"])
    assert any(t.get("resultAvailable") for t in reconnected["tasks"])
    code, exported = call(app, "GET", f"/api/tasks/{submitted['task']['id']}/export")
    assert code == 200 and exported["value"] == 900
    assert (
        call(app, "GET", f"/api/tasks/{submitted['task']['id']}/export", user="bob")[0]
        == 404
    )


def test_disk_queries_are_owner_scoped_and_validate_bounds(indexed):
    app, project = indexed
    for endpoint in ("nodes", "node", "neighborhood", "patterns"):
        path = f"/api/projects/{project}/{endpoint}"
        assert call(app, "GET", path, user="bob")[0] == 404
    for query in (
        "limit=201",
        "limit=0",
        "offset=-1",
        "depth=21",
        "depth=0",
        "depth=-1",
        "depth=x",
        "limit=x",
        "q=a&q=b",
        "kind=invalid",
    ):
        assert call(app, "GET", f"/api/projects/{project}/nodes", query=query)[0] == 400


@pytest.mark.parametrize("depth", [3, 8, 20])
def test_disk_neighborhood_accepts_deeper_bounded_read_only_queries(indexed, depth):
    app, project = indexed
    original_tasks = set(app.store.tasks)
    code, around = call(
        app,
        "GET",
        f"/api/projects/{project}/neighborhood",
        query=f"nodeId=Sheet%21B450&depth={depth}",
    )
    assert code == 200
    assert around["depth"] == depth
    assert {node["id"] for node in around["nodes"]} == {"Sheet!A450", "Sheet!B450"}
    assert not around["pagination"]["truncated"]
    assert around["pagination"]["limit"] == 200
    assert set(app.store.tasks) == original_tasks


def test_sheet_navigation_can_find_a_formula_beyond_the_first_page(indexed):
    app, project = indexed
    endpoint = f"/api/projects/{project}/nodes"
    original_tasks = set(app.store.tasks)
    code, page = call(app, "GET", endpoint, query="sheet=Sheet&kind=cell&limit=1")
    assert code == 200
    assert [node["id"] for node in page["nodes"]] == ["Sheet!B450"]
    assert page["pagination"]["total"] == 1
    code, page = call(app, "GET", endpoint, query="sheet=Sheet&kind=input&limit=1")
    assert code == 200 and page["nodes"][0]["id"] == "Sheet!A1"
    code, page = call(app, "GET", endpoint, query="q=Sheet!A1&kind=cell")
    assert code == 200 and page["nodes"] == []
    assert set(app.store.tasks) == original_tasks


def test_evidence_counts_describe_full_index_not_sample(indexed):
    from linexcel.lazy_store import evidence_graph
    from linexcel.web_ai import evidence

    app, project = indexed
    owner = next(iter(app.store.tasks.values()))["owner"]
    graph = evidence_graph(app.store.project_path(owner, project) / INDEX_FILENAME)
    dossier = evidence(graph, None, [])
    assert dossier["nodeCounts"] == {"cell": 1, "input": 450}
    retained = len(dossier["formula_patterns"]) + len(dossier["value_samples"])
    assert 0 < retained < 451
    assert dossier["omittedNodes"] + retained == 451
    assert [item["node_id"] for item in dossier["formula_patterns"]] == ["Sheet!B450"]
    assert dossier["perSheetCounts"]["Sheet"]["input"] == 450


def test_task_history_is_small_and_full_steps_remain_downloadable(indexed):
    app, project = indexed
    original = next(iter(app.store.tasks.values()))
    task = {**original, "operation": "evaluate", "nodeId": "Sheet!B450"}
    task_id = task["id"]
    path = app.store.project_path(task["owner"], project) / "tasks" / task_id
    result = {"value": 900, "steps": [{"nodeId": f"Sheet!A{i}"} for i in range(600)]}
    app.store._save_result(path, task, result)
    app.store.tasks[task_id] = task
    assert task["result"] is None
    code, observed = call(app, "GET", f"/api/tasks/{task_id}")
    assert code == 200
    preview = observed["task"]["result"]
    assert len(preview["steps"]) == 200
    assert preview["stepsPagination"]["total"] == 600
    code, downloaded = call(app, "GET", f"/api/tasks/{task_id}/export")
    assert code == 200 and downloaded == result


def test_index_disk_quota_is_independent_of_compressed_upload_limit(tmp_path):
    book = Workbook(write_only=True)
    sheet = book.create_sheet()
    # Formulas stay one record per cell in the index; literal values would
    # fit in a few hundred kilobytes of grid (index schema 5). 6,000 formulas
    # give an index of about 8.5 MiB, twice the size asserted below; 30,000
    # gave 42 MiB and an import that outlasted `finish` on a CI Windows runner.
    for row in range(2000):
        sheet.append([f"={row}+1", f"={row}+2", f"={row}+3"])
    stream = io.BytesIO()
    book.save(stream)
    assert len(stream.getvalue()) < 1048576
    app = create_app(
        tmp_path,
        resolve_user=lambda env: env.get("user"),
        max_upload_mb=1,
        max_storage_mb=64,
    )
    try:
        code, imported = call(
            app,
            "POST",
            "/api/projects",
            {
                "workbook": {
                    "name": "compressed.xlsx",
                    "data": base64.b64encode(stream.getvalue()).decode(),
                }
            },
        )
        assert code == 200
        task = finish(app.store, imported["task"]["id"])
        root = app.store.project_path(task["owner"], task["projectId"])
        assert (root / INDEX_FILENAME).stat().st_size > 4 * 1048576
    finally:
        app.close()


def test_hierarchy_task_persists_and_import_invalidates_it(indexed):
    app, project = indexed
    base = f"/api/projects/{project}"
    assert call(app, "GET", base + "/graph-view")[0] == 409
    code, built = call(app, "POST", base + "/tasks", {"operation": "build_graph"})
    assert code == 200
    assert built["task"]["budget"]["seconds"] == 3600
    finish(app.store, built["task"]["id"])
    count = len(app.store.tasks)
    code, view = call(app, "GET", base + "/graph-view")
    assert code == 200
    assert view["meta"]["nodeCount"] == 451
    assert view["meta"]["edgeCount"] == 1
    assert len(view["nodes"]) <= 33
    code, located = call(app, "GET", base + "/graph-view", query="nodeId=Sheet!B450")
    assert code == 200
    assert any(n.get("nodeId") == "Sheet!B450" for n in located["nodes"])
    assert len(app.store.tasks) == count  # Reading a view never evaluates.
    assert call(app, "GET", base + "/graph-view", user="bob")[0] == 404
    assert call(app, "GET", base + "/graph-view", query="view=bogus")[0] == 400
    assert call(app, "GET", base + "/graph-view", query="view=123456")[0] == 404
    assert call(app, "GET", base + "/graph-view", query="nodeId=missing")[0] == 404
    code, cached = call(app, "POST", base + "/tasks", {"operation": "build_graph"})
    assert code == 200 and cached["task"]["id"] == built["task"]["id"]
    code, imported = call(
        app, "POST", base + "/tasks", {"operation": "import", "force": True}
    )
    assert code == 200 and imported["task"]["budget"]["seconds"] == 3600
    finish(app.store, imported["task"]["id"])
    assert call(app, "GET", base + "/graph-view")[0] == 409
    code, rebuilt = call(app, "POST", base + "/tasks", {"operation": "build_graph"})
    assert code == 200 and rebuilt["task"]["id"] != built["task"]["id"]
    finish(app.store, rebuilt["task"]["id"])
    assert call(app, "GET", base + "/graph-view")[0] == 200


def test_hierarchy_and_import_exclude_each_other_and_failure_keeps_old_graph(
    indexed, monkeypatch
):
    import threading

    app, project = indexed
    base = f"/api/projects/{project}"
    _, built = call(app, "POST", base + "/tasks", {"operation": "build_graph"})
    finish(app.store, built["task"]["id"])
    entered, release = threading.Event(), threading.Event()
    original_worker = app.store._worker

    def wait_worker(task, root, event):
        entered.set()
        release.wait(10)
        return {"error": {"kind": "test_failure", "message": "forced failure"}}

    monkeypatch.setattr(app.store, "_worker", wait_worker)
    try:
        _, failed = call(
            app, "POST", base + "/tasks", {"operation": "build_graph", "force": True}
        )
        assert entered.wait(5)
        assert (
            call(app, "POST", base + "/tasks", {"operation": "import", "force": True})[
                0
            ]
            == 409
        )
    finally:
        release.set()
    deadline = time.monotonic() + 10
    while app.store.tasks[failed["task"]["id"]]["status"] not in {
        "failed",
        "succeeded",
    }:
        assert time.monotonic() < deadline
        time.sleep(0.02)
    assert app.store.tasks[failed["task"]["id"]]["status"] == "failed"
    assert call(app, "GET", base + "/graph-view")[0] == 200
    monkeypatch.setattr(app.store, "_worker", original_worker)


def test_exact_node_search_does_not_include_prefix_matches(indexed):
    app, project = indexed
    code, found = call(app, "GET", f"/api/projects/{project}/nodes", query="q=Sheet!A4")
    assert code == 200
    assert found["pagination"]["total"] == 1
    assert [n["id"] for n in found["nodes"]] == ["Sheet!A4"]
    assert found["pagination"]["cursor"] is None


def test_nodes_search_cursor_api_contract(indexed):
    import os
    from urllib.parse import quote

    app, project = indexed
    endpoint = f"/api/projects/{project}/nodes"
    code, first = call(app, "GET", endpoint, query="q=Sheet!A4&limit=1")
    assert code == 200
    assert first["pagination"]["cursor"] is None

    code, page1 = call(app, "GET", endpoint, query="q=Sheet!A&limit=3")
    assert code == 200
    cursor1 = page1["pagination"]["cursor"]
    assert page1["pagination"]["hasMore"] is True and cursor1 is not None
    code, page2 = call(
        app, "GET", endpoint, query=f"q=Sheet!A&limit=3&cursor={quote(cursor1)}"
    )
    assert code == 200
    assert page2["pagination"]["offset"] == 3
    ids1 = [n["id"] for n in page1["nodes"]]
    ids2 = [n["id"] for n in page2["nodes"]]
    assert len(ids1) == 3 and len(ids2) == 3 and not (set(ids1) & set(ids2))

    # Rejects combining cursor + offset, invalid cursors, and mismatched queries.
    assert (
        call(
            app,
            "GET",
            endpoint,
            query=f"q=Sheet!A&limit=3&offset=3&cursor={quote(cursor1)}",
        )[0]
        == 400
    )
    assert call(app, "GET", endpoint, query="q=Sheet!A&cursor=bad-token")[0] == 400
    assert (
        call(app, "GET", endpoint, query=f"q=Sheet!B&cursor={quote(cursor1)}")[0] == 400
    )

    # Touching the on-disk index makes the old cursor stale (409).
    owner = next(iter(app.store.tasks.values()))["owner"]
    index_path = app.store.project_path(owner, project) / INDEX_FILENAME
    stat = index_path.stat()
    os.utime(index_path, ns=(stat.st_atime_ns, stat.st_mtime_ns + 1_000_000_000))
    assert (
        call(app, "GET", endpoint, query=f"q=Sheet!A&limit=3&cursor={quote(cursor1)}")[
            0
        ]
        == 409
    )


class HeldSearch:
    """Keeps the first search for "held" open on its index, as a long one is."""

    def __init__(self, monkeypatch, app, project):
        from linexcel import lazy_store

        self.reading, self.finish = threading.Event(), threading.Event()
        self.answer = []
        real = lazy_store.graph_page

        def graph_page(index, **kwargs):
            if kwargs.get("query") != "held" or self.reading.is_set():
                return real(index, **kwargs)
            with lazy_store.WorkbookIndex(index):
                self.reading.set()
                deadline = time.monotonic() + 20
                while time.monotonic() < deadline and not self.finish.is_set():
                    if kwargs["stopped"]():
                        raise lazy_store.ReadStoppedError
                    time.sleep(0.005)
            return real(index, **kwargs)

        monkeypatch.setattr(lazy_store, "graph_page", graph_page)
        path = f"/api/projects/{project}/nodes"
        self.thread = threading.Thread(
            target=lambda: self.answer.extend(call(app, "GET", path, query="q=held"))
        )

    def __enter__(self):
        self.thread.start()
        assert self.reading.wait(10)
        return self

    def __exit__(self, *_):
        self.finish.set()
        self.thread.join(30)


def test_a_search_holds_up_no_other_request(indexed, monkeypatch):
    app, project = indexed
    base = f"/api/projects/{project}"
    answered = threading.Event()

    def others():
        assert call(app, "GET", base + "/node", query="nodeId=Sheet!A7")[0] == 200
        assert (
            call(app, "GET", base + "/neighborhood", query="nodeId=Sheet!B450")[0]
            == 200
        )
        assert call(app, "GET", base + "/nodes", query="offset=200")[0] == 200
        assert call(app, "GET", "/api/projects")[0] == 200
        answered.set()

    with HeldSearch(monkeypatch, app, project) as search:
        threading.Thread(target=others, daemon=True).start()
        waited = answered.wait(10)
        assert search.thread.is_alive()
    assert waited, "the requests waited for the search to end"
    assert search.answer[0] == 200


def test_an_import_replaces_the_index_a_search_reads_and_the_search_answers(
    indexed, monkeypatch
):
    app, project = indexed
    with HeldSearch(monkeypatch, app, project) as search:
        code, imported = call(
            app,
            "POST",
            f"/api/projects/{project}/tasks",
            {"operation": "import", "force": True},
        )
        assert code == 200
        finish(app.store, imported["task"]["id"])
        search.thread.join(10)
        # Read again from the new index, without being told to end.
        assert search.answer[0] == 200
        assert search.answer[1]["pagination"]["total"] == 0


def test_a_workspace_is_deleted_while_a_search_reads_it(indexed, monkeypatch):
    app, project = indexed
    with HeldSearch(monkeypatch, app, project) as search:
        assert call(app, "DELETE", f"/api/projects/{project}")[0] == 200
        search.thread.join(10)
        assert search.answer[0] == 404


def test_the_server_stops_while_a_search_runs(indexed, monkeypatch):
    app, project = indexed
    with HeldSearch(monkeypatch, app, project) as search:
        app.close()
        search.thread.join(10)
        assert search.answer[0] == 503
