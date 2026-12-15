"""An agent's view through the official SDK, over a real pair of pipes."""

import asyncio
import json
import re

import pytest
from openpyxl import Workbook
from test_agent_cli import make_heavy, save_wide
from test_agent_cli_risks import save_book
from test_agent_cli_trace import save_model

from linexcel.queries import OPERATIONS

mcp = pytest.importorskip("mcp")
pytestmark = pytest.mark.anyio


@pytest.fixture
def anyio_backend():
    return "asyncio"


@pytest.fixture
async def client():
    params = mcp.StdioServerParameters(command="linexcel", args=["mcp"])
    async with mcp.Client(params) as session:
        yield session


def save(path, first=1, rows=60):
    book = Workbook(write_only=True)
    data = book.create_sheet("Data")
    for row in range(1, rows + 1):
        data.append([first + row - 1, f"=A{row}*2", "€" * 100])
    book.save(path)


@pytest.fixture
def book(tmp_path):
    path = tmp_path / "prix été.xlsx"
    save(path)
    return {"workbook": str(path), "data_dir": str(tmp_path / "cache")}


async def call(client, name, arguments):
    result = await client.call_tool(name, arguments)
    body = result.structured_content
    assert body is not None, result.content
    assert body["op"] == name and body["v"] == 1
    assert result.is_error is not body["ok"]
    assert json.loads(result.content[0].text) == body
    if body["ok"]:
        said = [*body["coverage"]["reasons"], *body["warnings"]]
    else:
        said = [body["error"]["message"]]
    # A tool has arguments, not the options of a command line.
    assert not re.search("--[a-z]", " ".join(said)), said
    if body["ok"]:
        assert len(result.content[0].text.encode()) <= arguments.get("max_bytes", 16384)
    return body


async def test_tools_describe_the_arguments_of_each_question(client):
    tools = {t.name: t for t in (await client.list_tools()).tools}
    questions = {"inspect", "index", "sheets", "cell", "trace", "links", "calc"}
    assert questions <= tools.keys()
    assert tools.keys() == OPERATIONS.keys()
    for name, operation in OPERATIONS.items():
        assert set(tools[name].input_schema["properties"]) == set(operation.inputs)
        hints = tools[name].annotations
        assert hints is not None
        assert hints.read_only_hint and hints.destructive_hint is False
        assert hints.idempotent_hint and hints.open_world_hint is False
    for name in questions:
        schema = tools[name].input_schema
        assert schema["type"] == "object" and schema["additionalProperties"] is False
        props = schema["properties"]
        about_cells = name in {"cell", "trace", "calc"}
        required = {"workbook", "refs"} if about_cells else {"workbook"}
        assert set(schema["required"]) == required
        assert props["workbook"]["type"] == "string"
        assert props["max_bytes"]["default"] == 16384
        assert {"fields", "memory_mb", "seconds", "storage_mb"} <= props.keys()
        assert {"data_dir", "refs_dir"} <= props.keys()
        assert "op" not in props
        assert ("refs" in props) == about_cells
        assert ("rebuild" in props) == (name == "index")
        assert ("cursor" in props) == (name != "index")
        if name != "index":
            assert props["limit"]["default"] == 25
        else:
            assert "limit" not in props
    cell, trace, links, calc = (
        tools[name].input_schema["properties"]
        for name in ("cell", "trace", "links", "calc")
    )
    assert cell["refs"]["items"]["type"] == "string"
    assert "maxItems" not in cell["refs"]
    assert trace["refs"]["maxItems"] == calc["refs"]["maxItems"] == 1
    assert trace["direction"]["enum"] == ["precedents", "dependents"]
    defaults = [trace[name]["default"] for name in ("direction", "depth", "nodes")]
    assert defaults == ["precedents", 2, 200]
    for argument in (trace["depth"], trace["nodes"], links["source"]):
        assert argument["description"]
    assert not {"direction", "depth", "nodes"} & (cell.keys() | links.keys())


async def test_pages_drain_whole_and_in_order_without_writing_the_source(
    client, book, tmp_path
):
    path = tmp_path / "prix été.xlsx"
    before = path.read_bytes(), path.stat().st_mtime_ns
    inspected = await call(client, "inspect", book)
    limits = inspected["items"][0]["limits"]
    assert limits["seconds"] == 50 and limits["memoryMb"] >= 1024
    page = await call(client, "cell", {**book, "refs": ["Data!A1:A60"]})
    assert len(page["items"]) == 25 and page["page"]["more"]
    indexed = await call(client, "index", book)
    assert indexed["items"][0]["reused"]
    args = {**book, "refs": ["Data!C1:C60"], "max_bytes": 2048, "fields": ["saved"]}
    rows = []
    while True:
        reply = await call(client, "cell", args)
        assert reply["snapshot"] == indexed["snapshot"]
        assert reply["coverage"]["complete"] and reply["untrusted"]
        assert 0 < len(reply["items"]) < 25
        rows.extend(reply["items"])
        assert len(rows) <= 60
        if not reply["page"]["more"]:
            assert reply["page"]["cursor"] is None
            break
        args["cursor"] = reply["page"]["cursor"]
    assert [row["id"] for row in rows] == [f"Data!C{i}" for i in range(1, 61)]
    assert all(row["saved"]["value"] == "€" * 100 for row in rows)
    assert (path.read_bytes(), path.stat().st_mtime_ns) == before


@pytest.fixture
def model(tmp_path):
    save_model(tmp_path / "model.xlsx")
    return {
        "workbook": str(tmp_path / "model.xlsx"),
        "data_dir": str(tmp_path / "cache"),
    }


async def test_a_trace_drains_and_says_what_its_limits_left_out(client, model):
    args = {**model, "refs": ["Data!A3"], "direction": "dependents", "depth": 5}
    cells = []
    while True:
        reply = await call(client, "trace", {**args, "limit": 2})
        assert reply["coverage"]["complete"]
        cells += [(item["id"], item["distance"]) for item in reply["items"]]
        if not reply["page"]["more"]:
            break
        assert len(cells) < 20
        args["cursor"] = reply["page"]["cursor"]
    assert dict(cells) == {
        "Data!A3": 0,
        "Data!A1:A5": 1,
        "Data!B1": 1,
        "Data!B3": 1,
        "Data!B2": 2,
        "'Out put'!A1": 3,
        "'Out put'!A5": 4,
    }
    assert len(cells) == 7
    del args["cursor"]
    for argument, value in (("depth", 1), ("nodes", 2)):
        coverage = (await call(client, "trace", {**args, argument: value}))["coverage"]
        assert not coverage["complete"]
        assert f"{argument} {value}" in " ".join(coverage["reasons"])
    link = await call(client, "trace", {**model, "refs": ["Out put!A3"]})
    assert "(see refs_dir)" in " ".join(link["coverage"]["reasons"])


async def test_links_and_the_formulas_behind_one(client, model):
    book, *sheets = (await call(client, "links", model))["items"]
    assert (book["id"], book["supplied"]) == ("rates.xlsx", False)
    assert [sheet["id"] for sheet in sheets] == ["Data -> 'Out put'", "Data -> Dyn"]
    (reader,) = (await call(client, "links", {**model, "source": "rates.xlsx"}))[
        "items"
    ]
    assert reader["id"] == "'Out put'!A3"


async def test_a_cell_is_calculated_or_the_error_says_what_is_known(client, model):
    (item,) = (await call(client, "calc", {**model, "refs": ["Data!B2"]}))["items"]
    assert item["saved"]["value"] == 999 and item["calculated"]["value"] == 30
    assert item["comparison"] == "different"
    args = {**model, "refs": ["Out put!A7"]}
    error = (await call(client, "calc", args))["error"]
    assert error["code"] == "unsupported" and error["retry"] is None
    assert error["known"]["formula"] == '=FILTERXML(A8,"//a")'


async def drain(client, name, arguments):
    items = []
    while True:
        reply = await call(client, name, arguments)
        items += reply["items"]
        if not reply["page"]["more"]:
            return items
        arguments = {**arguments, "cursor": reply["page"]["cursor"]}


async def test_risks_are_chosen_by_kind_paged_and_bounded(client, book, tmp_path):
    cells = {f"A{row}": f"=B{row}*{row + 1}" for row in range(1, 31)}
    cells |= {"C1": "€" * 400, "D1": "=A1&NOW()"}
    save_book(tmp_path / "prix été.xlsx", {"Été": cells})
    args = {**book, "kind": ["volatile", "constant"], "max_bytes": 900}
    found = await drain(client, "risks", args)
    assert {item["id"]: item["risk"] for item in found} == {"'Été'!D1": "volatile"} | {
        f"'Été'!A{row}": "constant" for row in range(1, 31)
    }
    stale = {"A1": 1, "B1": ("=A1*2", 5), "B2": ("=A1*2", 2)}
    other = tmp_path / "stale.xlsx"
    save_book(other, {"S": stale})
    query = {**book, "workbook": str(other), "kind": ["stale"]}
    (item,) = await drain(client, "risks", query)
    assert (item["id"], item["calculated"]["value"]) == ("S!B1", 2)
    await retry(client, "risks", {**query, "seconds": 0.05}, "limit")
    again = await retry(client, "risks", {**args, "kind": ["colour"]}, "usage")
    assert again["coverage"]["scope"].startswith("constant,unread")
    page = await call(client, "risks", {**args, "limit": 1})
    save(tmp_path / "prix été.xlsx")
    stale = {**args, "limit": 1, "cursor": page["page"]["cursor"]}
    new = await retry(client, "risks", stale, "stale_cursor")
    assert new["items"][0]["id"] == "Data!B1"
    await retry(client, "risks", {**args, "max_bytes": 10}, "limit")


async def test_two_versions_are_compared_page_by_page(client, book, tmp_path):
    new = tmp_path / "prix été 2.xlsx"
    cells = {f"A{row}": row for row in range(1, 31)}
    cells |= {f"B{row}": (f"=A{row}*2", 1) for row in range(1, 31)}
    save_book(tmp_path / "prix été.xlsx", {"Été": cells, "Old": {"A1": 1}})
    changed = cells | {f"B{row}": (f"=A{row}*3", 2) for row in range(1, 31)}
    changed |= {"A1": "€", "B9": (cells["B9"][0], 5)}
    save_book(new, {"Été": changed, "New": {"A1": 2}})
    args = {**book, "new_workbook": str(new), "max_bytes": 1_200}
    found = await drain(client, "diff", args)
    assert [(item["id"], item["change"]) for item in found[:2]] == [
        ("Old", "removed"),
        ("New", "added"),
    ]
    edited = [f"'Été'!B{row}" for row in range(1, 31) if row != 9]
    assert [item["id"] for item in found[2:]] == ["'Été'!A1", *edited]
    results = await drain(client, "diff", {**args, "kind": ["result"]})
    assert [item["id"] for item in results[2:]] == ["'Été'!B9"]
    paired = await drain(client, "diff", {**args, "renamed": ["Old=New"]})
    assert paired[-1]["id"] == "New!A1"
    missing = await call(client, "diff", book)
    assert missing["error"]["code"] == "usage"
    await retry(client, "diff", {**args, "max_bytes": 10}, "limit")
    await retry(client, "diff", {**args, "kind": ["colour"]}, "usage")
    await retry(client, "diff", {**args, "renamed": ["Old=Nowhere"]}, "usage")
    page = await call(client, "diff", args)
    save(new)
    stale = {**args, "cursor": page["page"]["cursor"]}
    await retry(client, "diff", stale, "stale_cursor")


async def retry(client, name, arguments, code):
    failed = []
    while not (body := await call(client, name, arguments))["ok"]:
        assert body["error"]["code"] == code
        if limit := body["error"].get("limit"):
            assert limit in arguments
            assert limit in body["error"]["message"]
            assert "--" not in body["error"]["message"]
        failed.append({"name": name, "arguments": arguments})
        again = body["error"]["retry"]
        assert again and again not in failed
        name, arguments = again["name"], again["arguments"]
    assert failed
    return body


async def test_stale_cursor_restarts_on_the_changed_bytes(client, book, tmp_path):
    query = {**book, "refs": ["Data!A1:A60"], "limit": 1}
    page = await call(client, "cell", query)
    save(tmp_path / "prix été.xlsx", first=42)
    query["cursor"] = page["page"]["cursor"]
    new = await retry(client, "cell", query, "stale_cursor")
    assert new["items"][0]["saved"]["value"] == 42


async def test_retries_are_accepted_tool_calls(client, book, tmp_path):
    cache = tmp_path / "cache"
    cache.mkdir()
    (cache / "other").write_bytes(bytes(1024 * 1024))
    await retry(client, "index", {**book, "storage_mb": 1}, "limit")
    await retry(client, "index", {**book, "seconds": 0.001, "rebuild": True}, "limit")
    await retry(client, "sheets", {**book, "limit": 201}, "usage")
    await retry(client, "inspect", {**book, "max_bytes": 2**20 + 1}, "usage")
    await retry(client, "inspect", {**book, "max_bytes": 1}, "limit")
    query = {**book, "refs": ["Data!C1"], "max_bytes": 10}
    page = await retry(client, "cell", query, "limit")
    assert page["items"][0]["saved"]["value"] == "€" * 100
    sheets = await retry(client, "cell", {**book, "refs": ["X!A1"]}, "unknown_sheet")
    assert sheets["op"] == "sheets" and sheets["items"][0]["id"] == "Data"


async def test_every_retry_of_a_trace_links_or_calc_gets_further(client, model):
    await call(client, "index", model)
    trace = {**model, "refs": ["Data!B2"]}
    for changed in ({"depth": 9_999}, {"nodes": 0}, {"fields": ["colour"]}):
        await retry(client, "trace", {**trace, **changed}, "usage")
    kept = {**trace, "direction": "dependents", "depth": 1, "max_bytes": 300}
    reply = await retry(client, "trace", kept, "limit")
    # The retry still asks what the failed call did: by default, two cells
    # away would be all of them.
    assert reply["coverage"]["scope"] == "dependents"
    assert "beyond depth 1" in " ".join(reply["coverage"]["reasons"])
    await retry(client, "links", {**model, "source": "nowhere"}, "usage")
    await retry(client, "links", {**model, "max_bytes": 100}, "limit")
    reply = await retry(client, "calc", {**trace, "seconds": 0.01}, "limit")
    assert reply["items"][0]["calculated"]["value"] == 30
    for name in ("trace", "calc"):
        unknown = {**model, "refs": ["Nowhere!A1"]}
        assert (await retry(client, name, unknown, "unknown_sheet"))["op"] == "sheets"
        two = {**model, "refs": ["Data!A1", "Data!A2"]}
        assert (await call(client, name, two))["error"]["code"] == "usage"


async def test_a_partial_answer_names_the_argument_to_raise(client, book, tmp_path):
    save_wide(tmp_path / "prix été.xlsx")
    reply = await call(client, "sheets", {**book, "storage_mb": 12})
    assert not reply["coverage"]["complete"]
    assert "storage_mb was 12" in " ".join(reply["warnings"])


async def test_missing_workbook_and_invalid_arguments_are_tool_errors(client, book):
    error = await call(client, "cell", {**book, "refs": "Data!A1"})
    assert error["error"]["code"] == "usage"
    extra = await call(client, "sheets", {**book, "rebuild": True})
    assert extra["error"]["code"] == "usage"
    missing = await call(client, "sheets", {**book, "workbook": "missing.xlsx"})
    assert missing["error"]["code"] == "unreadable"
    assert missing["error"]["retry"] is None


async def test_unexpected_failure_is_an_envelope_and_the_session_survives(client, book):
    bad = await call(client, "sheets", {**book, "data_dir": book["workbook"]})
    assert bad["error"]["code"] == "internal"
    assert bad["error"]["phase"] == "command" and bad["error"]["retry"] is None
    assert (await call(client, "inspect", book))["ok"]


@pytest.mark.slow
async def test_import_hits_the_worker_memory_cap_and_can_be_retried(
    client, book, tmp_path
):
    make_heavy(tmp_path / "prix été.xlsx")
    args = {**book, "memory_mb": 128}
    error = (await call(client, "index", args))["error"]
    assert (error["limit"], error["value"]) == ("memory_mb", 128)
    assert "memory_mb" in error["message"]
    assert error["retry"] != {"name": "index", "arguments": args}
    assert (await call(client, **error["retry"]))["ok"]


@pytest.mark.slow
async def test_cancel_stops_a_build_while_other_calls_finish(client, book, tmp_path):
    save(tmp_path / "prix été.xlsx", rows=40_000)
    cache = tmp_path / "cache"
    building = asyncio.create_task(client.call_tool("index", book))
    async with asyncio.timeout(30):
        while not list(cache.rglob("*.building")):
            assert not building.done()
            await asyncio.sleep(0.01)
        other = await call(client, "inspect", book)
        assert not other["items"][0]["indexed"] and not building.done()
        second = tmp_path / "second.xlsx"
        save(second, first=42)
        args = {**book, "workbook": str(second), "seconds": 0.05}
        error = (await call(client, "sheets", args))["error"]
        assert error["phase"] == "waiting"
        assert (
            "Another build or calculation holds the data directory" in error["message"]
        )
        assert error["code"] == "limit" and error["limit"] == "seconds"
        assert error["retry"]["arguments"]["seconds"] > args["seconds"]
        building.cancel()
        with pytest.raises(asyncio.CancelledError):
            await building
        while list(cache.rglob("*.building")):
            await asyncio.sleep(0.01)
    assert not (await call(client, "inspect", book))["items"][0]["indexed"]
    assert (await call(client, **error["retry"]))["items"][0]["id"] == "Data"


@pytest.mark.slow
async def test_calls_that_wait_for_a_build_do_not_hold_up_the_others(
    client, book, tmp_path
):
    """More of them than a server has threads by default, on any machine."""
    save(tmp_path / "prix été.xlsx", rows=40_000)
    save(tmp_path / "second.xlsx")
    small = {**book, "workbook": str(tmp_path / "second.xlsx")}
    calls = [asyncio.create_task(client.call_tool("index", book))]
    async with asyncio.timeout(60):
        while not list((tmp_path / "cache").rglob("*.building")):
            assert not calls[0].done()
            await asyncio.sleep(0.01)
        calls += [
            asyncio.create_task(client.call_tool("sheets", small)) for _ in range(40)
        ]
        await asyncio.sleep(0)  # They are sent before the next call.
        assert (await call(client, "inspect", small))["ok"]
        assert not any(task.done() for task in calls)
        for task in calls:
            task.cancel()
        reply = await call(client, "sheets", small)
        assert reply["ok"], json.dumps(reply)
        assert reply["items"][0]["id"] == "Data"


async def test_calls_beyond_those_answered_at_once_are_queued(client, book):
    many = [asyncio.create_task(call(client, "inspect", book)) for _ in range(120)]
    for reply in await asyncio.gather(*many):
        assert reply["items"][1]["id"] == "Data"


@pytest.mark.slow
async def test_a_calculation_waits_for_the_build_of_another_workbook(
    client, book, model, tmp_path
):
    await call(client, "index", model)
    save(tmp_path / "prix été.xlsx", rows=40_000)
    calc = {**model, "refs": ["Data!B2"]}
    building = asyncio.create_task(client.call_tool("index", book))
    async with asyncio.timeout(60):
        while not list((tmp_path / "cache").rglob("*.building")):
            assert not building.done()
            await asyncio.sleep(0.01)
        error = (await call(client, "calc", {**calc, "seconds": 0.05}))["error"]
        assert (error["code"], error["limit"]) == ("limit", "seconds")
        assert "holds the data directory" in error["message"]
        assert (await call(client, "trace", calc))["ok"]
        waiting = asyncio.create_task(call(client, **error["retry"]))
        assert not building.done()
        building.cancel()
        reply = await waiting
    assert reply["items"][0]["calculated"]["value"] == 30
