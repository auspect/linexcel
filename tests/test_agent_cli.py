"""The agent-facing commands, driven as an agent drives them: real processes.

Expected values are written by hand from the workbook built here; none comes
from linexcel.
"""

import datetime as dt
import hashlib
import io
import json
import os
import re
import signal
import subprocess
import sys
import time
import zipfile
from concurrent.futures import ThreadPoolExecutor

import pytest
from openpyxl import Workbook

pytestmark = pytest.mark.xfail(strict=True, reason="written before the commands")

DEFAULT_ITEMS, DEFAULT_BYTES = 25, 16 * 1024
ROWS = 40


def save(path, cell_b2="=A2*2", notes="note"):
    """Three sheets; only the saved results set below exist in the file."""
    book = Workbook()
    data = book.active
    data.title = "Data"
    for row in range(1, ROWS + 1):
        data.append([row, f"=A{row}*2", notes])
    data["B2"] = cell_b2
    facts = book.create_sheet("Saved Facts")
    facts["A1"], facts["A2"], facts["A3"] = 0, "", True
    facts["A4"] = dt.datetime(2026, 3, 1)
    facts["A5"], facts["A6"] = "=1/0", "=Data!A1"
    facts["A7"] = "prix: 12 € 😀"
    book.create_sheet("Empty").sheet_state = "hidden"
    buffer = io.BytesIO()
    book.save(buffer)
    # openpyxl writes no formula results: set them in the XML, as Excel would.
    saved = {"sheet1": {"B1": ("n", "2"), "B2": ("n", "999")}}
    saved["sheet2"] = {"A5": ("e", "#DIV/0!")}
    with zipfile.ZipFile(buffer) as source, zipfile.ZipFile(path, "w") as target:
        for name in source.namelist():
            part = source.read(name).decode()
            for cell, (kind, value) in saved.get(
                name.removeprefix("xl/worksheets/").removesuffix(".xml"), {}
            ).items():
                part, count = re.subn(
                    rf'<c r="{cell}"([^>]*)>(<f>.*?</f>)<v ?/?>(?:</v>)?',
                    rf'<c r="{cell}" t="{kind}">\2<v>{value}</v>',
                    part,
                )
                assert count == 1, cell
            target.writestr(name, part)


class Agent:
    """Runs ``linexcel`` in a folder, with its own data directory."""

    def __init__(self, folder):
        self.folder = folder
        self.data = ["--data-dir", "data"]

    def command(self, *argv):
        return [sys.executable, "-m", "linexcel", *map(str, argv)]

    def raw(self, *argv):
        return subprocess.run(
            self.command(*argv), cwd=self.folder, capture_output=True, timeout=120
        )

    def run(self, *argv, code=0):
        """The envelope of one command; checks the status and the streams."""
        done = self.raw(*argv, *self.data)
        assert done.returncode == code, (done.stdout, done.stderr)
        assert done.stderr == b""
        assert done.stdout.count(b"\n") == 1
        reply = json.loads(done.stdout.decode("utf-8"))
        assert reply["v"] == 1 and reply["ok"] is (code == 0)
        assert reply["op"] == argv[0]
        return reply

    def error(self, *argv, code):
        return self.run(*argv, code=code)["error"]

    def retry(self, error, code=0):
        """Runs the command an error proposes, exactly as it gives it."""
        program, *argv = error["retry"]
        assert program == "linexcel"
        done = self.raw(*argv)
        assert done.returncode == code, (done.stdout, done.stderr)
        return json.loads(done.stdout.decode("utf-8"))

    def drain(self, *argv):
        """Every page of a command, following its cursors."""
        pages = [self.run(*argv)]
        while pages[-1]["page"]["more"]:
            pages.append(self.run(*argv, "--cursor", pages[-1]["page"]["cursor"]))
            assert len(pages) < 100
        assert pages[-1]["page"]["cursor"] is None
        return pages


@pytest.fixture
def agent(tmp_path):
    save(tmp_path / "book.xlsx")
    return Agent(tmp_path)


def ids(*pages):
    return [item["id"] for page in pages for item in page["items"]]


# ---- bounds, order and cursors -------------------------------------------------


def test_a_large_range_answers_one_bounded_page_by_default(agent):
    reply = agent.run("cell", "book.xlsx", "Data!A1:C40")
    assert len(reply["items"]) == DEFAULT_ITEMS
    assert reply["page"]["more"] and reply["page"]["cursor"]
    assert reply["coverage"]["complete"] is True
    assert reply["untrusted"] is True


def test_long_text_is_bounded_by_bytes_before_items(agent):
    save(agent.folder / "book.xlsx", notes="é" * 1_000)
    done = agent.raw("cell", "book.xlsx", "Data!C:C", *agent.data)
    assert len(done.stdout) <= DEFAULT_BYTES
    assert 1 < len(json.loads(done.stdout)["items"]) < DEFAULT_ITEMS


def test_pages_drain_in_sheet_row_column_order_without_gap_or_duplicate(agent):
    # Overlapping ranges, given out of order, spelt as a person types them.
    argv = ["cell", "book.xlsx", "saved facts!A1:A3", "Data!$B$2:C3", "data!A1:B5"]
    pages = agent.drain(*argv, "--limit", "4")
    assert [len(page["items"]) for page in pages] == [4, 4, 4, 3]
    expected = [f"Data!{column}{row}" for row in range(1, 6) for column in "ABC"]
    missing = {"Data!C1", "Data!C4", "Data!C5"}
    facts = ["'Saved Facts'!A1", "'Saved Facts'!A2", "'Saved Facts'!A3"]
    assert ids(*pages) == [i for i in expected if i not in missing] + facts
    whole = agent.run(*argv)
    assert whole["items"] == [item for page in pages for item in page["items"]]


def test_sheets_page_like_cells(agent):
    pages = agent.drain("sheets", "book.xlsx", "--limit", "1")
    assert ids(*pages) == ["Data", "Saved Facts", "Empty"]
    pages = agent.drain("inspect", "book.xlsx", "--limit", "1")
    assert ids(*pages) == ["book.xlsx", "Data", "Saved Facts", "Empty"]


def test_the_same_question_gets_the_same_bytes(agent):
    argv = ("cell", "book.xlsx", "Data!A1:C40", *agent.data)
    first, again = agent.raw(*argv), agent.raw(*argv)
    assert first.returncode == again.returncode == 0
    assert first.stdout == again.stdout


@pytest.mark.parametrize(
    "option, over, cap, unit",
    [("--limit", 201, 200, "items"), ("--bytes", 2**20 + 1, 2**20, "bytes")],
)
def test_the_hard_caps_are_named_and_the_retry_stays_under_them(
    agent, option, over, cap, unit
):
    argv = ("cell", "book.xlsx", "Data!A1:C40", option, over)
    error = agent.error(*argv, code=2)
    assert (error["limit"], error["value"], error["unit"]) == (option, cap, unit)
    assert agent.retry(error)["items"]


def test_a_cursor_is_refused_once_the_workbook_changes(agent):
    argv = ("cell", "book.xlsx", "Data!A1:C40")
    cursor = agent.run(*argv)["page"]["cursor"]
    save(agent.folder / "book.xlsx", cell_b2="=A2*3")
    error = agent.error(*argv, "--cursor", cursor, code=2)
    assert error["code"] == "stale_cursor"
    assert ids(agent.retry(error))[0] == "Data!A1"


def test_a_cursor_is_refused_for_another_question(agent):
    cursor = agent.run("cell", "book.xlsx", "Data!A1:C40")["page"]["cursor"]
    for argv in (
        ("cell", "book.xlsx", "Data!A1:C39"),
        ("cell", "book.xlsx", "Data!A1:C40", "--fields", "formula"),
        ("sheets", "book.xlsx"),
        ("inspect", "book.xlsx"),
    ):
        error = agent.error(*argv, "--cursor", cursor, code=2)
        assert error["code"] == "invalid_cursor"
        assert "--cursor" not in error["retry"]
        assert agent.retry(error)["ok"]


# ---- limits --------------------------------------------------------------------


def test_a_cell_over_the_byte_limit_gives_the_command_that_reads_it(agent):
    save(agent.folder / "book.xlsx", notes="é" * 3_000)
    argv = ("cell", "book.xlsx", "Data!C1:C3", "--bytes", 2_000)
    error = agent.error(*argv, code=3)
    assert (error["code"], error["limit"], error["value"]) == ("limit", "--bytes", 2000)
    done = agent.raw(*error["retry"][1:])
    assert len(done.stdout) <= error["required"]
    assert ids(json.loads(done.stdout)) == ["Data!C1"]


@pytest.mark.parametrize("command", [("index",), ("cell", "Data!B2")])
def test_a_time_limit_is_named_and_its_retry_works(agent, command):
    op, *refs = command
    error = agent.error(op, "book.xlsx", *refs, "--seconds", 0.01, code=3)
    assert (error["code"], error["limit"]) == ("limit", "--seconds")
    assert (error["value"], error["unit"]) == (0.01, "s")
    assert agent.retry(error)["ok"]


def test_sheets_the_time_limit_left_out_are_unknown_never_empty(agent):
    # Five seconds are kept to publish an import, so none are left to read in.
    error = agent.error("index", "book.xlsx", "--seconds", 4.5, code=3)
    assert error["limit"] == "--seconds"
    error = agent.error("cell", "book.xlsx", "Data!B2", "--seconds", 4.5, code=3)
    assert error["limit"] == "--seconds"
    # The default budget is larger: nothing incomplete satisfies it.
    reply = agent.run("cell", "book.xlsx", "Data!B2")
    assert reply["items"][0]["formula"] == "=A2*2"


def test_a_storage_limit_is_named_and_its_retry_works(agent):
    (agent.folder / "data").mkdir()
    (agent.folder / "data" / "kept").write_bytes(b"0" * 3 * 2**20)
    error = agent.error("index", "book.xlsx", "--storage-mb", 1, code=3)
    assert (error["limit"], error["value"], error["unit"]) == ("--storage-mb", 1, "MiB")
    assert agent.retry(error)["ok"]


def test_a_memory_limit_is_named_and_its_retry_works(agent):
    error = agent.error("index", "book.xlsx", "--memory-mb", 16, code=3)
    assert (error["limit"], error["value"]) == ("--memory-mb", 16)
    assert agent.retry(error)["ok"]


# ---- errors --------------------------------------------------------------------


@pytest.mark.parametrize(
    "argv, code",
    [
        (("cell", "absent.xlsx", "Data!A1"), "unreadable"),
        (("inspect", "absent.xlsx"), "unreadable"),
        (("index", "text.xlsx"), "unreadable"),
        (("inspect", "text.xlsx"), "unreadable"),
        (("sheets", "zip.xlsx"), "unreadable"),
        (("sheets", "@sha256:" + "0" * 64), "unknown_snapshot"),
        (("cell", "book.xlsx", "Nowhere!A1"), "unknown_sheet"),
        (("cell", "book.xlsx", "Data!TOTAL"), "usage"),
        (("cell", "book.xlsx", "A1"), "usage"),
        (("cell", "book.xlsx"), "usage"),
        (("cell", "book.xlsx", "Data!A1", "--fields", "colour"), "usage"),
        (("cell", "book.xlsx", "Data!A1", "--limit", "0"), "usage"),
        (("cell", "book.xlsx", "Data!A1", "--limit", "many"), "usage"),
        (("cell", "book.xlsx", "Data!A1", "--verbose"), "usage"),
    ],
)
def test_a_request_that_cannot_work_exits_2_with_one_json_error(agent, argv, code):
    (agent.folder / "text.xlsx").write_text("not a workbook")
    with zipfile.ZipFile(agent.folder / "zip.xlsx", "w") as archive:
        archive.writestr("readme.txt", "not a workbook either")
    error = agent.error(*argv, code=2)
    assert error["code"] == code and error["message"]
    if error["retry"]:
        assert agent.retry(error)["ok"]


def test_an_unknown_sheet_points_to_the_command_that_lists_them(agent):
    error = agent.error("cell", "book.xlsx", "Nowhere!A1", code=2)
    assert ids(agent.retry(error)) == ["Data", "Saved Facts", "Empty"]


# ---- what a cell says ----------------------------------------------------------


def test_saved_facts_keep_zero_error_absent_and_text_apart(agent):
    argv = ("cell", "book.xlsx", "Saved Facts!A1:A7", "Saved Facts!B9", "Data!B2")
    cells = {item["id"]: item for item in agent.run(*argv)["items"]}
    saved = {key.rpartition("!")[2]: item["saved"] for key, item in cells.items()}
    literal = {"status": "present", "source": "input"}
    assert saved["A1"] == {**literal, "type": "number", "value": 0}
    assert saved["A3"] == {**literal, "type": "boolean", "value": True}
    date = {"type": "date", "value": "2026-03-01T00:00:00", "serial": 46082}
    assert saved["A4"] == {**literal, **date}
    assert saved["A7"] == {**literal, "type": "text", "value": "prix: 12 € 😀"}
    cached = {"status": "present", "source": "formula_cache"}
    assert saved["A5"] == {**cached, "type": "error", "value": "#DIV/0!"}
    assert saved["B2"] == {**cached, "type": "number", "value": 999}
    # A formula never calculated, and a cell the file does not have.
    assert saved["A6"]["status"] == saved["B9"]["status"] == "absent"
    assert "value" not in saved["A6"] and "value" not in saved["B9"]
    assert cells["'Saved Facts'!A6"]["formula"] == "=Data!A1"
    assert cells["'Saved Facts'!B9"]["formula"] is None


def test_fields_choose_the_facts_and_keep_the_frame(agent):
    argv = ("cell", "book.xlsx", "Data!A1:C40")
    full = agent.run(*argv)
    brief = agent.run(*argv, "--fields", "formula")
    assert brief["items"][1] == {"kind": "cell", "id": "Data!B1", "formula": "=A1*2"}
    assert ids(brief) == ids(full)
    assert {k: v for k, v in brief.items() if k not in {"items", "page"}} == {
        k: v for k, v in full.items() if k not in {"items", "page"}
    }
    assert brief["page"]["more"] is True


def test_sheets_count_what_is_stored_and_inspect_what_is_declared(agent):
    sheets = agent.run("sheets", "book.xlsx")["items"]
    assert sheets[0] == {
        "kind": "sheet",
        "id": "Data",
        "state": "visible",
        "status": "complete",
        "formulas": ROWS,
        "inputs": 2 * ROWS,
    }
    assert sheets[2]["state"] == "hidden"
    book, data, *_ = agent.run("inspect", "book.xlsx")["items"]
    assert book["sheets"] == 3 and book["indexed"] is True
    assert book["limits"]["limit"] == DEFAULT_ITEMS
    assert data["declared"] == {"range": "A1:C40", "cells": 120}


def test_inspect_builds_nothing(agent):
    reply = agent.run("inspect", "book.xlsx")
    assert reply["items"][0]["indexed"] is False
    assert not (agent.folder / "data").exists()


# ---- the index behind the commands ---------------------------------------------


def test_the_workbook_is_never_written(agent):
    book = agent.folder / "book.xlsx"
    before = book.read_bytes(), book.stat().st_mtime_ns
    agent.run("inspect", "book.xlsx")
    agent.run("index", "book.xlsx", "--rebuild")
    agent.run("sheets", "book.xlsx")
    agent.run("cell", "book.xlsx", "Data!A1")
    assert (book.read_bytes(), book.stat().st_mtime_ns) == before
    assert sorted(p.name for p in agent.folder.iterdir()) == ["book.xlsx", "data"]


def test_an_index_is_reused_until_the_bytes_change(agent):
    first = agent.run("index", "book.xlsx")
    assert first["items"][0]["reused"] is False
    again = agent.run("index", "book.xlsx")
    assert again["items"][0]["reused"] is True
    assert again["snapshot"] == first["snapshot"]
    # Other bytes, the same size and the same modification time.
    book = agent.folder / "book.xlsx"
    stat = book.stat()
    save(book, cell_b2="=A2*7")
    assert book.stat().st_size == stat.st_size
    os.utime(book, ns=(stat.st_atime_ns, stat.st_mtime_ns))
    reply = agent.run("cell", "book.xlsx", "Data!B2")
    assert reply["items"][0]["formula"] == "=A2*7"
    assert reply["snapshot"] != first["snapshot"]


def test_copies_share_an_index_and_replaced_indexes_do_not_pile_up(agent):
    copy = agent.folder / "copy.xlsx"
    copy.write_bytes((agent.folder / "book.xlsx").read_bytes())
    agent.run("index", "book.xlsx")
    assert agent.run("index", "copy.xlsx")["items"][0]["reused"] is True
    for factor in range(3, 6):
        save(agent.folder / "book.xlsx", cell_b2=f"=A2*{factor}")
        agent.run("index", "book.xlsx")
    # One index for each file there is, and the copy still has its own.
    assert len(list((agent.folder / "data").rglob("index-*.sqlite"))) == 2
    assert agent.run("index", "copy.xlsx")["items"][0]["reused"] is True


def test_a_failed_build_keeps_the_previous_index(agent):
    snapshot = agent.run("index", "book.xlsx")["snapshot"]
    damaged = (agent.folder / "book.xlsx").read_bytes()[:-400]
    (agent.folder / "book.xlsx").write_bytes(damaged)
    failed = agent.run("cell", "book.xlsx", "Data!B2", code=2)
    assert failed["error"]["code"] == "unreadable"
    assert failed["snapshot"] == snapshot
    reply = agent.run("cell", "@" + snapshot, "Data!B2")
    assert reply["items"][0]["formula"] == "=A2*2"
    assert reply["snapshot"] == snapshot


def test_a_stopped_rebuild_keeps_the_complete_index(agent):
    agent.run("index", "book.xlsx")
    argv = ("index", "book.xlsx", "--rebuild", "--seconds")
    for seconds in (0.01, 4.5):
        assert agent.error(*argv, seconds, code=3)["limit"] == "--seconds"
    assert agent.run("index", "book.xlsx")["items"][0]["reused"] is True
    assert agent.run("sheets", "book.xlsx")["coverage"]["complete"] is True


def test_a_changed_reference_file_makes_another_snapshot(agent):
    refs = agent.folder / "refs"
    refs.mkdir()
    save(refs / "rates.xlsx")
    argv = ("index", "book.xlsx", "--refs-dir", "refs")
    first = agent.run(*argv)
    assert first["snapshot"] != agent.run("index", "book.xlsx")["snapshot"]
    assert agent.run(*argv)["items"][0]["reused"] is True
    save(refs / "rates.xlsx", cell_b2="=A2*3")
    assert agent.run(*argv)["snapshot"] != first["snapshot"]


def test_commands_started_together_build_one_index(agent):
    with ThreadPoolExecutor(4) as pool:
        replies = list(pool.map(lambda _: agent.run("index", "book.xlsx"), range(4)))
    assert len({reply["snapshot"] for reply in replies}) == 1
    assert [r["items"][0]["reused"] for r in replies].count(False) == 1


def test_an_interrupted_build_exits_130_and_the_next_command_works(agent):
    windows = sys.platform == "win32"
    # Enough rows for the import to be running when the signal arrives.
    book = Workbook(write_only=True)
    sheet = book.create_sheet("Data")
    for row in range(1, 40_001):
        sheet.append([row, f"=A{row}*{row}"])
    book.save(agent.folder / "long.xlsx")
    process = subprocess.Popen(
        agent.command("index", "long.xlsx", *agent.data),
        cwd=agent.folder,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        creationflags=subprocess.CREATE_NEW_PROCESS_GROUP if windows else 0,
    )
    deadline = time.monotonic() + 60
    while not list((agent.folder / "data").rglob("*.building")):
        assert process.poll() is None and time.monotonic() < deadline
        time.sleep(0.01)
    process.send_signal(signal.CTRL_BREAK_EVENT if windows else signal.SIGINT)
    stdout, stderr = process.communicate(timeout=30)
    assert (process.returncode, stderr) == (130, b"")
    assert json.loads(stdout)["error"]["code"] == "cancelled"
    assert not list((agent.folder / "data").rglob("*.building"))
    assert agent.run("sheets", "long.xlsx")["items"][0]["formulas"] == 40_000


def test_snapshots_do_not_depend_on_where_the_workbook_is(agent):
    other = agent.folder / "elsewhere"
    other.mkdir()
    moved = other / "renamed.xlsx"
    moved.write_bytes((agent.folder / "book.xlsx").read_bytes())
    here = agent.run("inspect", "book.xlsx")
    there = agent.run("inspect", "elsewhere/renamed.xlsx")
    assert here["snapshot"] == there["snapshot"]
    assert hashlib.sha256(moved.read_bytes()).hexdigest() == there["items"][0]["sha256"]
