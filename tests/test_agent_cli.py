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
import sqlite3
import subprocess
import sys
import time
import zipfile
from concurrent.futures import ThreadPoolExecutor
from contextlib import closing
from pathlib import Path
from types import SimpleNamespace

import pytest
from openpyxl import Workbook
from openpyxl.worksheet.formula import ArrayFormula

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
    facts["C1"] = ArrayFormula("C1:C2", "=Data!A1:A2*2")
    facts["C2"] = 4
    facts["D1"], facts["D2"], facts["E2"] = "=Data!F5", "Rate", 0.2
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


def save_wide(path):
    """Sixteen sheets of half a MiB of text each, with one formula in each.

    An import stops reading at half of the storage it may use. Text takes no
    more room once analyzed, where formulas can double: under 12 MiB, what was
    read always fits and is published.
    """
    book = Workbook(write_only=True)
    for number in range(1, 17):
        sheet = book.create_sheet(f"S{number}")
        sheet.append([1, "=A1*2"])
        for row in range(2_600):
            sheet.append([f"{number}-{row}-" + "x" * 190])
    book.save(path)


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


@pytest.fixture(scope="module")
def reader(tmp_path_factory):
    """An agent for the tests that change nothing: one index for all of them."""
    folder = tmp_path_factory.mktemp("reader")
    save(folder / "book.xlsx")
    (folder / "text.xlsx").write_text("not a workbook")
    with zipfile.ZipFile(folder / "zip.xlsx", "w") as archive:
        archive.writestr("readme.txt", "not a workbook either")
    return Agent(folder)


#: Five seconds of a build are kept to publish it. With 25 of these 30 gone
#: before its worker starts, none are left to read a sheet in.
SPENT = ("--seconds", 30)


def lose_time(monkeypatch):
    """Make the builds of this process start 25 seconds late.

    A budget just short of those five seconds would do the same on a fast
    machine, but leaves them alone to start the worker and publish: a slow one
    takes longer, is killed and publishes nothing.
    """
    from linexcel import file_index

    monkeypatch.setattr(file_index, "wall_clock", lambda: time.time() - 25)


@pytest.fixture
def out_of_time(agent, monkeypatch, capsysbinary):
    """Runs a command whose build has no time left to read any sheet."""
    from linexcel.cli import main

    def run(*argv):
        with monkeypatch.context() as late:
            lose_time(late)
            late.chdir(agent.folder)
            assert main([*argv, *map(str, SPENT), *agent.data]) == 3
        return json.loads(capsysbinary.readouterr().out)

    return run


def ids(*pages):
    return [item["id"] for page in pages for item in page["items"]]


def test_every_input_of_a_question_survives_the_command_that_asks_it(monkeypatch):
    """A retry is printed as a command: what it leaves out, or misspells, is lost."""
    from linexcel import agent_cli
    from linexcel.contract import Code, QueryError, Request
    from linexcel.queries import OPERATIONS

    asked = []

    def answer(request):
        asked.append(request)
        raise QueryError(request.op, Code.USAGE, "", "request")

    monkeypatch.setattr(agent_cli, "answer", answer)
    values = {
        "refs": ("'A b'!A1",),
        "direction": "dependents",
        "depth": 3,
        "nodes": 4,
        "source": "rates.xlsx",
        "new_workbook": "my new book.xlsx",
        "renamed": ("Old, 1=New, 1", "A=B"),
        "kind": ("a", "b"),
        "fields": ("a", "b"),
        "limit": 5,
        "max_bytes": 6,
        "cursor": "c1.x",
        "refs_dir": "refs",
        "data_dir": "data",
        "rebuild": True,
        "seconds": 7.5,
        "memory_mb": 800,
        "storage_mb": 9,
    }
    for op, operation in OPERATIONS.items():
        given = {k: values[k] for k in operation.inputs if k != "workbook"}
        request = Request(op, "my book.xlsx", **given)
        agent_cli.main(list(request.argv()[1:]))
        assert asked.pop() == request


# ---- bounds, order and cursors -------------------------------------------------


def test_a_large_range_answers_one_bounded_page_by_default(reader):
    reply = reader.run("cell", "book.xlsx", "Data!A1:C40")
    assert len(reply["items"]) == DEFAULT_ITEMS
    assert reply["page"]["more"] and reply["page"]["cursor"]
    assert reply["coverage"]["complete"] is True
    assert reply["untrusted"] is True


def test_long_text_is_bounded_by_bytes_before_items(agent):
    save(agent.folder / "book.xlsx", notes="é" * 1_000)
    done = agent.raw("cell", "book.xlsx", "Data!C:C", *agent.data)
    assert len(done.stdout) <= DEFAULT_BYTES
    assert 1 < len(json.loads(done.stdout)["items"]) < DEFAULT_ITEMS


def test_pages_drain_in_sheet_row_column_order_without_gap_or_duplicate(reader):
    # Overlapping ranges, given out of order, spelt as a person types them.
    argv = ["cell", "book.xlsx", "saved facts!A1:A3", "Data!$B$2:C3", "data!A1:B5"]
    pages = reader.drain(*argv, "--limit", "4")
    assert [len(page["items"]) for page in pages] == [4, 4, 4, 3]
    expected = [f"Data!{column}{row}" for row in range(1, 6) for column in "ABC"]
    missing = {"Data!C1", "Data!C4", "Data!C5"}
    facts = ["'Saved Facts'!A1", "'Saved Facts'!A2", "'Saved Facts'!A3"]
    assert ids(*pages) == [i for i in expected if i not in missing] + facts
    whole = reader.run(*argv)
    assert whole["items"] == [item for page in pages for item in page["items"]]


def test_sheets_page_like_cells(reader):
    pages = reader.drain("sheets", "book.xlsx", "--limit", "1")
    assert ids(*pages) == ["Data", "Saved Facts", "Empty"]
    pages = reader.drain("inspect", "book.xlsx", "--limit", "1")
    assert ids(*pages) == ["book.xlsx", "Data", "Saved Facts", "Empty"]


def test_the_same_question_gets_the_same_bytes(reader):
    argv = ("cell", "book.xlsx", "Data!A1:C40", *reader.data)
    first, again = reader.raw(*argv), reader.raw(*argv)
    assert first.returncode == again.returncode == 0
    assert first.stdout == again.stdout


@pytest.mark.parametrize(
    "option, over, cap, unit",
    [("--limit", 201, 200, "items"), ("--bytes", 2**20 + 1, 2**20, "bytes")],
)
def test_the_hard_caps_are_named_and_the_retry_stays_under_them(
    reader, option, over, cap, unit
):
    argv = ("cell", "book.xlsx", "Data!A1:C40", option, over)
    error = reader.error(*argv, code=2)
    assert (error["limit"], error["value"], error["unit"]) == (option, cap, unit)
    assert reader.retry(error)["items"]


def test_a_cursor_is_refused_once_the_workbook_changes(agent):
    argv = ("cell", "book.xlsx", "Data!A1:C40")
    cursor = agent.run(*argv)["page"]["cursor"]
    save(agent.folder / "book.xlsx", cell_b2="=A2*3")
    error = agent.error(*argv, "--cursor", cursor, code=2)
    assert error["code"] == "stale_cursor"
    assert ids(agent.retry(error))[0] == "Data!A1"


def test_a_cursor_is_refused_for_another_question(reader):
    cursor = reader.run("cell", "book.xlsx", "Data!A1:C40")["page"]["cursor"]
    for argv in (
        ("cell", "book.xlsx", "Data!A1:C39"),
        ("cell", "book.xlsx", "Data!A1:C40", "--fields", "formula"),
        ("sheets", "book.xlsx"),
        ("inspect", "book.xlsx"),
    ):
        error = reader.error(*argv, "--cursor", cursor, code=2)
        assert error["code"] == "invalid_cursor"
        assert "--cursor" not in error["retry"]
        assert reader.retry(error)["ok"]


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


def test_a_first_question_ends_before_the_shell_of_an_agent_gives_up(agent):
    # Such a tool stops a command after 60 to 120 seconds, and the build with it.
    limits = agent.run("inspect", "book.xlsx")["items"][0]["limits"]
    assert limits["seconds"] < 60
    error = agent.error("index", "book.xlsx", "--seconds", 4.9, code=3)
    asked = error["retry"][error["retry"].index("--seconds") + 1]
    assert float(asked) > limits["seconds"]
    assert agent.retry(error)["items"][0]["formulas"] == ROWS + 4


def test_sheets_the_time_limit_left_out_are_unknown_never_empty(agent, out_of_time):
    stopped = out_of_time("index", "book.xlsx")
    assert stopped["error"]["limit"] == "--seconds" and stopped["snapshot"]
    reply = agent.run("sheets", "book.xlsx", *SPENT)
    assert {sheet["status"] for sheet in reply["items"]} == {"not_imported"}
    assert {sheet["formulas"] for sheet in reply["items"]} == {None}
    assert reply["coverage"]["complete"] is False and reply["warnings"]
    for workbook in ("book.xlsx", "@" + stopped["snapshot"]):
        error = agent.error("cell", workbook, "Data!B2", *SPENT, code=3)
        assert error["limit"] == "--seconds"
    assert error["retry"] is None  # A snapshot alone cannot be imported again.
    # The default budget is larger: nothing incomplete satisfies it.
    reply = agent.run("cell", "book.xlsx", "Data!B2")
    assert reply["items"][0]["formula"] == "=A2*2"


def test_a_storage_limit_is_named_and_its_retry_works(agent):
    (agent.folder / "data").mkdir()
    (agent.folder / "data" / "kept").write_bytes(b"0" * 3 * 2**20)
    error = agent.error("index", "book.xlsx", "--storage-mb", 1, code=3)
    assert (error["limit"], error["value"], error["unit"]) == ("--storage-mb", 1, "MiB")
    assert agent.retry(error)["ok"]


def test_an_index_that_storage_stopped_is_completed_by_its_retry(agent):
    save_wide(agent.folder / "wide.xlsx")
    little = ("--storage-mb", 12)
    stopped = agent.run("index", "wide.xlsx", *little, code=3)
    assert stopped["error"]["limit"] == "--storage-mb"
    # What was read is published, and answers while nothing more is allowed.
    kept = agent.run("sheets", "wide.xlsx", *little)
    assert kept["snapshot"] == stopped["snapshot"]
    statuses = [sheet["status"] for sheet in kept["items"]]
    assert (statuses[0], statuses[15]) == ("complete", "not_imported")
    error = agent.error("cell", "wide.xlsx", "S16!B1", *little, code=3)
    assert agent.retry(error)["items"][0]["formula"] == "=A1*2"
    (index,) = agent.retry(stopped["error"])["items"]
    assert index["formulas"] == 16


def test_space_freed_in_the_data_directory_completes_an_index(agent):
    save_wide(agent.folder / "wide.xlsx")
    (agent.folder / "data").mkdir()
    other = agent.folder / "data" / "other"
    other.write_bytes(b"0" * 60 * 2**20)
    # The quota stays the same; only what else the directory holds changes.
    quota = ("--storage-mb", 72)
    assert agent.run("index", "wide.xlsx", *quota, code=3)["snapshot"]
    other.unlink()
    (index,) = agent.run("index", "wide.xlsx", *quota)["items"]
    assert index["formulas"] == 16


def imported(reply):
    return sum(sheet["status"] == "complete" for sheet in reply["items"])


def test_more_storage_that_is_still_too_little_settles_at_once(agent):
    save_wide(agent.folder / "wide.xlsx")
    first = agent.run("index", "wide.xlsx", "--storage-mb", 12, code=3)
    before = imported(agent.run("sheets", "@" + first["snapshot"]))
    agent.run("index", "wide.xlsx", "--storage-mb", 15, code=3)
    (index,) = (agent.folder / "data").rglob("index-*.sqlite")
    built = index.stat().st_mtime_ns
    pages = agent.drain("sheets", "wide.xlsx", "--storage-mb", 15, "--limit", 5)
    assert ids(*pages) == [f"S{number}" for number in range(1, 17)]
    assert index.stat().st_mtime_ns == built  # Reading built nothing again.
    # The first index is on disk while the second is built: it leaves less
    # room than before, and what it holds is not given up for less.
    assert sum(map(imported, pages)) >= before > 0


def test_an_index_whose_note_has_no_room_is_read(agent):
    save_wide(agent.folder / "wide.xlsx")
    little = ("--storage-mb", 12)
    agent.run("index", "wide.xlsx", *little, code=3)
    (index,) = (agent.folder / "data").rglob("index-*.sqlite")
    with closing(sqlite3.connect(index)) as db:
        changed = db.execute(
            "UPDATE metadata SET value=json_remove(value,'$.room') "
            "WHERE key='fileBuild' AND json_extract(value,'$.room') IS NOT NULL"
        )
        assert changed.rowcount == 1
        db.commit()
    assert len(agent.drain("sheets", "wide.xlsx", *little, "--limit", 5)) == 4


@pytest.fixture
def small_disk(agent, monkeypatch, capsysbinary):
    """Asks in this process, on a disk with room for so many MiB of data."""
    from linexcel import web_limits
    from linexcel.cli import main

    monkeypatch.chdir(agent.folder)
    capacity = 0

    def usage(_):
        files = (agent.folder / "data").rglob("*")
        taken = sum(file.stat().st_size for file in files if file.is_file())
        free = max(0, capacity * 2**20 - taken)
        return SimpleNamespace(total=100 * 2**30, used=taken, free=free)

    monkeypatch.setattr(web_limits.shutil, "disk_usage", usage)

    def ask(mebibytes, *argv):
        nonlocal capacity
        capacity = mebibytes
        data = [] if "--data-dir" in argv else agent.data
        main([*map(str, argv), *data])
        return json.loads(capsysbinary.readouterr().out)

    return ask


def test_free_space_that_comes_and_goes_rebuilds_nothing(agent, small_disk):
    save_wide(agent.folder / "wide.xlsx")
    assert small_disk(12, "index", "wide.xlsx")["error"]["limit"] == "--storage-mb"
    argv = ("sheets", "wide.xlsx", "--limit", 5)
    reply = small_disk(12, *argv)
    assert small_disk(13, *argv) == reply  # Another program freed 1 MiB.
    cursor = reply["page"]["cursor"]
    assert small_disk(12, *argv, "--cursor", cursor)["items"][0]["id"] == "S6"
    # No command gets further here: the error says what to do first, then run.
    for question in (("index", "wide.xlsx"), ("cell", "wide.xlsx", "S16!B1")):
        for explicit in ((), ("--storage-mb", 12)):
            error = small_disk(13, *question, *explicit)["error"]
            assert error["limit"] == "--storage-mb" and error["retry"] is None
            command = "linexcel index wide.xlsx --data-dir data --rebuild"
            assert command in error["message"]
    program, *rebuild = command.split()
    assert small_disk(500, *rebuild)["items"][0]["formulas"] == 16


def test_space_that_makes_a_difference_completes_an_index(agent, small_disk):
    save_wide(agent.folder / "wide.xlsx")
    small_disk(12, "index", "wide.xlsx")
    assert small_disk(500, "sheets", "wide.xlsx")["coverage"]["complete"] is True


def test_a_rebuild_that_storage_kills_leaves_the_partial_index(
    agent, small_disk, monkeypatch
):
    from linexcel import file_index
    from linexcel._process_budget import WorkerRun

    save_wide(agent.folder / "wide.xlsx")
    small_disk(12, "index", "wide.xlsx")
    argv = ("sheets", "wide.xlsx", "--limit", 5)
    partial = small_disk(12, *argv)
    calls = []

    def killed(_, root, **limits):
        calls.append(limits)
        (root / "stderr.txt").write_bytes(b"")
        return WorkerRun("storage_limit", 1, False, {})

    monkeypatch.setattr(file_index, "supervise", killed)
    for _ in range(2):
        assert small_disk(60, *argv)["items"] == partial["items"]
    assert len(calls) == 1  # Tried once with that much space, not at each read.


@pytest.mark.parametrize(
    "estimate, beyond, said",
    [(420, False, "about 420 s"), (3600, True, "more than 3600 s")],
)
def test_a_stopped_build_says_how_long_the_whole_one_takes(
    agent, out_of_time, estimate, beyond, said
):
    out_of_time("index", "book.xlsx")
    (index,) = (agent.folder / "data").rglob("index-*.sqlite")
    # The import of a workbook large enough to be measured writes this.
    measured = json.dumps({"seconds": estimate, "beyondMaximum": beyond})
    with closing(sqlite3.connect(index)) as db:
        db.execute(
            "UPDATE metadata SET value=json_set(value,'$.importEstimate',json(?)) "
            "WHERE key='meta'",
            (measured,),
        )
        db.commit()
    error = agent.error("cell", "book.xlsx", "Data!B2", *SPENT, code=3)
    assert said in error["message"]
    assert error["retry"][-1] == "3600"


def make_heavy(book):
    """Give a workbook a part of 150 MiB of blanks, which weigh nothing zipped."""
    with zipfile.ZipFile(book) as source:
        parts = {name: source.read(name) for name in source.namelist()}
    end = b"</workbook>"
    assert parts["xl/workbook.xml"].endswith(end)
    parts["xl/workbook.xml"] = (
        parts["xl/workbook.xml"].removesuffix(end)
        + b"<extLst>"
        + b" " * 150 * 2**20
        + b"</extLst>"
        + end
    )
    with zipfile.ZipFile(book, "w", zipfile.ZIP_DEFLATED) as target:
        for name, part in parts.items():
            target.writestr(name, part)


def test_a_memory_limit_is_named_and_its_retry_works(agent):
    make_heavy(agent.folder / "book.xlsx")
    error = agent.error("index", "book.xlsx", "--memory-mb", 128, code=3)
    assert (error["limit"], error["value"]) == ("--memory-mb", 128)
    assert agent.retry(error)["ok"]


@pytest.mark.parametrize(
    "op", ["index", "sheets", "cell", "trace", "links", "calc", "risks", "diff"]
)
@pytest.mark.parametrize(
    "stop, capacity, partial, solved",
    [
        (("--storage-mb", 12), 500, True, True),
        (("--storage-mb", 12), 13, True, False),  # The disk holds hardly more.
        (("--storage-mb", 1), 500, False, True),  # Refused before any build.
        ((), 12, True, False),  # The disk itself is the limit.
        (SPENT, 500, True, True),
        (("--seconds", 0.01), 500, False, True),  # Killed.
        (("--storage-mb", 12, *SPENT), 500, True, True),
        (("--memory-mb", 128), 500, False, True),
    ],
)
def test_a_retry_is_never_a_command_that_just_failed(
    agent, small_disk, monkeypatch, op, stop, capacity, partial, solved
):
    """Following every retry ends: in an answer, or in an error without one.

    ``partial``: the stopped build publishes what it read, which is an answer
    for the questions about the whole workbook.
    """
    if "--seconds" in stop:
        lose_time(monkeypatch)
    book = agent.folder / "wide.xlsx"
    save_wide(book)
    if "--memory-mb" in stop:
        make_heavy(book)
    (agent.folder / "data").mkdir()
    (agent.folder / "data" / "kept").write_bytes(b"0" * 2**20)
    refs = ["S16!B1"] if op in {"cell", "trace", "calc"} else []
    refs += ["book.xlsx"] if op == "diff" else []
    argv = [op, "wide.xlsx", *refs, *map(str, stop), *agent.data]
    failed = []
    while not (reply := small_disk(capacity, *argv))["ok"]:
        assert reply["error"]["code"] == "limit"
        # The order of the options makes no other command.
        failed.append(sorted(argv))
        if reply["error"]["retry"] is None:
            break
        program, *argv = reply["error"]["retry"]
        assert program == "linexcel" and sorted(argv) not in failed
    answered = op in {"sheets", "links", "risks", "diff"} and partial
    assert failed or answered
    assert reply["ok"] is (solved or answered)
    assert reply["ok"] or "--rebuild" in reply["error"]["message"]


@pytest.mark.skipif(os.name != "nt", reason="POSIX replaces a file being read")
def test_a_command_stopped_by_a_reader_does_not_offer_itself(agent):
    agent.run("index", "book.xlsx")
    (index,) = (agent.folder / "data").rglob("index-*.sqlite")
    with index.open("rb"):
        error = agent.error("index", "book.xlsx", "--rebuild", code=3)
    assert error["code"] == "busy" and error["retry"] is None
    assert "again" in error["message"]
    assert agent.run("index", "book.xlsx", "--rebuild")["ok"]


# ---- errors --------------------------------------------------------------------


def test_a_reply_that_cannot_be_written_says_so_on_stderr(reader):
    """A full disk or a reader that left: the command cannot end without a word."""
    command = reader.command("cell", "book.xlsx", "Data!A1:C40", *reader.data)
    with subprocess.Popen(
        command, cwd=reader.folder, stdout=subprocess.PIPE, stderr=subprocess.PIPE
    ) as process:
        process.stdout.close()  # As a full disk does, writing fails.
        written = process.stderr.read()
        assert process.wait(timeout=120) == 1
    error = json.loads(written)["error"]
    assert error["code"] == "internal" and error["phase"] == "reply"
    assert "cannot be written" in error["message"]


def test_a_reply_that_memory_has_no_room_for_is_still_an_error(
    reader, monkeypatch, capsysbinary
):
    from linexcel import agent_cli

    def full(_):
        raise MemoryError

    monkeypatch.chdir(reader.folder)
    monkeypatch.setattr(agent_cli, "encode", full)
    assert agent_cli.main(["sheets", "book.xlsx", *reader.data]) == 1
    error = json.loads(capsysbinary.readouterr().out)["error"]
    assert error["code"] == "internal" and "memory" in error["message"]


@pytest.mark.parametrize(
    "name, words, rebuilds",
    [
        ("SQLITE_CORRUPT", "damaged", True),
        ("SQLITE_NOTADB", "damaged", True),
        ("SQLITE_FULL", "space", False),
        ("SQLITE_IOERR_READ", "SQLITE_IOERR_READ", False),
    ],
)
def test_an_index_is_called_damaged_only_when_it_is(
    reader, monkeypatch, capsysbinary, name, words, rebuilds
):
    from linexcel import agent_cli
    from linexcel.lazy_store import WorkbookIndex

    def failing(_):
        error = sqlite3.OperationalError("what SQLite says")
        error.sqlite_errorname = name
        raise error

    monkeypatch.chdir(reader.folder)
    assert agent_cli.main(["index", "book.xlsx", *reader.data]) == 0
    capsysbinary.readouterr()
    monkeypatch.setattr(WorkbookIndex, "meta", property(failing))
    assert agent_cli.main(["sheets", "book.xlsx", *reader.data]) == 1
    error = json.loads(capsysbinary.readouterr().out)["error"]
    assert words in error["message"]
    assert bool(error["retry"]) is rebuilds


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
        (("cell", "book.xlsx", "Data!A1", "--seconds", "nan"), "usage"),
        (("cell", "book.xlsx", "Data!A1", "--verbose"), "usage"),
    ],
)
def test_a_request_that_cannot_work_exits_2_with_one_json_error(reader, argv, code):
    error = reader.error(*argv, code=2)
    assert error["code"] == code and error["message"]
    if error["retry"]:
        assert reader.retry(error)["ok"]


@pytest.mark.parametrize("damage", ["deflate", "encrypted"])
@pytest.mark.parametrize("part", ["xl/workbook.xml", "xl/worksheets/sheet1.xml"])
def test_a_part_that_cannot_be_unpacked_is_unreadable(agent, damage, part):
    book = agent.folder / "book.xlsx"
    with zipfile.ZipFile(book) as source:
        parts = {name: source.read(name) for name in source.namelist()}
    with zipfile.ZipFile(book, "w", zipfile.ZIP_DEFLATED) as target:
        for name, content in parts.items():
            target.writestr(name, content)
        entry = target.getinfo(part)
    data = bytearray(book.read_bytes())
    start = entry.header_offset
    if damage == "deflate":
        first = start + 30 + len(part)
        data[first : first + 8] = b"\xff" * 8  # No such deflate block.
    else:
        directory = data.rindex(part.encode()) - 46
        data[start + 6] |= 1
        data[directory + 8] |= 1
    book.write_bytes(data)
    for op in ("inspect", "index"):
        error = agent.error(op, "book.xlsx", code=2)
        assert error["code"] == "unreadable" and error["message"]


def test_a_reference_names_one_sheet(agent):
    book = Workbook()
    book.active.title = "Model"
    book.active["A1"] = 1
    book.create_sheet("My!Sheet")["A1"] = 2
    book.save(agent.folder / "names.xlsx")
    for ref in ("Model!Bogus!A1", "'Model'!Bogus!A1", "Model!'My!Sheet'!A1:B2"):
        error = agent.error("cell", "names.xlsx", ref, code=2)
        assert error["code"] == "usage" and ref in error["message"]
    (item,) = agent.run("cell", "names.xlsx", "'My!Sheet'!A1")["items"]
    assert (item["id"], item["saved"]["value"]) == ("'My!Sheet'!A1", 2)


def test_an_unknown_sheet_points_to_the_command_that_lists_them(reader):
    error = reader.error("cell", "book.xlsx", "Nowhere!A1", code=2)
    assert ids(reader.retry(error)) == ["Data", "Saved Facts", "Empty"]


# ---- what a cell says ----------------------------------------------------------


def test_saved_facts_keep_zero_error_absent_and_text_apart(reader):
    argv = ("cell", "book.xlsx", "Saved Facts!A1:A7", "Saved Facts!B9", "Data!B2")
    cells = {item["id"]: item for item in reader.run(*argv)["items"]}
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


def test_a_range_gives_the_cells_it_holds_and_none_is_an_answer(reader):
    # A formula reads Data!F5, where the file has no cell.
    assert reader.run("cell", "book.xlsx", "Data!E1:G9")["items"] == []
    assert ids(reader.run("cell", "book.xlsx", "Data!F5")) == ["Data!F5"]


def test_array_members_name_the_formula_that_fills_them(reader):
    reply = reader.run("cell", "book.xlsx", "Saved Facts!C1:C2", "Saved Facts!C2")
    anchor, member = reply["items"]
    assert anchor["formula"] == "=Data!A1:A2*2"
    assert anchor["array"] == {"anchor": "'Saved Facts'!C1", "range": "C1:C2"}
    assert member["formula"] is None
    assert member["array"] == {"anchor": "'Saved Facts'!C1"}
    assert member["saved"]["source"] == "formula_cache"


def test_labels_are_shown_on_request(reader):
    argv = ("cell", "book.xlsx", "Saved Facts!E2", "--fields", "labels")
    (item,) = reader.run(*argv)["items"]
    assert {"cell": "D2", "text": "Rate"} in item["labels"]


def test_fields_choose_the_facts_and_keep_the_frame(reader):
    argv = ("cell", "book.xlsx", "Data!A1:C40")
    full = reader.run(*argv)
    brief = reader.run(*argv, "--fields", "formula")
    assert brief["items"][1] == {"kind": "cell", "id": "Data!B1", "formula": "=A1*2"}
    assert ids(brief) == ids(full)
    assert {k: v for k, v in brief.items() if k not in {"items", "page"}} == {
        k: v for k, v in full.items() if k not in {"items", "page"}
    }
    assert brief["page"]["more"] is True


def test_sheets_count_what_is_stored_and_inspect_what_is_declared(reader):
    sheets = reader.run("sheets", "book.xlsx")["items"]
    assert sheets[0] == {
        "kind": "sheet",
        "id": "Data",
        "state": "visible",
        "status": "complete",
        "formulas": ROWS,
        "inputs": 2 * ROWS,
    }
    assert sheets[2]["state"] == "hidden"
    book, data, *_ = reader.run("inspect", "book.xlsx")["items"]
    assert book["sheets"] == 3 and book["indexed"] is True
    assert book["limits"]["limit"] == DEFAULT_ITEMS
    assert data["declared"] == {"range": "A1:C40", "cells": 120}


def test_inspect_reads_a_declared_area_under_any_namespace_prefix(agent):
    book = agent.folder / "book.xlsx"
    with zipfile.ZipFile(book) as source:
        parts = {name: source.read(name) for name in source.namelist()}
    parts["xl/worksheets/sheet1.xml"] = (
        b'<x:worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/'
        b'2006/main"><x:dimension ref="B2:C4"/><x:sheetData/></x:worksheet>'
    )
    with zipfile.ZipFile(book, "w") as target:
        for name, content in parts.items():
            target.writestr(name, content)
    sheet = agent.run("inspect", "book.xlsx")["items"][1]
    assert sheet["declared"] == {"range": "B2:C4", "cells": 6}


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


def test_a_record_that_cannot_be_read_costs_no_index(agent):
    save(agent.folder / "other.xlsx", cell_b2="=A2*5")
    agent.run("index", "other.xlsx")
    (record,) = (agent.folder / "data").rglob("paths/*.json")
    content = record.read_bytes()
    # Unreadable on every system: what another program holding it looks like.
    record.unlink()
    record.mkdir()
    for factor in (3, 4):
        save(agent.folder / "book.xlsx", cell_b2=f"=A2*{factor}")
        agent.run("index", "book.xlsx")
    record.rmdir()
    record.write_bytes(content)
    assert agent.run("index", "other.xlsx")["items"][0]["reused"] is True
    # With every record readable again, the replaced index goes.
    save(agent.folder / "book.xlsx", cell_b2="=A2*6")
    agent.run("index", "book.xlsx")
    assert len(list((agent.folder / "data").rglob("index-*.sqlite"))) == 2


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


def damage(index):
    """Damage the cells alone: it shows when a question is answered."""
    with closing(sqlite3.connect(index)) as db:
        (size,) = db.execute("PRAGMA page_size").fetchone()
        (page,) = db.execute(
            "SELECT rootpage FROM sqlite_master WHERE type='table' AND name='nodes'"
        ).fetchone()
    with index.open("r+b") as stream:
        stream.seek((page - 1) * size)
        stream.write(b"0" * size)


def test_a_damaged_index_is_built_again(agent):
    agent.run("index", "book.xlsx")
    (index,) = (agent.folder / "data").rglob("index-*.sqlite")
    index.write_bytes(b"0" * 5_000)
    assert agent.run("cell", "book.xlsx", "Data!B2")["items"][0]["formula"] == "=A2*2"
    damage(index)
    error = agent.error("cell", "book.xlsx", "Data!B2", code=1)
    assert error["code"] == "internal"
    assert agent.retry(error)["ok"]
    assert agent.run("cell", "book.xlsx", "Data!B2")["items"][0]["formula"] == "=A2*2"


def test_an_index_whose_note_is_damaged_is_built_again(agent):
    agent.run("index", "book.xlsx")
    (index,) = (agent.folder / "data").rglob("index-*.sqlite")
    with closing(sqlite3.connect(index)) as db:
        changed = db.execute("UPDATE metadata SET value='{' WHERE key='fileBuild'")
        assert changed.rowcount == 1
        db.commit()
    assert agent.run("cell", "book.xlsx", "Data!B2")["items"][0]["formula"] == "=A2*2"
    assert agent.run("index", "book.xlsx")["items"][0]["reused"] is True


def test_a_rebuild_that_meets_damage_does_not_offer_itself(
    agent, small_disk, monkeypatch
):
    from linexcel.lazy_store import WorkbookIndex

    def damaged(_):
        raise sqlite3.DatabaseError("database disk image is malformed")

    assert small_disk(500, "index", "book.xlsx")["ok"]
    monkeypatch.setattr(WorkbookIndex, "meta", property(damaged))
    error = small_disk(500, "cell", "book.xlsx", "Data!B2")["error"]
    assert error["code"] == "internal" and error["retry"][-1] == "--rebuild"
    error = small_disk(500, *error["retry"][1:])["error"]
    assert error["code"] == "internal" and error["retry"] is None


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


def test_cleanup_cannot_lose_an_index_published_during_its_scan(agent, monkeypatch):
    """A cache hit on a new path can clean up while another process builds."""
    from linexcel.contract import Request
    from linexcel.queries import answer

    agent.run("index", "book.xlsx")
    copy = agent.folder / "copy.xlsx"
    copy.write_bytes((agent.folder / "book.xlsx").read_bytes())
    save(agent.folder / "other.xlsx", cell_b2="=A2*3")
    published = []
    glob = Path.glob

    def publish_during_cleanup(path, pattern):
        yield from glob(path, pattern)
        if path.name == "paths" and not published:
            # The scan has seen all the old records. A separate process
            # publishes a new workbook before cleanup can delete anything.
            published.append(agent.run("index", "other.xlsx")["snapshot"])

    monkeypatch.setattr(Path, "glob", publish_during_cleanup)
    answer(Request("sheets", str(copy), data_dir=str(agent.folder / "data")))
    (snapshot,) = published
    cell = agent.run("cell", f"@{snapshot}", "Data!B2")
    assert cell["items"][0]["formula"] == "=A2*3"


def test_distinct_workbooks_share_one_build_budget_across_processes(agent, monkeypatch):
    from linexcel import file_index
    from linexcel.contract import Request
    from linexcel.queries import answer

    save(agent.folder / "other.xlsx", cell_b2="=A2*3")
    supervise = file_index.supervise
    waiting = []

    def during_import(*args, **kwargs):
        # Keep the first import in flight for the entire competing request.
        waiting.append(agent.error("sheets", "other.xlsx", "--seconds", 0.1, code=3))
        return supervise(*args, **kwargs)

    monkeypatch.setattr(file_index, "supervise", during_import)
    answer(
        Request(
            "index",
            str(agent.folder / "book.xlsx"),
            data_dir=str(agent.folder / "data"),
        )
    )
    (error,) = waiting
    assert error["phase"] == "waiting"
    assert "Another build or calculation holds the data directory" in error["message"]
    assert error["code"] == "limit" and error["limit"] == "--seconds"
    assert float(error["retry"][error["retry"].index("--seconds") + 1]) > 0.1
    assert agent.retry(error)["items"][0]["id"] == "Data"


@pytest.mark.slow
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
