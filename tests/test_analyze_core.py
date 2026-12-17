"""``linexcel analyze`` is one more question to the index of the others.

Same index, same limits, same errors, and the same facts as ``cell``, ``trace``
and ``calc`` for each cell of its graph.
"""

import io
import json
import runpy
import shlex
import time
from pathlib import Path

import formualizer as fz
import pytest
from conftest import with_saved_results
from openpyxl import Workbook, load_workbook
from openpyxl.workbook.defined_name import DefinedName
from test_agent_cli import (  # noqa: F401  (fixtures)
    SPENT,
    agent,
    lose_time,
    make_heavy,
    save_wide,
    small_disk,
)
from test_calculation_oracle import CASES, OPERATORS, write_books

from linexcel import ExecutionPolicy
from linexcel.analyzer import analyze_workbook
from linexcel.cli import main
from linexcel.contract import Request
from linexcel.queries import answer

# ---- one answer -------------------------------------------------------------------


@pytest.fixture(scope="module")
def asked(tmp_path_factory):
    """``(graph of a workbook, questions about the same one)``, by its name."""
    root = write_books(tmp_path_factory.mktemp("books"))
    data, kept = str(root / "data"), {}

    def ask(name):
        if name not in kept:
            book = "book" if name == "supplied" else name
            refs = str(root / "refs") if name == "supplied" else None
            argv = ["analyze", str(root / f"{book}.xlsx"), "--no-html", "--json"]
            argv += [str(root / f"{name}.json"), "--data-dir", data]
            assert main(argv + (["--refs-dir", refs] if refs else [])) == 0
            graph = json.loads((root / f"{name}.json").read_text("utf-8"))

            def question(op, *refs_asked, **options):
                return answer(
                    Request(
                        op,
                        str(root / f"{book}.xlsx"),
                        refs=refs_asked,
                        refs_dir=refs,
                        data_dir=data,
                        **options,
                    )
                )

            kept[name] = graph, question
        return kept[name]

    return ask


ALL = [
    pytest.param(name, case, id=f"{name}-{case.cell}")
    for name, cases in {**CASES, "operators": OPERATORS}.items()
    for case in cases
]


def _node(graph, case):
    return next(n for n in graph["nodes"] if n["id"] == f"c:{case.address}")


@pytest.mark.parametrize("name, case", ALL)
def test_a_result_is_the_one_that_calc_gives(asked, name, case):
    graph, question = asked(name)
    node = _node(graph, case)
    (known,) = question("cell", case.address).items
    assert node["formula"] == known["formula"]
    assert node.get("cachedValue") == known["saved"].get("value")
    try:
        (found,) = question("calc", case.address).items
    except Exception as refusal:
        assert refusal.code == "unsupported"
        assert node["value"] == known["saved"].get("value")
        assert node.get("valueSource") == ("file" if case.saved is not None else None)
        # The same reason, so the same thing to do about it.
        assert node["notCalculated"].split(": ")[-1][:40] in refusal.message
        return
    assert node["value"] == found["calculated"]["value"]
    # Both say whose kept values a result rests on.
    assert node.get("linkCache") == found.get("linkCache")
    sources = {"external-cache"} if "linkCache" in found else {"engine", "external"}
    assert node["valueSource"] in sources
    verdict = {"same": "equal", "differ": "different", None: "unknown"}
    assert verdict[node.get("cachedAgreement")] == found["comparison"]


def _cells(graph, name):
    """The single cells that a node of the graph reads, through names and areas."""
    nodes = {node["id"]: node for node in graph["nodes"]}
    found = set()
    for edge in graph["edges"]:
        if edge["target"] != name:
            continue
        source = nodes[edge["source"]]
        if source["kind"] == "name":
            found |= _cells(graph, source["id"])
        elif source["kind"] in {"input", "array_result"}:
            sheet = source["label"].rpartition("!")[0]
            found |= {f"{sheet}!{value['addr']}" for value in source["values"]}
        elif source["kind"] == "cell":
            found.add(source["id"].removeprefix("c:"))
    return found


@pytest.mark.parametrize("name, case", ALL)
def test_the_sources_are_those_that_trace_gives(asked, name, case):
    graph, question = asked(name)
    reply = question("trace", case.address, depth=1, nodes=200, limit=200)
    traced = {
        item["id"]
        for item in reply.items
        if item["kind"] == "cell" and item["distance"] and "workbook" not in item
    }
    assert _cells(graph, f"c:{case.address}") == traced
    whole = graph["meta"]["analysisCoverage"]["dependencyCompleteness"]
    unresolved = [r for r in reply.coverage.reasons if r.startswith("Not resolved")]
    assert not unresolved or whole == "incomplete"


def test_both_read_one_index(asked):
    graph, question = asked("book")
    assert question("index").items[0]["reused"] is True
    snapshot = graph["meta"]["execution"]["index"]["snapshot"]
    assert snapshot == question("index").snapshot


# ---- limits ------------------------------------------------------------------------


def analyze(folder, *argv):
    """``(exit status, meta.execution)`` of one command."""
    diagnostics = folder / "execution.json"
    diagnostics.unlink(missing_ok=True)
    status = main([*map(str, argv), "--no-html", "--diagnostics", str(diagnostics)])
    return status, json.loads(diagnostics.read_text("utf-8"))


@pytest.mark.parametrize(
    "stop, solved",
    [
        (("--storage-mb", 12), True),
        (("--storage-mb", 1), True),
        (("--seconds", 0.01), True),
        (("--analysis-seconds", 30), True),  # Its name until now.
        (("--storage-mb", 12, *SPENT), True),
        (("--memory-mb", 128), True),
    ],
)
def test_following_the_retries_of_analyze_ends_in_a_report(
    agent,  # noqa: F811
    monkeypatch,
    capsys,
    stop,
    solved,
):
    """As for the other commands: no retry is a command that just failed."""
    monkeypatch.chdir(agent.folder)
    if {"--seconds", "--analysis-seconds"} & set(stop):
        lose_time(monkeypatch)
    save_wide(agent.folder / "wide.xlsx")
    if "--memory-mb" in stop:
        make_heavy(agent.folder / "wide.xlsx")
    (agent.folder / "data").mkdir()
    (agent.folder / "data" / "kept").write_bytes(b"0" * 2 * 2**20)
    argv = ["analyze", "wide.xlsx", "--nodes", "50", *map(str, stop), *agent.data]
    failed = []
    while True:
        status, execution = analyze(agent.folder, *argv)
        said = capsys.readouterr().err
        if status == 0:
            break
        assert status == 3
        error = execution["error"]
        assert error["code"] == "limit" and execution["status"] != "completed"
        assert error["limit"] in said and "retry: linexcel analyze" in said
        failed.append(sorted(argv))
        program, *argv = error["retry"]
        assert program == "linexcel" and sorted(argv) not in failed
        # What was asked for is asked for again; only the limits move.
        assert argv[:4] == ["analyze", "wide.xlsx", "--nodes", "50"]
        argv = argv[: argv.index("--no-html")] + [
            word
            for word in argv[argv.index("--no-html") :]
            if word not in {"--no-html", "--diagnostics"}
            and not word.endswith("execution.json")
        ]
    assert failed and solved
    assert execution["status"] == "completed" and execution["error"] is None


def test_at_the_default_time_limit_no_empty_report_is_written(
    tmp_path, monkeypatch, capsys
):
    """One long sheet, of which the time allowed reads nothing.

    As for the other commands: status 3, what stopped it, and a command that
    gets further, which here ends.
    """
    from linexcel import file_index

    book = Workbook()
    for row in range(1, 30):
        book.active.cell(row, 1, row)
        book.active.cell(row, 2, f"=A{row}*2")
    book.save(tmp_path / "long.xlsx")
    monkeypatch.chdir(tmp_path)
    written = {tmp_path / "long_lineage.html", tmp_path / "graph.json"}
    argv = ["analyze", "long.xlsx", "--json", "graph.json", "--data-dir", "data"]
    with monkeypatch.context() as late:
        # All but four of the seconds of the build are gone when it starts.
        gone = 120 * file_index._INDEX_SHARE - 4
        late.setattr(file_index, "wall_clock", lambda: time.time() - gone)
        assert main([*argv, "--diagnostics", "why.json"]) == 3
    said = capsys.readouterr()
    assert not any(path.exists() for path in written)
    assert "--seconds is 120 s" in said.err and "No report was written" in said.err
    assert said.out == "" and "Nodes:" not in said.err
    (retry,) = [line for line in said.err.splitlines() if line.startswith("retry: ")]
    known = json.loads((tmp_path / "why.json").read_text("utf-8"))
    assert known["status"] == "timed_out"
    program, *again = shlex.split(retry.removeprefix("retry: "))
    assert (program, known["error"]["retry"]) == ("linexcel", [program, *again])
    assert main(again) == 0
    assert all(path.exists() for path in written)
    graph = json.loads((tmp_path / "graph.json").read_text("utf-8"))
    assert graph["meta"]["stats"]["totalFormulas"] == 29


@pytest.mark.parametrize("seconds, said", [(100, "about 143 s"), (2_600, "more than")])
def test_the_time_advised_is_that_of_the_command_not_of_its_index(seconds, said):
    """A report leaves its index seven tenths of the time."""
    from types import SimpleNamespace

    from linexcel.file_index import FileIndexes, Stop

    files = FileIndexes(Request("analyze", "book.xlsx"))
    files.share = 0.7
    estimate = {"seconds": seconds, "beyondMaximum": False}
    index = SimpleNamespace(
        stopped=Stop("--seconds", 84),
        store=SimpleNamespace(meta={"importEstimate": estimate}),
        snapshot=None,
    )
    error = files.incomplete(index)
    assert said in str(error) and error.retry.seconds > 1_000


def test_what_a_limit_left_out_of_the_index_is_said_in_the_report(
    agent,  # noqa: F811
    monkeypatch,
    tmp_path,
):
    """The sheets that were read are drawn; the command still says it failed."""
    monkeypatch.chdir(agent.folder)
    save_wide(agent.folder / "wide.xlsx")
    out = tmp_path / "graph.json"
    argv = ["analyze", "wide.xlsx", "--no-html", "--json", str(out), *agent.data]
    assert main([*argv, "--storage-mb", "12"]) == 3
    graph = json.loads(out.read_text("utf-8"))
    assert graph["nodes"]
    missing = {
        omission["sheet"]
        for omission in graph["meta"]["analysisCoverage"]["omissions"]
        if omission["phase"] == "import"
    }
    assert "S16" in missing and "S1" not in missing
    coverage = graph["meta"]["analysisCoverage"]
    assert coverage["dependencyCompleteness"] == "incomplete"


def test_formulas_past_the_limit_are_counted_and_the_option_named(tmp_path, capsys):
    book = Workbook()
    for sheet in (book.active, book.create_sheet("Small")):
        rows = 3 if sheet.title == "Small" else 40
        for row in range(1, rows + 1):
            sheet.cell(row, 1, row)
            sheet.cell(row, 2, f"=A{row}*{row}+{row}")
    book.save(tmp_path / "many.xlsx")
    out = tmp_path / "graph.json"
    argv = ["analyze", str(tmp_path / "many.xlsx"), "--no-html", "--json", str(out)]
    assert main([*argv, "--nodes", "10"]) == 0
    graph = json.loads(out.read_text("utf-8"))
    shown = [n["sheet"] for n in graph["nodes"] if n["kind"] == "cell"]
    # A small sheet is not starved by a large one.
    assert (shown.count("Small"), shown.count("Sheet")) == (3, 7)
    (rest,) = [n for n in graph["nodes"] if n["kind"] == "misc"]
    assert (rest["sheet"], rest["count"]) == ("Sheet", 33)
    (omission,) = graph["meta"]["analysisCoverage"]["omissions"]
    assert (omission["reason"], omission["omittedCells"]) == ("node_limit", 33)
    assert "--nodes 10" in capsys.readouterr().err
    assert main(argv) == 0
    graph = json.loads(out.read_text("utf-8"))
    assert not graph["meta"]["analysisCoverage"]["omissions"]


def test_results_that_time_leaves_out_are_named_and_the_retry_has_them(
    tmp_path, monkeypatch, capsys
):
    """The lineage is whole; the command says what is missing from the values."""
    from linexcel import file_index

    book = Workbook()
    for row in range(1, 30):
        book.active.cell(row, 1, row)
        book.active.cell(row, 2, f"=A{row}*{row}")
    book.save(tmp_path / "book.xlsx")
    monkeypatch.chdir(tmp_path)
    argv = ["analyze", "book.xlsx", "--data-dir", "data"]
    inner = file_index.FileIndexes._calculated

    def no_time(self, index, question):
        return inner(self, index, {**question, "until": 0, "stepsUntil": 0})

    with monkeypatch.context() as late:
        late.setattr(file_index.FileIndexes, "_calculated", no_time)
        status, execution = analyze(tmp_path, *argv)
    said = capsys.readouterr().err
    assert (status, execution["status"]) == (3, "timed_out")
    assert "29 of the 29 results" in said
    program, *again = execution["error"]["retry"]
    assert main(again) == 0


# ---- what the graph says ----------------------------------------------------------


def test_a_name_kept_by_a_sheet_does_not_hide_the_one_of_the_workbook(tmp_path):
    book = Workbook()
    sheet, other = book.active, book.create_sheet("Other")
    sheet["A1"], other["A1"] = 2, 5
    book.defined_names.add(DefinedName("Rate", attr_text="Sheet!$A$1"))
    other.defined_names.add(DefinedName("Rate", attr_text="Other!$A$1"))
    sheet["B1"], other["B1"] = "=Rate*10", "=Rate*10"
    book.save(tmp_path / "names.xlsx")
    out = tmp_path / "graph.json"
    argv = ["analyze", str(tmp_path / "names.xlsx"), "--no-html", "--json", str(out)]
    assert main(argv) == 0
    graph = json.loads(out.read_text("utf-8"))
    edges = {(edge["source"], edge["target"]) for edge in graph["edges"]}
    assert ("n:Rate", "c:Sheet!B1") in edges
    assert ("n:Other!Rate", "c:Other!B1") in edges
    values = {node["id"]: node.get("value") for node in graph["nodes"]}
    assert (values["c:Sheet!B1"], values["c:Other!B1"]) == (20, 50)


def _steps(step):
    if step is not None:
        yield step
        for child in step["children"]:
            yield from _steps(child)


@pytest.mark.parametrize("book", ["sales", "stress"])
def test_each_step_is_what_the_engine_gives_for_its_expression(book):
    """Read from the file by the engine alone, with no index in between.

    A formula and its sources are calculated together: a source is never taken
    for a blank because it is a formula of the same report.
    """
    root = Path(__file__).parents[1]
    built = runpy.run_path(str(root / "validation_workbooks.py"))
    data = built[f"build_{book}_workbook"]()
    graph = analyze_workbook(data, execution=ExecutionPolicy(isolated=False))["graph"]
    alone = load_workbook(io.BytesIO(data))
    for sheet in alone.worksheets:
        for row in sheet.iter_rows():
            for cell in row:
                if cell.data_type == "f" and ".xlsx]" in str(cell.value):
                    cell.value = None  # The engine takes no file with a link.
    stream = io.BytesIO()
    alone.save(stream)
    engine = fz.Workbook.from_bytes(stream.getvalue())
    compared, wrong = 0, []
    for node in graph["nodes"]:
        for step in _steps(node.get("steps")):
            value, expression = step["value"], step["expr"]
            if not step["evaluated"] or not isinstance(value, (int, float)):
                continue
            if "[" in expression:
                continue  # A table or another workbook: the index reads them.
            # A place of its own, on the sheet the expression is written for.
            place = node["sheet"], 9_999, 99
            engine.set_formula(*place, "=" + expression)
            found = engine.evaluate_cell(*place)
            if not isinstance(found, (int, float)):
                continue  # A date, or what only the index resolves.
            compared += 1
            if found != pytest.approx(value):
                wrong.append((node["label"], expression, value, found))
    assert not wrong
    assert compared > {"sales": 15, "stress": 25}[book]


def test_sources_come_in_the_order_the_formula_reads_them():
    book = Workbook()
    sheet, other = book.active, book.create_sheet("Other")
    sheet.title = "S"
    for row in range(1, 21):
        sheet.cell(row, 1, row)
        sheet.cell(row, 3, f"=A{row}*{row}+{row}")
        other.cell(row, 1, row)
    book.defined_names.add(DefinedName("Rate", attr_text="Other!$A$9"))
    sheet["E1"] = "=SUM(C5:C14)"
    sheet["E2"] = "=A11+C3+Rate+A2+SUM(C9:C11)+Other!A3+C1"
    for row in range(1, 12):
        sheet.cell(row, 7, f"=C{row}+A{row}+Other!A{row}")
    stream = io.BytesIO()
    book.save(stream)
    graph = analyze_workbook(
        stream.getvalue(), execution=ExecutionPolicy(isolated=False)
    )["graph"]

    def sources(target):
        return [e["source"] for e in graph["edges"] if e["target"] == target]

    assert sources("c:S!E1") == [f"c:S!C{n}" for n in range(5, 15)]
    assert sources("c:S!E2") == [
        *("i:S!A11", "c:S!C3", "n:Rate", "i:S!A2"),
        *("c:S!C9", "c:S!C10", "c:S!C11", "i:Other!A3", "c:S!C1"),
    ]
    # What the other copies read is beside what the first one does.
    copied = [f"c:S!C{n}" for n in range(1, 12)]
    assert sources("g:S!G1#11") == [*copied, "i:S!A1:A11", "i:Other!A1:A11"]


def test_the_graph_holds_what_it_takes_to_write_a_value_as_excel_does():
    """The number behind a saved date, the format of a cell, and the calendar."""
    book = Workbook()
    sheet = book.active
    sheet["A1"], sheet["B1"], sheet["C1"] = 46054.75, "=A1", "=A1*2"
    sheet["B1"].number_format = "yyyy-mm-dd hh:mm"
    data = with_saved_results(book, {"Sheet": {"B1": "46054.75", "C1": "3"}})
    policy = ExecutionPolicy(isolated=False)
    graph = analyze_workbook(data, execution=policy)["graph"]
    nodes = {node.get("addr"): node for node in graph["nodes"]}
    assert graph["meta"]["dateSystem"] == "1900"
    assert nodes["B1"]["cachedValue"].startswith("2026-02-01")
    assert nodes["B1"]["cachedSerial"] == 46054.75
    assert nodes["B1"]["numberFormat"] == "yyyy-mm-dd hh:mm"
    assert "cachedSerial" not in nodes["C1"]


def test_a_copied_formula_names_the_cells_that_differ_the_first_one_too():
    book = Workbook()
    sheet = book.active
    for row in range(1, 5):
        sheet.append([f"Line {row}", row, f"=B{row}*2"])
    saved = {"C1": "9", "C2": "4", "C3": "6", "C4": "9"}
    data = with_saved_results(book, {"Sheet": saved})
    policy = ExecutionPolicy(isolated=False)
    graph = analyze_workbook(data, execution=policy)["graph"]
    (group,) = [node for node in graph["nodes"] if node["kind"] == "group"]
    assert group["label"] == "Sheet!C1 x4"
    assert {s["addr"]: s.get("label") for s in group["samples"]} == {
        "C1": "Line 1",
        "C2": None,
        "C3": None,
        "C4": "Line 4",
    }


def test_the_overview_knows_the_size_and_the_formulas_of_each_sheet():
    from linexcel.aidoc import build_workbook_dossier

    root = Path(__file__).parents[1]
    built = runpy.run_path(str(root / "validation_workbooks.py"))
    data = built["build_sales_workbook"]()
    graph = analyze_workbook(data, execution=ExecutionPolicy(isolated=False))["graph"]
    sheets = {
        sheet["name"]: (*sheet["dimensions"].values(), sheet["formula_cells"])
        for sheet in build_workbook_dossier(graph)["sheets"]
    }
    book = load_workbook(io.BytesIO(data))
    assert sheets == {
        sheet.title: (
            max(c.row for r in sheet.iter_rows() for c in r if c.value is not None),
            max(c.column for r in sheet.iter_rows() for c in r if c.value is not None),
            sum(c.data_type == "f" for r in sheet.iter_rows() for c in r),
        )
        for sheet in book.worksheets
    }
    assert sum(formulas for *_, formulas in sheets.values()) == 50


def test_a_step_reads_the_result_of_the_formula_it_names():
    """``C6*RebateRate`` read 0 for a C6 that is a formula, beside a right total."""
    root = Path(__file__).parents[1]
    built = runpy.run_path(str(root / "validation_workbooks.py"))
    data = built["build_sales_workbook"]()
    graph = analyze_workbook(data, execution=ExecutionPolicy(isolated=False))["graph"]
    shown = {
        step["expr"]: step["value"]
        for node in graph["nodes"]
        if node["id"] in {"c:Summary!C8", "c:Summary!C9", "c:Summary!C10"}
        for step in _steps(node["steps"])
    }
    assert shown["C6 * RebateRate"] == pytest.approx(46_897.9)
    assert shown["C8 * Assumptions!$D$8"] == pytest.approx(60_034)
    assert shown["C8 - C6 * RebateRate"] == pytest.approx(876_702.1)
    assert shown["C8 / C6"] == pytest.approx(923_600 / 1_339_940)
    assert shown["SUM(Sales!$J$6:$J$45)"] == pytest.approx(1_339_940)
