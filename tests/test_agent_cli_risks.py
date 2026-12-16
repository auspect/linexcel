"""``risks``, driven as an agent drives it: real processes.

Every expected finding is written by hand from the workbook built here; none
comes from linexcel.
"""

import io
import json
import re
import zipfile

import pytest
from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from test_agent_cli import DEFAULT_BYTES, DEFAULT_ITEMS, Agent, ids
from test_external import _link

from linexcel.file_results import stale_results
from linexcel.lazy_store import WorkbookIndex, build_index

KINDS = (
    "constant",
    "unread",
    "inconsistent",
    "error",
    "external",
    "dynamic",
    "volatile",
)  # ``stale`` is for another test: it takes a calculation.


def save_book(path, sheets, names=None, link=None):
    """Write cells as Excel would: ``(formula, saved result)`` or a value.

    A result written ``"#N/A"`` is an error; ``("=A1", "'#N/A")`` is a text.
    """
    book = Workbook()
    book.remove(book.active)
    for title, cells in sheets.items():
        sheet = book.create_sheet(title)
        for address, value in cells.items():
            sheet[address] = value[0] if isinstance(value, tuple) else value
    for name, target in (names or {}).items():
        book.defined_names.add(DefinedName(name, attr_text=target))
    if link:
        book._external_links.append(_link(*link))
    buffer = io.BytesIO()
    book.save(buffer)
    # openpyxl writes no formula results: set them in the XML.
    with zipfile.ZipFile(buffer) as source, zipfile.ZipFile(path, "w") as target:
        for part_name in source.namelist():
            part = source.read(part_name)
            if found := re.fullmatch(r"xl/worksheets/sheet(\d+)\.xml", part_name):
                cells = list(sheets.values())[int(found[1]) - 1]
                part = _with_results(part.decode(), cells).encode()
            target.writestr(part_name, part)


def _with_results(part, cells):
    def result(match):
        value = cells[match[1]]
        saved = value[1] if isinstance(value, tuple) else None
        if saved is None:
            return match[0]
        kind = "n"
        if isinstance(saved, str):
            kind = "e" if saved.startswith("#") else "str"
            saved = saved.removeprefix("'")
        return f'<c r="{match[1]}" t="{kind}">{match[2]}<v>{saved}</v></c>'

    cell = r'<c r="([A-Z]+\d+)"[^>]*>(<f>.*?</f>)<v ?/?>(?:</v>)?</c>'
    return re.sub(cell, result, part)


def save_model(path, rate=2):
    model = {}
    for row in range(1, 41):
        model[f"A{row}"] = row
        model[f"B{row}"] = (f"=A{row}*{rate}", row * 2)
        model[f"C{row}"] = (f"=ROUND(B{row},2)", row * 2)
    model["B20"] = 55  # Typed over the formula: nothing reads A20 any more.
    model["B30"] = ("=A30*3", 90)
    for row, value in ((1, 7), (2, 8), (3, 9), (5, 10)):
        model[f"E{row}"] = value
    model["F1"] = "A title, which no formula has to read"
    sums = {
        "A1": ("=SUM(Model!C1:C40)", 1_000),
        "A2": ("=A1+1000", 2_000),
        "A3": ("=A1*1+0-1", 999),
        "A4": ("=IF(A1>100,-0.2,5%)", -0.2),
        "A5": ("=NOW()", 46_000),
        "A6": ("=OFFSET(A1,1,0)", 2_000),
        "A7": ("='[1]Rates'!A1+2.5", 9.5),
        "A8": ("=A1/B8", "#DIV/0!"),
        "A9": ("=IFERROR(Model!#REF!,0)", 0),
        "A10": ('="#REF! "&"NOW()"', "'#REF! NOW()"),
        "A11": ('="#N/A"', "'#N/A"),
        "A12": "#N/A",
    }
    lookups = {}
    for row in range(1, 31):
        lookups[f"B{row}"] = row
        saved = {3: "#REF!"}.get(row, "#N/A" if row >= 5 else row)
        lookups[f"A{row}"] = (f"=VLOOKUP(B{row},Model!$B$1:$D$40,3,0)", saved)
    save_book(
        path,
        {"Model": model, "Été 😀": sums, "Lookups": lookups},
        {"Gone": "#REF!$A$1", "Elsewhere": "'[1]Rates'!$A$1", "Rate": "0.2"},
        ("rates.xlsx", "Rates", {"A1": 7}),
    )


@pytest.fixture(scope="module")
def reader(tmp_path_factory):
    """An agent for the tests that change nothing: one index for all of them."""
    folder = tmp_path_factory.mktemp("risks")
    save_model(folder / "book.xlsx")
    return Agent(folder)


@pytest.fixture
def agent(tmp_path):
    save_model(tmp_path / "book.xlsx")
    return Agent(tmp_path)


def risks(agent, kind, *options):
    """``{id: item}`` of one kind, each item being of that kind."""
    reply = agent.run("risks", "book.xlsx", "--kind", kind, "--limit", 200, *options)
    assert {item["risk"] for item in reply["items"]} <= {kind}
    found = {item["id"]: item for item in reply["items"]}
    assert len(found) == len(reply["items"]) and not reply["page"]["more"]
    return found


# ---- what each kind finds ------------------------------------------------------


def test_constants_are_the_numbers_typed_inside_formulas(reader):
    found = risks(reader, "constant")
    assert {cell: item["numbers"] for cell, item in found.items()} == {
        "Model!B1": [2],
        "Model!B30": [3],
        "'Été 😀'!A2": [1000],
        "'Été 😀'!A4": [100, -0.2, "5%"],
        "'Été 😀'!A7": [2.5],
    }
    # Copied formulas are one finding, with the number of cells that hold it.
    copied = found["Model!B1"]
    assert (copied["cells"], copied["last"]) == (38, "Model!B40")
    assert copied["formula"] == "=A1*2" and copied["saved"]["value"] == 2
    assert "cells" not in found["Model!B30"]


def test_unread_inputs_are_numbers_that_no_formula_reads(reader):
    found = risks(reader, "unread")
    # A range, a copied formula and a lookup table all count as readers.
    assert {cell: item.get("cells", 1) for cell, item in found.items()} == {
        "Model!A20": 1,
        "Model!E1:E3": 3,
        "Model!E5": 1,
    }
    assert found["Model!E1:E3"]["kind"] == "range"
    assert found["Model!E1:E3"]["saved"]["value"] == 7


def test_an_input_only_an_unused_name_points_to_is_unread(agent):
    cells = {"A1": 1, "A2": 2, "A3": 3, "B1": ("=Used*2", 4), "B2": ("=SUM(Both)", 3)}
    names = {"Unused": "S!$A$1", "Used": "S!$A$2", "Alone": "S!$A$1:$A$3"}
    save_book(agent.folder / "book.xlsx", {"S": cells}, names | {"Both": "S!$A$2:$A$2"})
    assert list(risks(agent, "unread")) == ["S!A1", "S!A3"]


def test_a_reference_that_is_not_resolved_leaves_unread_inputs_open(agent):
    cells = {"A1": "A", "A2": 2, "B1": '=INDIRECT(TEXT(NOW(),"0")&A1)'}
    save_book(agent.folder / "book.xlsx", {"S": cells})
    reply = agent.run("risks", "book.xlsx", "--kind", "unread")
    assert ids(reply) == ["S!A2"]
    assert reply["coverage"]["complete"] is False
    assert "S!B1" in reply["coverage"]["reasons"][0]


def test_inconsistent_cells_differ_from_the_copied_formula_around_them(reader):
    found = risks(reader, "inconsistent")
    assert {cell: item["expected"] for cell, item in found.items()} == {
        "Model!B20": "=A20*2",
        "Model!B30": "=A30*2",
    }
    assert found["Model!B20"]["formula"] is None
    assert found["Model!B20"]["saved"]["source"] == "input"


def test_inconsistent_cells_are_found_across_a_row_and_next_to_each_other(agent):
    cells = {f"{column}1": 10 for column in "ABCDEFGHIJ"}
    cells |= {f"{column}2": f"={column}1*1" for column in "ABCDEFGHIJ"}
    cells |= {"E2": 5, "F2": "=F1*4"}
    # Formulas on every other row are a layout, not a break, and a subtotal
    # among the rows it adds up is not one either.
    for row in range(1, 21):
        cells[f"L{row}"] = f"=A{row}+1" if row % 2 else row
        cells[f"M{row}"] = f"=A{row}+2"
    cells["M10"] = "=SUM(M1:M9)"
    save_book(agent.folder / "book.xlsx", {"S": cells})
    assert {
        cell: i["expected"] for cell, i in risks(agent, "inconsistent").items()
    } == {
        "S!E2": "=E1*1",
        "S!F2": "=F1*1",
    }


def test_the_same_slip_made_many_times_is_still_inconsistent(agent):
    cells = {}
    for row in range(1, 41):
        cells[f"A{row}"] = row
        cells[f"B{row}"] = f"=A{row}*2"
        # A row of its own formula, copied across, is how a table is laid out.
        for column, left in (("D", "A"), ("E", "B"), ("F", "C")):
            factor = 7 if row % 10 == 0 else 2
            cells[f"{column}{row}"] = f"={left}{row}*{factor}"
    for row in (5, 17, 30, 35):
        cells[f"B{row}"] = f"=A{row}*3"
    save_book(agent.folder / "book.xlsx", {"S": cells})
    found = risks(agent, "inconsistent")
    assert {cell: item["expected"] for cell, item in found.items()} == {
        f"S!B{row}": f"=A{row}*2" for row in (5, 17, 30, 35)
    }


def test_errors_are_saved_errors_and_broken_references(reader):
    found = risks(reader, "error")
    name = found.pop("Gone")
    assert name["kind"] == "name" and name["formula"] == "=#REF!$A$1"
    assert {cell: item["saved"]["value"] for cell, item in found.items()} == {
        "'Été 😀'!A8": "#DIV/0!",
        "'Été 😀'!A9": 0,  # IFERROR hides the reference that is gone.
        "'Été 😀'!A12": "#N/A",
        "Lookups!A3": "#REF!",
        "Lookups!A5": "#N/A",
    }
    # One finding for an error repeated by a copied formula.
    assert (found["Lookups!A5"]["cells"], found["Lookups!A5"]["last"]) == (
        26,
        "Lookups!A30",
    )
    assert "cells" not in found["Lookups!A3"]


def test_external_dynamic_and_volatile_come_from_references_not_from_text(reader):
    external = risks(reader, "external")
    assert {cell: item["workbooks"] for cell, item in external.items()} == {
        "Elsewhere": ["rates.xlsx"],
        "'Été 😀'!A7": ["rates.xlsx"],
    }
    dynamic, volatile = risks(reader, "dynamic"), risks(reader, "volatile")
    assert {cell: item["functions"] for cell, item in dynamic.items()} == {
        "'Été 😀'!A6": ["OFFSET"]
    }
    assert {cell: item["functions"] for cell, item in volatile.items()} == {
        "'Été 😀'!A5": ["NOW"]
    }


# ---- results that a calculation does not give ------------------------------------


def save_stale(path, rows=300):
    """A running total over copied formulas; some saved results are wrong."""
    cells = {}
    for row in range(1, rows + 1):
        cells[f"A{row}"] = row
        cells[f"B{row}"] = (f"=A{row}*2", row * 2)
        total = row * (row + 1)
        cells[f"C{row}"] = (f"=C{row - 1}+B{row}" if row > 1 else "=B1", total)
    cells["B7"] = ("=A7*2", 999)
    cells["C250"] = ("=C249+B250", "#N/A")
    cells["B299"] = "=A299*2"  # Nothing saved: nothing to compare.
    others = {
        "A1": ("=NOW()", 1),
        "A2": ("=A1+1", 1),
        "A3": ('=FILTERXML("<a/>","//a")', 1),
        "A4": ("=S!B5", 10.000000000000002),
        "A5": ("=S!B5&S!B6", "'1012"),
        "A6": ("=S!B5", 11),
    }
    save_book(path, {"S": cells, "Été": others})


STALE = {"S!B7": (999, 14), "S!C250": ("#N/A", 62_750), "'Été'!A6": (11, 10)}


def test_stale_results_are_calculated_only_when_asked(agent):
    save_stale(agent.folder / "book.xlsx")
    argv = ("risks", "book.xlsx", "--kind", "stale")
    reply = agent.run(*argv)
    found = {
        i["id"]: (i["saved"]["value"], i["calculated"]["value"]) for i in reply["items"]
    }
    # The totals below B7 do not read what is saved there, and NOW() is never
    # the same twice.
    assert found == STALE
    assert reply["items"][0]["calculated"]["status"] == "completed"
    # What could not be calculated is said, never passed over.
    (reason,) = reply["coverage"]["reasons"]
    assert "1 saved result " in reason and "'Été'!A3" in reason
    assert reply["coverage"]["complete"] is False
    by_default = agent.run("risks", "book.xlsx", "--limit", 200)
    assert "stale" not in by_default["coverage"]["scope"]
    assert not {i["risk"] for i in by_default["items"]} & {"stale"}


def test_stale_results_are_merged_in_order_and_paged(agent):
    save_stale(agent.folder / "book.xlsx")
    argv = ("risks", "book.xlsx", "--kind", "stale,error,volatile")
    whole = agent.run(*argv)
    assert [(i["id"], i["risk"]) for i in whole["items"]] == [
        ("S!B7", "stale"),
        ("S!C250", "error"),
        ("S!C250", "stale"),
        ("'Été'!A1", "volatile"),
        ("'Été'!A6", "stale"),
    ]
    pages = agent.drain(*argv, "--limit", 1)
    assert [i for page in pages for i in page["items"]] == whole["items"]


def test_a_row_of_more_stale_results_than_a_page_holds_is_drained(agent):
    cells = {"A1": 1}
    cells |= {f"{c}2": ("=A1", 5) for c in "ABCDEFGHIJ"}
    save_book(agent.folder / "book.xlsx", {"S": cells})
    pages = agent.drain("risks", "book.xlsx", "--kind", "stale", "--limit", 3)
    assert ids(*pages) == [f"S!{c}2" for c in "ABCDEFGHIJ"]


def test_the_last_page_remembers_what_an_earlier_one_could_not_check(agent):
    cells = {"A1": 1, "A2": ('=FILTERXML("<a/>","//a")', 1)}
    cells |= {f"B{row}": ("=A$1", 5) for row in range(3, 9)}
    save_book(agent.folder / "book.xlsx", {"S": cells})
    pages = agent.drain("risks", "book.xlsx", "--kind", "stale", "--limit", 2)
    assert ids(*pages) == [f"S!B{row}" for row in range(3, 9)]
    for page in pages:
        assert page["coverage"]["complete"] is False
        assert "not be checked" in page["coverage"]["reasons"][0]


def test_a_calculation_killed_by_its_time_has_a_retry_that_ends(agent):
    save_stale(agent.folder / "book.xlsx")
    agent.run("index", "book.xlsx")
    argv = ("risks", "book.xlsx", "--kind", "stale")
    error = agent.error(*argv, "--seconds", 0.05, code=3)
    assert error["limit"] == "--seconds" and error["phase"] == "calculation"
    assert ids(agent.retry(error)) == list(STALE)


def test_a_calculation_out_of_time_says_where_it_got_and_misses_nothing(tmp_path):
    save_stale(tmp_path / "book.xlsx")
    build_index(tmp_path / "book.xlsx", tmp_path / "index.sqlite")
    start, found, calls = (1, 1, 0), [], 0
    with WorkbookIndex(tmp_path / "index.sqlite") as index:
        while start:
            # Out of time at the fourth question of each call.
            asked = iter([False] * 3)
            reply = stale_results(index, start, 10, lambda: next(asked, True))
            assert reply["reached"] != list(start)
            start, calls = reply["reached"], calls + 1
            found += [each[3]["nodeId"] for each in reply["found"]]
    assert calls > 2
    assert found == list(STALE)


# ---- the frame -----------------------------------------------------------------


def test_every_kind_that_reads_the_file_is_looked_for_by_default(reader):
    reply = reader.run("risks", "book.xlsx", "--limit", 200)
    found = [(item["risk"], item["id"]) for item in reply["items"]]
    alone = [(kind, cell) for kind in KINDS for cell in risks(reader, kind)]
    assert sorted(found) == sorted(alone)
    assert reply["coverage"] == {
        "complete": True,
        "scope": ",".join(KINDS),
        "reasons": [],
    }
    sheets = [cell.rpartition("!")[0] for _, cell in found]
    order = ["", "Model", "'Été 😀'", "Lookups"]
    assert sheets == sorted(sheets, key=order.index)


@pytest.mark.parametrize("options", [("--limit", 1), ("--limit", 4), ("--bytes", 900)])
def test_pages_drain_without_gap_or_duplicate_within_their_bytes(reader, options):
    whole = reader.run("risks", "book.xlsx", "--limit", 200)
    pages = reader.drain("risks", "book.xlsx", *options)
    assert len(pages) > 1
    assert [item for page in pages for item in page["items"]] == whole["items"]
    for page in pages:
        size = len(json.dumps(page, ensure_ascii=False, separators=(",", ":")).encode())
        assert size < dict([options]).get("--bytes", DEFAULT_BYTES)


def test_a_search_out_of_time_says_so_and_goes_on_from_its_cursor(agent):
    sheet = {}
    for row in range(1, 4_001):
        sheet[f"A{row}"] = row
        sheet[f"B{row}"] = f"=A{row}*1"
    sheet["B3900"] = "=A3900*7"
    save_book(agent.folder / "book.xlsx", {"S": sheet})
    agent.run("index", "book.xlsx")
    argv = ("risks", "book.xlsx", "--kind", "constant", "--seconds", 0.001)
    pages = agent.drain(*argv)
    assert ids(*pages) == ["S!B3900"]
    assert pages[0]["items"] == [] and len(pages) > 2
    for page in pages:
        # Never complete while the search has not seen the end.
        stopped = any("time allowed" in r for r in page["coverage"]["reasons"])
        assert page["coverage"]["complete"] is not stopped
        assert stopped or not page["page"]["more"]


def test_a_finding_over_the_byte_limit_gives_the_command_that_reads_it(reader):
    error = reader.error("risks", "book.xlsx", "--bytes", 300, code=3)
    assert error["limit"] == "--bytes"
    assert len(reader.retry(error)["items"]) == 1


def test_a_cursor_is_refused_once_the_workbook_changes_or_for_other_kinds(agent):
    argv = ("risks", "book.xlsx", "--limit", 2)
    cursor = agent.run(*argv)["page"]["cursor"]
    error = agent.error(*argv, "--kind", "error", "--cursor", cursor, code=2)
    assert error["code"] == "invalid_cursor"
    assert {i["risk"] for i in agent.retry(error)["items"]} == {"error"}
    # The order and the repetition of the kinds make no other question.
    assert agent.run(*argv, "--kind", ",".join(reversed(KINDS)), "--cursor", cursor)
    save_model(agent.folder / "book.xlsx", rate=4)
    error = agent.error(*argv, "--cursor", cursor, code=2)
    assert error["code"] == "stale_cursor"
    assert len(agent.retry(error)["items"]) == 2


@pytest.mark.parametrize("kind", ["colour", "error,colour", ""])
def test_an_unknown_kind_lists_those_there_are(reader, kind):
    error = reader.error("risks", "book.xlsx", "--kind", kind, code=2)
    assert error["code"] == "usage" and "inconsistent" in error["message"]
    assert reader.retry(error)["items"]


def test_fields_choose_the_facts_and_keep_the_finding(reader):
    (first, *_) = reader.run(
        "risks", "book.xlsx", "--kind", "constant", "--fields", "numbers"
    )["items"]
    assert first == {
        "kind": "cell",
        "id": "Model!B1",
        "risk": "constant",
        "numbers": [2],
    }


def test_an_index_stopped_early_never_calls_an_input_unread(agent):
    # Five seconds are kept to publish an import, so none are left to read in.
    reply = agent.run("risks", "book.xlsx", "--seconds", 4.9)
    # The names were read before any sheet.
    assert ids(reply) == ["Gone", "Elsewhere"] and not reply["page"]["more"]
    assert reply["coverage"]["complete"] is False
    assert any("unread" in reason for reason in reply["coverage"]["reasons"])
    assert reply["warnings"]


def test_many_findings_answer_one_bounded_page(agent):
    cells = {f"A{row}": f"=B{row}*{row + 1}" for row in range(1, 301)}
    save_book(agent.folder / "book.xlsx", {"S": cells})
    done = agent.raw("risks", "book.xlsx", *agent.data)
    assert len(done.stdout) <= DEFAULT_BYTES
    assert len(json.loads(done.stdout)["items"]) == DEFAULT_ITEMS
