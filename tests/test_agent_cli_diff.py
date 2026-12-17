"""``diff``, driven as an agent drives it: real processes.

Every expected change is written by hand from the two workbooks built here;
none comes from linexcel.
"""

import gc
import json
import random
import re
import time
from array import array
from dataclasses import replace
from types import SimpleNamespace

import pytest
from openpyxl.utils import get_column_letter
from test_agent_cli import (
    DEFAULT_BYTES,
    DEFAULT_ITEMS,
    Agent,
    damage,
    ids,
    save_wide,
)
from test_agent_cli_risks import save_book

from linexcel import file_diff, file_index
from linexcel.agent_cli import main
from linexcel.contract import QueryError, Request
from linexcel.file_diff import Alignment, Cut, align
from linexcel.file_index import FileIndexes
from linexcel.queries import answer
from linexcel.row_identity import telling_columns


def compare(agent, old, new, *options, names=(None, None), **more):
    """Save two workbooks and return their differences, by address."""
    for path, sheets, defined in zip(
        ("old.xlsx", "new.xlsx"), (old, new), names, strict=True
    ):
        save_book(agent.folder / path, sheets, defined, **more)
    return agent.run("diff", "old.xlsx", "new.xlsx", "--limit", 200, *options)


def changes(reply):
    """``{id: (change, type, old, new)}``, values and formulas alone."""

    def shown(side):
        if side is None:
            return None
        saved = side.get("saved", {})
        return side.get("formula") or saved.get("value", saved.get("status"))

    found = {
        item["id"]: (
            item["change"],
            item.get("type", item["kind"]),
            shown(item.get("old")),
            shown(item.get("new")),
        )
        for item in reply["items"]
    }
    assert len(found) == len(reply["items"]) and not reply["page"]["more"]
    return found


@pytest.fixture
def agent(tmp_path):
    return Agent(tmp_path)


def table(rows, formula="=A{row}*2"):
    """Distinct inputs in A, a copied formula in B."""
    cells = {}
    for row in range(1, rows + 1):
        cells[f"A{row}"] = row * 10
        cells[f"B{row}"] = (formula.format(row=row), row * 20)
    return cells


# ---- cells ---------------------------------------------------------------------


def test_inputs_and_formulas_are_compared_by_what_they_hold(agent):
    old = {"A1": 1, "A2": 2, "A3": "x", "A4": 4, "A5": "1", "A6": True, "A8": 8}
    old |= {"B1": ("=A1*2", 2), "B2": ("=A2*2", 4), "B3": 5, "B4": ("=A4", 4)}
    new = {"A1": 1, "A2": 20, "A3": "é😀", "A5": 1, "A6": 1, "A7": 0, "A8": 8.0}
    new |= {"B1": ("=A1*3", 3), "B2": ("=A2*2", 4), "B3": ("=A5", 5), "B4": 4}
    reply = compare(agent, {"S": old}, {"S": new})
    assert changes(reply) == {
        "S!A2": ("changed", "input", 2, 20),
        "S!A3": ("changed", "input", "x", "é😀"),
        "S!A4": ("removed", "input", 4, None),
        "S!A5": ("changed", "input", "1", 1),  # A text became a number.
        "S!A6": ("changed", "input", True, 1),
        "S!A7": ("added", "input", None, 0),
        "S!B1": ("changed", "formula", "=A1*2", "=A1*3"),
        "S!B3": ("changed", "formula", 5, "=A5"),
        "S!B4": ("changed", "formula", "=A4", 4),
    }
    assert ids(reply) == sorted(ids(reply), key=lambda i: (i[3:], i[2]))
    assert reply["coverage"]["complete"] and reply["warnings"] == []
    assert reply["snapshot"] != reply["newSnapshot"]


def test_a_result_that_changed_alone_is_told_and_listed_on_request(agent):
    old = {"S": {"A1": 1, "B1": ("=A1*2", 2), "B2": ("=A1*3", 3), "B3": "=A1"}}
    new = {"S": {"A1": 1, "B1": ("=A1*2", 999), "B2": ("=A1*3", "#N/A"), "B3": "=A1"}}
    reply = compare(agent, old, new)
    # An empty list alone would say that the two workbooks are the same.
    assert reply["items"] == [] and "result" in reply["warnings"][0]
    reply = agent.run("diff", "old.xlsx", "new.xlsx", "--kind", "result")
    assert reply["warnings"] == []
    assert changes(reply) == {
        "S!B1": ("changed", "result", 2, 999),
        "S!B2": ("changed", "result", 3, "#N/A"),
    }
    assert reply["items"][0]["formula"] == "=A1*2"
    assert reply["items"][1]["new"]["saved"]["type"] == "error"


def test_an_empty_text_is_not_a_blank_and_a_format_is_not_a_change(agent):
    old = {"A1": "", "A2": "", "A4": 46_000, "C1": "=A2"}
    new = {"A1": "", "A3": "", "A4": 46_000, "C1": "=A2"}
    for path, cells in (("old.xlsx", old), ("new.xlsx", new)):
        save_book(agent.folder / path, {"S": cells})
    from openpyxl import load_workbook

    book = load_workbook(agent.folder / "new.xlsx")
    book["S"]["A4"].number_format = "yyyy-mm-dd"
    book["S"]["A6"].number_format = "0.00"  # A blank cell with a format.
    book["S"]["A3"].value = ""
    book["S"]["A1"].value = ""
    book.save(agent.folder / "new.xlsx")
    found = changes(agent.run("diff", "old.xlsx", "new.xlsx"))
    assert found == {
        "S!A2": ("removed", "input", "", None),
        "S!A3": ("added", "input", None, ""),
    }


def test_the_same_workbook_under_two_names_has_no_difference(agent):
    reply = compare(agent, {"S": table(5)}, {"S": table(5)})
    assert reply["items"] == [] and reply["warnings"] == []
    reply = agent.run("diff", "old.xlsx", "old.xlsx")
    assert reply["items"] == [] and reply["snapshot"] == reply["newSnapshot"]


def test_a_defined_name_that_points_elsewhere_is_a_formula_change(agent):
    cells = {"S": {"A1": 1, "A2": 2, "B1": ("=Rate*2", 2)}}
    names = {"Rate": "S!$A$1", "Same": "S!$A$2", "Old": "0.2"}
    reply = compare(
        agent,
        cells,
        cells,
        names=(names, {"rate": "S!$A$2", "Same": "S!$A$2", "New": "0.3"}),
    )
    assert [(i["kind"], i["id"], i["change"]) for i in reply["items"]] == [
        ("name", "New", "added"),
        ("name", "Old", "removed"),
        ("name", "rate", "changed"),
    ]
    assert reply["items"][2]["old"] == {"formula": "=S!$A$1"}


def test_the_number_of_a_link_is_compared_by_its_workbook(agent):
    cells = {"S": {"A1": ("='[1]Rates'!A1", 7)}}
    save_book(agent.folder / "old.xlsx", cells, None, ("a.xlsx", "Rates", {"A1": 7}))
    save_book(agent.folder / "new.xlsx", cells, None, ("b.xlsx", "Rates", {"A1": 7}))
    (item,) = agent.run("diff", "old.xlsx", "new.xlsx")["items"]
    assert (item["id"], item["type"]) == ("S!A1", "formula")


# ---- rows and sheets -----------------------------------------------------------


def shifted(rows, at, by, **more):
    """``table`` as Excel writes it once ``by`` rows are inserted at ``at``."""
    cells = {}
    for row in range(1, rows + 1):
        now = row + by if row >= at else row
        cells[f"A{now}"] = row * 10
        cells[f"B{now}"] = (f"=A{now}*2", row * 20)
    return cells | more


def test_inserted_rows_are_one_change_and_move_the_references_to_them(agent):
    report = {
        "A1": ("=SUM(S!A1:A20)", 1),
        "A2": ("=S!A15+S!$A$3", 1),
        "A3": ("=SUM(S!A:A)", 1),
        "A4": ("=S!A15", 1),
        "A5": ("=S!A2", 1),
    }
    moved = report | {
        "A1": ("=SUM(S!A1:A22)", 1),
        "A2": ("=S!A17+S!$A$3", 1),
        "A4": ("=S!A15", 1),  # Excel would have written A17: it reads other data.
    }
    old = {"S": table(20) | {"D1": ("=SUM(B1:B20)", 1)}, "Report": report}
    new = {"S": shifted(20, 10, 2, A10=7, D1=("=SUM(B1:B22)", 1)), "Report": moved}
    new["S"]["B19"] = ("=A19*5", 1)
    reply = compare(agent, old, new)
    assert changes(reply) == {
        "S!10:11": ("added", "rows", None, None),
        "S!B19": ("changed", "formula", "=A17*2", "=A19*5"),
        "Report!A4": ("changed", "formula", "=S!A15", "=S!A15"),
    }
    rows, edit, _ = reply["items"]
    assert rows["cells"] == 1
    assert edit["was"] == "S!B17"
    # The other way round, the same rows went.
    back = agent.run("diff", "new.xlsx", "old.xlsx", "--limit", 200)
    assert changes(back) == {
        "S!10:11": ("removed", "rows", None, None),
        "S!B17": ("changed", "formula", "=A19*5", "=A17*2"),
        "Report!A4": ("changed", "formula", "=S!A15", "=S!A15"),
    }


def ledger(chance, rows=60, columns="BCDEFGHIJ"):
    """Named rows of amounts, as ``[name, {column: amount}]``."""
    return [
        [f"item {row}", {c: chance.randrange(1, 10_007) for c in columns}]
        for row in range(1, rows + 1)
    ]


def placed(rows, name="A"):
    cells = {}
    for at, (label, amounts) in enumerate(rows, 1):
        cells[f"{name}{at}"] = label
        cells |= {f"{column}{at}": value for column, value in amounts.items()}
    return cells


def test_a_row_is_found_though_every_row_got_the_value_of_a_new_period(agent):
    """The shape of Ofgem's default tariff cap model, v1.28 to v1.29.

    Each quarter fills one more column of its tables, and inserts rows.
    https://www.ofgem.gov.uk/energy-regulation/default-tariff-cap
    """
    rows = ledger(random.Random(1))
    old = {"Data": placed(rows)}
    old["Calc"] = {f"A{n}": (f"=Data!B{n}*2", 0) for n in range(1, 61)}
    rows.insert(20, ["new", dict.fromkeys("BCDEFGHIJ", 90_001)])
    new = {"Data": placed(rows) | {f"K{n}": n + 0.5 for n in range(1, 62)}}
    new["Calc"] = {f"A{n}": (f"=Data!B{n + (n > 20)}*2", 0) for n in range(1, 61)}
    reply = compare(agent, old, new)
    filled = [f"Data!K{n}" for n in range(1, 62) if n != 21]
    assert sorted(changes(reply)) == sorted(["Data!21:21", *filled])
    assert reply["warnings"] == [] and reply["coverage"]["complete"]


def test_columns_that_number_or_rank_the_rows_do_not_name_them(agent):
    """The same values in both versions, on other rows."""
    chance = random.Random(2)
    rows = ledger(chance, columns="DEF")
    ranks = [chance.sample(range(1, 61), 60), chance.sample(range(1, 60), 59)]
    old = placed(rows, name="C")
    gone = rows.pop(29)
    assert gone[0] == "item 30"
    new = placed(rows, name="C")
    for cells, count, rank in ((old, 60, ranks[0]), (new, 59, ranks[1])):
        for row in range(1, count + 1):
            cells[f"A{row}"], cells[f"B{row}"] = row, rank[row - 1]
    old["H1"] = new["H1"] = "total"
    old["I1"], new["I1"] = ("=SUM(D1:D60)", 1), ("=SUM(D1:D59)", 1)
    found = changes(compare(agent, {"S": old}, {"S": new}, "--bytes", 1_000_000))
    assert found.pop("S!30:30")[0] == "removed"
    # What is left are the numbers and the ranks, each with its own row.
    assert {cell[:3] for cell in found} <= {"S!A", "S!B"}
    assert [cell for cell in found if cell[:3] == "S!A"] == [
        f"S!A{row}" for row in range(30, 60)
    ]


def test_rows_edited_here_and_there_are_found_by_what_they_kept(agent):
    """No row is whole any more, and no column is."""
    chance = random.Random(4)
    rows = ledger(chance, rows=300)
    old = placed(rows)
    edited = []
    for label, amounts in rows:
        column = chance.choice("BCDEFGHIJ")
        amounts[column] += 20_000
        edited.append((label, column))
    del rows[100:103]
    new = placed(rows)
    compare(agent, {"S": old}, {"S": new})
    found = ids(*agent.drain("diff", "old.xlsx", "new.xlsx", "--limit", 200))
    expected = [
        f"S!{column}{at}"
        for at, (_, column) in enumerate(edited[:100] + edited[103:], 1)
    ]
    assert found == [*expected[:100], "S!101:103", *expected[100:]]


def sheet_of(rows):
    """``[[A1, B1, …], [A2, …]]`` as cells; ``None`` is a blank."""
    return {
        f"{get_column_letter(column)}{row}": value
        for row, values in enumerate(rows, 1)
        for column, value in enumerate(values, 1)
        if value is not None
    }


def moved_rows(agent, old, new):
    """The blocks of rows found in one sheet, and whether ``diff`` doubts them."""
    for path, rows in (("old.xlsx", old), ("new.xlsx", new)):
        save_book(agent.folder / path, {"S": sheet_of(rows)})
    reply = agent.run(
        "diff", "old.xlsx", "new.xlsx", "--kind", "formula", "--limit", 200
    )
    blocks = [(i["id"], i["change"]) for i in reply["items"] if i["kind"] == "rows"]
    return blocks, any("Rows" in warning for warning in reply["warnings"])


@pytest.fixture
def inside(agent, capsysbinary):
    """``agent`` in this process, where a limit of the module can be changed."""

    class Inside:
        folder = agent.folder

        def run(self, op, old, new, *argv):
            books = (str(agent.folder / name) for name in (old, new))
            assert main([op, *books, *map(str, argv), *agent.data]) == 0
            return json.loads(capsysbinary.readouterr().out)

    return Inside()


def test_formulas_do_not_say_that_a_rank_names_the_rows(agent):
    """Twenty columns of formulas are the same in whatever rows are paired."""
    chance = random.Random(123)
    kinds = [f"Cat{chance.randrange(10)}" for _ in range(100)]
    ranks = chance.sample(range(1, 101), 100), chance.sample(range(1, 102), 101)

    def formulas(row):
        return [f"=C{row}*{column}" for column in range(5, 25)]

    old = [
        [ranks[0][n - 1], f"item_{n}", n * 10, kinds[n - 1], *formulas(n)]
        for n in range(1, 101)
    ]
    new = []
    for row in range(1, 102):
        was = None if row == 20 else row - (row > 20)
        name = "NEW" if was is None else f"item_{was}" + "_v2" * (5 <= row <= 12)
        kind = "CatNew" if was is None else kinds[was - 1]
        new.append([ranks[1][row - 1], name, row * 10 + 99_999, kind, *formulas(row)])
    assert moved_rows(agent, old, new) == ([("S!20:20", "added")], False)


@pytest.mark.parametrize("labels", [["UK"], ["Yes", "No"]])
def test_a_column_of_few_values_does_not_prove_where_a_row_came(agent, labels):
    """Its header alone is the same in both, in a table typed again."""
    chance = random.Random(8)
    told = [chance.choice(labels) for _ in range(150)]
    old = [["Country", "2025"], *([label, n] for n, label in enumerate(told))]
    told.insert(49, labels[0])
    new = [["Country", "2026"], *([label, n + 99_999] for n, label in enumerate(told))]
    _, doubted = moved_rows(agent, old, new)
    assert doubted


def test_a_row_far_down_a_long_sheet_is_found(agent):
    """Nothing above it says that the line numbers are not the names."""

    def row(number, was):
        if was is None:
            return [number, "NEW", *[777] * 7, number * 2.3]
        return [number, f"item_{was}", *(was * c % 997 for c in range(3, 10))]

    old = [[*row(n, n), n * 1.1] for n in range(1, 6_001)]
    new = [
        [*row(n, None if n == 5_500 else n - (n > 5_500))[:9], n * 2.3 + 50_000]
        for n in range(1, 6_002)
    ]
    assert moved_rows(agent, old, new) == ([("S!5500:5500", "added")], False)


def test_a_table_under_one_that_did_not_change_is_followed(agent):
    chance = random.Random(6)
    above = [[chance.random() for _ in range(15)] for _ in range(4_000)]
    names = [f"name {chance.getrandbits(40)}" for _ in range(1_000)]
    old = [*above, *([name, chance.random()] for name in names)]
    names.insert(499, "NEW")
    new = [*above, *([name, chance.random()] for name in names)]
    assert moved_rows(agent, old, new) == ([("S!4500:4500", "added")], False)


def test_two_columns_that_name_the_rows_together_beat_a_line_number(agent):
    names = [(f"Reg{r}", f"Prod{p}") for r in range(10) for p in range(10)]
    old = [[n, *pair, n * 10] for n, pair in enumerate(names, 1)]
    names.insert(40, ("RegX", "ProdX"))
    new = [[n, *pair, n * 10 + 99_999] for n, pair in enumerate(names, 1)]
    assert moved_rows(agent, old, new) == ([("S!41:41", "added")], False)


def test_a_total_under_the_table_does_not_hide_a_row_that_came_late(agent):
    def table_of(rows):
        lines = [
            [n, "NEW" if was is None else f"item_{was}", (was or 5_882) * 17 % 1_000]
            for n, was in enumerate(rows, 1)
        ]
        return [*lines, ["Total", "All", f"=SUM(C1:C{len(lines)})"]]

    rows = list(range(1, 1_001))
    old = table_of(rows)
    rows.insert(920, None)
    assert moved_rows(agent, old, table_of(rows)) == ([("S!921:921", "added")], False)


def test_rows_that_came_and_went_under_line_numbers_are_found(agent):
    """As many of each: the numbers, and where the sheet ends, stay the same."""
    chance = random.Random(12)
    rows = [[f"name {chance.getrandbits(40)}", chance.random()] for _ in range(400)]
    old = [[n, *row] for n, row in enumerate(rows, 1)]
    del rows[229]
    rows.insert(199, ["NEW", 0.5])
    new = [[n, *row] for n, row in enumerate(rows, 1)]
    blocks, doubted = moved_rows(agent, old, new)
    assert blocks == [("S!200:200", "added"), ("S!230:230", "removed")]
    assert not doubted


def test_rows_that_moved_where_nothing_was_read_are_looked_for_there(
    inside, monkeypatch
):
    """The first and the last rows say that line numbers are as good as names."""
    monkeypatch.setattr(file_diff, "_CELLS_READ", 600)
    chance = random.Random(16)
    names = [f"name {chance.getrandbits(40)}" for _ in range(600)]
    old = [[n, name, chance.random()] for n, name in enumerate(names, 1)]
    del names[319]
    names.insert(289, "NEW")
    new = [[n, name, chance.random()] for n, name in enumerate(names, 1)]
    blocks = [("S!290:290", "added"), ("S!320:320", "removed")]
    assert moved_rows(inside, old, new) == (blocks, False)


def test_a_typed_total_that_changed_is_still_the_total(agent):
    chance = random.Random(19)
    rows = [[f"name {chance.getrandbits(40)}", n * 7 % 50] for n in range(1, 41)]
    old, new = [*rows, ["Total", 981]], [*rows, ["NEW", 9], ["Total", 990]]
    assert moved_rows(agent, old, new) == ([("S!41:41", "added")], False)
    # Line numbers do not say whether a row came above the total, or after it.
    for side in (old, new):
        side[:40] = [[f"Line {n}", value] for n, (_, value) in enumerate(rows, 1)]
    _, doubted = moved_rows(agent, old, new)
    assert doubted


def test_the_oldest_month_goes_and_the_next_one_takes_over_its_year(agent):
    chance = random.Random(17)
    months = [(2_024 + n // 12, f"M{n % 12 + 1}", chance.random()) for n in range(31)]

    def window(start):
        return [
            [year if n == 0 or month == "M1" else None, month, value]
            for n, (year, month, value) in enumerate(months[start : start + 30])
        ]

    blocks = [("S!1:1", "removed"), ("S!30:30", "added")]
    assert moved_rows(agent, window(0), window(1)) == (blocks, False)


def test_two_columns_that_do_not_agree_on_the_rows_are_said_to(agent):
    """Cells inserted in one column only: either one can name the rows."""
    chance = random.Random(18)
    ones, others = ([chance.getrandbits(40) for _ in range(60)] for _ in range(2))
    old = [[f"a{a}", f"b{b}"] for a, b in zip(ones, others, strict=True)]
    ones.insert(20, 1)
    others.insert(45, 2)
    new = [[f"a{a}", f"b{b}"] for a, b in zip(ones, others, strict=True)]
    _, doubted = moved_rows(agent, old, new)
    assert doubted


def test_many_columns_that_shift_do_not_hide_the_one_that_names(agent):
    chance = random.Random(13)
    names = [f"name {chance.getrandbits(40)}" for _ in range(120)]

    def numbered(rows):
        return [
            [*(n if c % 2 else f"Line {n}" for c in range(8)), name, chance.random()]
            for n, name in enumerate(rows, 1)
        ]

    old = numbered(names)
    del names[60]
    assert moved_rows(agent, old, numbered(names)) == ([("S!61:61", "removed")], False)


@pytest.mark.parametrize("period", [False, True])
@pytest.mark.parametrize("added", [0, 2])
def test_rows_that_were_sorted_are_said_not_to_be_followed(agent, period, added):
    chance = random.Random(14)
    rows = [[f"name {chance.getrandbits(40)}", chance.random()] for _ in range(80)]
    later = [list(row) for row in rows]
    later += [[f"new {n}", chance.random()] for n in range(added)]
    later.sort(key=lambda row: row[1])
    if period:
        later = [[*row, chance.random()] for row in later]
    _, doubted = moved_rows(agent, rows, later)
    assert doubted


def test_rows_not_looked_at_for_lack_of_time_are_said_to_be_in_doubt(
    inside, monkeypatch
):
    chance = random.Random(20)
    names = [f"name {chance.getrandbits(40)}" for _ in range(60)]
    old = [[name, chance.random()] for name in names]
    names.insert(30, "NEW")
    new = [[name, chance.random()] for name in names]
    monkeypatch.setattr(file_diff, "_A_LOOK", 1e9)
    _, doubted = moved_rows(inside, old, new)
    assert doubted


def test_a_few_rows_put_beside_their_place_in_a_long_sheet_are_said(agent):
    """Each alone between two blocks: too little to be sure of its place."""
    chance = random.Random(21)
    rows = [[f"name {chance.getrandbits(40)}", chance.random()] for _ in range(30_000)]
    new = list(rows)
    for at in (20_000, 20_005, 20_010, 20_015):
        new[at], new[at + 1] = new[at + 1], new[at]
    _, doubted = moved_rows(agent, rows, new)
    assert doubted


def test_line_numbers_are_known_in_rows_read_here_and_there():
    """Edits far from each other are each looked at with a few rows around."""
    chance = random.Random(22)
    names = [f"name {chance.getrandbits(40)}" for _ in range(900)]
    read = [row for row in range(1, 900) if row % 100 < 8]
    old = {row: {1: ("number", row), 2: ("text", names[row - 1])} for row in read}
    names.insert(440, "NEW")
    new = {row: {1: ("number", row), 2: ("text", names[row - 1])} for row in read}
    found = telling_columns(old, new)
    assert found.columns == {2} and not found.disputed and not found.thin


def test_rows_that_stayed_are_not_doubted(agent):
    """A model updated in place, line numbers and ranks typed again included."""
    chance = random.Random(15)
    names = [f"name {chance.getrandbits(40)}" for _ in range(90)]

    def version():
        ranks = chance.sample(range(1, 91), 90)
        return [
            [n, ranks[n - 1], name, chance.random()] for n, name in enumerate(names, 1)
        ]

    assert moved_rows(agent, version(), version()) == ([], False)


def test_the_columns_that_name_the_rows_are_looked_for_in_whole_rows_only(
    monkeypatch,
):
    """A sheet can have 16,384 columns: cells are counted, not rows."""
    read = []

    class Wide:
        def literal_values(self, _, bounds):
            for row in range(bounds[0], bounds[2] + 1):
                for column in range(1, 1_001):
                    read.append(row)
                    yield row, column, column, "number"

    monkeypatch.setattr(file_diff, "_CELLS_READ", 5_000)
    side = file_diff.Side(Wide(), None)
    numbers = array("q", range(1, 10**6))
    everything = [range(len(numbers))]
    rows, whole = file_diff._typed(side, "S", numbers, everything, lambda: None)
    assert list(rows) == [1, 2, 3, 999_997, 999_998, 999_999] and not whole
    assert {len(row) for row in rows.values()} == {1_000}
    assert len(read) <= 6_002


def test_rows_that_nothing_names_are_said_not_to_be_followed(agent):
    chance = random.Random(3)
    old = {f"A{row}": chance.random() for row in range(1, 81)}
    new = {f"A{row}": chance.random() for row in range(1, 84)}
    same = {"B1": 5, "B2": 6}
    reply = compare(
        agent,
        {"Old 'n new": old, "Same": same},
        {"Old 'n new": new, "Same": same},
    )
    (warning,) = reply["warnings"]
    assert "'Old ''n new'" in warning and "Same" not in warning
    # As many rows as before, each with another value: nothing to say.
    new = {f"A{row}": chance.random() for row in range(1, 81)}
    assert compare(agent, {"S": old}, {"S": new})["warnings"] == []


def test_a_reference_already_lost_is_not_a_change(agent):
    """Excel keeps the sheet of a lost reference: ``Data!#REF!``.

    The names of ONS's consumer price inflation tables, v148 to v149, hold it.
    """
    cells = {"A1": ("=Data!$B$30+Data!#REF!", 0), "A2": ("='My data'!#REF!", 0)}
    old = {"Data": table(40), "My data": {"A1": 1}, "Calc": cells}
    new = {"Data": shifted(40, 21, 1), "My data": {"A1": 1}}
    new["Data"]["A21"] = -1
    new["Calc"] = cells | {"A1": ("=Data!$B$31+Data!#REF!", 0)}
    names = {"Lost": "Data!#REF!", "Gone": "'My data'!#REF!"}
    reply = compare(agent, old, new, names=(names, names))
    assert ids(reply) == ["Data!21:21"]
    new["Ours"] = new.pop("My data")
    new["Calc"] = new.pop("Calc") | {"A2": ("=Ours!#REF!", 0)}
    for path, defined in (("old.xlsx", names), ("new.xlsx", None)):
        sheets = old if path == "old.xlsx" else new
        defined = defined or {"Lost": "Data!#REF!", "Gone": "Ours!#REF!"}
        save_book(agent.folder / path, sheets, defined)
    argv = ("diff", "old.xlsx", "new.xlsx", "--renamed", "My data=Ours")
    assert ids(agent.run(*argv)) == ["Data!21:21"]


def test_a_deleted_row_leaves_a_lost_reference_where_excel_does(agent):
    old = {"S": table(9) | {"D1": ("=A5+1", 1), "D2": ("=SUM(A5:A7)", 1)}}
    new = {"S": {}}
    for row in range(1, 9):
        was = row + 1 if row >= 5 else row
        new["S"] |= {f"A{row}": was * 10, f"B{row}": (f"=A{row}*2", was * 20)}
    new["S"] |= {"D1": ("=#REF!+1", "#REF!"), "D2": ("=SUM(A5:A6)", 1)}
    reply = compare(agent, old, new)
    assert changes(reply) == {"S!5:5": ("removed", "rows", None, None)}


# ---- what Excel does, replayed ------------------------------------------------


def excel(formula, sheet, edited, at, rows):
    """A formula of ``sheet`` once ``rows`` came at a row of ``edited`` or went.

    Written from what Excel does, for ``A1``, ``A$1``, ``A1:A9`` and the same
    after ``S1!``. Nothing here is shared with linexcel.
    """

    def moved(match):
        prefix, first, last = match["sheet"], match["r1"], match["r2"]
        if (prefix[:-1] if prefix else sheet) != edited:
            return match[0]
        start, end = int(first), int(last or first)
        if rows > 0:
            start, end = (r + rows if r >= at else r for r in (start, end))
        else:
            past = at - rows  # The first row kept after those deleted.
            start = start if start < at else max(start, past) + rows
            end = end if end < at else at - 1 if end < past else end + rows
            if start > end:
                return "#REF!" if not prefix else f"{prefix}#REF!"
        cells = f"{match['c1']}{start}" + (f":{match['c2']}{end}" if last else "")
        return (prefix or "") + cells

    reference = (
        r"(?P<sheet>S\d+!)?(?P<c1>\$?[A-Z]\$?)(?P<r1>\d+)"
        r"(?::(?P<c2>\$?[A-Z]\$?)(?P<r2>\d+))?"
    )
    return re.sub(reference, moved, formula)


def excel_rows(sheets, edited, at, rows, came=()):
    """Every sheet once rows came or went in one of them."""
    result = {}
    for name, cells in sheets.items():
        result[name] = {}
        for address, value in cells.items():
            column, row = address[0], int(address[1:])
            if name == edited and row >= at:
                if row < at - rows:
                    continue  # Deleted.
                row += rows
            if isinstance(value, tuple):
                value = (excel(value[0], name, edited, at, rows), value[1])
            result[name][f"{column}{row}"] = value
    for offset, value in enumerate(came):
        result[edited][f"A{at + offset}"] = value
    return result


def test_what_excel_does_to_references_is_never_a_change(agent):
    """Blocks of rows in sixty sheets, with the edits made beside them."""
    chance = random.Random(11)
    old = {}
    for number in range(60):
        name, rows = f"S{number}", chance.randrange(25, 60)
        cells = {
            "D1": (f"=SUM(A2:A{rows})", 1),
            "D2": (f"=SUM(S{max(0, number - 1)}!A3:A20)", 1),
            "D3": ("=SUM(A$2:A$9)+A12", 1),
        }
        for row in range(2, rows + 1):
            if row in {2, rows} or chance.random() > 0.2:  # Else a blank row.
                cells[f"A{row}"] = 1_000 * number + row
                cells[f"B{row}"] = (f"=A{row}*2", 1)
                cells[f"C{row}"] = (f"=SUM(A$2:A{row})", 1)
        old[name] = cells
    new, expected = old, {}
    for name in old:
        filled = sorted(int(a[1:]) for a in new[name] if a[0] == "A")
        size = chance.randrange(1, 5)
        if chance.random() < 0.5:
            at = chance.randrange(4, filled[-1] + 1)
            came = [-chance.randrange(1, 10**6) for _ in range(size)]
            new = excel_rows(new, name, at, size, came)
            expected[f"{name}!{at}:{at + size - 1}"] = "added"
        else:
            at = chance.choice([row for row in filled if 4 <= row < filled[-1] - 8])
            # The last of them holds something too: a blank row tells nothing.
            last = max(row for row in filled if at <= row < at + size)
            new = excel_rows(new, name, at, at - last - 1)
            expected[f"{name}!{at}:{last}"] = "removed"
        edited = next(a for a in ("A2", "A3") if a in new[name])
        new[name][edited] = -5
        expected[f"{name}!{edited}"] = "changed"
    save_book(agent.folder / "old.xlsx", old)
    save_book(agent.folder / "new.xlsx", new)
    pages = agent.drain("diff", "old.xlsx", "new.xlsx", "--limit", 200)
    assert {i["id"]: i["change"] for p in pages for i in p["items"]} == expected


def test_rows_of_few_values_that_were_edited_did_not_move(agent):
    """A column of ratings: any five rows are found again somewhere else."""
    chance = random.Random(3)
    old = {f"A{row}": chance.randrange(1, 6) for row in range(1, 2_001)}
    new = dict(old)
    edited = ["A100", "A101", "A102", "A103", "A104", "A1900"]
    for address in edited:
        new[address] = old[address] % 5 + 1
    reply = compare(agent, {"S": old}, {"S": new})
    assert ids(reply) == [f"S!{address}" for address in edited]
    assert {item["change"] for item in reply["items"]} == {"changed"}


def test_a_row_deleted_among_rows_of_few_values_is_the_only_one(agent):
    """An edit far below keeps the rows from matching back from the end."""
    chance = random.Random(5)
    old = {f"A{row}": chance.randrange(1, 6) for row in range(1, 2_001)}
    old |= {"A700": 1, "A701": 2, "A702": 4}  # One row only can have gone.
    old["C1"] = ("=A1000+SUM(A600:A800)", 1)
    new = {"C1": ("=A999+SUM(A600:A799)", 1)}
    for row in range(1, 2_000):
        new[f"A{row}"] = old[f"A{row + (row >= 700)}"]
    new["A1500"] = old["A1501"] % 5 + 1
    reply = compare(agent, {"S": old}, {"S": new})
    assert ids(reply) == ["S!700:700", "S!A1500"]
    back = agent.run("diff", "new.xlsx", "old.xlsx", "--limit", 200)
    assert ids(back) == ["S!700:700", "S!A1501"]


@pytest.mark.parametrize("values", [2, 5, 10, 1_000])
def test_rows_of_few_values_move_only_where_they_did(values):
    """Blocks that came or went with edits far away, and rows typed again."""
    chance = random.Random(values)

    def marks(size):
        return [chance.randrange(1, values + 1) for _ in range(size)]

    def found(old, new):
        rows = [array("q", range(1, len(side) + 1)) for side in (old, new)]
        result = align(rows[0], array("q", old), rows[1], array("q", new))
        assert result.tail is None
        return result.cuts

    for size in (1, 5, 60, 600):
        for _ in range(8):
            old = marks(3_000)
            at = chance.randrange(200, 1_500)
            without = old[:at] + old[at + size :]
            edited = at + chance.randrange(300, 700)
            without[edited] = without[edited] % values + 1
            for before, after, sign in ((old, without, -1), (without, old, 1)):
                (cut,) = found(before, after)
                assert cut.rows == sign * size
                # Where rows read alike, another place can describe it as well.
                start = cut.old - 1
                longer, first = (old, start) if sign < 0 else (old, cut.new - 1)
                shorter = longer[:first] + longer[first + size :]
                differ = [
                    n
                    for n, pair in enumerate(zip(shorter, without))
                    if pair[0] != pair[1]
                ]
                assert len(differ) <= 4 and differ[-1] == edited
    for _ in range(30):
        old = marks(2_000)
        at = chance.randrange(100, 1_700)
        assert found(old, old[:at] + marks(200) + old[at + 200 :]) == []


@pytest.mark.parametrize("period", [2, 7, 12, 50])
@pytest.mark.parametrize("size", [400, 2_500, 9_000])
def test_rows_that_come_round_again_move_only_where_they_did(period, size):
    """Months or weekdays: a year further on, every row reads the same."""
    chance = random.Random(period + size)

    def found(old, new):
        rows = [array("q", range(1, len(side) + 1)) for side in (old, new)]
        return align(rows[0], array("q", old), rows[1], array("q", new)).cuts

    old = [row % period + 1 for row in range(size)]
    for _ in range(40):
        at = chance.randrange(50, size - 250)
        typed = chance.randrange(1, 60)
        edited = list(old)
        for row in range(at, at + typed):
            edited[row] = chance.randrange(1, period + 1)
        edited[at + 150] = period + 1
        assert found(old, edited) == []
        rows = chance.randrange(1, period)  # A whole turn would show nowhere.
        without = old[:at] + old[at + rows :]
        without[at + 100] = period + 1
        (cut,) = found(old, without)
        assert cut.rows == -rows and 0 <= cut.old - 1 - at < 10


def test_a_row_added_under_rows_that_read_like_it_is_the_last(agent):
    """It moves no reference: Excel leaves the total as it was."""
    cells = {f"A{row}": row % 3 for row in range(1, 101)}
    cells["C1"] = ("=SUM(A1:A100)", 1)
    new = cells | {"A50": 7, "A101": cells["A100"]}
    new = {a: v for a, v in new.items()}
    reply = compare(agent, {"S": cells}, {"S": new})
    assert ids(reply) == ["S!A50", "S!101:101"]
    back = agent.run("diff", "new.xlsx", "old.xlsx")
    assert ids(back) == ["S!A50", "S!101:101"]


def test_spaces_and_line_breaks_are_kept_when_a_reference_moves(agent):
    def sheet(row, spaces="  "):
        return table(8) | {
            "D1": (f'=IF(A{row}>1,{spaces}A{row + 1},\n      "a  b")', 1),
            "D2": (f"=SUM( A{row} ,\n\n  A{row} )", 1),
        }

    moved = sheet(9)
    rows = {"A4": -1}
    for row in range(1, 9):
        now = row + (row >= 4)
        rows |= {f"A{now}": row * 10, f"B{now}": (f"=A{now}*2", row * 20)}
    new = {"D1": moved["D1"], "D2": moved["D2"], **rows}
    reply = compare(agent, {"S": sheet(8)}, {"S": new})
    assert ids(reply) == ["S!4:4"]
    # An edit of the spaces alone is an edit, whether a reference moved or not.
    new["D1"] = sheet(9, " ")["D1"]
    reply = compare(agent, {"S": sheet(8)}, {"S": new})
    assert ids(reply) == ["S!D1", "S!4:4"]


def test_a_renamed_sheet_is_followed_in_references_to_several_sheets(agent):
    old = {"Jan": {"B2": 1}, "Feb": {"B2": 2}, "Mar": {"B2": 3}}
    total = {"A1": ("=SUM(Jan:Mar!B2)", 6), "A2": ("=SUM(Jan:Feb!B2)", 3)}
    other = {"A1": ("=SUM('1 Jan:Mar'!B2)", 6), "A2": ("=SUM('1 Jan:Mar'!B2)", 6)}
    new = {"1 Jan" if name == "Jan" else name: c for name, c in old.items()}
    compare(agent, old | {"Sum": total}, new | {"Sum": other})
    reply = agent.run("diff", "old.xlsx", "new.xlsx", "--renamed", "Jan=1 Jan")
    assert ids(reply) == ["Sum!A2"]


def test_a_sheet_that_differs_almost_everywhere_is_said(agent):
    old, new = {}, {}
    for row in range(1, 31):
        for position, column in enumerate("ABCD"):
            old[f"{column}{row}"] = row * 10 + position
            # As if a column had come before B.
            new["ACDE"[position] + str(row)] = row * 10 + position
        new[f"B{row}"] = -row
    reply = compare(agent, {"S": old}, {"S": new}, "--limit", 10)
    assert any("column" in warning for warning in reply["warnings"])
    back = agent.run("diff", "new.xlsx", "old.xlsx", "--limit", 10)
    (warning,) = back["warnings"]
    assert "column" in warning and "in S," in warning.replace("In", "in")
    reply = compare(agent, {"S": old}, {"S": old | {"B4": 0, "C4": 0}})
    assert reply["warnings"] == []


def test_formulas_edited_where_they_are_do_not_move_a_column(agent):
    """``$H$9`` became ``$L$9`` in Ofgem's Annex 4, v1.23 to v1.25.

    Most of these formulas give a dash, as the cell on their left does.
    """
    old = {f"{c}{row}": (f"=$H$9*{row}", "'-") for row in range(1, 9) for c in "ABCDEF"}
    new = {cell: (f"=$L$9*{cell[1:]}", "'-") for cell in old}
    other = {"A1": 1}
    reply = compare(agent, {"S": old, "T": other}, {"S": new, "T": other})
    assert len(reply["items"]) == 48 and reply["warnings"] == []


@pytest.mark.parametrize("limit", [5, 200])
def test_a_block_of_edits_is_not_taken_for_a_column(agent, limit):
    old = {f"{c}{row}": row * 7 + ord(c) for row in range(1, 301) for c in "AB"}
    new = old | {f"{c}{row}": -row - ord(c) for row in range(1, 16) for c in "AB"}
    reply = compare(agent, {"S": old}, {"S": new}, "--limit", limit)
    assert len(reply["items"]) == min(limit, 30)
    assert reply["warnings"] == []


def test_rows_added_after_the_last_one_are_one_change(agent):
    old = {"S": table(5) | {"D1": ("=SUM(A1:A100)", 1)}}
    new = {"S": table(300) | {"D1": ("=SUM(A1:A100)", 1)}}
    reply = compare(agent, old, new)
    assert changes(reply) == {"S!6:300": ("added", "rows", None, None)}
    assert reply["items"][0]["cells"] == 590


def test_a_row_changed_in_place_is_not_taken_for_another(agent):
    old, new = table(12), table(12)
    new |= {"A5": 1, "A6": 2, "B6": ("=A6*9", 1)}
    del new["A9"]
    reply = compare(agent, {"S": old}, {"S": new})
    assert changes(reply) == {
        "S!A5": ("changed", "input", 50, 1),
        "S!A6": ("changed", "input", 60, 2),
        "S!B6": ("changed", "formula", "=A6*2", "=A6*9"),
        "S!A9": ("removed", "input", 90, None),
    }


def test_a_renamed_sheet_is_two_changes_until_its_names_are_paired(agent):
    old = {"Plan 2025": table(9), "Sum": {"A1": ("=SUM('Plan 2025'!A1:A9)", 1)}}
    new = {"Plan=2026": table(9), "Sum": {"A1": ("=SUM('Plan=2026'!A1:A9)", 1)}}
    new["Plan=2026"]["A3"] = 5
    reply = compare(agent, old, new)
    assert changes(reply) == {
        "Plan 2025": ("removed", "sheet", None, None),
        "Plan=2026": ("added", "sheet", None, None),
        "Sum!A1": (
            "changed",
            "formula",
            "=SUM('Plan 2025'!A1:A9)",
            "=SUM('Plan=2026'!A1:A9)",
        ),
    }
    assert reply["items"][0]["formulas"] == 9
    assert "renamed" in reply["warnings"][0]
    argv = ("diff", "old.xlsx", "new.xlsx")
    reply = agent.run(*argv, "--renamed", "plan 2025=Plan=2026")
    assert changes(reply) == {"'Plan=2026'!A3": ("changed", "input", 30, 5)}
    assert reply["items"][0]["was"] == "'Plan 2025'!A3"
    error = agent.error(*argv, "--renamed", "Plan=Sum", code=2)
    assert error["code"] == "usage" and agent.retry(error)["items"]


def test_a_sheet_renamed_in_another_case_is_the_same_sheet(agent):
    old = {"data": table(9), "Sum": {"A1": ("=SUM(data!A1:A9)", 1)}}
    new = {"Data": table(9), "Sum": {"A1": ("=SUM(Data!A1:A9)", 1)}}
    assert compare(agent, old, new)["items"] == []


@pytest.mark.parametrize(
    "old, new, cuts, tail",
    [
        ("abcdef", "abXcdef", [(3, 3, 1)], None),
        ("abXcdef", "abcdef", [(3, 3, -1)], None),
        ("abcdef", "abcdefXY", [], (7, 7, 2)),
        ("abcdefXY", "abcdef", [], (7, 7, -2)),
        ("", "ab", [], (1, 1, 2)),
        ("abcdefgh", "Xabcdefgh", [(1, 1, 1)], None),
        ("abcdefgh", "abXXcdYefgh", [(3, 3, 2), (5, 7, 1)], None),
        ("abcdefghij", "abXcdefhij", [(3, 3, 1), (7, 8, -1)], None),
        # A row without anything in it counts as a row.
        ("abcdef", "ab cdef", [(3, 3, 1)], None),
        ("ab cdef", "abcdef", [(3, 3, -1)], None),
        # Changed in place, and blanked in place.
        ("abcdef", "abXdef", [], None),
        ("abcdef", "ab def", [], None),
        ("abcdef", "XYZWVU", [], None),
        # Rows that are all alike tell nothing: the last ones came.
        ("aaaa", "aaaaaa", [], (5, 5, 2)),
        # A row that came above or below a blank one, and one that went.
        ("abcde f", "abcdeX f", [(6, 6, 1)], None),
        ("abcde f", "abcde Xf", [(7, 7, 1)], None),
        ("abcdeX f", "abcde f", [(6, 6, -1)], None),
        ("abcde Xf", "abcde f", [(7, 7, -1)], None),
        # A block that came, and as many rows that went a little after.
        (
            "".join(map(chr, range(1_000, 1_300))),
            "".join(map(chr, range(1_000, 1_100)))
            + "ZZZZZ"
            + "".join(map(chr, range(1_100, 1_130)))
            + "".join(map(chr, range(1_135, 1_300))),
            [(101, 101, 5), (131, 136, -5)],
            None,
        ),
        # Found however many rows did not match before it.
        (
            "ABCDEFGH" * 300 + "".join(map(chr, range(1_000, 3_500))),
            "IJKLMNOP" * 300
            + "".join(map(chr, range(1_000, 2_400)))
            + "Z" * 700
            + "".join(map(chr, range(2_400, 3_499)))
            + "!",
            [(3_801, 3_801, 700)],
            None,
        ),
    ],
)
def test_rows_are_matched_by_what_they_hold(old, new, cuts, tail):
    def rows(text):
        kept = [(n, ord(c)) for n, c in enumerate(text, 1) if c != " "]
        return array("q", [n for n, _ in kept]), array("q", [c for _, c in kept])

    found = align(*rows(old), *rows(new))
    assert found.cuts == [Cut(*cut) for cut in cuts]
    assert found.tail == (Cut(*tail) if tail else None)


# ---- the frame -----------------------------------------------------------------


def save_many(folder, rows=120):
    """Every input and every formula of the first columns differs."""
    old, new = {}, {}
    for row in range(1, rows + 1):
        old |= {f"A{row}": row, f"B{row}": (f"=A{row}*2", row), f"C{row}": f"é{row}"}
        new |= {f"A{row}": -row, f"B{row}": (f"=A{row}*3", row), f"C{row}": f"é{row}"}
    save_book(folder / "old.xlsx", {"Été 😀": old})
    save_book(folder / "new.xlsx", {"Été 😀": new})


def test_pages_drain_without_gap_or_duplicate_within_their_bytes(agent):
    save_many(agent.folder)
    argv = ("diff", "old.xlsx", "new.xlsx")
    done = agent.raw(*argv, *agent.data)
    assert len(done.stdout) <= DEFAULT_BYTES
    assert len(json.loads(done.stdout)["items"]) == DEFAULT_ITEMS
    pages = agent.drain(*argv, "--bytes", 4_000, "--limit", 200)
    expected = [f"'Été 😀'!{c}{row}" for row in range(1, 121) for c in "AB"]
    assert ids(*pages) == expected
    for page in pages:
        size = len(json.dumps(page, ensure_ascii=False, separators=(",", ":")).encode())
        assert size < 4_000


def test_a_search_out_of_time_says_so_and_goes_on_from_its_cursor(agent):
    old, new = table(3_000), table(3_000)
    new |= {"A2": 1, "A2900": 1}
    for path, cells in (("old.xlsx", old), ("new.xlsx", new)):
        save_book(agent.folder / path, {"S": cells})
        agent.run("index", path)
    argv = ("diff", "old.xlsx", "new.xlsx", "--seconds", 0.001)
    pages = agent.drain(*argv)
    assert ids(*pages) == ["S!A2", "S!A2900"]
    assert len(pages) > 2 and pages[-1]["coverage"]["complete"]
    assert pages[0]["coverage"]["complete"] is False
    assert "time allowed" in pages[0]["coverage"]["reasons"][0]


def test_a_page_that_stops_after_deleted_rows_gives_them_once(agent):
    for path, rows in (("old.xlsx", 2_000), ("new.xlsx", 1_998)):
        cells = {
            f"A{row}": row if path == "old.xlsx" or row < 300 else row + 2
            for row in range(1, rows + 1)
        }
        save_book(agent.folder / path, {"S": cells})
        agent.run("index", path)
    pages = agent.drain("diff", "old.xlsx", "new.xlsx", "--seconds", 0.001)
    assert len(pages) > 2 and ids(*pages) == ["S!300:301"]


@pytest.mark.filterwarnings("error::pytest.PytestUnraisableExceptionWarning")
def test_rows_not_matched_in_time_are_an_error_with_a_retry(agent, monkeypatch):
    save_many(agent.folder)
    request = Request(
        "diff",
        str(agent.folder / "old.xlsx"),
        new_workbook=str(agent.folder / "new.xlsx"),
        data_dir=str(agent.folder / "data"),
    )
    assert answer(request).items
    monkeypatch.setattr(file_diff, "GRACE", -60)
    with pytest.raises(QueryError) as caught:
        answer(replace(request, seconds=0.001))
    error = caught.value
    assert (error.limit, error.phase) == ("--seconds", "matching the rows")
    assert answer(error.retry).items
    del caught, error
    gc.collect()  # Nothing is left reading an index that is closed.


@pytest.mark.parametrize("first", [True, False])
def test_the_snapshot_compared_outlives_the_build_of_the_new_version(
    agent, monkeypatch, first
):
    """Nothing names it once its workbook changed: the next build deletes it.

    Windows keeps a file that is open. What is asked to go is watched, so that
    the test means the same there.
    """
    book = agent.folder / "book.xlsx"
    save_book(book, {"S": table(9)})
    snapshot = agent.run("index", "book.xlsx")["snapshot"]
    (kept,) = (agent.folder / "data" / "cli" / "indexes").iterdir()
    save_book(book, {"S": table(9) | {"A3": 5}})
    gone = []
    delete = file_index.delete_released

    def watched(paths, *seconds):
        gone.extend(paths := list(paths))
        delete(paths, *seconds)

    monkeypatch.setattr(file_index, "delete_released", watched)
    sides = ["@" + snapshot, str(book)]
    request = Request(
        "diff",
        sides[not first],
        new_workbook=sides[first],
        data_dir=str(agent.folder / "data"),
        limit=1,
    )
    (item,) = answer(request).items
    assert item["id"] == "S!A3"
    assert kept.name not in {path.name for path in gone}
    assert answer(request).items == (item,)  # And for the next page.


def test_a_cursor_is_refused_once_either_workbook_changes(agent):
    save_many(agent.folder)
    argv = ("diff", "old.xlsx", "new.xlsx", "--limit", 2)
    cursor = agent.run(*argv)["page"]["cursor"]
    for other in (("--kind", "input"), ("--fields", "old")):
        error = agent.error(*argv, *other, "--cursor", cursor, code=2)
        assert error["code"] == "invalid_cursor" and agent.retry(error)["items"]
    for path in ("old.xlsx", "new.xlsx"):
        cursor = agent.run(*argv)["page"]["cursor"]
        cells = table(9) | {"C1": path}
        save_book(agent.folder / path, {"Été 😀": cells})
        error = agent.error(*argv, "--cursor", cursor, code=2)
        assert error["code"] == "stale_cursor"
        assert agent.retry(error)["items"]


def test_a_change_over_the_byte_limit_gives_the_command_that_reads_it(agent):
    save_many(agent.folder)
    error = agent.error("diff", "old.xlsx", "new.xlsx", "--bytes", 400, code=3)
    assert error["limit"] == "--bytes"
    assert agent.retry(error)["items"]


def test_a_side_read_in_part_is_said_and_nothing_is_called_removed(agent):
    for path in ("old.xlsx", "new.xlsx"):
        save_wide(agent.folder / path)
    book = agent.folder / "new.xlsx"
    book.write_bytes(book.read_bytes() + b"\0")  # Other bytes, the same cells.
    assert agent.run("index", "old.xlsx")["items"][0]["formulas"] == 16
    size = sum(p.stat().st_size for p in (agent.folder / "data").rglob("*"))
    quota = size // 2**20 + 12
    agent.run("index", "new.xlsx", "--storage-mb", quota, code=3)
    for old, new in (("old.xlsx", "new.xlsx"), ("new.xlsx", "old.xlsx")):
        reply = agent.run("diff", old, new, "--storage-mb", quota)
        assert reply["items"] == [] and not reply["page"]["more"]
        assert reply["coverage"]["complete"] is False
        assert all(r.startswith("new.xlsx: ") for r in reply["coverage"]["reasons"])
        assert reply["warnings"][0].startswith("new.xlsx: The import stopped")


def test_a_damaged_index_is_the_one_that_is_built_again(agent):
    save_many(agent.folder)
    argv = ("diff", "old.xlsx", "new.xlsx")
    agent.run("index", "old.xlsx")
    (old,) = (agent.folder / "data").rglob("index-*.sqlite")
    whole = agent.run(*argv)
    (new,) = set((agent.folder / "data").rglob("index-*.sqlite")) - {old}
    for index, path in ((new, "new.xlsx"), (old, "old.xlsx")):
        damage(index)
        error = agent.error(*argv, code=1)
        assert error["retry"][1:3] == ["index", path]
        agent.retry(error)
        assert agent.run(*argv)["items"] == whole["items"]


@pytest.mark.parametrize(
    "argv, code",
    [
        (("old.xlsx",), "usage"),
        (("old.xlsx", "absent.xlsx"), "unreadable"),
        (("absent.xlsx", "old.xlsx"), "unreadable"),
        (("old.xlsx", "@sha256:" + "0" * 64), "unknown_snapshot"),
        (("old.xlsx", "old.xlsx", "--kind", "colour"), "usage"),
    ],
)
def test_a_request_that_cannot_work_exits_2_with_one_json_error(agent, argv, code):
    save_book(agent.folder / "old.xlsx", {"S": {"A1": 1}})
    error = agent.error("diff", *argv, code=2)
    assert error["code"] == code and error["message"]


def test_the_second_workbook_has_the_time_the_first_one_left(agent):
    save_many(agent.folder)
    agent.run("index", "old.xlsx")
    argv = ("diff", "old.xlsx", "new.xlsx", "--seconds", 0.01)
    error = agent.error(*argv, code=3)
    assert (error["limit"], error["value"]) == ("--seconds", 0.01)
    assert agent.retry(error)["items"]


def test_what_the_first_workbook_took_is_not_given_again(agent, monkeypatch):
    save_many(agent.folder)
    request = Request(
        "diff",
        str(agent.folder / "old.xlsx"),
        new_workbook=str(agent.folder / "new.xlsx"),
        data_dir=str(agent.folder / "data"),
        seconds=30,
    )
    agent.run("index", "old.xlsx")
    files = FileIndexes(request)
    monkeypatch.setattr(file_index, "supervise", killed)
    with files.open() as old, pytest.raises(QueryError) as caught:
        files.deadline = time.monotonic() + 0.5  # As if it had taken the rest.
        with files.beside(old, request.new_workbook):
            pass
    error = caught.value
    assert (error.limit, error.value) == ("--seconds", 30)
    assert "second workbook had 1 s left" in error.message
    assert error.retry == replace(request, seconds=3600)


def killed(*_, seconds, **__):
    assert seconds == 1
    failure = {"kind": "timeout", "message": "stopped"}
    return SimpleNamespace(failure=lambda _: failure)


def test_any_edit_of_the_rows_is_described_in_full():
    """The blocks found never overlap, and account for every row that moved."""
    chance = random.Random(7)
    for _ in range(4_000):
        # Few letters make rows alike, many make them distinct; 0 is blank.
        letters = chance.choice([2, 4, 30])
        old = [chance.randrange(letters) for _ in range(chance.randrange(30))]
        new = list(old)
        for _ in range(chance.randrange(4)):
            at, size = chance.randrange(len(new) + 1), chance.randrange(1, 5)
            kind = chance.choice("idc")
            if kind == "i":
                new[at:at] = [chance.randrange(letters) for _ in range(size)]
            elif kind == "d":
                del new[at : at + size]
            elif at < len(new):
                new[at] = chance.randrange(letters)

        def rows(sheet):
            kept = [(row, mark) for row, mark in enumerate(sheet, 1) if mark]
            return array("q", [r for r, _ in kept]), array("q", [m for _, m in kept])

        found = align(*rows(old), *rows(new))
        was, now = 1, 1
        for cut in [*found.cuts, *([found.tail] if found.tail else [])]:
            # As many rows on both sides since the last block, then this one.
            assert cut.old >= was and cut.old - was == cut.new - now, (old, new, cut)
            assert cut.rows
            was, now = cut.old + max(0, -cut.rows), cut.new + max(0, cut.rows)
        if found.tail:
            # Nothing is left past the last block on either side.
            assert not any(old[was - 1 :]) and not any(new[now - 1 :])
        for row in range(1, len(old) + 1):
            moved = Alignment(found.cuts).moved(row)
            assert moved is None or 1 <= moved
