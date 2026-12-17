"""Copied formulas are indexed as if each had been analyzed on its own.

A large workbook is one formula copied many times. The import analyzes the first
copies and writes the others from them (``linexcel.formula_copies``), and plain
cells reach the index without a full description (``SourceCells.take``). These
tests hold the index to what the full way writes, and count how often it is taken.
"""

import sqlite3
import subprocess
import sys
import zipfile
import zlib
from itertools import zip_longest
from xml.sax.saxutils import escape, quoteattr

import pytest

import linexcel.lazy_store as lazy_store
from linexcel.cell_reader import FormulaStage, SourceCells
from linexcel.lazy_store import ImportBudget, WorkbookIndex, build_index
from linexcel.refs import a1, quote_sheet

MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = "http://schemas.openxmlformats.org/package/2006"


def cell(row, col, formula=None, value=None, *, kind="", style="", attrs=""):
    body = "" if formula is None else f"<f{attrs}>{escape(formula)}</f>"
    body += "" if value is None else f"<v>{escape(str(value))}</v>"
    kind = f' t="{kind}"' if kind else ""
    style = f' s="{style}"' if style else ""
    return f'<c r="{a1(row, col)}"{style}{kind}>{body}</c>'


def write_book(path, sheets, *, names=(), table=None, before="", styles=None):
    """Sheets are ``{name: {row: [cell XML]}}``, or pairs when a name is repeated;
    ``table`` is on the first one."""
    sheets = list(sheets.items() if isinstance(sheets, dict) else sheets)
    parts = {
        "xl/styles.xml": f'<styleSheet xmlns="{MAIN}">'
        + (
            styles
            or '<cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="14"/></cellXfs>'
        )
        + "</styleSheet>",
        "xl/sharedStrings.xml": f'<sst xmlns="{MAIN}"><si><t>word é</t></si></sst>',
        "xl/workbook.xml": f'<workbook xmlns="{MAIN}" xmlns:r="{REL}"><sheets>'
        + "".join(
            f'<sheet name={quoteattr(name)} sheetId="{i}" r:id="rId{i}"/>'
            for i, (name, _) in enumerate(sheets, 1)
        )
        + "</sheets><definedNames>"
        + "".join(
            f'<definedName name="{name}">{escape(target)}</definedName>'
            for name, target in names
        )
        + "</definedNames></workbook>",
        "xl/_rels/workbook.xml.rels": f'<Relationships xmlns="{PKG}/relationships">'
        + "".join(
            f'<Relationship Id="rId{i}" Type="{REL}/worksheet" '
            f'Target="worksheets/sheet{i}.xml"/>'
            for i in range(1, len(sheets) + 1)
        )
        + f'<Relationship Id="s" Type="{REL}/styles" Target="styles.xml"/>'
        f'<Relationship Id="t" Type="{REL}/sharedStrings" '
        'Target="sharedStrings.xml"/></Relationships>',
    }
    for i, (_, rows) in enumerate(sheets, 1):
        data = "".join(
            f'<row r="{row}"{" hidden=" + quoteattr("1") if row == 4 else ""}>'
            f"{''.join(cells)}</row>"
            for row, cells in rows.items()
        )
        tail = ""
        if table and i == 1:
            tail = f'<tableParts><tablePart xmlns:r="{REL}" r:id="rId1"/></tableParts>'
            parts["xl/worksheets/_rels/sheet1.xml.rels"] = (
                f'<Relationships xmlns="{PKG}/relationships"><Relationship Id="rId1" '
                f'Type="{REL}/table" Target="../tables/table1.xml"/></Relationships>'
            )
            parts["xl/tables/table1.xml"] = table
        parts[f"xl/worksheets/sheet{i}.xml"] = (
            f'<worksheet xmlns="{MAIN}">{before}<sheetData>{data}</sheetData>{tail}'
            "</worksheet>"
        )
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as package:
        for name, xml in parts.items():
            package.writestr(name, '<?xml version="1.0" encoding="UTF-8"?>' + xml)
    return path


def rows_of(index):
    """Every row of an index, its records inflated; not its timings."""
    with sqlite3.connect(index) as db:
        for (table,) in db.execute(
            "SELECT name FROM sqlite_master WHERE type='table' ORDER BY name"
        ).fetchall():
            order = {"nodes": "seq", "patterns": "rowid"}.get(table, "1,2")
            for row in db.execute(f'SELECT * FROM "{table}" ORDER BY {order}'):
                if table == "nodes":
                    row = (*row[:6], zlib.decompress(row[6]).decode(), *row[7:])
                elif table == "metadata" and row[0] == "meta":
                    continue
                yield table, row
    db.close()


#: What a formula copied to ``(row, col)`` says, as Excel would have filled it.
LETTER = "ABCDEFGHIJKLMNOPQRSTUVWXYZ"
FILLS = {
    "offsets": lambda r, c: f"{a1(r, c - 6)}*{a1(r + 3, c - 5)}",
    "fixed cell": lambda r, c: f"$A$5+{a1(r, 1)}*'L''été 50%s'!B$2",
    "range that grows": lambda r, c: f"SUM(A$5:A{r})",
    "range that shrinks": lambda r, c: f"SUM(A{r}:$A$9)",
    "whole columns": lambda r, c: f"SUM($A:$B)+SUM({LETTER[c - 6]}:{LETTER[c - 5]})",
    "name, text, percent": lambda r, c: f'IF(A{r}>Rate,"A1 %s ""B2""",A{r}%)',
    "local names": lambda r, c: f"LET(x,A{r},Rate,2,x*Rate)+A{r}",
    "not a reference": lambda r, c: f"LOG10(A{r})+1E5",
    "twice the same": lambda r, c: f"A{r}+A{r}+$A{r}",
    "blank sources": lambda r, c: f"T{r}+U$3",
    "volatile": lambda r, c: f"NOW()+A{r}",
    "gone": lambda r, c: f"Gone!A{r}+A{r}",
    "a computed end": lambda r, c: f"A{r}:INDEX(A{r + 2},1)",
    "one above": lambda r, c: f"{a1(r - 1, c)}+1" if r > 2 else "A1",
    # Column S of the first sheet: a source that is itself not resolved.
    "reads a copy": lambda r, c: f"OFFSET(S{r},1,0)+A{r}",
    "constant": lambda r, c: "ROW()*3",
    "table": lambda r, c: f"SUM(Lines[Qty])*A{r}",
}
#: What some cells of a fill hold among its numbers. 60.5 is no date, whatever
#: its format, and an empty ``<v>`` is no value.
VALUES = [("", 60.5), ("str", "a"), ("", None), ("", ""), ("b", 1), ("e", "#N/A")]


def fills_book(path):
    """Each fill down twelve rows, on sheets that mix values, styles and arrays."""
    sheets = {}
    for number, (sheet, across) in enumerate([("Data", 1), ("L'été 50%s", 3)]):
        rows = {row: [] for row in range(1, 25)}
        for row in rows:
            rows[row] += [
                cell(row, 1, value=row),
                cell(row, 2, value=40000 + row, style="1"),
                cell(row, 3, value=0, kind="s"),
            ]
        # Fills stand side by side: a row reads them all, as in a real model.
        for at, make in enumerate(FILLS.values()):
            for row in range(2, 24):
                for col in range(7 + at * across, 7 + (at + 1) * across):
                    kind, value = "", 12
                    if row > 9 and row % 2:
                        kind, value = VALUES[at % len(VALUES)]
                    style = "1" if at in {0, 6} else ""
                    text = make(row, 8 if number else 7)
                    rows[row].append(
                        cell(row, col, text, value, kind=kind, style=style)
                    )
        sheets[sheet] = rows
    shared = {row: [cell(row, 1, value=row)] for row in range(1, 25)}
    for index, master in enumerate(["A2*$A$3", "SUM(A$1:A2)", "Rate+A2", "A1+A:A"]):
        for row in range(2, 24):
            for col in (3 + 2 * index, 4 + 2 * index):
                first = row == 2 and col == 3 + 2 * index
                attrs = f' t="shared" si="{index}"'
                if first:
                    attrs += f' ref="{a1(2, col)}:{a1(23, col + 1)}"'
                shared[row].append(
                    cell(row, col, master if first else "", row, attrs=attrs)
                )
    attrs = ' t="array" ref="N10:O11"'
    shared[10].append(cell(10, 14, "A1:B2*2", 1, attrs=attrs))
    shared[11].append(cell(11, 14, value=2))
    for row in range(2, 24):
        shared[row].append(cell(row, 15, f"A{row}*5", row))
    sheets["Shared"] = shared
    table = (
        f'<table xmlns="{MAIN}" id="1" name="Lines" displayName="Lines" ref="A1:B20">'
        '<tableColumns count="2"><tableColumn id="1" name="Qty"/>'
        '<tableColumn id="2" name="Day"/></tableColumns></table>'
    )
    columns = '<cols><col min="8" max="9" hidden="1"/></cols>'
    return write_book(
        path, sheets, names=[("Rate", "Data!$A$2")], table=table, before=columns
    )


def test_copies_are_indexed_as_the_full_analysis_indexes_them(tmp_path, monkeypatch):
    path = fills_book(tmp_path / "fills.xlsx")
    copied = []
    write_copy = FormulaStage.write_copy

    def counted(self, staged, bind):
        done = write_copy(self, staged, bind)
        copied.append(done)
        return done

    with monkeypatch.context() as counting:
        counting.setattr(FormulaStage, "write_copy", counted)
        build_index(path, tmp_path / "copies.sqlite")
    with monkeypatch.context() as described:
        # No short way at all: each cell is described, stored, then analyzed.
        described.setattr(SourceCells, "take", lambda *_: None)
        build_index(path, tmp_path / "full.sqlite")
    # Both ways were taken, each hundreds of times.
    assert copied.count(True) > 500 and copied.count(False) > 500
    for short, full in zip_longest(
        rows_of(tmp_path / "copies.sqlite"), rows_of(tmp_path / "full.sqlite")
    ):
        assert short == full


def one_column(path, formula, rows=range(1, 13), **options):
    return write_book(
        path,
        {
            "S": {
                row: [cell(row, 1, value=row), cell(row, 2, formula(row), row)]
                for row in rows
            }
        },
        **options,
    )


def sources(path, tmp_path):
    build_index(path, tmp_path / "index.sqlite")
    with WorkbookIndex(tmp_path / "index.sqlite") as store:
        return {
            node["row"]: node["dependencies"]
            for node in store.values()
            if node["kind"] == "cell"
        }


def test_a_range_copied_past_its_fixed_end_is_read_the_right_way(tmp_path):
    """``A$6:A1`` copied down is read backwards, then one cell, then forwards."""
    found = sources(
        one_column(tmp_path / "b.xlsx", lambda r: f"SUM(A$6:A{r})"), tmp_path
    )
    assert found[1] == ["S!A1:A6"] and found[5] == ["S!A5:A6"]
    assert found[6] == ["S!A6"]
    assert found[7] == ["S!A6:A7"] and found[12] == ["S!A6:A12"]
    found = sources(
        one_column(tmp_path / "c.xlsx", lambda r: f"SUM(A{r}:A$6)"), tmp_path
    )
    assert found[1] == ["S!A1:A6"] and found[5] == ["S!A5:A6"]
    assert found[6] == ["S!A6"]
    assert found[7] == ["S!A6:A7"] and found[12] == ["S!A6:A12"]


def test_two_references_that_meet_on_one_cell_are_one_source(tmp_path):
    found = sources(one_column(tmp_path / "b.xlsx", lambda r: f"A$6+A{r}"), tmp_path)
    assert found[5] == ["S!A6", "S!A5"]
    assert found[6] == ["S!A6"]
    assert found[7] == ["S!A6", "S!A7"]


def test_a_name_spelt_like_a_cell_is_not_the_next_copy(tmp_path):
    """Excel refuses the name ``A7``; a file can still declare it."""
    found = sources(
        one_column(tmp_path / "b.xlsx", lambda r: f"A{r}*2", names=[("A7", "S!$A$1")]),
        tmp_path,
    )
    assert found[6] == ["S!A6"] and found[8] == ["S!A8"]
    assert found[7] == ["name:*:A7"]


def test_a_number_is_not_the_copy_of_a_reference_left_of_the_sheet(tmp_path):
    """``G6*2`` in J6, taken eight columns left, would be spelt ``6*2``."""
    rows = {row: [cell(row, 10, f"G{row}*2", 1)] for row in range(1, 6)}
    rows[6] = [cell(6, 3, "6*2", 12)]
    build_index(write_book(tmp_path / "b.xlsx", {"S": rows}), tmp_path / "index.sqlite")
    with WorkbookIndex(tmp_path / "index.sqlite") as store:
        assert store["S!J5"]["dependencies"] == ["S!G5"]
        assert store["S!C6"]["dependencies"] == []


def test_a_formula_given_twice_to_a_cell_is_the_last_one(tmp_path):
    rows = {
        row: [cell(row, 1, value=row), cell(row, 2, f"A{row}*2", row)]
        for row in range(1, 6)
    }
    rows[3].append(cell(3, 2, "A3*7", 21))
    path = write_book(tmp_path / "b.xlsx", {"S": rows})
    build_index(path, tmp_path / "index.sqlite")
    with WorkbookIndex(tmp_path / "index.sqlite") as store:
        assert store["S!B3"]["formula"] == "=A3*7" and store["S!B3"]["value"] == 21
        assert [store[f"S!B{r}"]["formula"] for r in (2, 4)] == ["=A2*2", "=A4*2"]
        assert store.meta["formulaCount"] == 5


def test_a_repeated_cell_leaves_no_gap_in_the_numbers_of_the_nodes(tmp_path):
    """The numbers are the order of the file, which every listing follows."""
    rows = {row: [cell(row, 1, value=row)] for row in range(1, 4)}
    unread = cell(3, 2, value=99, kind="s")
    rows[3] += [unread, unread, cell(3, 3, "A3*2", 6)]
    path = write_book(tmp_path / "b.xlsx", {"S": rows})
    build_index(path, tmp_path / "index.sqlite")
    with WorkbookIndex(tmp_path / "index.sqlite") as store:
        numbers = store.db.execute("SELECT seq,id FROM nodes ORDER BY seq").fetchall()
    assert numbers == [(1, "S!B3"), (2, "S!C3")]


@pytest.mark.parametrize("sheet", ["S", "Sheet 2"])
@pytest.mark.parametrize("array", [False, True], ids=["plain", "with an array"])
def test_more_copies_take_no_more_analyses(tmp_path, monkeypatch, array, sheet):
    """Counted, never timed: a copy costs no reading of its formula or sources.

    An array formula elsewhere on the sheet changes nothing for the others, and
    nor does a sheet whose name is quoted.
    """
    read = []
    for name in ("formula_tokens", "parse_ref"):
        parse = getattr(lazy_store, name)
        monkeypatch.setattr(
            lazy_store,
            name,
            lambda text, *args, _parse=parse, **options: (
                read.append(text) or _parse(text, *args, **options)
            ),
        )

    def readings(count):
        rows = {
            row: [cell(row, 1, value=row), cell(row, 2, f"A{row}*$A$1+1", row)]
            for row in range(1, count + 1)
        }
        if array:
            attrs = ' t="array" ref="E9:E10"'
            rows[9].append(cell(9, 5, "A1:A2*2", 1, attrs=attrs))
        path = write_book(tmp_path / f"{count}.xlsx", {sheet: rows})
        read.clear()
        build_index(path, tmp_path / f"{count}.sqlite")
        counted = len(read)
        home = quote_sheet(sheet)
        with WorkbookIndex(tmp_path / f"{count}.sqlite") as store:
            assert store.meta["formulaCount"] == count + array
            last = store[f"{home}!B{count}"]
            assert last["dependencies"] == [f"{home}!A{count}", f"{home}!A1"]
            assert last["patternMemberCount"] == count
        return counted

    # Both include the formulas of the first page, which the import returns.
    assert readings(3_000) == readings(1_000)


PEAKS = """
import sys, tracemalloc
from pathlib import Path
from linexcel.lazy_store import build_index

for path in map(Path, sys.argv[1:]):
    tracemalloc.start()
    build_index(path, path.with_suffix(".sqlite"))
    print(tracemalloc.get_traced_memory()[1])
    tracemalloc.stop()
"""


def python_memory(*paths):
    """The Python memory at its peak while each workbook is indexed, in order.

    In a process of its own: the count would take in coverage, and whatever an
    earlier test left running. The first workbook loads modules and caches.
    """
    done = subprocess.run(
        [sys.executable, "-c", PEAKS, *map(str, paths)],
        capture_output=True,
        text=True,
        timeout=300,
    )
    assert done.returncode == 0, done.stderr
    return [int(line) for line in done.stdout.split()][1:]


def test_the_import_holds_no_formula_in_memory(tmp_path):
    """Sixteen thousand more formulas add less than 16 bytes each.

    They used to be listed, all at once, to find the data regions: a hundred
    megabytes for a million formulas.
    """

    def book(count):
        rows = {
            row: [cell(row, 1, value=row), cell(row, 2, f"A{row}*2", row)]
            for row in range(1, count + 1)
        }
        return write_book(tmp_path / f"{count}.xlsx", {"S": rows})

    few, many = python_memory(book(100), book(4_000), book(20_000))
    grown = many - few
    assert grown < 16_000 * 16, f"{grown / 16_000:.0f} bytes a formula"


def test_the_styles_of_a_workbook_are_not_kept_in_memory(tmp_path):
    """A cell needs one number format; the rest of the part is read in passing."""

    def book(count):
        xf = '<xf numFmtId="14" fontId="1"><alignment horizontal="center"/></xf>'
        return write_book(
            tmp_path / f"{count}.xlsx",
            {"S": {1: [cell(1, 1, value=45_000, style=str(count - 1))]}},
            styles=f"<cellXfs>{xf * count}</cellXfs>",
        )

    few, many = python_memory(book(10), book(2_000), book(22_000))
    with WorkbookIndex(tmp_path / "22000.sqlite") as store:
        assert store["S!A1"]["value"] == "2023-03-15T00:00:00"
    grown = many - few
    assert grown < 20_000 * 100, f"{grown / 20_000:.0f} bytes a style"


def test_only_the_styles_of_cells_give_a_number_format(tmp_path):
    """Named styles and conditional formats repeat the same element names."""
    date, plain = '<numFmt numFmtId="170" formatCode="yyyy"/>', '<xf numFmtId="0"/>'
    styles = (
        f"<numFmts>{date}</numFmts><cellStyleXfs>{plain * 3}</cellStyleXfs>"
        f'<cellXfs>{plain}<xf numFmtId="170"/></cellXfs><dxfs><dxf>'
        '<numFmt numFmtId="170" formatCode="0.0"/></dxf></dxfs>'
    )
    path = write_book(
        tmp_path / "b.xlsx",
        {"S": {1: [cell(1, 1, value=45_000, style="1"), cell(1, 2, value=45_000)]}},
        styles=styles,
    )
    build_index(path, tmp_path / "index.sqlite")
    with WorkbookIndex(tmp_path / "index.sqlite") as store:
        assert store["S!A1"]["numberFormat"] == "yyyy"
        assert store["S!A1"]["value"] == "2023-03-15T00:00:00"
        assert store["S!B1"]["value"] == 45_000


def test_an_empty_style_leaves_the_value_of_its_cell_unknown(tmp_path):
    """``s=""`` names no style: 45000 can be a number or a day of 2023."""
    rows = {
        1: [
            '<c r="A1" s=""><v>45000</v></c>',
            '<c r="B1" s=""><f>A2*2</f><v>2</v></c>',
        ],
        2: [cell(2, 1, value=1)],
    }
    path = write_book(tmp_path / "b.xlsx", {"S": rows})
    build_index(path, tmp_path / "index.sqlite")
    with WorkbookIndex(tmp_path / "index.sqlite") as store:
        for address, formula in (("A1", None), ("B1", "=A2*2")):
            node = store[f"S!{address}"]
            assert (node["value"], node["formula"]) == (None, formula)
            assert any("metadata unreadable" in text for text in node["diagnostics"])
        assert store["S!A2"]["value"] == 1


def test_two_sheets_of_one_name_are_read_and_the_last_cell_is_kept(tmp_path):
    """Excel refuses such a file; another program can still write it."""
    first = {row: [cell(row, 1, f"B{row}*2", row)] for row in range(1, 6)}
    second = {row: [cell(row, 1, f"C{row}*3", row)] for row in range(2, 4)}
    path = write_book(tmp_path / "b.xlsx", [("S", first), ("T", {}), ("S", second)])
    build_index(path, tmp_path / "index.sqlite")
    with WorkbookIndex(tmp_path / "index.sqlite") as store:
        formulas = {
            node["cell"]: node["formula"]
            for node in store.values()
            if node["kind"] == "cell"
        }
        assert formulas == {
            "A1": "=B1*2",
            "A2": "=C2*3",
            "A3": "=C3*3",
            "A4": "=B4*2",
            "A5": "=B5*2",
        }
        assert store["S!A3"]["dependencies"] == ["S!C3"]


def full_after(pages, monkeypatch):
    """From here on, SQLite refuses to make an index file larger than that."""
    schema = lazy_store._schema

    def limited(db):
        schema(db)
        db.execute(f"PRAGMA max_page_count={pages}").fetchone()

    monkeypatch.setattr(lazy_store, "_schema", limited)


def test_a_full_disk_never_gives_an_index_that_lacks_rows(tmp_path, monkeypatch):
    """The build fails and the previous index stays, wherever the room ends."""
    # Formulas that all differ, and that each name six blank cells: most of the
    # room is asked for while references are resolved, where errors are caught.
    rows = {
        row: [cell(row, 1, f"C{row}+D{row}+E{row}+F{row}+G{row}+H{row}+{row}", row)]
        for row in range(1, 601)
    }
    path = write_book(tmp_path / "b.xlsx", {"S": rows})
    build_index(path, tmp_path / "whole.sqlite")
    whole = list(rows_of(tmp_path / "whole.sqlite"))
    with sqlite3.connect(tmp_path / "whole.sqlite") as db:
        needed = db.execute("PRAGMA page_count").fetchone()[0]
    db.close()
    index = tmp_path / "index.sqlite"
    index.write_bytes(b"the previous index")
    refused = 0
    sizes = range(needed // 2, needed + 40, 12)
    for pages in sizes:
        with monkeypatch.context() as disk:
            full_after(pages, disk)
            try:
                build_index(path, index)
            except sqlite3.Error:
                refused += 1
                assert index.read_bytes() == b"the previous index"
                continue
        assert list(rows_of(index)) == whole, f"{pages} of {needed} pages"
        index.write_bytes(b"the previous index")
    assert 10 < refused < len(sizes)


def test_a_text_that_sqlite_cannot_give_stops_the_import(tmp_path, monkeypatch):
    """A cell is unreadable for what its file says, never for a failing disk."""

    def fails(self, raw):
        raise sqlite3.OperationalError("disk I/O error")

    path = write_book(tmp_path / "b.xlsx", {"S": {1: [cell(1, 1, value=0, kind="s")]}})
    monkeypatch.setattr(SourceCells, "_string", fails)
    monkeypatch.setattr(SourceCells, "take", lambda *_: None)
    with pytest.raises(sqlite3.OperationalError):
        build_index(path, tmp_path / "index.sqlite")


def test_a_sheet_that_can_be_indexed_in_time_is_read_to_its_end():
    """700,000 copies take 32 seconds, of which 26 once they are read: they were
    refused after six of the fifty that ``linexcel index`` allows."""
    budget = ImportBudget.for_task(0.0, 50)
    budget.clock = lambda: 8.0
    budget.formulas_seen = budget.unwritten = 700_000
    assert budget.exhausted("index.sqlite") is None
    # Twice as many do not fit, and are refused before it is too late.
    budget.formulas_seen = budget.unwritten = 1_400_000
    assert budget.exhausted("index.sqlite") == "time_budget"


def test_time_is_kept_to_write_the_formulas_that_are_not_analyzed(tmp_path):
    """An analysis that stops still publishes every formula with its value."""
    path = one_column(tmp_path / "b.xlsx", lambda r: f"A{r}*2", rows=range(1, 1_001))
    budget = ImportBudget.for_task(0.0, 60)  # 55 s with the final margin
    budget.WRITE_FORMULA_SECONDS = 0.02  # 20 s for the thousand
    readings = iter([0.0, 1.0, *[30.0] * 400])
    budget.clock = lambda: next(readings, 45.0)
    build_index(path, tmp_path / "index.sqlite", budget=budget)
    with WorkbookIndex(tmp_path / "index.sqlite") as store:
        left = store.meta["importTimings"]["formulasNotAnalyzed"]
        # At 45 s, 500 formulas can still be written before the 55th.
        assert 500 <= left <= 602
        assert store.meta["sheetDetails"][0]["unanalyzedFormulas"] == left
        last = store["S!B1000"]
        assert last["value"] == 1_000 and last["dependencies"] == []
        assert any("not analyzed" in text for text in last["diagnostics"])
        assert store["S!B2"]["dependencies"] == ["S!A2"]


class _NoAnalysis(ImportBudget):
    def analysis_exhausted(self):
        return True


def test_formulas_left_unanalyzed_are_described_in_full(tmp_path, monkeypatch):
    path = fills_book(tmp_path / "fills.xlsx")
    build_index(path, tmp_path / "short.sqlite", budget=_NoAnalysis())
    with monkeypatch.context() as described:
        described.setattr(SourceCells, "take", lambda *_: None)
        build_index(path, tmp_path / "full.sqlite", budget=_NoAnalysis())
    with WorkbookIndex(tmp_path / "short.sqlite") as store:
        assert store.meta["importTimings"]["formulasNotAnalyzed"] > 1_500
    for short, full in zip_longest(
        rows_of(tmp_path / "short.sqlite"), rows_of(tmp_path / "full.sqlite")
    ):
        assert short == full


def test_room_is_kept_for_the_formulas_still_to_write(tmp_path):
    """Formulas read take little room until their nodes are written."""
    rows = {row: [cell(row, 2, f"A{row}*2", row)] for row in range(1, 10_001)}
    path = write_book(tmp_path / "b.xlsx", {"S": rows, "T": {1: [cell(1, 1, value=1)]}})
    budget = ImportBudget(max_bytes=5 * 1024 * 1024)
    build_index(path, tmp_path / "index.sqlite", budget=budget)
    with WorkbookIndex(tmp_path / "index.sqlite") as store:
        details = {s["name"]: s for s in store.meta["sheetDetails"]}
    assert details["S"]["status"] == "not_imported"
    assert details["S"]["reason"] == "storage_budget"
    # What was read of that sheet went with it, so the next one has room.
    assert details["T"]["status"] == "complete"
