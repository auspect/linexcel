"""What the node-list search (``graph_page`` with a query) finds.

Each case pins what the search returns: substrings of ids, formulas, saved
values (including formatted/rounded numbers) and ``nearbyLabels``, with ASCII
letters folded as SQLite ``LIKE`` does, ranked so exact references lead, then
formula cells, then non-text inputs/names, and literal text labels last.
"""

import os
import random
from datetime import datetime

import pytest
from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.table import Table

from linexcel import lazy_store
from linexcel.cell_grid import GridReader
from linexcel.lazy_store import (
    InvalidCursorError,
    StaleCursorError,
    build_index,
    graph_page,
)


def search_workbook():
    book = Workbook()
    text = book.active
    text.title = "Texte"
    for value in [
        "Été",
        "été",
        "ÉTÉ",
        "Straße",
        "STRASSE",
        "strasse",
        "İstanbul",
        "istanbul",
        "ISTANBUL",
        "Euro EUR",
        "eur",
        "50%_off",
    ]:
        text.append([value])
    text["B1"] = '=LEN("Été")'
    plan = book.create_sheet("Plan 2")
    plan["A1"] = 12.5
    plan["A2"] = 0.1 + 0.2
    plan["A3"] = datetime(2024, 3, 15)
    plan["A4"] = True
    plan["A5"] = -7
    plan["A6"] = 1e20
    # Text in a cell formatted as a date, and text that reads as a boolean.
    plan["C1"] = "15/03/2024"
    plan["C1"].number_format = "dd/mm/yyyy"
    plan["C2"] = "TRUE"
    plan["B12"] = "x"
    plan["B120"] = "y"
    data = book.create_sheet("Données")
    for row in range(1, 31):
        data.cell(row, 1, f"ligne {row}")
    data["B1"] = "b"
    return book


#: (query, sheet filter, page size)
CASES = [
    # Case: ASCII letters fold, other letters do not.
    ("é", None, 200),
    ("É", None, 200),
    ("e", None, 200),
    ("E", None, 200),
    ("ß", None, 200),
    ("ss", None, 200),
    ("SS", None, 200),
    ("İ", None, 200),
    ("i", "Texte", 200),
    ("eur", None, 200),
    ("%_", None, 200),
    # Queries that look like an address, or end a sheet name.
    ("b12", None, 200),
    ("2!a1", None, 200),
    ("2'!a1", None, 200),
    ("es!", None, 200),
    ("es!b", None, 200),
    ("es'!b", None, 200),
    ("plan 2!", None, 200),
    ("texte!a1", None, 200),
    ("'plan", None, 200),
    # Numbers, dates and booleans, by their text.
    ("12.5", None, 200),
    ("0.3", None, 200),
    ("2024-03", None, 200),
    ("true", None, 200),
    ("-7", None, 200),
    ("e+20", None, 200),
    ("15/03", None, 200),
    ("03-15", None, 200),
    # Sheet filter.
    ("e", "Texte", 200),
    ("a1", "Données", 200),
    # A total past a full page.
    ("ligne", None, 5),
    ("ligne", "Données", 5),
    ("a", None, 5),
]

#: Ranked expected search results: (total, ids of the page).
EXPECTED = {
    ("é", None, 200): (
        34,
        [
            "Texte!B1",
            "Texte!A1",
            "Texte!A2",
            "'Données'!A1",
            "'Données'!B1",
            "'Données'!A2",
            "'Données'!A3",
            "'Données'!A4",
            "'Données'!A5",
            "'Données'!A6",
            "'Données'!A7",
            "'Données'!A8",
            "'Données'!A9",
            "'Données'!A10",
            "'Données'!A11",
            "'Données'!A12",
            "'Données'!A13",
            "'Données'!A14",
            "'Données'!A15",
            "'Données'!A16",
            "'Données'!A17",
            "'Données'!A18",
            "'Données'!A19",
            "'Données'!A20",
            "'Données'!A21",
            "'Données'!A22",
            "'Données'!A23",
            "'Données'!A24",
            "'Données'!A25",
            "'Données'!A26",
            "'Données'!A27",
            "'Données'!A28",
            "'Données'!A29",
            "'Données'!A30",
        ],
    ),
    ("É", None, 200): (3, ["Texte!B1", "Texte!A1", "Texte!A3"]),
    ("e", None, 200): (
        47,
        [
            "Texte!B1",
            "'Plan 2'!A4",
            "'Plan 2'!A6",
            "Texte!A1",
            "Texte!A2",
            "Texte!A3",
            "Texte!A4",
            "Texte!A5",
            "Texte!A6",
            "Texte!A7",
            "Texte!A8",
            "Texte!A9",
            "Texte!A10",
            "Texte!A11",
            "Texte!A12",
            "'Plan 2'!C2",
            "'Données'!A1",
            "'Données'!B1",
            "'Données'!A2",
            "'Données'!A3",
            "'Données'!A4",
            "'Données'!A5",
            "'Données'!A6",
            "'Données'!A7",
            "'Données'!A8",
            "'Données'!A9",
            "'Données'!A10",
            "'Données'!A11",
            "'Données'!A12",
            "'Données'!A13",
            "'Données'!A14",
            "'Données'!A15",
            "'Données'!A16",
            "'Données'!A17",
            "'Données'!A18",
            "'Données'!A19",
            "'Données'!A20",
            "'Données'!A21",
            "'Données'!A22",
            "'Données'!A23",
            "'Données'!A24",
            "'Données'!A25",
            "'Données'!A26",
            "'Données'!A27",
            "'Données'!A28",
            "'Données'!A29",
            "'Données'!A30",
        ],
    ),
    ("E", None, 200): (
        47,
        [
            "Texte!B1",
            "'Plan 2'!A4",
            "'Plan 2'!A6",
            "Texte!A1",
            "Texte!A2",
            "Texte!A3",
            "Texte!A4",
            "Texte!A5",
            "Texte!A6",
            "Texte!A7",
            "Texte!A8",
            "Texte!A9",
            "Texte!A10",
            "Texte!A11",
            "Texte!A12",
            "'Plan 2'!C2",
            "'Données'!A1",
            "'Données'!B1",
            "'Données'!A2",
            "'Données'!A3",
            "'Données'!A4",
            "'Données'!A5",
            "'Données'!A6",
            "'Données'!A7",
            "'Données'!A8",
            "'Données'!A9",
            "'Données'!A10",
            "'Données'!A11",
            "'Données'!A12",
            "'Données'!A13",
            "'Données'!A14",
            "'Données'!A15",
            "'Données'!A16",
            "'Données'!A17",
            "'Données'!A18",
            "'Données'!A19",
            "'Données'!A20",
            "'Données'!A21",
            "'Données'!A22",
            "'Données'!A23",
            "'Données'!A24",
            "'Données'!A25",
            "'Données'!A26",
            "'Données'!A27",
            "'Données'!A28",
            "'Données'!A29",
            "'Données'!A30",
        ],
    ),
    ("ß", None, 200): (1, ["Texte!A4"]),
    ("ss", None, 200): (2, ["Texte!A5", "Texte!A6"]),
    ("SS", None, 200): (2, ["Texte!A5", "Texte!A6"]),
    ("İ", None, 200): (1, ["Texte!A7"]),
    ("i", "Texte", 200): (2, ["Texte!A8", "Texte!A9"]),
    ("eur", None, 200): (2, ["Texte!A11", "Texte!A10"]),
    ("%_", None, 200): (1, ["Texte!A12"]),
    ("b12", None, 200): (2, ["'Plan 2'!B12", "'Plan 2'!B120"]),
    ("2!a1", None, 200): (0, []),
    ("2'!a1", None, 200): (1, ["'Plan 2'!A1"]),
    ("es!", None, 200): (0, []),
    ("es!b", None, 200): (0, []),
    ("es'!b", None, 200): (1, ["'Données'!B1"]),
    # Since the search reads a reference however it is typed, `plan 2!` names
    # the start of every id of Plan 2. `texte!a1` names Texte!A1, which leads.
    ("plan 2!", None, 200): (
        10,
        [
            "'Plan 2'!A1",
            "'Plan 2'!C1",
            "'Plan 2'!A2",
            "'Plan 2'!C2",
            "'Plan 2'!A3",
            "'Plan 2'!A4",
            "'Plan 2'!A5",
            "'Plan 2'!A6",
            "'Plan 2'!B12",
            "'Plan 2'!B120",
        ],
    ),
    ("texte!a1", None, 200): (4, ["Texte!A1", "Texte!A10", "Texte!A11", "Texte!A12"]),
    ("'plan", None, 200): (
        10,
        [
            "'Plan 2'!A1",
            "'Plan 2'!A2",
            "'Plan 2'!A3",
            "'Plan 2'!A4",
            "'Plan 2'!A5",
            "'Plan 2'!A6",
            "'Plan 2'!C1",
            "'Plan 2'!C2",
            "'Plan 2'!B12",
            "'Plan 2'!B120",
        ],
    ),
    ("12.5", None, 200): (1, ["'Plan 2'!A1"]),
    ("0.3", None, 200): (1, ["'Plan 2'!A2"]),
    ("2024-03", None, 200): (1, ["'Plan 2'!A3"]),
    ("true", None, 200): (2, ["'Plan 2'!A4", "'Plan 2'!C2"]),
    ("-7", None, 200): (1, ["'Plan 2'!A5"]),
    ("e+20", None, 200): (1, ["'Plan 2'!A6"]),
    ("15/03", None, 200): (1, ["'Plan 2'!C1"]),
    ("03-15", None, 200): (1, ["'Plan 2'!A3"]),
    ("e", "Texte", 200): (
        13,
        [
            "Texte!B1",
            "Texte!A1",
            "Texte!A2",
            "Texte!A3",
            "Texte!A4",
            "Texte!A5",
            "Texte!A6",
            "Texte!A7",
            "Texte!A8",
            "Texte!A9",
            "Texte!A10",
            "Texte!A11",
            "Texte!A12",
        ],
    ),
    ("a1", "Données", 200): (
        11,
        [
            "'Données'!A1",
            "'Données'!A10",
            "'Données'!A11",
            "'Données'!A12",
            "'Données'!A13",
            "'Données'!A14",
            "'Données'!A15",
            "'Données'!A16",
            "'Données'!A17",
            "'Données'!A18",
            "'Données'!A19",
        ],
    ),
    ("ligne", None, 5): (
        30,
        [
            "'Données'!A1",
            "'Données'!A2",
            "'Données'!A3",
            "'Données'!A4",
            "'Données'!A5",
        ],
    ),
    ("ligne", "Données", 5): (
        30,
        [
            "'Données'!A1",
            "'Données'!A2",
            "'Données'!A3",
            "'Données'!A4",
            "'Données'!A5",
        ],
    ),
    ("a", None, 5): (
        52,
        [
            "'Plan 2'!A1",
            "'Plan 2'!A2",
            "'Plan 2'!A3",
            "'Plan 2'!A4",
            "'Plan 2'!A5",
        ],
    ),
}


@pytest.fixture(scope="module")
def index(tmp_path_factory):
    root = tmp_path_factory.mktemp("graph-page-search")
    book = root / "search.xlsx"
    search_workbook().save(book)
    path = root / "index.sqlite"
    build_index(book, path)
    return path


@pytest.mark.parametrize(("query", "sheet", "limit"), CASES)
def test_search_finds_what_it_found_before(index, query, sheet, limit):
    page = graph_page(index, query=query, sheet=sheet, limit=limit)
    total, ids = EXPECTED[(query, sheet, limit)]
    assert page["pagination"]["total"] == total
    assert [node["id"] for node in page["nodes"]] == ids


#: Texts and queries whose case folding differs between ASCII-only folding
#: and Unicode lower-casing (the Kelvin sign lowers to "k" in Python).
FOLDING = [
    "ÉtÉ",
    "Straße",
    "İstanbul",
    "K",
    "K",
    "ABC xyz [@`{]",
    "Ǆ",
    "ΣΑΣ",
    "",
]


@pytest.mark.parametrize("text", FOLDING)
@pytest.mark.parametrize("query", [*FOLDING[:-1], "k", "abc", "é", "ss"])
def test_the_scan_folds_case_as_sqlite_like_does(text, query):
    import sqlite3

    from linexcel.lazy_store import _filters, _like_search

    _, args = _filters(None, query, None)
    db = sqlite3.connect(":memory:")
    try:
        row = db.execute("SELECT ? LIKE ? ESCAPE '\\'", (text, args[0])).fetchone()
    finally:
        db.close()
    assert _like_search(query)(text) is bool(row[0])


def test_a_text_cell_searches_by_its_own_text(index):
    # The scan compares text values directly, without search_text.
    from linexcel.lazy_store import WorkbookIndex

    with WorkbookIndex(index) as store:
        texts = [
            raw
            for name in store.grid.sheets
            for _, _, *raw in store.grid.scan(name)
            if type(raw[0]) is str
        ]
        assert len(texts) > 40
        assert all(store.grid.search_text(raw) == raw[0] for raw in texts)


@pytest.fixture(scope="module")
def references(tmp_path_factory):
    """Sheets whose names need quotes, a formula that writes $ and one that
    does not, and a text cell that holds a reference as a person types it."""
    book = Workbook()
    cross = book.active
    cross.title = "Cross Refs"
    cross["B15"] = 7
    cross["B150"] = 8
    cross["C1"] = "=B15*2"
    cafe = book.create_sheet("O'Brien's Café")
    cafe["B3"] = "=SUM('Cross Refs'!$B$15)"
    cafe["B4"] = "='Cross Refs'!B15+1"
    book.create_sheet("Data")["A1"] = "Cross Refs!$B$15"
    root = tmp_path_factory.mktemp("graph-page-references")
    book.save(root / "references.xlsx")
    build_index(root / "references.xlsx", root / "index.sqlite")
    return root / "index.sqlite"


CROSS_B15 = "'Cross Refs'!B15"
CAFE = "'O''Brien''s Café'"


B150 = "'Cross Refs'!B150"


@pytest.mark.parametrize(
    ("query", "sheet", "found"),
    [
        # A whole reference typed as its id finds that cell only, from the
        # index. Typed otherwise, the cell comes first, then what the search
        # finds: ids it begins, formulas that write the reference or the
        # text typed, values that hold the text.
        (CROSS_B15, None, [CROSS_B15]),
        ("Cross Refs!B15", None, [CROSS_B15, B150, f"{CAFE}!B4"]),
        ("cross refs!$b$15", None, [CROSS_B15, B150, f"{CAFE}!B4", "Data!A1"]),
        ("'Cross Refs'!$B$15", None, [CROSS_B15, B150, f"{CAFE}!B3", f"{CAFE}!B4"]),
        ("O'Brien's Café!B3", None, [f"{CAFE}!B3"]),
        ("'O''Brien''s Café'!$B$3", None, [f"{CAFE}!B3"]),
        # A reference being typed finds the ids it begins, and the formulas
        # that write it.
        ("Cross Refs!B", None, [CROSS_B15, B150, f"{CAFE}!B4"]),
        ("Cross Refs!B", "Cross Refs", [CROSS_B15, B150]),
        ("O'Brien's Café!", None, [f"{CAFE}!B3", f"{CAFE}!B4"]),
        # The text typed is still searched for in values.
        ("Cross Refs!$B$", None, [CROSS_B15, B150, f"{CAFE}!B4", "Data!A1"]),
        # A sheet the workbook does not hold names no reference.
        ("Cross Ref!B15", None, []),
    ],
)
def test_a_reference_is_found_however_it_is_typed(references, query, sheet, found):
    page = graph_page(references, query=query, sheet=sheet)
    ids = [node["id"] for node in page["nodes"]]
    assert page["pagination"]["total"] == len(found)
    assert ids[:1] == found[:1], ids
    assert sorted(ids) == sorted(found)


def test_the_cell_a_reference_names_leads_every_page_once(references):
    """Pages of any size list the same cells as one page, the named cell first."""
    whole = [n["id"] for n in graph_page(references, query="cross refs!$b$15")["nodes"]]
    assert whole[0] == CROSS_B15 and len(whole) == len(set(whole)) == 4
    for size in (1, 2, 3):
        paged = []
        for offset in range(0, 6, size):
            page = graph_page(
                references, query="cross refs!$b$15", offset=offset, limit=size
            )
            assert page["pagination"]["total"] == 4
            assert page["pagination"]["hasMore"] == (offset + size < 4)
            paged += [n["id"] for n in page["nodes"]]
        assert paged == whole, size


def test_a_kind_the_named_cell_lacks_still_finds_the_formulas_that_write_it(
    references,
):
    """Formulas only: the named cell, an input, is left out, not the rest."""
    page = graph_page(references, query="'Cross Refs'!$B$15", kind="cell")
    assert sorted(n["id"] for n in page["nodes"]) == [f"{CAFE}!B3", f"{CAFE}!B4"]
    assert page["pagination"]["total"] == 2


@pytest.fixture(scope="module")
def labelled_index(tmp_path_factory):
    """Workbook exercising nearbyLabels, numeric values, formulas and cursor paging."""
    book = Workbook()
    summary = book.active
    summary.title = "Exec_Summary"
    summary.merge_cells("A1:C1")
    summary["A1"] = "Consolidated Headline"
    summary["A2"] = "Metric"
    summary["B2"] = "FY26"
    summary["A3"] = "Revenue"
    summary["B3"] = 23053536.99
    summary["C3"] = "=B3*1.1"
    summary["A4"] = "Gross Profit"
    summary["B4"] = "=B3*0.4"
    summary["A5"] = "Opex"
    summary["B5"] = 4371414.80
    summary["A6"] = "EBITDA"
    summary["B6"] = "=B4-B5"
    summary["A7"] = "EBITDA Margin"
    summary["B7"] = "=B6/B3"
    summary["A8"] = "TaxRate"
    summary["B8"] = 0.24
    summary["A9"] = "Code"
    summary["B9"] = "e5"
    summary["A10"] = "Version"
    summary["B10"] = "1.2.3"
    book.defined_names.add(DefinedName("EffectiveTax", attr_text="Exec_Summary!$B$8"))

    tbl = book.create_sheet("Schedule")
    tbl.append(["Entity", "BonusPool"])
    for idx in range(2, 12):
        tbl.append([f"Unit {idx}", idx * 1000])
    tbl.add_table(Table(displayName="tblBonus", ref="A1:B11"))

    root = tmp_path_factory.mktemp("graph-page-labelled")
    book.save(root / "labelled.xlsx")
    path = root / "index.sqlite"
    build_index(root / "labelled.xlsx", path)
    return path


def test_label_search_ranks_formula_cells_above_text_labels(labelled_index):
    page = graph_page(labelled_index, query="EBITDA")
    ids = [n["id"] for n in page["nodes"]]
    assert ids[0] == "Exec_Summary!B6"
    assert "Exec_Summary!B7" in ids
    assert ids.index("Exec_Summary!B6") < ids.index("Exec_Summary!A6")
    assert ids.index("Exec_Summary!B7") < ids.index("Exec_Summary!A7")

    # Merged section heading and single-cell defined name also locate cells.
    section_ids = [
        n["id"]
        for n in graph_page(labelled_index, query="Consolidated Headline")["nodes"]
    ]
    assert "Exec_Summary!C3" in section_ids
    assert section_ids.index("Exec_Summary!C3") < section_ids.index("Exec_Summary!A1")

    name_ids = [
        n["id"] for n in graph_page(labelled_index, query="EffectiveTax")["nodes"]
    ]
    assert "Exec_Summary!B8" in name_ids

    # Declared table column headers resolve cells beyond the 8-row scan window.
    table_ids = [
        n["id"] for n in graph_page(labelled_index, query="BonusPool")["nodes"]
    ]
    assert "Schedule!B11" in table_ids
    assert table_ids.index("Schedule!B11") < table_ids.index("Schedule!B1")


def test_numeric_search_finds_formatted_and_rounded_values_without_text_false_positives(
    labelled_index,
):
    for query in ("23,053,536.99", "$23,053,537", "23053536.99"):
        ids = [n["id"] for n in graph_page(labelled_index, query=query)["nodes"]]
        assert ids[0] == "Exec_Summary!B3", (query, ids)

    pct_ids = [n["id"] for n in graph_page(labelled_index, query="24%")["nodes"]]
    assert "Exec_Summary!B8" in pct_ids

    # Malformed numeric-looking text ("e5", "1.2.3") must not match numeric queries.
    zero_ids = [n["id"] for n in graph_page(labelled_index, query="0")["nodes"]]
    assert "Exec_Summary!B9" not in zero_ids
    one_point_two = [n["id"] for n in graph_page(labelled_index, query="1.2")["nodes"]]
    assert "Exec_Summary!B10" in one_point_two  # literal substring match
    assert "Exec_Summary!B9" not in one_point_two


def test_cursor_pagination_partitions_ranked_results_and_rejects_bad_or_stale_cursors(
    tmp_path,
):
    book = Workbook()
    ws = book.active
    ws.title = "Items"
    for row in range(1, 16):
        ws.cell(row, 1, f"Metric {row}")
        ws.cell(row, 2, f"=C{row}*2")
        ws.cell(row, 3, row * 10)
    xlsx = tmp_path / "cursor.xlsx"
    idx = tmp_path / "index.sqlite"
    book.save(xlsx)
    build_index(xlsx, idx)

    full = graph_page(idx, query="Metric", limit=200)
    full_ids = [n["id"] for n in full["nodes"]]
    assert full["pagination"]["total"] == len(full_ids) == 45
    assert full["pagination"]["hasMore"] is False
    assert full["pagination"]["cursor"] is None
    # Formulas (column B) rank ahead of numeric inputs (C) and text labels (A).
    assert full_ids[:15] == [f"Items!B{r}" for r in range(1, 16)]

    # Draining with cursor produces the exact same sequence with no gaps or duplicates.
    seen: list[str] = []
    cursor = None
    while True:
        page = graph_page(idx, query="Metric", limit=7, cursor=cursor)
        seen.extend(n["id"] for n in page["nodes"])
        cursor = page["pagination"]["cursor"]
        if not page["pagination"]["hasMore"]:
            assert cursor is None
            break
        assert cursor is not None
    assert seen == full_ids

    # Malformed cursor and cursor from another query are rejected.
    first_cursor = graph_page(idx, query="Metric", limit=5)["pagination"]["cursor"]
    assert first_cursor is not None
    with pytest.raises(InvalidCursorError):
        graph_page(idx, query="Metric", limit=5, cursor="not-a-cursor")
    with pytest.raises(InvalidCursorError):
        graph_page(idx, query="Other", limit=5, cursor=first_cursor)
    with pytest.raises(InvalidCursorError):
        graph_page(idx, query="Metric", kind="cell", limit=5, cursor=first_cursor)

    # Touching the index invalidates outstanding cursors as stale.
    stat = idx.stat()
    os.utime(idx, ns=(stat.st_atime_ns, stat.st_mtime_ns + 1_000_000_000))
    with pytest.raises(StaleCursorError):
        graph_page(idx, query="Metric", limit=5, cursor=first_cursor)


def test_exact_label_beats_label_cap_and_reports_partial(tmp_path):
    """More than 2,000 substring labels must not hide an exact headline label."""
    book = Workbook()
    ledger = book.active
    ledger.title = "Ledger"
    for row in range(1, 2501):
        ledger.append([f"EBITDA adjustment {row}", row, f"=B{row}*2"])
    summary = book.create_sheet("Summary")
    summary["A1"] = "EBITDA"
    summary["B1"] = "=SUM(Ledger!C1:C10)"

    xlsx = tmp_path / "long_ledger.xlsx"
    idx = tmp_path / "index.sqlite"
    book.save(xlsx)
    build_index(xlsx, idx)

    page = graph_page(idx, query="EBITDA", limit=20)
    ids = [n["id"] for n in page["nodes"]]
    assert ids[0] == "Summary!B1", ids[:5]
    assert page["pagination"]["partial"] is True


def test_large_table_header_cap_reports_partial(tmp_path):
    """A table with > 500 rows capped on header expansion must mark partial=True."""
    book = Workbook()
    ws = book.active
    ws.title = "TableSheet"
    ws.append(["Item", "BonusPool"])
    for row in range(1, 1201):
        ws.append([f"Row {row}", row * 10])
    ws.add_table(Table(displayName="tblBig", ref="A1:B1201"))

    xlsx = tmp_path / "big_table.xlsx"
    idx = tmp_path / "index.sqlite"
    book.save(xlsx)
    build_index(xlsx, idx)

    page = graph_page(idx, query="BonusPool", limit=20)
    assert page["pagination"]["partial"] is True


def test_table_with_text_inputs_in_nodes_reports_partial_when_sql_limit_hit(tmp_path):
    """Text inputs in `nodes` count toward SQL LIMIT and must still set partial."""
    import xml.etree.ElementTree as ET
    import zipfile

    book = Workbook()
    ws = book.active
    ws.title = "TableSheet"
    ws.append(["Item", "BonusPool"])
    for row in range(2, 51):
        ws.cell(row=row, column=1, value=f"Row {row}")
        ws.cell(row=row, column=2, value="TBD")
    for row in range(51, 602):
        ws.cell(row=row, column=1, value=f"Row {row}")
        ws.cell(row=row, column=2, value="=ROW()*10")
    ws.add_table(Table(displayName="tblMixed", ref="A1:B601"))

    raw_xlsx = tmp_path / "ordered.xlsx"
    xlsx = tmp_path / "out_of_order_table.xlsx"
    idx = tmp_path / "index.sqlite"
    book.save(raw_xlsx)

    # Move the last worksheet row right after the header so subsequent literal
    # text inputs are stored in SQLite `nodes` instead of the ordered cell grid.
    with zipfile.ZipFile(raw_xlsx, "r") as zin, zipfile.ZipFile(xlsx, "w") as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == "xl/worksheets/sheet1.xml":
                root = ET.fromstring(data)
                ns = root.tag.split("}")[0] + "}" if "}" in root.tag else ""
                sheet_data = root.find(f"{ns}sheetData")
                assert sheet_data is not None
                rows = list(sheet_data)
                last = rows[-1]
                sheet_data.remove(last)
                sheet_data.insert(1, last)
                data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            zout.writestr(info, data)

    build_index(xlsx, idx)

    page = graph_page(idx, query="BonusPool", limit=20)
    assert page["pagination"]["partial"] is True


def test_non_capped_search_reports_partial_false(labelled_index):
    assert graph_page(labelled_index, query="EBITDA")["pagination"]["partial"] is False
    assert graph_page(labelled_index)["pagination"]["partial"] is False


def test_oversized_or_deeply_nested_cursor_raises_invalid_cursor(labelled_index):
    import base64

    nested = "s1." + base64.urlsafe_b64encode(
        b"[" * 30000 + b"]" * 30000
    ).decode().rstrip("=")
    with pytest.raises(InvalidCursorError):
        graph_page(labelled_index, query="EBITDA", cursor=nested)


def _index_of(book, tmp_path):
    book.save(tmp_path / "book.xlsx")
    build_index(tmp_path / "book.xlsx", tmp_path / "index.sqlite")
    return tmp_path / "index.sqlite"


@pytest.fixture
def cells_read(monkeypatch):
    """How many single grid cells a search reads, whatever the machine's speed."""
    read = [0]
    raw = GridReader.raw

    def counted(self, *where):
        read[0] += 1
        return raw(self, *where)

    monkeypatch.setattr(GridReader, "raw", counted)
    return read


def test_a_table_declared_to_the_last_row_costs_the_cells_it_holds(
    tmp_path, cells_read
):
    book = Workbook()
    sheet = book.active
    sheet.append(["Item", "BonusPool"])
    for row in range(2, 12):
        sheet.append([f"Unit {row}", row * 10])
    sheet["B900000"] = 7
    sheet.add_table(Table(displayName="tblTall", ref="A1:B1048576"))

    page = graph_page(_index_of(book, tmp_path), query="BonusPool")

    ids = {n["id"] for n in page["nodes"]}
    assert {f"Sheet!B{row}" for row in range(2, 12)} < ids
    assert "Sheet!B900000" in ids
    assert page["pagination"]["partial"] is False
    assert cells_read[0] < 1_000


def test_a_label_merged_over_thousands_of_rows_costs_the_cells_it_names(
    tmp_path, cells_read
):
    book = Workbook()
    sheet = book.active
    sheet["A1"] = "North"
    sheet.merge_cells("A1:A5000")
    for row in range(1, 5001):
        sheet.cell(row, 2, row)

    page = graph_page(_index_of(book, tmp_path), query="North")

    # A label reaches eight cells from the top of its block, no further.
    assert [n["id"] for n in page["nodes"]] == [
        *(f"Sheet!B{row}" for row in range(1, 10)),
        "Sheet!A1",
    ]
    assert cells_read[0] < 2_000


def test_a_search_reads_each_neighbouring_cell_about_once(tmp_path, cells_read):
    """Labels of 1,000 rows by 3 values: the same cells serve every neighbour."""
    book = Workbook()
    sheet = book.active
    for row in range(1, 1001):
        sheet.append([f"Revenue {row}", row, row * 2, row * 3])

    page = graph_page(_index_of(book, tmp_path), query="Revenue")

    assert page["pagination"]["total"] == 4000
    assert page["pagination"]["partial"] is False
    assert cells_read[0] < 4 * 4000


def test_the_cells_checked_for_labels_are_capped_and_the_exact_label_still_found(
    tmp_path, monkeypatch
):
    monkeypatch.setattr(lazy_store, "MAX_LABEL_CANDIDATES", 50)
    book = Workbook()
    ledger = book.active
    ledger.append([f"Margin {column}" for column in range(1, 9)])
    for row in range(2, 102):
        ledger.append([row * column for column in range(1, 9)])
    ledger.add_table(Table(displayName="tblMargins", ref="A1:H101"))
    summary = book.create_sheet("Summary")
    summary["A1"] = "Margin"
    summary["B1"] = "=SUM(Sheet!A2:A101)"
    index = _index_of(book, tmp_path)

    page = graph_page(index, query="Margin")

    assert page["nodes"][0]["id"] == "Summary!B1"
    assert page["pagination"]["partial"] is True
    assert page["pagination"]["total"] <= 50 + 9  # The cells and the label texts.


def test_the_best_ranks_are_kept_without_sorting_them_again_at_each_improvement():
    """Deep pages keep thousands of entries, and a label improves most of them."""
    compared = [0]

    class Rank(tuple):
        def __gt__(self, other):
            compared[0] += 1
            return tuple(self) > tuple(other)

    def rank(value, n):
        return Rank((value, 0, 0, n))

    size = 2_000
    best = lazy_store._BoundedTopK(size)
    for n in range(size):
        best.offer(rank(9, n), f"n{n}", None)
    for n in range(size):
        best.offer(rank(1, n), f"n{n}", None)
    assert [entry.node_id for entry in best.sorted_entries()] == [
        f"n{n}" for n in range(size)
    ]
    assert compared[0] < 100 * size


@pytest.mark.parametrize("limit", [0, 1, 7, 40, 500])
def test_the_ranks_kept_are_the_best_of_all_those_offered(limit):
    draw = random.Random(limit)
    best, offered = lazy_store._BoundedTopK(limit), {}
    direct = [(f"n{n}", draw.randrange(5, 9)) for n in range(200)]
    # A label improves the rank of a cell already found, or finds a new one.
    labels = [(f"n{n}", draw.randrange(0, 9)) for n in draw.sample(range(300), 150)]
    for node_id, tier in direct + labels:
        rank = (tier, 0, 0, int(node_id[1:]))
        assert not best.would_reject_row(*rank) or limit <= len(offered)
        best.offer(rank, node_id, None)
        offered[node_id] = min(rank, offered.get(node_id, rank))
    assert [entry.node_id for entry in best.sorted_entries()] == sorted(
        offered, key=lambda node_id: offered[node_id]
    )[:limit]


@pytest.fixture(scope="module")
def long_index(tmp_path_factory):
    book = Workbook()
    for row in range(1, 3001):
        book.active.append([f"Revenue {row}", row, f"=B{row}*2"])
    return _index_of(book, tmp_path_factory.mktemp("graph-page-long"))


@pytest.mark.parametrize("query", ["Revenue", "nothing holds this", None])
@pytest.mark.parametrize("asked", [0, 1, 3])
def test_a_page_nobody_wants_any_more_stops_and_frees_its_file(
    tmp_path, long_index, query, asked
):
    index = tmp_path / "index.sqlite"
    index.write_bytes(long_index.read_bytes())
    calls = iter(range(1_000_000))

    with pytest.raises(lazy_store.ReadStoppedError):
        graph_page(
            index, query=query, offset=5_000, stopped=lambda: next(calls) >= asked
        )
    # Windows refuses to replace a file that is still open.
    other = tmp_path / "next.sqlite"
    other.write_bytes(index.read_bytes())
    os.replace(other, index)
