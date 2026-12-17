"""The report of ``linexcel analyze``: what its reader finds in the file.

Everything but the drawing of the lineage is written by Python, so these tests
read the document. ``test_viewer_browser.py`` drives it in a browser.
"""

import io
import re

import pytest
from openpyxl import Workbook
from report_helpers import lineage, part, record, text_of
from test_external import _link, linked_workbook

from linexcel import ExecutionPolicy, LineageResult, analyze
from linexcel.analyzer import analyze_workbook
from linexcel.i18n import LANGUAGES, UI_STRINGS
from linexcel.viewer import render_html, wrap_iframe

EN = UI_STRINGS["en"]


def graph_of(data, **options):
    return analyze_workbook(data, execution=ExecutionPolicy(isolated=False), **options)[
        "graph"
    ]


def one(**fields):
    """A graph of one formula, calculated, with what a test changes."""
    node = {
        "id": "c:S!A1",
        "kind": "cell",
        "label": "S!A1",
        "sheet": "S",
        "addr": "A1",
        "formula": "=B1",
        "value": 1,
        "valueSource": "engine",
        "cachedValue": 1,
        "cachedAgreement": "same",
        **fields,
    }
    return {"nodes": [node], "edges": [], "meta": {}}


def said(graph, language="en", node="c:S!A1"):
    return record(render_html(graph, language=language), node)


# Both results --------------------------------------------------------------------


def test_the_first_screen_says_which_cells_differ_by_how_much_and_why():
    from conftest import build_discrepancy_workbook

    graph = graph_of(build_discrepancy_workbook())
    table = part(render_html(graph, language="en"), "discrepancies")
    assert re.match(r"\d+ of \d+ cells differ from the saved result", table)
    for words in ("Expected (saved)", "Computed (Linexcel)", "Differs from the cache"):
        assert words in table
    listed = re.findall(r"^Board!\w+$", table, re.M)
    differing = [
        node["addr"]
        for node in graph["nodes"]
        if node.get("cachedAgreement") == "differ"
    ]
    assert differing
    assert {f"Board!{addr}" for addr in differing} <= set(listed)


def test_a_difference_names_the_cell_it_starts_at():
    cell = one()["nodes"][0]
    graph = {
        "nodes": [
            cell | {"value": 5, "cachedAgreement": "differ"},
            cell
            | {"id": "c:S!A2", "label": "S!A2", "addr": "A2", "value": 10}
            | {"cachedAgreement": "differ"},
        ],
        "edges": [{"source": "c:S!A1", "target": "c:S!A2", "kind": "dep"}],
        "meta": {},
    }
    document = render_html(graph)
    assert "Nothing it reads differs" in record(document, "c:S!A1")
    assert "Starts at S!A1." in record(document, "c:S!A2")


def test_copies_that_were_not_compared_are_not_called_equal():
    """Five of a hundred copies were: the difference may come from another."""
    samples = [
        {"addr": f"A{row}", "value": 1, "cachedValue": 1, "cachedAgreement": "same"}
        | {"valueSource": "engine"}
        for row in (1, 100)
    ]
    cell = one()["nodes"][0]
    graph = {
        "nodes": [
            cell
            | {"id": "g", "kind": "group", "count": 100, "bbox": "A1:A100"}
            | {"samples": samples},
            cell
            | {"id": "total", "addr": "B1", "value": 5, "cachedAgreement": "differ"},
        ],
        "edges": [{"source": "g", "target": "total", "kind": "dep"}],
        "meta": {},
    }
    document = render_html(graph)
    assert "1 of its sources was not compared in full" in record(document, "total")
    assert "linexcel risks --kind stale" in part(document, "discrepancies")


@pytest.mark.parametrize(
    "fields,pill,absent",
    [
        ({}, "Matches the cache", "Differs"),
        (
            {"value": 2, "cachedAgreement": "differ"},
            "Differs from the cache",
            "Matches",
        ),
        ({"cachedValue": None, "cachedAgreement": None}, "No saved value", "Matches"),
        ({"valueSource": "volatile"}, "Volatile formula · not compared", "Matches"),
        ({"valueSource": "file"}, "Not calculated", "Matches"),
        (
            {"valueSource": "file", "notCalculated": "S!A1: why"},
            "Cannot be calculated",
            "Matches",
        ),
    ],
)
def test_a_verdict_never_claims_a_comparison_that_was_not_made(fields, pill, absent):
    text = said(one(**fields))
    assert pill in text
    assert absent not in text


def test_both_results_are_shown_even_when_one_is_missing():
    text = said(one(value=816, cachedValue=None, cachedAgreement=None))
    assert EN["value_col_file"] in text and EN["value_col_calc"] in text
    assert "816" in text and "Not saved" in text
    kept = said(one(valueSource="volatile", value=45000, cachedValue=45000))
    calculated = kept.split(EN["value_col_calc"])[1]
    assert "45000" not in calculated.split("\n")[1], "a kept value is no calculation"


def test_numbers_are_written_in_the_format_of_the_workbook():
    book = Workbook()
    sheet = book.active
    sheet["A1"], sheet["B1"] = 70_728_469.494, "=A1*1"
    sheet["B1"].number_format = '"$"#,##0.00'
    raw = io.BytesIO()
    book.save(raw)
    text = said(graph_of(raw.getvalue()), node="c:Sheet!B1")
    assert "$70,728,469.49" in text


def test_a_difference_of_separators_is_no_claim_of_equality():
    text = said(one(value="6.7 €", cachedValue="6,7 €", cachedAgreement="format"))
    assert EN["value_match_format"] in text


def test_a_group_shows_each_sampled_cell_and_how_many_it_stands_for():
    samples = [
        {"addr": "A1", "value": 1, "cachedValue": 1, "cachedAgreement": "same"}
        | {"valueSource": "engine"},
        {"addr": "A50", "value": 2, "cachedValue": 9, "cachedAgreement": "differ"}
        | {"valueSource": "engine", "label": "Late row"},
        {"addr": "A99", "value": 3, "cachedValue": 3, "valueSource": "file"}
        | {"notCalculated": "S!A99: External workbook was not supplied: Rates.xlsx"},
    ]
    graph = one(kind="group", count=100, bbox="A1:A100", samples=samples, r1c1="RC[1]")
    document = render_html(graph)
    text = record(document, "c:S!A1")
    assert "Compared sample cells: 2 / 3" in text
    assert "3 cells sampled out of 100." in text
    assert "RC[1]" in text and "Stretched pattern over 100 cells (A1:A100)." in text
    assert "not supplied: Rates.xlsx" in text
    node = lineage(document)["nodes"]["c:S!A1"]
    assert node["state"] == "different", "one sampled cell that drifted marks the node"
    assert re.search(r'data-verdict="different"><th scope="row">A50<', node["record"])
    table = part(document, "discrepancies")
    assert "S!A50" in table and "Late row" in table
    assert "S!A99" in table


# Dates ---------------------------------------------------------------------------

MOMENTS = [
    (46054.75, "2026-02-01", "2026-02-01 18:00:00"),
    (46054.5 + 0.123 / 86400, "2026-02-01", "2026-02-01 12:00:00.123"),
    (46054, "2026-02-01", "2026-02-01"),
    (46055 - 0.0004 / 86400, "2026-02-01", "2026-02-02"),
    (46055 - 0.001 / 86400, "2026-02-01", "2026-02-01 23:59:59.999"),
    (0.5, "12:00:00", "12:00:00"),
    (60 - 0.0004 / 86400, "1900-02-28", "1900-02-29"),
]


@pytest.mark.parametrize("value,date,expected", MOMENTS)
@pytest.mark.parametrize("group", [False, True])
def test_a_date_keeps_its_time_and_its_rounding(value, date, expected, group):
    names = ("date", "source") if group else ("valueDate", "valueSource")
    cell = {
        "addr": "A1",
        "value": value,
        names[0]: date,
        names[1]: "engine",
        "cachedValue": "2026-02-01 12:00:00",
        "cachedAgreement": "differ",
    }
    graph = one(**cell)
    if group:
        graph = one(kind="group", count=2, samples=[cell, cell | {"addr": "A2"}])
    document = render_html(graph)
    lines = record(document, "c:S!A1").split("\n")
    assert expected in lines or f"{expected} Differs from the cache" in lines
    shown = lineage(document)["nodes"]["c:S!A1"]["value"]
    assert shown.removesuffix(" …") == expected, "the card of the graph says the same"


@pytest.mark.parametrize("epoch_1904", [False, True])
@pytest.mark.parametrize(
    "serial,expected_1900,expected_1904",
    [
        (1 - 0.25 / 86_400_000, "1900-01-01", "1904-01-02"),
        (1.5, "1900-01-01 12:00:00", "1904-01-02 12:00:00"),
        (-2.25, "1899-12-27 18:00:00", "1903-12-29 18:00:00"),
        (61 - 0.25 / 86_400_000, "1900-03-01", "1904-03-02"),
    ],
)
def test_the_calendar_of_the_workbook_dates_a_calculated_moment(
    epoch_1904, serial, expected_1900, expected_1904
):
    from test_negative_date_cache import workbook_bytes

    data = workbook_bytes(epoch_1904, serial, "yyyy-mm-dd hh:mm:ss.000")
    graph = graph_of(data)
    node = next(n for n in graph["nodes"] if n.get("addr") == "B1")
    document = render_html(graph)
    expected = expected_1904 if epoch_1904 else expected_1900
    assert lineage(document)["nodes"][node["id"]]["value"] == expected


@pytest.mark.parametrize(
    "value,cached,agree",
    [
        (46054.75, "2026-02-01", False),
        (46054.75, "2026-02-01T18:00:00", True),
        (46054, "2026-02-01 00:00:00.000000", True),
        (46054.5 + 0.123 / 86400, "2026-02-01 12:00:00.123000", True),
        (1, 1, True),
        (1, 2, False),
    ],
)
def test_a_graph_of_an_older_version_still_gets_a_verdict(value, cached, agree):
    date = "2026-02-01" if isinstance(cached, str) else None
    graph = one(value=value, cachedValue=cached, valueDate=date)
    del graph["nodes"][0]["cachedAgreement"]
    text = said(graph)
    assert ("Matches the cache" in text) is agree
    assert ("Differs from the cache" in text) is not agree


# Why, in the language of the report -------------------------------------------------


@pytest.fixture(scope="module")
def unsupplied():
    return graph_of(
        linked_workbook(
            {"A1": "='[1]Data'!Z9", "A2": "=A1*2"}, [_link("Rates.xlsx", "Data")]
        )
    )


@pytest.mark.parametrize(
    "language,reason",
    [
        ("en", "External workbook was not supplied: Rates.xlsx"),
        ("fr", "le classeur Rates.xlsx n’a pas été fourni."),
    ],
)
def test_a_refusal_is_explained_in_the_language_of_the_report(
    unsupplied, language, reason
):
    document = render_html(unsupplied, language=language)
    assert reason in record(document, "c:S!A2")
    assert reason in part(document, "discrepancies")
    if language == "fr":
        table = part(document, "discrepancies")
        assert "not supplied" not in table


@pytest.mark.parametrize("language", ["en", "fr"])
def test_a_result_resting_on_kept_values_names_their_workbook(language):
    graph = graph_of(
        linked_workbook(
            {"A1": "='[1]Data'!B1+1", "A2": "=A1*2", "A3": "=1+1"},
            [_link("Rates <b>.xlsx", "Data", {"B1": 7})],
        )
    )
    document = render_html(graph, language=language)
    words = {
        "en": "the values Excel kept of",
        "fr": "les valeurs qu’Excel a gardées de",
    }
    assert f"{words[language]} Rates <b>.xlsx" in record(document, "c:S!A2")
    assert "Rates" not in record(document, "c:S!A3").split("\n")[-1]
    assert "Rates <b>.xlsx" in part(document, "workbooks")
    assert "<b>.xlsx" not in document


def test_a_stale_total_beside_a_link_is_among_the_discrepancies():
    from test_kept_links import model

    document = render_html(graph_of(model()))
    nodes = lineage(document)["nodes"].values()
    assert [n["id"] for n in nodes if n["state"] == "different"] == ["c:S!C16"]
    assert "Rates.xlsx" in record(document, "c:S!C16")
    assert "S!C16" in part(document, "discrepancies")


@pytest.mark.parametrize("language", LANGUAGES)
def test_an_engine_reading_is_not_called_a_recalculation(language):
    words = UI_STRINGS[language]
    place = {"id": "i:S!A1", "kind": "input", "label": "S!A1", "sheet": "S"}
    name = {"id": "n:Rate", "kind": "name", "label": "Rate", "targets": ["S!A1"]}
    read = {"value": 5000, "valueSource": "engine", "cachedValue": 5000}
    graph = {"nodes": [place | read, name | read], "edges": [], "meta": {}}
    document = render_html(graph, language=language)
    for node in ("i:S!A1", "n:Rate"):
        text = record(document, node)
        assert words["value_col_read"] in text and "5000" in text
        assert words["value_engine_read_desc"] in text
        assert words["value_col_calc"] not in text.split("\n")


# What a node is made of -------------------------------------------------------------


def test_source_and_canonical_formulas_stand_apart_when_they_differ():
    text = said(one(sourceFormula="=+b1", canonicalFormula="=B1", formula="=B1"))
    assert text.index(EN["source_formula"]) < text.index("=+b1")
    assert text.index(EN["canonical_formula"]) < text.index("=B1")
    assert EN["canonical_formula"] not in said(one(sourceFormula="=B1"))
    assert EN["source_formula_missing"] in said(one(sourceFormula=None))


def test_a_formula_is_the_same_text_once_its_parts_are_told_apart():
    from linexcel.report_table import formula_html

    for formula in (
        '=IF(A1>1,"a ""quoted"" <b>",SUM(\'My sheet\'!$B$2:C9))',
        "=LET(x, 2, x*#REF!A1) ",
        "=@Table1[[#This Row],[Net €]]",
        "=(",
        "=1 + 2",
    ):
        shown = formula_html(formula)
        assert "<b>" not in shown.replace('<b class="tok-fn">', "")
        assert text_of(f"<pre>{shown}</pre>") == " ".join(formula.split())


@pytest.mark.parametrize(
    "value,evaluated,shown",
    [
        ("#VALUE!", True, "#VALUE!"),
        ({"type": "Error", "kind": "Div"}, True, "#DIV/0!"),
        (None, False, EN["not_evaluated"]),
    ],
)
def test_each_step_says_what_it_reads_and_gives(value, evaluated, shown):
    steps = {
        "label": "SUM",
        "expr": 'SUM(A1:A9, "x")',
        "value": value,
        "evaluated": evaluated,
        "inputs": [
            {"ref": "A1:A9", "value": {"range": "S!A1:A9", "n": 9000}},
            {"ref": "B1", "value": 46054, "date": "2026-02-01"},
            {"literal": "x"},
        ],
        "children": [],
    }
    document = render_html(one(steps=steps))
    text = record(document, "c:S!A1")
    assert f'{EN["final_result"]} SUM(A1:A9, "x") {shown}' in text
    assert "A1:A9 = S!A1:A9 (9,000 cells)" in text
    assert "B1 = 2026-02-01" in text
    assert '"x"' in text.split("\n")
    marked = 'class="is-error"' in lineage(document)["nodes"]["c:S!A1"]["record"]
    assert marked is shown.startswith("#")


def test_a_result_of_an_array_shows_its_owner_and_both_readings():
    from test_batch_source_regions import dynamic_array_package

    document = render_html(graph_of(dynamic_array_package(), targets=["Sheet!A2"]))
    (found,) = [
        node
        for node in lineage(document)["nodes"].values()
        if node["name"] == "Sheet!A2"
    ]
    assert found["kindLabel"] == EN["kind_array_result"]
    text = text_of(found["record"])
    file, _, calculated = text.partition(EN["value_col_calc"])
    assert "999" in file and "3" in calculated.split("\n")
    assert found["state"] == "different"
    sources = [e[0] for e in lineage(document)["edges"] if e[1] == found["id"]]
    assert any("Sheet!A1" in source for source in sources)


def test_several_results_of_an_array_are_listed_not_called_uncalculated():
    values = [{"addr": f"A{n}", "value": n, "source": "engine"} for n in (2, 3)]
    wide = {"id": "w", "kind": "array_result", "label": "S!A2:A3", "sheet": "S"}
    wide |= {"addr": "A2:A3", "count": 2, "values": values}
    document = render_html({"nodes": [wide], "edges": [], "meta": {}})
    assert "A2 = 2\nA3 = 3" in record(document, "w")
    assert "Not calculated" not in text_of(document)


def test_inputs_and_names_show_plain_values_and_dates():
    values = [
        {"addr": "A1", "value": 46054.75, "date": "2026-02-01"},
        {"addr": "A2", "value": 0.5, "date": "12:00:00"},
        {"addr": "A3", "value": 0},
        {"addr": "A4", "value": False},
        {"addr": "A5", "value": None},
    ]
    graph = {
        "nodes": [
            {"id": "i", "kind": "input", "label": "S!A1:A9", "sheet": "S"}
            | {"count": 9, "values": values},
            {"id": "n", "kind": "name", "label": "When", "targets": ["S!A1"]}
            | {"value": 46054.75, "valueDate": "2026-02-01", "valueSource": "file"},
        ],
        "edges": [],
        "meta": {},
    }
    document = render_html(graph)
    lines = record(document, "i").split("\n")
    for line in (
        "A1 = 2026-02-01 18:00:00",
        "A2 = 12:00:00",
        "A3 = 0",
        "A4 = FALSE",
        "A5 = —",
        "and 4 more cells",
    ):
        assert line in lines
    assert "S!A1" in record(document, "n") and "18:00:00" in record(document, "n")


def test_macros_show_their_source_and_that_nothing_ran():
    from pathlib import Path

    path = Path(__file__).parent / "fixtures/macros.xlsm"
    document = analyze(path).to_html()
    macros = [n for n in lineage(document)["nodes"].values() if n["kind"] == "vba"]
    assert macros
    text = text_of(macros[0]["record"])
    assert EN["vba_static_source"] in text
    assert "Sub" in text or "Function" in text
    assert "VBA" in text_of(document).split("\n")[3], "the header counts them"


def test_a_query_shows_its_source_and_names_what_it_did_not_read():
    query = {
        "id": "q",
        "kind": "query",
        "label": "Import source",
        "code": 'let Source = File.Contents("data.csv") in Source',
        "sources": [
            {"kind": "file", "target": "data.csv", "function": "File.Contents"}
        ],
    }
    loaded = query | {"id": "t", "loadedTo": [{"sheet": "My sheet", "ref": "A1:B9"}]}
    loaded["sources"] = [{"kind": "table", "target": "T", "function": "Excel"}]
    document = render_html({"nodes": [query, loaded], "edges": [], "meta": {}})
    text = record(document, "q")
    assert 'File.Contents("data.csv")' in text
    assert EN["query_not_loaded"] in text and EN["query_reads_hint"] in text
    text = record(document, "t")
    assert "Loaded into 'My sheet'!A1:B9" in text
    assert EN["query_reads_hint"] not in text


def test_a_known_engine_limit_is_said_on_the_nodes_it_reaches_only():
    graph = one(
        verification="unverified_engine_semantics",
        semanticRisks=[{"feature": "<img onerror=alert(1)>", "origin": "dependency"}],
        doc="## An explanation",
    )
    graph["nodes"].append(graph["nodes"][0] | {"id": "b", "verification": None})
    document = render_html(graph)
    text = record(document, "c:S!A1")
    assert text.index("Potentially affected") < text.index("An explanation")
    assert "not independently verified" in text
    assert "<img onerror" not in document
    assert "Potentially affected" not in record(document, "b")


def test_external_workbooks_say_how_far_each_was_followed():
    books = [
        {"name": "A.xlsx", "path": "../A.xlsx", "read": "folder", "file": "A.xlsx"},
        {"name": "B.xlsx", "path": "B.xlsx", "read": "cache"},
        {"name": "C.xlsx", "read": "none"},
    ]
    document = render_html(one(externalBooks=books))
    for text in (record(document, "c:S!A1"), part(document, "workbooks")):
        for book in books:
            assert book["name"] in text
            assert EN[f"external_read_{book['read']}"] in text
        assert "--refs-dir" in text
    unread = one(kind="opaque", externalBooks=[books[2]], valueSource=None, value=None)
    node = lineage(render_html(unread))["nodes"]["c:S!A1"]
    assert node["outside"] and node["kindLabel"] == EN["external_unresolved"]


# The sheets and the images ----------------------------------------------------------

IMAGE = "data:image/png;base64,aW1hZ2U="


def sheets(*names, **meta):
    context = {
        "sheets": [
            {
                "name": name,
                "visibility": "veryHidden" if name == "Old" else "visible",
                "dimensions": {"rows": 12, "columns": 3},
                "preview_range": "A1:B1",
                "preview": [{"row": 1, "values": [f"In {name}", 2]}],
                "hidden_columns": ["B"],
                "freeze_panes": "A2",
                "merged_ranges": ["C1:D1"],
                "comments": [{"cell": "A1", "author": "Ana", "text": f"Note {name}"}],
            }
            for name in names
        ]
    }
    context["sheets"][0] |= meta.pop("first", {})
    context |= meta.pop("context", {})
    return one(sheet=names[0]) | {"meta": {"workbookContext": context, **meta}}


def test_each_sheet_shows_its_layout_comments_and_first_cells():
    document = render_html(sheets("S", "Old"))
    text = part(document, "sheets")
    for words in (
        "12 rows × 3 columns",
        "Visibility: very hidden",
        "Freeze panes: A2",
        "Hidden columns: B",
        "Merged ranges: C1:D1",
        "Comments (1)",
        "Note Old",
        "Cell preview — A1:B1",
        "In Old",
    ):
        assert words in text, words
    assert "veryHidden" not in text
    assert 'class="is-hidden" title="Hidden columns">B<' in document


def test_a_warning_stays_with_the_sheet_it_names():
    warnings = ["Comments of 'Old' were not read: <img src=x>", "Styles were dropped"]
    document = render_html(
        sheets("S", "Old", context={"warnings": warnings}, first={"warnings": ["Mine"]})
    )
    first, last = document.split('id="sheet-1"')
    first = first.split('id="sheet-0"')[1]
    assert "Styles were dropped" in first and "Mine" in first
    assert "were not read" not in first
    assert "were not read: &lt;img" in last and "Mine" not in last


def test_an_image_stands_under_its_sheet_with_what_a_model_read_there():
    document = render_html(
        sheets(
            "S",
            screenshots={"S": [IMAGE], "Chart1": [IMAGE, IMAGE]},
            screenshotDocs={"S": "Blue **inputs**.", "Chart1": "A bar chart."},
        )
    )
    text = part(document, "sheets")
    assert text.index("Rendered sheet") < text.index("Blue inputs.")
    assert EN["ai_vision"] in text
    # A chart sheet has no cells: its image is not lost for it.
    pages = part(document, "pages")
    assert "Chart1 — Page 1" in pages and "A bar chart." in pages
    assert document.count(f'src="{IMAGE}"') == 3


def test_pages_keep_the_description_made_for_them():
    document = render_html(
        sheets(
            "S",
            screenshots=[IMAGE, "shots/finance-02.png"],
            screenshotNames=["finance-01", None],
            screenshotDocs={
                "finance-02": "Second page.",
                "old-page": "**Lost** image.",
            },
        )
    )
    pages = part(document, "pages")
    assert pages.index("Page 2") < pages.index("Second page.")
    assert pages.index("old-page") < pages.index("Lost image.")
    assert "Second page." not in pages.split("Page 2")[0]
    assert 'src="shots/finance-02.png"' in document


def test_without_sheets_or_images_the_page_promises_none():
    document = render_html(one())
    for anchor in ("sheets", "pages", "overview", "workbooks"):
        assert f'href="#{anchor}"' not in document and not part(document, anchor)


# Notices and coverage ----------------------------------------------------------------


@pytest.mark.parametrize("language", ["en", "fr"])
def test_an_analysis_cut_short_says_so_first_and_how_to_go_on(language):
    graph = {"nodes": [], "edges": [], "meta": {"stats": {"totalFormulas": None}}}
    graph["meta"]["execution"] = {
        "status": "timed_out",
        "error": {
            "message": "The time allowed ran out. <b>",
            "retry": ["linexcel", "analyze", "my book.xlsx", "--seconds", "900"],
        },
    }
    document = render_html(graph, language=language)
    text = text_of(document)
    words = {
        "en": "Analysis interrupted: Time limit. Results are incomplete.",
        "fr": "Analyse interrompue : Limite de temps. Les résultats sont incomplets.",
    }
    assert words[language] in text
    assert "linexcel analyze 'my book.xlsx' --seconds 900" in text
    assert "ran out. <b>" in text and "<b>" not in document.split("<script")[0]
    assert "— form" in text, "an unknown count of formulas is not zero"
    assert UI_STRINGS[language]["graph_empty"] in part(document, "explorer")


def test_coverage_counts_each_verdict_and_lists_what_was_left_out():
    graph = one(value=2, cachedAgreement="differ")
    graph["meta"] = {
        "warnings": ["Trace incomplete: <source> omitted"],
        "sourceSha256": "ab" * 32,
        "stats": {"totalFormulas": 12_000},
    }
    text = part(render_html(graph), "coverage")
    assert "Differs from the cache\n1" in text
    assert "12,000 formulas" in text
    assert "Trace incomplete: <source> omitted" in text
    assert "do not say that the analysis is complete" in text
    assert "ab" * 32 in text


def test_the_table_says_how_many_cells_it_leaves_to_the_lineage():
    cell = one(value=2, cachedAgreement="differ")["nodes"][0]
    nodes = [cell | {"id": f"c:S!A{n}", "addr": f"A{n}"} for n in range(1, 61)]
    table = part(
        render_html({"nodes": nodes, "edges": [], "meta": {}}), "discrepancies"
    )
    assert table.startswith("60 of 60 cells differ from the saved result")
    assert "10 more cells are not listed here; Lineage shows them." in table
    assert len(re.findall(r"^S!A\d+$", table, re.M)) == 50


def fan(differing, missing=0):
    """``S!A1`` differs, and feeds cells that differ, after cells never saved."""
    cell = one(value=2, cachedAgreement="differ")["nodes"][0]
    unsaved = {"cachedValue": None, "cachedAgreement": None}
    nodes = [cell | {"id": "root"}]
    nodes += [
        cell | unsaved | {"id": f"m{n}", "addr": f"M{n}"} for n in range(1, missing + 1)
    ]
    nodes += [cell | {"id": f"d{n}", "addr": f"D{n}"} for n in range(1, differing + 1)]
    edges = [{"source": "root", "target": n["id"], "kind": "dep"} for n in nodes[1:]]
    return render_html({"nodes": nodes, "edges": edges, "meta": {}})


def test_the_table_does_not_use_up_the_explanations_of_the_records():
    document = fan(differing=350)
    told = [record(document, f"d{n}") for n in range(1, 351)]
    assert all("Starts at S!A1." in text for text in told)


def test_cells_never_saved_do_not_take_the_place_of_those_that_differ():
    document = fan(differing=10, missing=400)
    for n in range(1, 11):
        assert "Starts at S!A1." in record(document, f"d{n}")
    for n in (1, 400):
        text = record(document, f"m{n}")
        assert "It depends on S!A1, whose saved result differs." in text


@pytest.mark.parametrize("language", ["en", "fr"])
def test_a_difference_not_followed_to_its_start_says_so(language):
    """A chain of 4,000: following each to its start would never end."""
    cell = one(value=2, cachedAgreement="differ")["nodes"][0]
    nodes = [cell | {"id": f"c{n}", "addr": f"A{n}"} for n in range(1, 4001)]
    edges = [
        {"source": f"c{n}", "target": f"c{n + 1}", "kind": "dep"}
        for n in range(1, 4000)
    ]
    loop = [cell | {"id": f"l{n}", "addr": f"B{n}"} for n in (1, 2)]
    edges += [{"source": "l1", "target": "l2"}, {"source": "l2", "target": "l1"}]
    graph = {"nodes": [*loop, *nodes], "edges": edges, "meta": {}}
    document = render_html(graph, language=language)
    cut = {"en": "was not followed to the end", "fr": "n’a pas été suivi jusqu’au bout"}
    starts = {"en": "Starts at S!A1.", "fr": "L’écart commence en S!A1."}
    assert starts[language] in record(document, "c50")
    assert cut[language] in record(document, "c4000")
    assert cut[language] not in record(document, "c50")
    # Cells that differ in a circle have no start: nothing was cut there.
    assert cut[language] not in record(document, "l1")
    nodes = lineage(document)["nodes"].values()
    left = sum(cut[language] in text_of(node["record"]) for node in nodes)
    note = {"en": "not followed to where", "fr": "jusqu’à l’origine d’un écart"}
    (said,) = [
        line
        for line in part(document, "coverage").split("\n")
        if note[language] in line
    ]
    counted = re.search(r": ([\d, ]+)\.", said)[1]
    assert int(re.sub(r"\D", "", counted)) == left > 1000
    assert note["en"] not in part(fan(differing=350), "coverage")


def test_nothing_compared_is_not_called_no_discrepancy():
    table = part(render_html(one(valueSource="file")), "discrepancies")
    assert table.startswith("No cell was compared")
    assert part(render_html(one()), "discrepancies").startswith("No discrepancy found")


# The file -----------------------------------------------------------------------------


def test_the_file_is_whole_and_asks_for_nothing():
    document = render_html(one())
    assert document.startswith("<!doctype html>")
    assert "default-src 'none'" in document
    assert not re.search(
        r'<(?:script|link|img|iframe)[^>]+(?:src|href)="http', document
    )


def test_a_page_of_its_own_can_hold_the_report():
    body = render_html(one(), full_document=False)
    assert body.startswith("<style>")
    assert "<html" not in body.split("<script")[0]
    assert 'id="lineage-data"' in body


def test_a_notebook_shows_the_report_in_a_frame_of_its_own():
    import base64

    frame = wrap_iframe(render_html(one(), language="fr"))
    assert frame.startswith('<iframe src="data:text/html;base64,')
    assert 'sandbox="allow-scripts"' in frame
    inside = base64.b64decode(frame.split("base64,")[1].split('"')[0]).decode()
    assert "Rapport de lignage" in inside


@pytest.mark.parametrize("language", LANGUAGES)
def test_the_whole_page_is_in_the_language_asked(language):
    document = render_html(sheets("S", workbookDoc="Words."), language=language)
    assert f'<html lang="{language}">' in document
    text = text_of(document)
    for key in ("overview", "sheets_tab", "coverage_title", "precedents"):
        assert UI_STRINGS[language][key] in text + str(lineage(document)["words"])
    if language != "en":
        for english in ("Discrepancies", "Matches the cache", "Analysis coverage"):
            assert english not in text


def test_a_result_without_its_workbook_still_gives_a_report():
    document = LineageResult(graph=one()).to_html()
    assert "Matches the cache" in text_of(document)
    assert not part(document, "sheets")
