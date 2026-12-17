"""Engine input reads and name resolution must not claim formula recalculation."""

from pathlib import Path

import pytest
from test_viewer_browser import browser as browser

from linexcel.i18n import LANGUAGES, UI_STRINGS
from linexcel.viewer import render_html


def value_graph():
    nodes = [
        {
            "id": "input",
            "kind": "input",
            "value": 5000,
            "cachedValue": 5000,
        },
        {
            "id": "name",
            "kind": "name",
            "targets": ["Params!C4"],
            "value": 5000,
            "cachedValue": 5000,
        },
        {"id": "input-no-cache", "kind": "input", "value": 5000},
        {
            "id": "name-no-cache",
            "kind": "name",
            "targets": ["Params!C4"],
            "value": 5000,
        },
        {"id": "input-unavailable", "kind": "input", "value": None},
        {
            "id": "input-different",
            "kind": "input",
            "value": 5000,
            "cachedValue": 4000,
        },
        {
            "id": "input-samples",
            "kind": "input",
            "value": 5000,
            "samples": [
                {
                    "addr": "C4",
                    "value": 5000,
                    "cachedValue": 5000,
                    "source": "engine",
                },
                {
                    "addr": "C5",
                    "value": 4000,
                    "source": "engine",
                },
            ],
        },
        {
            "id": "formula",
            "kind": "cell",
            "formula": "=2+3",
            "value": 5,
            "cachedValue": 5,
        },
        {
            "id": "formula-name",
            "kind": "name",
            "targets": ["Params!C4"],
            "formula": "=2+3",
            "value": 5,
            "cachedValue": 5,
        },
        {
            "id": "formula-samples",
            "kind": "group",
            "formula": "=B1*2",
            "count": 3,
            "samples": [
                {
                    "addr": "A1",
                    "value": 4,
                    "cachedValue": 4,
                    "valueSource": "engine",
                },
                {"addr": "A2", "value": 6, "valueSource": "engine"},
            ],
            "value": 4,
        },
    ]
    for node in nodes:
        node.update(label=node["id"], sheet="Params", valueSource="engine")
    return {
        "nodes": nodes,
        "edges": [],
        "meta": {"stats": {"totalFormulas": 3, "totalNodes": len(nodes)}},
    }


def open_values(browser, tmp_path, language, *, width=1440, fallback=False, graph=None):
    page = browser.new_page(viewport={"width": width, "height": 900})
    errors = []
    page.on("pageerror", lambda error: errors.append(str(error)))
    html = render_html(graph or value_graph(), language=language)
    if fallback:
        html = html.replace(
            "function boot() {", "function boot() { window.cytoscape = undefined;"
        )
    path = Path(tmp_path) / f"values-{language}-{width}-{fallback}.html"
    path.write_text(html, encoding="utf-8")
    page.goto(path.as_uri())
    if fallback:
        page.locator(".lin-fallback-list button").first.wait_for()
    else:
        page.wait_for_function("document.querySelector('#lin-cy')._cyreg?.cy != null")
    return page, errors


def select(page, node_id, *, fallback):
    if fallback:
        page.locator(f'.lin-fallback-list button[data-node-id="{node_id}"]').click()
    else:
        page.evaluate(
            "id => { document.querySelector('#lin-cy')._cyreg.cy"
            ".getElementById(id).emit('tap'); }",
            node_id,
        )
    page.locator("#lin-panel .lin-vcard").first.wait_for()
    return page.locator("#lin-panel")


@pytest.mark.parametrize("language", LANGUAGES)
def test_input_and_name_readings_keep_their_provenance_in_every_language(
    browser, tmp_path, language
):
    page, errors = open_values(browser, tmp_path, language, fallback=True)
    text = UI_STRINGS[language]
    try:
        for node_id in ["input", "name"]:
            panel = select(page, node_id, fallback=True)
            assert (
                panel.locator(".lin-verdict").inner_text() == text["value_read_match"]
            )
            assert text["value_col_read"] in panel.text_content()
            assert text["value_engine_read_desc"] in panel.text_content()
            assert text["value_col_calc"] not in panel.text_content()
            assert text["value_match"] not in panel.text_content()
        for node_id in ["input-no-cache", "name-no-cache"]:
            panel = select(page, node_id, fallback=True)
            assert not panel.locator(".lin-verdict").count()
            assert text["value_col_read"] in panel.text_content()
            assert text["value_read_no_cache_desc"] in panel.text_content()
            assert text["value_no_cache_desc"] not in panel.text_content()
        panel = select(page, "input-unavailable", fallback=True)
        assert text["coverage_unavailable"] in panel.text_content()
        assert text["value_not_recalc"] not in panel.text_content()
        panel = select(page, "input-different", fallback=True)
        assert panel.locator(".lin-verdict").inner_text() == text["value_read_mismatch"]
        assert panel.locator(".lin-vcard.is-diff").count() == 1
        panel = select(page, "input-samples", fallback=True)
        assert (
            text["value_col_read"] in panel.locator(".lin-vtable thead").text_content()
        )
        assert text["value_col_calc"] not in panel.text_content()
        assert panel.locator(".lin-comparison-scope").inner_text() == text[
            "value_sample_scope"
        ].format(compared=1, shown=2)
        for node_id in ["formula", "formula-name"]:
            panel = select(page, node_id, fallback=True)
            assert panel.locator(".lin-vcard").count() == 1
            assert panel.locator(".lin-verdict").inner_text() == text["value_match"]
            assert text["value_col_calc"] in panel.text_content()
            assert text["value_col_read"] not in panel.text_content()
            if node_id == "formula-name":
                assert panel.locator("code.lin-formula").all_text_contents() == [
                    "=2+3",
                    "Params!C4",
                ]
        panel = select(page, "formula-samples", fallback=True)
        assert panel.locator(".lin-verdict").inner_text() == text["value_sample_match"]
        assert panel.locator(".lin-comparison-scope").inner_text() == text[
            "value_sample_scope"
        ].format(compared=1, shown=2)
        assert text["sampled_cells"].format(shown=2, count=3) in panel.text_content()
        assert text["value_col_calc"] in panel.text_content()
        assert text["value_col_read"] not in panel.text_content()
        assert text["value_match"] not in panel.text_content()
        assert not errors
    finally:
        page.close()


@pytest.mark.parametrize("language", ["en", "fr"])
@pytest.mark.parametrize("width", [1440])
def test_named_reading_and_formula_keep_distinct_labels_in_the_live_graph(
    browser, tmp_path, language, width
):
    page, errors = open_values(browser, tmp_path, language, width=width)
    text = UI_STRINGS[language]
    try:
        panel = select(page, "name", fallback=False)
        assert text["value_read_match"] in panel.text_content()
        assert text["value_col_read"] in panel.text_content()
        assert text["value_match"] not in panel.text_content()
        for node_id in ["formula", "formula-name"]:
            panel = select(page, node_id, fallback=False)
            assert panel.locator(".lin-vcard").count() == 1
            assert panel.locator(".lin-verdict").inner_text() == text["value_match"]
            assert text["value_col_calc"] in panel.text_content()
            assert text["value_col_read"] not in panel.text_content()
            if node_id == "formula-name":
                assert panel.locator("code.lin-formula").all_text_contents() == [
                    "=2+3",
                    "Params!C4",
                ]
        panel = select(page, "formula-samples", fallback=False)
        assert panel.locator(".lin-verdict").inner_text() == text["value_sample_match"]
        assert panel.locator(".lin-comparison-scope").inner_text() == text[
            "value_sample_scope"
        ].format(compared=1, shown=2)
        assert text["value_match"] not in panel.text_content()
        assert not page.evaluate("document.documentElement.scrollWidth > innerWidth")
        assert not errors
    finally:
        page.close()


@pytest.mark.parametrize("language", LANGUAGES)
def test_a_result_resting_on_kept_values_names_their_workbook(
    browser, tmp_path, language
):
    """Not only beside the link: the cells far from it have the same limit."""
    from test_external import _link, linked_workbook

    from linexcel import ExecutionPolicy
    from linexcel.analyzer import analyze_workbook

    data = linked_workbook(
        {"A1": "='[1]Data'!B1+1", "A2": "=A1*2", "A3": "=1+1"},
        [_link("Rates <b>.xlsx", "Data", {"B1": 7})],
    )
    graph = analyze_workbook(data, execution=ExecutionPolicy(isolated=False))["graph"]
    page, errors = open_values(browser, tmp_path, language, graph=graph)
    try:
        said = UI_STRINGS[language]["value_external_cache_desc"].replace(
            "{books}", "Rates <b>.xlsx"
        )
        for node, kept in {
            "c:S!A2": True,
            "c:S!A3": False,
        }.items():
            panel = select(page, node, fallback=False)
            hints = panel.locator(".lin-hint").all_text_contents()
            assert (said in hints) is kept, (node, hints)
        assert not errors
    finally:
        page.close()


@pytest.mark.parametrize("language", ["en", "fr"])
def test_a_stale_total_beside_a_link_is_shown_as_one(browser, tmp_path, language):
    """In its card, and among the discrepancies: a link does not excuse it."""
    from test_kept_links import model

    from linexcel import ExecutionPolicy
    from linexcel.analyzer import analyze_workbook

    graph = analyze_workbook(model(), execution=ExecutionPolicy(isolated=False))
    page, errors = open_values(browser, tmp_path, language, graph=graph["graph"])
    text = UI_STRINGS[language]
    try:
        panel = select(page, "c:S!C16", fallback=False)
        assert panel.locator(".lin-verdict").inner_text() == text["value_mismatch"]
        assert panel.locator(".lin-vcard.is-diff").count() == 1
        assert "Rates.xlsx" in panel.text_content()
        page.locator("#lin-panel .lin-close").click()
        page.click("#lin-diffs-only")
        shown = page.evaluate(
            "() => document.querySelector('#lin-cy')._cyreg.cy"
            ".nodes(':visible').map(n => n.id())"
        )
        assert shown == ["c:S!C16"]
        assert not errors
    finally:
        page.close()


def test_a_formula_that_is_not_calculated_says_why(browser, tmp_path):
    from test_external import _link, linked_workbook

    from linexcel import ExecutionPolicy
    from linexcel.analyzer import analyze_workbook

    data = linked_workbook(
        {"A1": "='[1]Data'!Z9", "A2": "=A1*2"}, [_link("Rates.xlsx", "Data")]
    )
    graph = analyze_workbook(data, execution=ExecutionPolicy(isolated=False))["graph"]
    page, errors = open_values(browser, tmp_path, "en", graph=graph)
    try:
        panel = select(page, "c:S!A2", fallback=False)
        hints = panel.locator(".lin-hint").all_inner_texts()
        (said,) = [hint for hint in hints if "not supplied: Rates.xlsx" in hint]
        assert said.startswith(UI_STRINGS["en"]["value_not_recalc"])
        assert not errors
    finally:
        page.close()
