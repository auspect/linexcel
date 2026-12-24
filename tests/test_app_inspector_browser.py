"""Behaviour tests for the unified cell inspector and hop-1 step ordering."""

from __future__ import annotations

import importlib.util
import os
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from urllib.parse import parse_qs, urlsplit

import pytest
from graph_test_helpers import (
    NO_HIGHLIGHTS,
    french_words,
    open_cell_list,
    open_graph,
    open_project,
)

playwright = pytest.importorskip("playwright.sync_api")

APP = Path(__file__).parents[1] / "src/linexcel/assets/app.html"


@pytest.fixture(scope="module")
def browser():
    with playwright.sync_playwright() as driver:
        instance = driver.chromium.launch(
            channel=os.environ.get("LINEXCEL_BROWSER_CHANNEL") or None
        )
        yield instance
        instance.close()


def _serve_asset(route) -> bool:
    url = route.request.url
    if url.endswith(("app-graph.js", "app-graph.css")):
        route.fulfill(
            body=(APP.parent / url.rsplit("/", 1)[-1]).read_text(encoding="utf-8"),
            content_type="text/css"
            if url.endswith(".css")
            else "application/javascript",
        )
        return True
    parsed = urlsplit(url)
    if parsed.path in {"/mounted", "/mounted/"}:
        route.fulfill(
            body=APP.read_text(encoding="utf-8"),
            content_type="text/html",
        )
        return True
    return False


def _inject_cached_value(xlsx_path: Path, sheet_xml: str, cell_ref: str, value: str):
    """Write a saved Excel formula cache `<v>` into a worksheet XML part."""
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    ET.register_namespace("", ns)
    with zipfile.ZipFile(xlsx_path, "r") as zin:
        entries = {name: zin.read(name) for name in zin.namelist()}
    root = ET.fromstring(entries[sheet_xml])
    cell = root.find(f".//{{{ns}}}c[@r='{cell_ref}']")
    assert cell is not None, f"Cell {cell_ref} not found in {sheet_xml}"
    val = cell.find(f"{{{ns}}}v")
    if val is None:
        val = ET.SubElement(cell, f"{{{ns}}}v")
    val.text = value
    entries[sheet_xml] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    with zipfile.ZipFile(xlsx_path, "w") as zout:
        for name, data in entries.items():
            zout.writestr(name, data)


def _mount_indexed_workbook(page, xlsx_path: Path, index_path: Path, project_name: str):
    from linexcel.lazy import evaluate_node
    from linexcel.lazy_store import graph_neighborhood, graph_page

    project = {"id": "p1", "name": project_name, "revision": 1}
    tasks: list[dict] = []

    def handle(route):
        if _serve_asset(route):
            return
        url = urlsplit(route.request.url)
        path = url.path.removeprefix("/mounted/api/")
        query = parse_qs(url.query)
        if path == "config":
            body = {}
        elif path == "projects":
            body = {"projects": [project]}
        elif path == "projects/p1":
            body = {"project": project, "graph": graph_page(index_path), "tasks": tasks}
        elif path == "projects/p1/nodes":
            body = graph_page(
                index_path,
                query=query.get("q", [None])[0],
                sheet=query.get("sheet", [None])[0],
                offset=int(query.get("offset", ["0"])[0]),
                limit=int(query.get("limit", ["200"])[0]),
            )
        elif path == "projects/p1/neighborhood":
            body = graph_neighborhood(
                index_path,
                query["nodeId"][0],
                depth=int(query.get("depth", ["1"])[0]),
            )
        elif path == "projects/p1/tasks":
            payload = route.request.post_data_json
            if payload["operation"] == "build_graph":
                route.fulfill(
                    status=409,
                    json={"error": {"message": "Overview unavailable in fixture"}},
                )
                return
            assert payload["operation"] == "evaluate"
            node_id = payload["nodeId"]
            result = evaluate_node(xlsx_path, node_id, index_path=index_path)
            task = {
                "id": f"eval-{len(tasks) + 1}",
                "operation": "evaluate",
                "nodeId": node_id,
                "status": "succeeded",
                "finishedAt": 1765785600,
                "resultAvailable": True,
                "result": result,
            }
            tasks.append(task)
            body = {"task": task}
        elif path.startswith("tasks/"):
            task_id = path.split("/")[1]
            body = {"task": next(t for t in tasks if t["id"] == task_id)}
        elif path.endswith("/highlights"):
            body = NO_HIGHLIGHTS
        else:
            raise AssertionError(f"Unexpected request: {path}")
        route.fulfill(json=body)

    page.route("**/*", handle)


def _assert_unclipped_value_strip(
    root_locator, expected_cache: str, expected_engine: str, expected_verdict: str
):
    values = root_locator.locator(".inspector-values")
    playwright.expect(values).to_be_visible()
    playwright.expect(values).to_contain_text(expected_cache)
    playwright.expect(values).to_contain_text(expected_engine)
    playwright.expect(values).to_contain_text(expected_verdict)
    spans = values.locator(":scope > span")
    assert spans.count() >= 3
    for i in range(spans.count()):
        span = spans.nth(i)
        playwright.expect(span).to_be_visible()
        metrics = span.evaluate(
            """el => {
              const style = getComputedStyle(el);
              return {
                text: el.textContent,
                overflowX: el.scrollWidth - el.clientWidth,
                textOverflow: style.textOverflow,
                whiteSpace: style.whiteSpace,
              };
            }"""
        )
        assert metrics["textOverflow"] != "ellipsis", metrics
        assert metrics["overflowX"] <= 1, metrics


def _build_sales_workbook() -> bytes:
    spec = importlib.util.spec_from_file_location(
        "linexcel_validation_workbooks",
        Path(__file__).resolve().parents[1] / "validation_workbooks.py",
    )
    assert spec and spec.loader
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module.build_sales_workbook()


def test_sales_workbook_inspector_orders_direct_hop_one_sources_first(
    browser, tmp_path
):
    from linexcel.lazy_store import build_index

    xlsx = tmp_path / "fy26_commercial_review.xlsx"
    index = tmp_path / "index.sqlite"
    xlsx.write_bytes(_build_sales_workbook())
    build_index(xlsx, index)

    page = browser.new_page(viewport={"width": 1440, "height": 900})
    errors: list[str] = []
    page.on("pageerror", lambda err: errors.append(str(err)))
    _mount_indexed_workbook(page, xlsx, index, "FY26 Commercial Review")

    direct_sources = {
        "Summary!C8",
        "Summary!C6",
        "name:*:RebateRate",
        "Assumptions!D8",
    }
    # A row spells a defined name as Excel does, not as the index identifies it.
    shown_sources = {
        "RebateRate" if source.startswith("name:") else source
        for source in direct_sources
    }
    try:
        page.goto("http://localhost/mounted/?lang=en")
        open_project(page, "p1")
        open_cell_list(page)
        page.locator("#search").fill("Summary!C10")
        page.locator("[data-node='Summary!C10']").click()

        # Check Nodes tab inspector.
        detail = page.locator("#graph-preview")
        detail.locator("#graph-calculation-steps .step-card").first.wait_for()
        playwright.expect(detail.locator(".graph-reader-heading h3")).to_contain_text(
            "Net Commercial Contribution"
        )
        playwright.expect(detail.locator(".graph-reader-heading h3")).to_contain_text(
            "Summary · C10"
        )
        for target_id in direct_sources:
            playwright.expect(
                detail.locator(
                    f".formula-chips button.formula-chip[data-related='{target_id}']"
                )
            ).to_be_visible()

        detail_step_ids = detail.locator(
            "#graph-calculation-steps .step-card > summary strong"
        ).all_inner_texts()
        assert detail_step_ids[0] == "Summary!C10"
        assert set(detail_step_ids[1:5]) == shown_sources, detail_step_ids[:10]
        assert "Sales!J10" in detail_step_ids
        assert detail_step_ids.index("Sales!J10") >= 5
        assert french_words(detail.inner_text()) == []

        # Check Graph tab unified inspector has identical hop-1 order, label, chips.
        open_graph(page)
        preview = page.locator("#graph-preview")
        preview.locator("#graph-calculation-steps .step-card").first.wait_for()
        playwright.expect(preview.locator(".graph-reader-heading h3")).to_contain_text(
            "Net Commercial Contribution"
        )
        graph_step_ids = preview.locator(
            "#graph-calculation-steps .step-card > summary strong"
        ).all_inner_texts()
        assert graph_step_ids[0] == "Summary!C10"
        assert set(graph_step_ids[1:5]) == shown_sources, graph_step_ids[:10]
        assert "Sales!J10" in graph_step_ids
        assert graph_step_ids.index("Sales!J10") >= 5
        assert french_words(preview.inner_text()) == []

        # Clicking a formula chip jumps directly to that precedent.
        preview.locator(
            ".formula-chips button.formula-chip[data-related='Summary!C8']"
        ).click()
        playwright.expect(preview.locator(".graph-reader-heading h3")).to_contain_text(
            "Summary · C8"
        )
        assert not errors
    finally:
        page.close()


@pytest.mark.parametrize("language", ["en", "fr"])
def test_inspector_keeps_formula_values_verdict_and_chips_visible(
    browser, tmp_path, language
):
    from openpyxl import Workbook

    from linexcel.lazy_store import build_index

    wb = Workbook()
    ws_exec = wb.active
    ws_exec.title = "Exec_Summary"
    ws_exec["A9"] = "Ending Cash Balance"
    ws_exec["B9"] = "=Cashflow!F7"

    ws_cf = wb.create_sheet("Cashflow")
    ws_cf["E7"] = "Net Closing Cash"
    ws_cf["F7"] = 18574926.91

    xlsx = tmp_path / "fy26_cash_mismatch.xlsx"
    index = tmp_path / "index.sqlite"
    wb.save(xlsx)
    _inject_cached_value(xlsx, "xl/worksheets/sheet1.xml", "B9", "12345678")
    build_index(xlsx, index)

    page = browser.new_page(viewport={"width": 1440, "height": 900})
    errors: list[str] = []
    page.on("pageerror", lambda err: errors.append(str(err)))
    _mount_indexed_workbook(page, xlsx, index, "FY26 Cash Review")

    expected_verdict = (
        "Differs from the cache" if language == "en" else "Différent du cache"
    )
    try:
        page.goto(f"http://localhost/mounted/?lang={language}")
        open_project(page, "p1")
        open_cell_list(page)
        page.locator("[data-node='Exec_Summary!B9']").click()

        # 1. Nodes tab unified inspector.
        detail = page.locator("#graph-preview")
        playwright.expect(detail.locator(".graph-reader-heading h3")).to_contain_text(
            "Ending Cash Balance"
        )
        playwright.expect(detail.locator(".graph-reader-heading h3")).to_contain_text(
            "Exec_Summary · B9"
        )
        detail_formula = detail.locator(".graph-reader-heading .formula")
        playwright.expect(detail_formula).to_be_visible()
        playwright.expect(detail_formula).to_have_text("=Cashflow!F7")
        _assert_unclipped_value_strip(
            detail, "12345678", "18574926.91", expected_verdict
        )
        detail_chip = detail.locator(
            ".formula-chips button.formula-chip[data-related='Cashflow!F7']"
        )
        playwright.expect(detail_chip).to_be_visible()

        # 2. Graph tab unified inspector.
        open_graph(page)
        preview = page.locator("#graph-preview")
        playwright.expect(preview).to_be_visible()
        playwright.expect(preview.locator(".graph-reader-heading h3")).to_contain_text(
            "Ending Cash Balance"
        )
        playwright.expect(preview.locator(".graph-reader-heading h3")).to_contain_text(
            "Exec_Summary · B9"
        )
        graph_formula = preview.locator(".graph-reader-heading .formula")
        playwright.expect(graph_formula).to_be_visible()
        assert graph_formula.evaluate("el => getComputedStyle(el).display") != "none"
        playwright.expect(graph_formula).to_have_text("=Cashflow!F7")
        _assert_unclipped_value_strip(
            preview, "12345678", "18574926.91", expected_verdict
        )

        # No horizontal overflow.
        assert page.evaluate("document.documentElement.scrollWidth <= innerWidth")

        # Clickable formula reference chip navigates to Cashflow!F7.
        graph_chip = preview.locator(
            ".formula-chips button.formula-chip[data-related='Cashflow!F7']"
        )
        playwright.expect(graph_chip).to_be_visible()
        graph_chip.click()
        playwright.expect(preview.locator(".graph-reader-heading h3")).to_contain_text(
            "Net Closing Cash"
        )
        playwright.expect(preview.locator(".graph-reader-heading h3")).to_contain_text(
            "Cashflow · F7"
        )
        assert not errors
    finally:
        page.close()


@pytest.mark.parametrize("language", ["en", "fr"])
def test_inspector_names_the_workbook_whose_kept_values_it_used(
    browser, tmp_path, language
):
    from test_external import _link, linked_workbook

    from linexcel.lazy_store import build_index

    xlsx, index = tmp_path / "linked.xlsx", tmp_path / "index.sqlite"
    xlsx.write_bytes(
        linked_workbook(
            {"A1": "='[1]Data'!B1+1", "A2": "=A1*2", "A3": "=1+1"},
            [_link("Rates & co.xlsx", "Data", {"B1": 7})],
        )
    )
    build_index(xlsx, index)
    page = browser.new_page(viewport={"width": 1440, "height": 900})
    errors: list[str] = []
    page.on("pageerror", lambda err: errors.append(str(err)))
    _mount_indexed_workbook(page, xlsx, index, "Linked")
    said = {
        "en": "Workbook not supplied. Calculated from the values Excel kept of it: ",
        "fr": "Classeur non fourni. Calculé avec les valeurs qu’Excel en a gardées : ",
    }[language]
    try:
        page.goto(f"http://localhost/mounted/?lang={language}")
        open_project(page, "p1")
        open_cell_list(page)
        detail = page.locator("#graph-preview")
        for cell, value, kept in (("S!A2", "16", True), ("S!A3", "2", False)):
            page.locator(f"[data-node='{cell}']").click()
            playwright.expect(detail.locator(".inspector-values")).to_contain_text(
                f" · {value}"
            )
            notice = detail.locator("p.notice", has_text=said + "Rates & co.xlsx")
            playwright.expect(notice).to_have_count(int(kept))
        assert not errors
    finally:
        page.close()


def test_evaluate_node_keeps_hop_one_dependencies_first_in_large_closure(tmp_path):
    """Direct hop-1 sources must stay ahead of 200+ deep leaves in step order."""
    from openpyxl import Workbook

    from linexcel.lazy import evaluate_node
    from linexcel.lazy_store import build_index

    wb = Workbook()
    ws_leaf = wb.active
    ws_leaf.title = "A_Leaf"
    for row in range(1, 221):
        ws_leaf[f"A{row}"] = f"={row}*2"

    ws_chain = wb.create_sheet("A_Chain")
    ws_chain["A1"] = "=SUM(A_Leaf!A1:A220)"

    ws_direct = wb.create_sheet("Z_Direct")
    ws_direct["B1"] = "=10+5"

    ws_summary = wb.create_sheet("Summary")
    ws_summary["Z1"] = "=Z_Direct!B1+A_Chain!A1"

    xlsx = tmp_path / "large_closure.xlsx"
    index = tmp_path / "index.sqlite"
    wb.save(xlsx)
    build_index(xlsx, index)

    result = evaluate_node(xlsx, "Summary!Z1", index_path=index)
    assert result["status"] == "completed"
    step_ids = [step["nodeId"] for step in result["steps"]]
    assert step_ids[0] == "Summary!Z1"
    assert result["steps"][0]["hop"] == 0
    assert set(step_ids[1:3]) == {"Z_Direct!B1", "A_Chain!A1"}, step_ids[:10]
    assert all(step["hop"] == 1 for step in result["steps"][1:3])
    leaf_indices = [i for i, nid in enumerate(step_ids) if nid.startswith("A_Leaf!")]
    assert leaf_indices and min(leaf_indices) >= 3


@pytest.mark.parametrize("language", ["en", "fr"])
def test_unified_inspector_shows_recalculation_date_value_origin_and_cache_caveat(
    browser, tmp_path, language
):
    """Unified inspector preserves recalculation date, value origin, and caveat."""
    from linexcel.lazy_store import build_index

    xlsx = tmp_path / "fy26_commercial_review.xlsx"
    index = tmp_path / "index.sqlite"
    xlsx.write_bytes(_build_sales_workbook())
    build_index(xlsx, index)

    page = browser.new_page(viewport={"width": 1440, "height": 900})
    errors: list[str] = []
    page.on("pageerror", lambda err: errors.append(str(err)))
    _mount_indexed_workbook(page, xlsx, index, "FY26 Provenance")

    caveat = (
        "Value saved in the imported file. It may be missing or outdated."
        if language == "en"
        else "Valeur enregistrée dans le fichier importé. "
        "Elle peut être absente ou ancienne."
    )
    input_origin = "Workbook input" if language == "en" else "Entrée du classeur"
    try:
        page.goto(f"http://localhost/mounted/?lang={language}")
        open_project(page, "p1")
        open_cell_list(page)

        # 1. Recalculated formula cell: date + caveat in Nodes and Graph inspectors.
        page.locator("#search").fill("Summary!C10")
        page.locator("[data-node='Summary!C10']").click()
        detail = page.locator("#graph-preview")
        detail.locator("#graph-calculation-steps .step-card").first.wait_for()
        detail.locator(".inspector-evidence > summary").click()
        detail_ev = detail.locator(".inspector-evidence")
        playwright.expect(detail_ev).to_contain_text(caveat, use_inner_text=True)
        playwright.expect(detail_ev).to_contain_text("2025", use_inner_text=True)
        if language == "en":
            assert french_words(detail_ev.inner_text()) == []

        open_graph(page)
        preview = page.locator("#graph-preview")
        preview.locator("#graph-calculation-steps .step-card").first.wait_for()
        # The same record, still open beside the graph.
        graph_ev = preview.locator(".inspector-evidence")
        playwright.expect(graph_ev).to_contain_text(caveat, use_inner_text=True)
        playwright.expect(graph_ev).to_contain_text("2025", use_inner_text=True)
        if language == "en":
            assert french_words(graph_ev.inner_text()) == []

        # 2. Source input cell: Workbook input origin + caveat in both inspectors.
        open_cell_list(page)
        page.locator("#search").fill("Assumptions!D8")
        page.locator("[data-node='Assumptions!D8']").click()
        detail.locator(".inspector-evidence > summary").click()
        playwright.expect(detail_ev).to_contain_text(input_origin, use_inner_text=True)
        playwright.expect(detail_ev).to_contain_text(caveat, use_inner_text=True)
        if language == "en":
            assert french_words(detail_ev.inner_text()) == []

        open_graph(page)
        playwright.expect(graph_ev).to_contain_text(input_origin, use_inner_text=True)
        playwright.expect(graph_ev).to_contain_text(caveat, use_inner_text=True)
        if language == "en":
            assert french_words(graph_ev.inner_text()) == []

        assert not errors
    finally:
        page.close()


def test_formula_chips_use_design_radius_and_group_role(browser, tmp_path):
    """Formula reference chips stay within DESIGN.md's 4-10 px radius scale
    and sit inside an accessible group container."""
    from linexcel.lazy_store import build_index

    xlsx = tmp_path / "fy26_commercial_review.xlsx"
    index = tmp_path / "index.sqlite"
    xlsx.write_bytes(_build_sales_workbook())
    build_index(xlsx, index)

    page = browser.new_page(viewport={"width": 1440, "height": 900})
    errors: list[str] = []
    page.on("pageerror", lambda err: errors.append(str(err)))
    _mount_indexed_workbook(page, xlsx, index, "FY26 Chip Geometry")

    try:
        page.goto("http://localhost/mounted/?lang=en")
        open_project(page, "p1")
        open_cell_list(page)
        page.locator("#search").fill("Summary!C10")
        page.locator("[data-node='Summary!C10']").click()
        page.locator("#graph-calculation-steps .step-card").first.wait_for()

        for tab_id, root_selector in [
            (None, "#graph-preview"),
            ("#tab-graph", "#graph-preview"),
        ]:
            if tab_id:
                page.locator(tab_id).click()
            group = page.locator(f"{root_selector} .formula-chips").first
            playwright.expect(group).to_be_visible()
            chip = group.locator(".formula-chip").first
            playwright.expect(chip).to_be_visible()
            radii = chip.evaluate(
                """el => {
                  const s = getComputedStyle(el);
                  return [
                    parseFloat(s.borderTopLeftRadius),
                    parseFloat(s.borderTopRightRadius),
                    parseFloat(s.borderBottomRightRadius),
                    parseFloat(s.borderBottomLeftRadius),
                  ];
                }"""
            )
            assert all(4.0 <= r <= 10.0 for r in radii), radii
            assert group.get_attribute("role") == "group"
        assert not errors
    finally:
        page.close()


@pytest.mark.parametrize("language", ["en", "fr"])
def test_defined_name_shows_no_recalculation_in_unified_inspector(
    browser, tmp_path, language
):
    """Defined names are never recalculated; both inspectors show No recalculation."""
    from linexcel.lazy_store import build_index

    xlsx = tmp_path / "fy26_commercial_review.xlsx"
    index = tmp_path / "index.sqlite"
    xlsx.write_bytes(_build_sales_workbook())
    build_index(xlsx, index)

    page = browser.new_page(viewport={"width": 1440, "height": 900})
    errors: list[str] = []
    page.on("pageerror", lambda err: errors.append(str(err)))
    _mount_indexed_workbook(page, xlsx, index, "FY26 Defined Name")

    expected = (
        "Linexcel result · No recalculation"
        if language == "en"
        else "Résultat Linexcel · Sans recalcul"
    )
    forbidden = "On selection" if language == "en" else "À la sélection"
    try:
        page.goto(f"http://localhost/mounted/?lang={language}")
        open_project(page, "p1")
        open_cell_list(page)
        page.locator("#search").fill("RebateRate")
        page.locator("[data-node='name:*:RebateRate']").click()

        for tab_id, root_selector, recalc_id in [
            (None, "#graph-preview", "#graph-recalculate"),
            ("#tab-graph", "#graph-preview", "#graph-recalculate"),
        ]:
            if tab_id:
                page.locator(tab_id).click()
            root = page.locator(root_selector)
            values = root.locator(".inspector-values")
            playwright.expect(values).to_contain_text(expected)
            assert forbidden not in values.inner_text()
            playwright.expect(page.locator(recalc_id)).to_be_hidden()
            assert "after a successful recalculation" not in root.inner_text()
            assert "après un recalcul réussi" not in root.inner_text()
            if language == "en":
                assert french_words(root.inner_text()) == []
        assert not errors
    finally:
        page.close()
