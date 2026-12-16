"""Behaviour tests for unified workspace search, ranking, race guard, and jump."""

from __future__ import annotations

import importlib.util
import io
import json
import os
import re
import threading
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from socketserver import ThreadingMixIn
from urllib.parse import parse_qs
from wsgiref.simple_server import WSGIRequestHandler, WSGIServer, make_server

import pytest
from graph_test_helpers import (
    open_cell_list,
    open_graph,
)
from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from test_library_search_transitions import scope_ready
from test_web import request, wait

from linexcel import lazy_store
from linexcel.catalog import CatalogLimits
from linexcel.web import create_app

playwright = pytest.importorskip("playwright.sync_api")

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


@pytest.fixture(scope="module")
def browser():
    with playwright.sync_playwright() as driver:
        instance = driver.chromium.launch(
            channel=os.environ.get("LINEXCEL_BROWSER_CHANNEL") or None
        )
        yield instance
        instance.close()


def _inject_cached_values(
    raw_xlsx: bytes, values: dict[tuple[str, str], float | int]
) -> bytes:
    """Write Excel formula <v> cached values into worksheet XML parts."""
    ET.register_namespace("", NS_MAIN)
    with zipfile.ZipFile(io.BytesIO(raw_xlsx), "r") as zin:
        wb_xml = ET.fromstring(zin.read("xl/workbook.xml"))
        rels_xml = ET.fromstring(zin.read("xl/_rels/workbook.xml.rels"))
        rid_to_target = {
            el.attrib["Id"]: el.attrib["Target"].lstrip("/")
            for el in rels_xml
            if el.tag.endswith("Relationship")
        }
        sheet_xml_map: dict[str, str] = {}
        for el in wb_xml.iter():
            if el.tag.endswith("}sheet") or el.tag == "sheet":
                name = el.attrib["name"]
                rid = next(
                    v for k, v in el.attrib.items() if k.endswith("}id") or k == "r:id"
                )
                target = rid_to_target[rid]
                if not target.startswith("xl/"):
                    target = "xl/" + target
                sheet_xml_map[target] = name

        out = io.BytesIO()
        with zipfile.ZipFile(out, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename in sheet_xml_map:
                    sheet_name = sheet_xml_map[item.filename]
                    root = ET.fromstring(data)
                    changed = False
                    for c_el in root.iter(f"{{{NS_MAIN}}}c"):
                        coord = c_el.attrib.get("r", "")
                        if (sheet_name, coord) not in values:
                            continue
                        val = values[(sheet_name, coord)]
                        v_el = c_el.find(f"{{{NS_MAIN}}}v")
                        if v_el is None:
                            v_el = ET.SubElement(c_el, f"{{{NS_MAIN}}}v")
                        v_el.text = (
                            repr(float(val)) if isinstance(val, float) else str(val)
                        )
                        changed = True
                    if changed:
                        data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
                zout.writestr(item, data)
        return out.getvalue()


def build_consolidated_search_workbook() -> bytes:
    """Compact twin of the wave-1 consolidated model for search behaviour tests."""
    wb = Workbook()
    ws_exec = wb.active
    ws_exec.title = "Exec_Summary"
    ws_pnl = wb.create_sheet("P&L_Consolidated")
    ws_cf = wb.create_sheet("Cashflow")
    ws_assump = wb.create_sheet("Assumptions")

    # Assumptions
    ws_assump.append(["Parameter", "Code", "Value", "Units"])
    ws_assump.append(["Corporate Tax Rate", "TaxRate", 0.24, "ratio"])
    ws_assump.append(["Opening Cash FY26", "OpeningCash", 4_850_000, "USD"])
    ws_assump["C2"].number_format = "0.0%"
    ws_assump["C3"].number_format = "#,##0"
    wb.defined_names.add(DefinedName("TaxRate", attr_text="Assumptions!$C$2"))
    wb.defined_names.add(DefinedName("OpeningCash", attr_text="Assumptions!$C$3"))

    # P&L_Consolidated (rows match wave-1 consolidated model layout)
    ws_pnl.append(["Line_Item", "Q1", "Q2", "Q3", "Q4", "FY26_Total"])
    for r in range(2, 17):
        ws_pnl.cell(row=r, column=1, value=f"Line {r}")
        for c in range(2, 6):
            ws_pnl.cell(row=r, column=c, value=1_000_000)
        ws_pnl.cell(row=r, column=6, value=f"=SUM(B{r}:E{r})")
    ws_pnl.cell(row=17, column=1, value="EBITDA")
    for idx, val in enumerate(
        [5_500_000.25, 5_750_000.25, 5_850_000.25, 5_953_536.24], start=2
    ):
        ws_pnl.cell(row=17, column=idx, value=f"={val}")
    ws_pnl.cell(row=17, column=6, value="=SUM(B17:E17)")
    ws_pnl.cell(row=18, column=1, value="EBITDA Margin %")
    for col_i, col in enumerate("BCDE", start=2):
        ws_pnl.cell(row=18, column=col_i, value=f"={col}17/10000000")
    ws_pnl.cell(row=18, column=6, value="=F17/40000000")

    # Cashflow
    ws_cf.append(["Cashflow_Line", "Q1", "Q2", "Q3", "Q4", "FY26_Total"])
    for r in range(2, 7):
        ws_cf.cell(row=r, column=1, value=f"CF Line {r}")
        ws_cf.cell(row=r, column=6, value=r * 100)
    ws_cf.cell(row=7, column=1, value="Ending Cash")
    ws_cf.cell(row=7, column=5, value=18_574_926.91)
    ws_cf.cell(row=7, column=6, value="=E7")

    # Exec_Summary (mirrors wave-1 consolidated model: row 6 = EBITDA, row 9 = Cash)
    ws_exec.append(
        ["FY26 Consolidated Financial Model — Executive Scorecard", "", "", "", ""]
    )
    ws_exec.append(["KPI", "FY26 Plan", "Q4 Run-Rate", "Driver / Check", "Status Note"])
    ws_exec.append(
        [
            "Net Revenue",
            "='P&L_Consolidated'!F7",
            "='P&L_Consolidated'!E7*4",
            "=B3",
            "Top line",
        ]
    )
    ws_exec.append(
        [
            "Gross Profit",
            "='P&L_Consolidated'!F12",
            "='P&L_Consolidated'!E12*4",
            "=B4",
            "Margin",
        ]
    )
    ws_exec.append(
        [
            "Total Operating Expenses",
            "='P&L_Consolidated'!F16",
            "='P&L_Consolidated'!E16*4",
            "=B5",
            "Opex",
        ]
    )
    ws_exec.append(
        [
            "EBITDA",
            "='P&L_Consolidated'!F17",
            "='P&L_Consolidated'!E17*4",
            "='P&L_Consolidated'!F18",
            "Primary operating profitability KPI",
        ]
    )
    ws_exec.append(
        ["Net Income", "=B6*(1-TaxRate)", "=C6*(1-TaxRate)", "=B7/B6", "Bottom line"]
    )
    ws_exec.append(
        ["Free Cash Flow", "=Cashflow!F6", "=Cashflow!F6", "=B8", "OCF less Capex"]
    )
    ws_exec.append(
        [
            "Ending Cash Balance",
            "=Cashflow!F7",
            "=Cashflow!E7",
            "=B9-OpeningCash",
            "Stale cache check",
        ]
    )

    buf = io.BytesIO()
    wb.save(buf)
    return _inject_cached_values(
        buf.getvalue(),
        {
            ("P&L_Consolidated", "B17"): 5_500_000.25,
            ("P&L_Consolidated", "C17"): 5_750_000.25,
            ("P&L_Consolidated", "D17"): 5_850_000.25,
            ("P&L_Consolidated", "E17"): 5_953_536.24,
            ("P&L_Consolidated", "F17"): 23_053_536.99,
            ("P&L_Consolidated", "F18"): 0.57633842475,
            ("Cashflow", "F7"): 18_574_926.91,
            ("Exec_Summary", "B6"): 23_053_536.99,
            ("Exec_Summary", "C6"): 23_814_144.96,
            ("Exec_Summary", "D6"): 0.57633842475,
            ("Exec_Summary", "B9"): 12_345_678.00,
        },
    )


def _live_server(tmp_path):
    app = create_app(
        tmp_path / "data",
        resolve_user=lambda env: "alice",
        catalog_limits=CatalogLimits(hits=50),
    )

    class Server(ThreadingMixIn, WSGIServer):
        daemon_threads = True

    class Handler(WSGIRequestHandler):
        def log_message(self, *args):
            pass

    gate = {
        "query": None,
        "ready": threading.Event(),
        "release": threading.Event(),
        "requests": [],
    }

    def gated_app(environ, start_response):
        path = environ.get("PATH_INFO", "")
        qs = environ.get("QUERY_STRING", "")
        gate["requests"].append((environ.get("REQUEST_METHOD", ""), path, qs))
        target = gate["query"]
        if target and path.endswith("/nodes"):
            params = parse_qs(qs)
            if params.get("q") == [target]:
                gate["query"] = None
                response = app(environ, start_response)
                gate["ready"].set()
                gate["release"].wait(10)
                return response
        return app(environ, start_response)

    server = make_server(
        "127.0.0.1", 0, gated_app, server_class=Server, handler_class=Handler
    )
    thread = threading.Thread(target=server.serve_forever, daemon=True)
    thread.start()

    def upload(name: str, raw: bytes, *, imported: bool = True) -> dict:
        code, body, _ = request(
            app,
            "POST",
            "/api/uploads",
            {"workbook": {"name": name, "size": len(raw)}},
        )
        assert code == 200, body
        upload_id = json.loads(body)["upload"]["id"]
        code, body, _ = request(
            app,
            "PUT",
            f"/api/uploads/{upload_id}/files/0",
            CONTENT_TYPE="application/octet-stream",
            CONTENT_LENGTH=str(len(raw)),
            HTTP_X_UPLOAD_OFFSET="0",
            **{"wsgi.input": io.BytesIO(raw)},
        )
        assert code == 200, body
        code, body, _ = request(app, "POST", f"/api/uploads/{upload_id}/complete", {})
        assert code == 200, body
        result = json.loads(body)
        if imported:
            assert wait(app.store, result["task"]["id"])["status"] == "succeeded"
        return result["project"]

    return app, server, thread, f"http://127.0.0.1:{server.server_port}", upload, gate


@pytest.fixture
def live_search_app(tmp_path):
    app, server, thread, url, upload, gate = _live_server(tmp_path)
    try:
        yield app, url, upload, gate
    finally:
        gate["release"].set()
        server.shutdown()
        thread.join(5)
        server.server_close()
        app.close()


def test_ebitda_search_returns_exec_summary_b6_first_and_numeric_values_find_cells(
    browser, live_search_app
):
    _, url, upload, _ = live_search_app
    project = upload(
        "fy26_consolidated_model.xlsx", build_consolidated_search_workbook()
    )
    page = browser.new_page(viewport={"width": 1440, "height": 900})
    page.set_default_timeout(10000)
    errors: list[str] = []
    page.on("pageerror", lambda err: errors.append(str(err)))
    try:
        page.goto(f"{url}/?lang=en&project={project['id']}")
        page.locator("#project-title").wait_for()
        page.locator("#connection[data-state='ok']").wait_for(state="attached")
        open_cell_list(page)

        # 1. Nodes search for "EBITDA" returns Exec_Summary!B6 first, above label A6.
        search = page.locator("#search")
        search.fill("EBITDA")
        first_node = page.locator("#node-list [data-node]").first
        playwright.expect(first_node).to_have_attribute("data-node", "Exec_Summary!B6")
        ids = page.locator("#node-list [data-node]").evaluate_all(
            "els => els.map(el => el.dataset.node)"
        )
        assert ids[0] == "Exec_Summary!B6", ids
        assert "Exec_Summary!A6" in ids, ids
        assert ids.index("Exec_Summary!B6") < ids.index("Exec_Summary!A6"), ids
        label_color = first_node.locator(".node-label").evaluate(
            "el => getComputedStyle(el).color"
        )
        assert label_color == "rgb(56, 74, 68)", label_color

        # 2. Numeric value search finds its cell and surfaces the saved value.
        search.fill("23,053,536.99")
        playwright.expect(
            page.locator("#node-list [data-node]").first
        ).to_have_attribute("data-node", "Exec_Summary!B6")
        playwright.expect(
            page.locator("#node-list [data-node]").first.locator("small")
        ).to_contain_text("23053536.99")
        search.fill("4,850,000")
        playwright.expect(
            page.locator("#node-list [data-node='Assumptions!C3']")
        ).to_be_visible()
        search.fill("24%")
        playwright.expect(
            page.locator("#node-list [data-node='Assumptions!C2']")
        ).to_be_visible()

        # 3. Graph search for "EBITDA" also returns Exec_Summary!B6 first.
        open_graph(page)
        graph_search = page.locator("#graph-search")
        graph_search.fill("EBITDA")
        first_graph_hit = page.locator("#graph-results [data-related]").first
        playwright.expect(first_graph_hit).to_have_attribute(
            "data-related", "Exec_Summary!B6"
        )
        first_graph_hit.click()
        preview = page.locator("#graph-preview")
        playwright.expect(preview.locator(".graph-reader-heading h3")).to_contain_text(
            "EBITDA"
        )
        playwright.expect(preview.locator(".graph-reader-heading h3")).to_contain_text(
            "Exec_Summary · B6"
        )
        assert not errors
    finally:
        page.close()


def test_formula_cells_rank_above_text_labels(browser, live_search_app):
    _, url, upload, _ = live_search_app
    wb = Workbook()
    ws = wb.active
    ws.title = "Model"
    ws["A1"] = "Gross Margin"
    ws["B1"] = "=100/200"
    ws["A5"] = "Gross Margin note"
    ws["B5"] = '=IF(A1="Gross Margin", 42, 0)'
    buf = io.BytesIO()
    wb.save(buf)
    project = upload("ranking.xlsx", buf.getvalue())

    page = browser.new_page(viewport={"width": 1440, "height": 900})
    page.set_default_timeout(10000)
    errors: list[str] = []
    page.on("pageerror", lambda err: errors.append(str(err)))
    try:
        page.goto(f"{url}/?lang=en&project={project['id']}")
        page.locator("#project-title").wait_for()
        open_cell_list(page)
        page.locator("#search").fill("Gross Margin")
        playwright.expect(
            page.locator("#node-list [data-node]").first
        ).to_have_attribute("data-node", "Model!B1")
        ids = page.locator("#node-list [data-node]").evaluate_all(
            "els => els.map(el => el.dataset.node)"
        )
        formula_indices = [ids.index("Model!B1"), ids.index("Model!B5")]
        label_indices = [ids.index("Model!A1"), ids.index("Model!A5")]
        assert max(formula_indices) < min(label_indices), ids
        assert not errors
    finally:
        page.close()


def _load_validation_workbooks():
    path = Path(__file__).parents[1] / "validation_workbooks.py"
    spec = importlib.util.spec_from_file_location("validation_workbooks_mod", path)
    assert spec and spec.loader
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def test_rapid_fill_then_enter_on_cross_refs_b11_never_selects_taxrate(
    browser, live_search_app
):
    vw = _load_validation_workbooks()

    _, url, upload, gate = live_search_app
    project = upload("validation_stress.xlsx", vw.build_stress_workbook())

    page = browser.new_page(viewport={"width": 1440, "height": 900})
    page.set_default_timeout(10000)
    errors: list[str] = []
    page.on("pageerror", lambda err: errors.append(str(err)))
    try:
        page.goto(f"{url}/?lang=en&project={project['id']}")
        page.locator("#project-title").wait_for()
        page.locator("#connection[data-state='ok']").wait_for(state="attached")
        open_cell_list(page)

        # Confirm TaxRate sits first before searching (the D8 race precondition).
        first_before = page.locator("#node-list [data-node]").first
        playwright.expect(first_before).to_be_visible()
        assert "TaxRate" in first_before.inner_text()

        # Hold the Cross Refs!B11 response so fill+Enter happens while in flight.
        gate["requests"].clear()
        gate["ready"].clear()
        gate["release"].clear()
        gate["query"] = "Cross Refs!B11"

        search = page.locator("#search")
        search.fill("Cross Refs!B11")
        search.press("Enter")
        assert gate["ready"].wait(5), "Search request for Cross Refs!B11 did not fire"
        gate["release"].set()

        detail = page.locator("#graph-preview")
        playwright.expect(detail.locator(".graph-reader-heading h3")).to_contain_text(
            "Cross Refs · B11"
        )
        playwright.expect(
            detail.locator(".graph-reader-heading .formula")
        ).to_have_text("=RevenueColumn")
        assert "TaxRate" not in detail.locator(".graph-reader-heading h3").inner_text()
        assert not any(
            "TaxRate" in qs
            for _, path, qs in gate["requests"]
            if path.endswith("/neighborhood")
        ), gate["requests"]

        # Debounced stale-click guard: refill empty -> TaxRate back at row 0, then
        # fill Cross Refs!B11 while held and click row 0 during debounce.
        search.fill("")
        playwright.expect(page.locator("#node-list [data-node]").first).to_contain_text(
            "TaxRate"
        )
        gate["requests"].clear()
        gate["ready"].clear()
        gate["release"].clear()
        gate["query"] = "Cross Refs!B11"
        search.fill("Cross Refs!B11")
        # Immediately try clicking whatever first node button exists during debounce.
        page.evaluate(
            "() => { const b = document.querySelector('#node-list [data-node]'); "
            "if (b) b.click(); }"
        )
        assert gate["ready"].wait(5), "Debounced search for Cross Refs!B11 did not fire"
        gate["release"].set()
        playwright.expect(
            page.locator("#node-list [data-node]").first
        ).to_have_attribute("data-node", "'Cross Refs'!B11")
        assert not any(
            "TaxRate" in qs
            for _, path, qs in gate["requests"]
            if path.endswith("/neighborhood")
        ), gate["requests"]

        # Graph search rapid fill + Enter also selects Cross Refs!B11 directly.
        open_graph(page)
        graph_search = page.locator("#graph-search")
        graph_search.fill("Cross Refs!B11")
        graph_search.press("Enter")
        preview = page.locator("#graph-preview")
        playwright.expect(preview.locator(".graph-reader-heading h3")).to_contain_text(
            "Cross Refs · B11"
        )
        assert "TaxRate" not in preview.locator(".graph-reader-heading h3").inner_text()
        assert not errors
    finally:
        gate["release"].set()
        page.close()


@pytest.mark.parametrize("language", ["en", "fr"])
@pytest.mark.parametrize("viewport", [(1440, 900), (390, 844)])
def test_library_search_hit_opens_in_workspace_at_right_cell(
    browser, live_search_app, language, viewport
):
    _, url, upload, _ = live_search_app
    upload("fy26_consolidated_model.xlsx", build_consolidated_search_workbook())

    page = browser.new_page(viewport={"width": viewport[0], "height": viewport[1]})
    page.set_default_timeout(10000)
    errors: list[str] = []
    page.on("pageerror", lambda err: errors.append(str(err)))
    try:
        page.goto(f"{url}/?lang={language}")
        page.locator("#connection[data-state='ok']").wait_for(state="attached")
        page.locator(".library-search-trigger").click()
        scope_ready(page, url)

        query = page.locator("#library-search-query")
        query.fill("23053536.99")
        query.press("Enter")

        card = page.locator(".library-result").filter(has_text="Exec_Summary!B6").first
        playwright.expect(card).to_be_visible()

        button_label = (
            "Open in workspace"
            if language == "en"
            else "Ouvrir dans l’espace de travail"
        )
        open_btn = card.get_by_role("button", name=button_label, exact=False)
        playwright.expect(open_btn).to_be_visible()
        if viewport[0] == 1440:
            card.locator(".library-result-select").click()
            header_btn = page.locator(
                ".library-lineage-controls .library-open-workspace"
            )
            header_select = page.locator(".library-lineage-controls select")
            playwright.expect(header_btn).to_be_visible()
            playwright.expect(header_select).to_be_visible()
            btn_box = header_btn.bounding_box()
            sel_box = header_select.bounding_box()
            assert btn_box and sel_box, (btn_box, sel_box)
            assert btn_box["x"] + btn_box["width"] <= sel_box["x"] + 2, (
                btn_box,
                sel_box,
            )
            assert (
                abs(
                    (btn_box["y"] + btn_box["height"])
                    - (sel_box["y"] + sel_box["height"])
                )
                <= 4
            ), (btn_box, sel_box)
        if viewport[0] == 390:
            box = open_btn.bounding_box()
            assert box and box["height"] >= 44, box
            assert page.evaluate("document.documentElement.scrollWidth <= innerWidth")

        open_btn.click()

        playwright.expect(page.locator("#library-search-view")).to_be_hidden()
        playwright.expect(page.locator("#workspace-content")).to_be_visible()
        preview = page.locator("#graph-preview")
        playwright.expect(preview).to_be_visible()
        playwright.expect(preview.locator(".graph-reader-heading h3")).to_contain_text(
            "EBITDA"
        )
        playwright.expect(preview.locator(".graph-reader-heading h3")).to_contain_text(
            "Exec_Summary · B6"
        )
        playwright.expect(
            preview.locator(".graph-reader-heading .formula")
        ).to_have_text("='P&L_Consolidated'!F17")
        assert page.evaluate("document.documentElement.scrollWidth <= innerWidth")
        assert not errors
    finally:
        page.close()


@pytest.mark.parametrize("language", ["en", "fr"])
def test_workspace_search_usable_at_390px_en_and_fr(browser, live_search_app, language):
    _, url, upload, _ = live_search_app
    project = upload(
        "fy26_consolidated_model.xlsx", build_consolidated_search_workbook()
    )

    page = browser.new_page(viewport={"width": 390, "height": 844})
    page.set_default_timeout(10000)
    errors: list[str] = []
    page.on("pageerror", lambda err: errors.append(str(err)))
    try:
        page.goto(f"{url}/?lang={language}&project={project['id']}")
        page.locator("#project-title").wait_for()
        page.locator("#connection[data-state='ok']").wait_for(state="attached")
        open_cell_list(page)

        # Nodes search at 390px
        search = page.locator("#search")
        search_box = search.bounding_box()
        assert search_box and search_box["height"] >= 44 and search_box["width"] >= 120
        search.fill("EBITDA")
        first = page.locator("#node-list [data-node]").first
        playwright.expect(first).to_have_attribute("data-node", "Exec_Summary!B6")
        # A task that ends draws the list again: find and measure in one step.
        page.wait_for_function(
            "document.querySelector('#node-list [data-node]')"
            "?.getBoundingClientRect().height >= 44"
        )
        assert page.evaluate("document.documentElement.scrollWidth <= innerWidth")

        # Graph search at 390px
        open_graph(page)
        graph_search = page.locator("#graph-search")
        gs_box = graph_search.bounding_box()
        assert gs_box and gs_box["height"] >= 44 and gs_box["width"] >= 120
        graph_search.fill("EBITDA")
        graph_hit = page.locator(
            "#graph-results [data-related='Exec_Summary!B6']"
        ).first
        playwright.expect(graph_hit).to_be_visible()
        pop_box = page.locator("#graph-results").bounding_box()
        assert pop_box and pop_box["x"] >= 0 and pop_box["x"] + pop_box["width"] <= 391
        hit_box = graph_hit.bounding_box()
        assert hit_box and hit_box["height"] >= 44
        graph_hit.click()
        playwright.expect(page.locator(".graph-reader-heading h3")).to_contain_text(
            "Exec_Summary · B6"
        )
        assert page.evaluate("document.documentElement.scrollWidth <= innerWidth")
        assert not errors
    finally:
        page.close()


def test_search_503_shows_failure_and_retry_without_selecting_stale_row(
    browser, live_search_app
):
    """A failed /nodes search shows failure + Retry, never leaving the list stuck."""
    _, url, upload, _ = live_search_app
    project = upload(
        "fy26_consolidated_model.xlsx", build_consolidated_search_workbook()
    )

    page = browser.new_page(viewport={"width": 1440, "height": 900})
    page.set_default_timeout(15000)
    errors: list[str] = []
    page.on("pageerror", lambda err: errors.append(str(err)))
    fail_nodes = {"active": False}
    neighborhood_calls: list[str] = []

    def intercept(route):
        req_url = route.request.url
        if "/neighborhood" in req_url:
            neighborhood_calls.append(req_url)
        if fail_nodes["active"] and "/nodes?" in req_url and "q=EBITDA" in req_url:
            route.fulfill(
                status=503,
                content_type="application/json",
                body='{"error":{"message":"Service temporairement indisponible"}}',
            )
            return
        route.continue_()

    page.route("**/api/projects/**", intercept)
    try:
        page.goto(f"{url}/?lang=en&project={project['id']}")
        page.locator("#project-title").wait_for()
        page.locator("#connection[data-state='ok']").wait_for(state="attached")
        open_cell_list(page)
        first = page.locator("#node-list [data-node]").first
        first.wait_for()
        assert "TaxRate" in first.inner_text()

        fail_nodes["active"] = True
        search = page.locator("#search")
        search.fill("EBITDA")

        retry = page.locator("#node-retry")
        playwright.expect(retry).to_be_visible()
        playwright.expect(page.locator("#message")).to_contain_text(
            "Service temporarily unavailable"
        )
        playwright.expect(page.locator("#node-count")).not_to_contain_text(
            "Loading nodes"
        )
        # Stale rows remain disabled, and Enter while 503 fails must not select one.
        playwright.expect(page.locator("#node-list [data-node]").first).to_be_disabled()
        neighborhood_calls.clear()
        search.press("Enter")
        playwright.expect(retry).to_be_visible()
        assert page.locator("#graph-preview").is_hidden()
        assert not neighborhood_calls

        # Switching tabs and returning preserves the error + Retry state.
        page.locator("#tab-health").click()
        open_cell_list(page)
        playwright.expect(retry).to_be_visible()

        # Once the server recovers, clicking Retry loads page 1, enables results
        # and clears the top error banner.
        fail_nodes["active"] = False
        retry.click()
        playwright.expect(
            page.locator("#node-list [data-node]").first
        ).to_have_attribute("data-node", "Exec_Summary!B6")
        playwright.expect(page.locator("#node-list [data-node]").first).to_be_enabled()
        playwright.expect(retry).to_be_hidden()
        playwright.expect(page.locator("#message")).to_have_text("")
        page.locator("#node-list [data-node='Exec_Summary!B6']").click()
        playwright.expect(page.locator(".graph-reader-heading h3")).to_contain_text(
            "Exec_Summary · B6"
        )
        assert not errors
    finally:
        page.close()


@pytest.mark.parametrize("language", ["en", "fr"])
def test_stale_cursor_409_on_next_reloads_page_one_cleanly(
    browser, live_search_app, language
):
    """A 409 stale cursor on Next reloads page 1 and reports the reload cleanly."""
    _, url, upload, _ = live_search_app
    wb = Workbook()
    ws = wb.active
    ws.title = "Items"
    for row in range(1, 240):
        ws.cell(row=row, column=1, value=f"Row {row}")
        ws.cell(row=row, column=2, value=row * 10)
    stream = io.BytesIO()
    wb.save(stream)
    project = upload("paged_items.xlsx", stream.getvalue())

    page = browser.new_page(viewport={"width": 1440, "height": 900})
    page.set_default_timeout(15000)
    errors: list[str] = []
    page.on("pageerror", lambda err: errors.append(str(err)))
    injected_409 = {"done": False}
    page_one_reloads: list[str] = []

    def intercept(route):
        req_url = route.request.url
        if "/nodes?" in req_url and "cursor=" in req_url and not injected_409["done"]:
            injected_409["done"] = True
            route.fulfill(
                status=409,
                content_type="application/json",
                body=(
                    '{"error":{"message":"L\u2019index a chang\u00e9 depuis '
                    "l\u2019\u00e9mission de ce curseur ; relancez la recherche "
                    'depuis la premi\u00e8re page"}}'
                ),
            )
            return
        if injected_409["done"] and "/nodes?" in req_url and "offset=0" in req_url:
            page_one_reloads.append(req_url)
        route.continue_()

    page.route("**/api/projects/**", intercept)
    try:
        page.goto(f"{url}/?lang={language}&project={project['id']}")
        page.locator("#project-title").wait_for()
        page.locator("#connection[data-state='ok']").wait_for(state="attached")
        open_cell_list(page)
        next_btn = page.locator("#node-next")
        playwright.expect(next_btn).to_be_visible()
        playwright.expect(next_btn).to_be_enabled()

        next_btn.click()
        expected_notice = (
            "reloaded from the first page"
            if language == "en"
            else "rechargés depuis la première page"
        )
        playwright.expect(page.locator("#message")).to_contain_text(expected_notice)
        msg_text = page.locator("#message").inner_text().lower()
        assert "restart" not in msg_text and "relancez" not in msg_text, msg_text
        playwright.expect(page.locator("#node-count")).to_contain_text("1–200")
        playwright.expect(page.locator("#node-list [data-node]").first).to_be_enabled()
        assert page_one_reloads, "Expected automatic page-1 reload after 409"

        first = page.locator("#node-list [data-node]").first
        first_id = first.get_attribute("data-node")
        first.click()
        playwright.expect(page.locator(".graph-reader-heading h3")).to_contain_text(
            first_id.replace("!", " · ")
        )
        # Moving to the next page cleanly clears the previous 409 notice.
        next_btn.click()
        playwright.expect(page.locator("#node-count")).to_contain_text("201–")
        playwright.expect(page.locator("#message")).to_have_text("")
        assert not errors
    finally:
        page.close()


@pytest.mark.parametrize("language", ["en", "fr"])
def test_capped_search_shows_partial_count_in_nodes_and_graph(
    browser, live_search_app, language
):
    """When pagination.partial=True, Nodes and Graph state results may be incomplete."""
    _, url, upload, _ = live_search_app
    project = upload(
        "fy26_consolidated_model.xlsx", build_consolidated_search_workbook()
    )

    page = browser.new_page(viewport={"width": 1440, "height": 900})
    page.set_default_timeout(15000)
    errors: list[str] = []
    page.on("pageerror", lambda err: errors.append(str(err)))

    def mark_partial(route):
        req_url = route.request.url
        if "/nodes?" in req_url and "q=EBITDA" in req_url:
            resp = route.fetch()
            data = resp.json()
            data["pagination"]["partial"] = True
            route.fulfill(
                status=resp.status,
                content_type="application/json",
                body=json.dumps(data),
            )
            return
        route.continue_()

    page.route("**/api/projects/**", mark_partial)
    try:
        page.goto(f"{url}/?lang={language}&project={project['id']}")
        page.locator("#project-title").wait_for()
        page.locator("#connection[data-state='ok']").wait_for(state="attached")
        open_cell_list(page)

        at_least = "at least" if language == "en" else "au moins"
        uncertain = "may be incomplete" if language == "en" else "peut-être incomplets"

        page.locator("#search").fill("EBITDA")
        playwright.expect(page.locator("#node-count")).to_contain_text(at_least)
        playwright.expect(page.locator("#node-count")).to_contain_text(uncertain)

        open_graph(page)
        page.locator("#graph-search").fill("EBITDA")
        playwright.expect(page.locator("#graph-results")).to_contain_text(at_least)
        playwright.expect(page.locator("#graph-results")).to_contain_text(uncertain)
        assert not errors
    finally:
        page.close()


def test_matched_column_label_displays_in_ink2_at_390px(browser, live_search_app):
    """A column-header search displays the matched column label in --ink-2 at 390 px."""
    _, url, upload, _ = live_search_app
    wb = Workbook()
    ws = wb.active
    ws.title = "Sales"
    ws["A1"] = "SKU"
    ws["B1"] = "Net Revenue"
    ws["A2"] = "NS-CORE-500"
    ws["B2"] = "=100*5"
    stream = io.BytesIO()
    wb.save(stream)
    project = upload("column_label.xlsx", stream.getvalue())

    page = browser.new_page(viewport={"width": 390, "height": 844})
    page.set_default_timeout(15000)
    errors: list[str] = []
    page.on("pageerror", lambda err: errors.append(str(err)))
    try:
        page.goto(f"{url}/?lang=en&project={project['id']}")
        page.locator("#project-title").wait_for()
        page.locator("#connection[data-state='ok']").wait_for(state="attached")
        open_cell_list(page)

        page.locator("#search").fill("Net revenue")
        first = page.locator("#node-list [data-node]").first
        playwright.expect(first).to_have_attribute("data-node", "Sales!B2")
        label = first.locator(".node-label")
        playwright.expect(label).to_have_text("Net Revenue")
        assert label.evaluate("el => getComputedStyle(el).color") == "rgb(56, 74, 68)"
        assert page.evaluate("document.documentElement.scrollWidth <= innerWidth")
        assert not errors
    finally:
        page.close()


def _open(browser, url, project, language="en", viewport=(1440, 900)):
    page = browser.new_page(viewport={"width": viewport[0], "height": viewport[1]})
    page.set_default_timeout(15000)
    page.goto(f"{url}/?lang={language}&project={project['id']}")
    page.locator("#project-title").wait_for()
    page.locator("#connection[data-state='ok']").wait_for(state="attached")
    return page


#: Per view: the search box, its results, what names their cell, its Retry.
BOXES = {
    "list": ("#search", "#node-list [data-node]", "data-node", "#node-retry"),
    "graph": (
        "#graph-search",
        "#graph-results [data-related]",
        "data-related",
        "#graph-retry",
    ),
}


SHOW = {"list": open_cell_list, "graph": open_graph}


@pytest.mark.parametrize("tab", BOXES)
def test_text_typed_while_a_search_runs_is_sent_once_it_ends(
    browser, live_search_app, tab
):
    """The server runs each search to its end: they must not pile up there."""
    _, url, upload, gate = live_search_app
    project = upload("model.xlsx", build_consolidated_search_workbook())
    box, hits, attribute, _ = BOXES[tab]
    page = _open(browser, url, project)
    try:
        SHOW[tab](page)
        gate["requests"].clear()
        gate["query"] = "E"
        page.locator(box).press_sequentially("E")
        assert gate["ready"].wait(10)
        # Slower than the pause that sends a search, as a person types.
        page.locator(box).press_sequentially("BITDA", delay=250)
        page.locator(box).press("Shift")
        sent = [parse_qs(qs).get("q") for _, p, qs in gate["requests"] if "/nodes" in p]
        assert sent == [["E"]]
        gate["release"].set()
        playwright.expect(page.locator(hits).first).to_have_attribute(
            attribute, "Exec_Summary!B6"
        )
        playwright.expect(page.locator(hits).first).to_be_enabled()
        sent = [parse_qs(qs).get("q") for _, p, qs in gate["requests"] if "/nodes" in p]
        assert sent == [["E"], ["EBITDA"]]
    finally:
        page.close()


@pytest.fixture
def held_import(live_search_app, monkeypatch):
    """Imports wait for this event, as a large workbook's import takes minutes."""
    app = live_search_app[0]
    release, worker = threading.Event(), app.store._worker

    def import_when_released(task, root, event):
        if task["operation"] == "import":
            release.wait(60)
        return worker(task, root, event)

    monkeypatch.setattr(app.store, "_worker", import_when_released)
    yield release
    release.set()


def test_text_typed_during_the_first_import_is_searched_when_it_ends(
    browser, live_search_app, held_import
):
    _, url, upload, _ = live_search_app
    project = upload("model.xlsx", build_consolidated_search_workbook(), imported=False)
    page = _open(browser, url, project)
    try:
        open_cell_list(page)
        page.locator("#search").fill("EBITDA")
        held_import.set()
        playwright.expect(
            page.locator("#node-list [data-node]").first
        ).to_have_attribute("data-node", "Exec_Summary!B6", timeout=30_000)
        page.locator("#search").press("Enter")
        playwright.expect(page.locator(".graph-reader-heading h3")).to_contain_text(
            "Exec_Summary · B6"
        )
    finally:
        page.close()


def test_graph_results_still_open_their_cell_after_a_new_import(
    browser, live_search_app, held_import
):
    """The new index answers the search again: its results are not left inert."""
    app, url, upload, _ = live_search_app
    held_import.set()
    project = upload("model.xlsx", build_consolidated_search_workbook())
    held_import.clear()
    again = {"operation": "import", "force": True}
    path = f"/api/projects/{project['id']}/tasks"
    assert request(app, "POST", path, again)[0] == 200
    page = _open(browser, url, project)
    try:
        page.locator("#tab-graph").click()
        page.locator("#graph-search").fill("EBITDA")
        hit = page.locator("#graph-results [data-related='Exec_Summary!B6']")
        hit.wait_for()
        with page.expect_response(
            lambda r: "/nodes?" in r.url and "q=EBITDA" in r.url, timeout=30_000
        ):
            held_import.set()
        hit.click()
        playwright.expect(page.locator("#graph-preview h3").first).to_contain_text(
            "Exec_Summary · B6"
        )
    finally:
        page.close()


def test_a_number_typed_the_french_way_shows_the_value_it_found(
    browser, live_search_app
):
    _, url, upload, _ = live_search_app
    project = upload("model.xlsx", build_consolidated_search_workbook())
    page = _open(browser, url, project, "fr")
    try:
        ebitda, margin = (
            ("Exec_Summary!B6", "23053536.99"),
            (
                "Exec_Summary!D6",
                "0.57633842475",
            ),
        )
        for typed, (node_id, value) in {
            "23 053 536,99": ebitda,
            "23\u202f053\u202f536,99": ebitda,
            "23053536,99": ebitda,
            "23.053.536,99": ebitda,
            "57,6 %": margin,
            "57,6\u00a0%": margin,
            "0,576": margin,
        }.items():
            open_cell_list(page)
            page.locator("#search").fill(typed)
            row = page.locator(f"#node-list [data-node='{node_id}']")
            playwright.expect(row.locator("small")).to_contain_text(" · " + value)
            open_graph(page)
            page.locator("#graph-search").fill(typed)
            hit = page.locator(f"#graph-results [data-related='{node_id}']")
            playwright.expect(hit.locator("small")).to_contain_text(" · " + value)
    finally:
        page.close()


SPELLINGS = [
    *("23 053 536,99", "23053536,99", "23.053.536,99", "23,053,536.99"),
    *("23\u00a0053\u00a0536,99", "23\u202f053\u202f536,99 €", "€ 23'053'536.99"),
    *(
        "57,6 %",
        "57,6%",
        "57.6%",
        "57,6\u00a0%",
        "0,576",
        "-12,5",
        "+3",
        "1,234",
        "1.234",
    ),
    *(
        "1,234,567",
        "1.234.567",
        "1.234,5",
        "1e6",
        ".5",
        "5.",
        "12 34",
        "1,2,3",
        "1.2.3",
    ),
    *("", "€", "%", "EBITDA", "B15", "-", "$1,200", "1200$", "12,345,67", "1,", "1-2"),
]


def test_the_page_reads_a_number_as_the_server_does(browser):
    """The page shows the saved value of what a number found: both must agree."""
    source = (Path(lazy_store.__file__).parent / "assets" / "app.html").read_text(
        encoding="utf-8"
    )
    reader = re.search(r"^function displayedNumbers\(.*?^}$", source, re.M | re.S)
    assert reader
    page = browser.new_page()
    read = page.evaluate(
        "([source, queries]) => {"
        " const read = new Function('return ' + source)();"
        " return queries.map(q => read(q).map(n => [n.lo, n.hi])) }",
        [reader[0], SPELLINGS],
    )
    page.close()
    for query, bounds in zip(SPELLINGS, read, strict=True):
        expected = lazy_store._search_numeric_ranges(query)
        assert [pytest.approx(pair, rel=1e-12) for pair in expected] == [
            tuple(pair) for pair in bounds
        ], query


@pytest.mark.parametrize("language", ["en", "fr"])
@pytest.mark.parametrize("tab", BOXES)
def test_a_failed_search_is_retried_from_the_keyboard(
    browser, live_search_app, tab, language
):
    """The failure stays with its search: nothing of it outlives a later result."""
    _, url, upload, _ = live_search_app
    project = upload("model.xlsx", build_consolidated_search_workbook())
    box, hits, attribute, retry = BOXES[tab]
    page = _open(browser, url, project, language)
    failing = {"on": True}

    def route(route):
        if failing["on"] and "q=EBITDA" in route.request.url:
            route.fulfill(
                status=503,
                content_type="application/json",
                body='{"error":{"message":"Service temporairement indisponible"}}',
            )
        else:
            route.continue_()

    page.route("**/nodes?*", route)
    try:
        SHOW[tab](page)
        page.locator(box).fill("EBITDA")
        button = page.locator(retry)
        playwright.expect(button).to_be_visible()
        playwright.expect(button).to_have_text(
            "Retry" if language == "en" else "Réessayer"
        )
        if tab == "graph":
            playwright.expect(page.locator("#graph-results")).to_contain_text(
                "Search failed. Service temporarily unavailable"
                if language == "en"
                else "La recherche a échoué. Service temporairement indisponible"
            )
        failing["on"] = False
        button.focus()
        playwright.expect(button).to_be_focused()
        page.keyboard.press("Enter")
        playwright.expect(page.locator(hits).first).to_have_attribute(
            attribute, "Exec_Summary!B6"
        )
        playwright.expect(button).to_be_hidden()
        playwright.expect(page.locator("#message")).to_have_text("")
        playwright.expect(page.locator(box)).to_be_focused()
    finally:
        page.close()


@pytest.mark.parametrize("language", ["en", "fr"])
@pytest.mark.parametrize("tab", BOXES)
def test_a_search_without_an_answer_ends_and_lets_the_next_one_go(
    browser, live_search_app, tab, language
):
    """One search is sent at a time: one that never ends would block the rest."""
    _, url, upload, _ = live_search_app
    project = upload("model.xlsx", build_consolidated_search_workbook())
    box, hits, attribute, retry = BOXES[tab]
    page = browser.new_page(viewport={"width": 1440, "height": 900})
    page.set_default_timeout(15000)
    page.clock.install()  # Time still runs, and can be moved on.
    page.goto(f"{url}/?lang={language}&project={project['id']}")
    page.locator("#connection[data-state='ok']").wait_for(state="attached")
    held = []

    def route(route):
        if "q=TaxRate" in route.request.url:
            held.append(route)  # Neither answered nor refused.
        else:
            route.continue_()

    page.route("**/nodes?*", route)
    try:
        SHOW[tab](page)
        page.locator(box).fill("TaxRate")
        for _ in range(100):
            if held:
                break
            page.wait_for_timeout(50)
        assert held
        page.clock.fast_forward(31_000)
        button = page.locator(retry)
        playwright.expect(button).to_be_visible()
        shown = page.locator(".node-error-bar:visible").first
        playwright.expect(shown).to_contain_text(
            "No answer from the server within 30 s"
            if language == "en"
            else "Pas de réponse du serveur en 30 s",
            use_inner_text=True,
        )
        page.locator(box).fill("EBITDA")
        playwright.expect(page.locator(hits).first).to_have_attribute(
            attribute, "Exec_Summary!B6"
        )
        playwright.expect(button).to_be_hidden()
    finally:
        page.close()


def test_enter_in_an_empty_search_box_opens_nothing(browser, live_search_app):
    _, url, upload, gate = live_search_app
    project = upload("model.xlsx", build_consolidated_search_workbook())
    page = _open(browser, url, project)
    try:
        open_cell_list(page)
        page.locator("#node-list [data-node]").first.wait_for()
        gate["requests"].clear()
        page.locator("#search").press("Enter")
        page.locator("#search").fill("   ")
        page.locator("#search").press("Enter")
        # A search that does open its first result shows the page still answers.
        page.locator("#search").fill("EBITDA")
        page.locator("#search").press("Enter")
        playwright.expect(page.locator(".graph-reader-heading h3")).to_contain_text(
            "Exec_Summary · B6"
        )
        opened = [
            parse_qs(qs)["nodeId"]
            for _, path, qs in gate["requests"]
            if path.endswith("/neighborhood")
        ]
        assert opened and set(map(tuple, opened)) == {("Exec_Summary!B6",)}
    finally:
        page.close()


def test_a_jump_to_a_sheet_of_the_open_workspace_drops_the_former_search(
    browser, live_search_app
):
    _, url, upload, _ = live_search_app
    project = upload("model.xlsx", build_consolidated_search_workbook())
    page = _open(browser, url, project)
    try:
        open_cell_list(page)
        page.locator("#search").fill("TaxRate")
        playwright.expect(
            page.locator("#node-list [data-node='Assumptions!C2']")
        ).to_be_enabled()
        page.evaluate(
            "project => window.linexcelOpenWorkspace("
            "{projectId: project, sheet: 'Cashflow'})",
            project["id"],
        )
        playwright.expect(
            page.locator("#node-list [data-node='Cashflow!F7']")
        ).to_be_enabled()
        playwright.expect(page.locator("#search")).to_have_value("")
        playwright.expect(page.locator("#sheet-filter")).to_have_value("Cashflow")
    finally:
        page.close()
