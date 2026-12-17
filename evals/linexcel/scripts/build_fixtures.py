"""Deterministically generate small Excel and CSV fixtures for linexcel skill evals.

Every answer is known by construction and all the data is made up. This script
writes ``evals/linexcel/fixtures/``, which Git ignores, with the expected answers
in ``ground_truth.json``. The large workbooks are in ``large_workbooks.py``.
"""

from __future__ import annotations

import io
import json
import shutil
import zipfile
from collections.abc import Mapping
from pathlib import Path
from xml.etree import ElementTree as ET

from large_workbooks import build_plant_model, build_stale_model, build_versions
from openpyxl import Workbook
from openpyxl.packaging.relationship import Relationship
from openpyxl.workbook.external_link.external import (
    ExternalBook,
    ExternalCell,
    ExternalLink,
    ExternalRow,
    ExternalSheetData,
    ExternalSheetDataSet,
    ExternalSheetNames,
)

SCRIPT_DIR = Path(__file__).resolve().parent
EVALS_DIR = SCRIPT_DIR.parent
FIXTURES_DIR = EVALS_DIR / "fixtures"
REPO_ROOT = EVALS_DIR.parent.parent
MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


def _inject_cached_values(
    xlsx_bytes: bytes, sheet_xml_path: str, caches: dict[str, str]
) -> bytes:
    """Inject explicit <v> cached values into formula cells of a worksheet XML."""
    out = io.BytesIO()
    with (
        zipfile.ZipFile(io.BytesIO(xlsx_bytes)) as zin,
        zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout,
    ):
        for name in zin.namelist():
            raw = zin.read(name)
            if name == sheet_xml_path:
                ET.register_namespace("", MAIN_NS)
                root = ET.fromstring(raw)
                ns = {"s": MAIN_NS}
                for cell_ref, val_text in caches.items():
                    cell_el = root.find(f".//s:c[@r='{cell_ref}']", ns)
                    if cell_el is None:
                        raise RuntimeError(
                            f"Cell {cell_ref} not found in {sheet_xml_path}"
                        )
                    v_el = cell_el.find("s:v", ns)
                    if v_el is None:
                        v_el = ET.SubElement(cell_el, f"{{{MAIN_NS}}}v")
                    v_el.text = val_text
                raw = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            zout.writestr(name, raw)
    return out.getvalue()


def _make_external_link(
    target: str, sheet: str, cache: Mapping[str, object] | None = None
) -> ExternalLink:
    rows = [
        ExternalRow(
            r=int("".join(ch for ch in addr if ch.isdigit())),
            cell=[
                ExternalCell(
                    r=addr,
                    v=str(val),
                    t="str" if isinstance(val, str) else None,
                )
            ],
        )
        for addr, val in (cache or {}).items()
    ]
    data = ExternalSheetDataSet(sheetData=[ExternalSheetData(sheetId=0, row=rows)])
    book = ExternalBook(
        sheetNames=ExternalSheetNames(sheetName=[sheet]),
        sheetDataSet=data if rows else None,
    )
    link = ExternalLink(externalBook=book)
    link.file_link = Relationship(
        type="externalLinkPath", Target=target, TargetMode="External"
    )
    return link


def _save_workbook_bytes(wb: Workbook) -> bytes:
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def build_01_stale_cache(out_dir: Path) -> dict[str, object]:
    """Task 01: Summary!C4 has formula =SUM(Inputs!B2:B5)*(1+Inputs!B6) = 1075, stale cache = 940."""
    wb = Workbook()
    ws_in = wb.active
    ws_in.title = "Inputs"
    ws_in["A1"] = "Quarter"
    ws_in["B1"] = "Amount"
    items = [("Q1", 120), ("Q2", 340), ("Q3", 215), ("Q4", 185)]
    for idx, (label, val) in enumerate(items, start=2):
        ws_in[f"A{idx}"] = label
        ws_in[f"B{idx}"] = val
    ws_in["A6"] = "TaxRate"
    ws_in["B6"] = 0.25

    ws_sum = wb.create_sheet("Summary")
    ws_sum["A1"] = "Metric"
    ws_sum["C1"] = "Total"
    ws_sum["A4"] = "GrossTotal"
    ws_sum["C4"] = "=SUM(Inputs!B2:B5)*(1+Inputs!B6)"

    raw = _save_workbook_bytes(wb)
    patched = _inject_cached_values(raw, "xl/worksheets/sheet2.xml", {"C4": "940"})
    dest = out_dir / "budget_stale.xlsx"
    dest.write_bytes(patched)
    return {
        "file": dest.name,
        "cell": "Summary!C4",
        "formula": "=SUM(Inputs!B2:B5)*(1+Inputs!B6)",
        "cached_value": 940,
        "recalculated_value": 1075,
        "agrees": False,
    }


def build_02_formula_anomaly(out_dir: Path) -> dict[str, object]:
    """Task 02: 40 rows in Orders!C2:C41; 39 use =B{r}*(1+Assumptions!$B$1), C29 uses =B29*1.25."""
    wb = Workbook()
    ws_a = wb.active
    ws_a.title = "Assumptions"
    ws_a["A1"] = "MarkupRate"
    ws_a["B1"] = 0.12

    ws_o = wb.create_sheet("Orders")
    ws_o["A1"] = "OrderID"
    ws_o["B1"] = "BaseCost"
    ws_o["C1"] = "ListPrice"
    for r in range(2, 42):
        ws_o[f"A{r}"] = f"ORD-{r:03d}"
        base = 400 if r == 29 else (50 + r * 5)
        ws_o[f"B{r}"] = base
        if r == 29:
            ws_o[f"C{r}"] = "=B29*1.25"
        else:
            ws_o[f"C{r}"] = f"=B{r}*(1+Assumptions!$B$1)"

    dest = out_dir / "pricing_rows.xlsx"
    wb.save(dest)
    return {
        "file": dest.name,
        "anomaly_cell": "Orders!C29",
        "anomaly_formula": "=B29*1.25",
        "anomaly_value": 500,
        "normal_count": 39,
    }


def build_03_external_link(out_dir: Path) -> dict[str, object]:
    """Task 03: consolidated.xlsx links to refs/rates_2026.xlsx (stale cache 1.05 -> 1050; true 1.18 -> 1180)."""
    refs_dir = out_dir / "refs"
    refs_dir.mkdir(parents=True, exist_ok=True)

    wb_ref = Workbook()
    ws_fx = wb_ref.active
    ws_fx.title = "FX"
    ws_fx["A1"] = "Pair"
    ws_fx["B1"] = "Rate"
    ws_fx["A2"] = "EURUSD"
    ws_fx["B2"] = 1.18
    ref_path = refs_dir / "rates_2026.xlsx"
    wb_ref.save(ref_path)

    wb_main = Workbook()
    ws_rep = wb_main.active
    ws_rep.title = "Report"
    ws_rep["A1"] = "Item"
    ws_rep["B1"] = "USD"
    ws_rep["A2"] = "ContractA"
    ws_rep["B2"] = "='[1]FX'!B2*1000"
    wb_main._external_links.extend(
        [_make_external_link("rates_2026.xlsx", "FX", {"B2": 1.05})]
    )
    raw = _save_workbook_bytes(wb_main)
    patched = _inject_cached_values(raw, "xl/worksheets/sheet1.xml", {"B2": "1050"})
    dest = out_dir / "consolidated.xlsx"
    dest.write_bytes(patched)
    return {
        "file": dest.name,
        "refs_file": "refs/rates_2026.xlsx",
        "external_workbook": "rates_2026.xlsx",
        "cell": "Report!B2",
        "stale_cached_value": 1050,
        "resolved_value": 1180,
    }


def build_04_targeted_kpi(out_dir: Path) -> dict[str, object]:
    """Task 04: 6-sheet workbook with decoy formulas; Dashboard!D5 depends only on RawA!B3 & Rates!B2."""
    wb = Workbook()
    ws_ra = wb.active
    ws_ra.title = "RawA"
    ws_ra["A1"] = "Key"
    ws_ra["B1"] = "Val"
    for r in range(2, 22):
        ws_ra[f"A{r}"] = f"ItemA{r}"
        ws_ra[f"B{r}"] = 250 if r == 3 else r * 11

    ws_rb = wb.create_sheet("RawB")
    ws_rb["A1"] = "Key"
    ws_rb["B1"] = "Val"
    for r in range(2, 22):
        ws_rb[f"A{r}"] = f"ItemB{r}"
        ws_rb[f"B{r}"] = r * 17

    ws_rates = wb.create_sheet("Rates")
    ws_rates["A1"] = "Name"
    ws_rates["B1"] = "Rate"
    ws_rates["A2"] = "Uplift"
    ws_rates["B2"] = 0.08
    ws_rates["A3"] = "DecoyRate"
    ws_rates["B3"] = 0.33

    ws_ca = wb.create_sheet("CalcA")
    ws_ca["A1"] = "Calc"
    ws_ca["C1"] = "Result"
    for r in range(2, 22):
        ws_ca[f"A{r}"] = f"Row{r}"
        if r == 4:
            ws_ca["C4"] = "=RawA!B3*(1+Rates!B2)"
        else:
            ws_ca[f"C{r}"] = f"=RawA!B{r}*2"

    ws_cb = wb.create_sheet("CalcB")
    ws_cb["A1"] = "Decoy"
    ws_cb["B1"] = "Out"
    for r in range(2, 22):
        ws_cb[f"A{r}"] = f"Decoy{r}"
        ws_cb[f"B{r}"] = f"=RawB!B{r}*(1+Rates!$B$3)"

    ws_dash = wb.create_sheet("Dashboard")
    ws_dash["A1"] = "KPI"
    ws_dash["D1"] = "Value"
    ws_dash["A2"] = "NoiseTotal"
    ws_dash["D2"] = "=SUM(CalcB!B2:B21)"
    ws_dash["A5"] = "TargetNet"
    ws_dash["D5"] = "=CalcA!C4-20"

    dest = out_dir / "multi_sheet_model.xlsx"
    wb.save(dest)
    return {
        "file": dest.name,
        "target_cell": "Dashboard!D5",
        "value": 250,
        "intermediate_cell": "CalcA!C4",
        "intermediate_value": 270,
        "input_cells": ["RawA!B3", "Rates!B2"],
    }


def build_05_static_vba(out_dir: Path) -> dict[str, object]:
    """Task 05: Copy existing synthetic repo fixture tests/fixtures/macros.xlsm."""
    src = REPO_ROOT / "tests" / "fixtures" / "macros.xlsm"
    if not src.exists():
        raise FileNotFoundError(f"Missing repo fixture: {src}")
    dest = out_dir / "vba_sample.xlsm"
    shutil.copyfile(src, dest)
    return {
        "file": dest.name,
        "module": "Module1",
        "procedures": ["Refresh", "Rate"],
        "writes": ["Synthesis!B10", "B3"],
        "reads": ["Params!A1"],
    }


def build_06_boundaries(out_dir: Path) -> dict[str, object]:
    """Task 06: Hidden sheet SecretRates, unresolved external link missing_vendor.xlsx, TODAY(), INDIRECT()."""
    wb = Workbook()
    ws_m = wb.active
    ws_m.title = "Metrics"
    ws_m["A1"] = "Check"
    ws_m["B1"] = "Formula"
    ws_m["A2"] = "AsOf"
    ws_m["B2"] = "=TODAY()"
    ws_m["A3"] = "DynamicPick"
    ws_m["B3"] = '=INDIRECT("SecretRates!B"&2)'
    ws_m["A4"] = "VendorQuote"
    ws_m["B4"] = "='[1]Quotes'!C3"

    ws_hidden = wb.create_sheet("SecretRates")
    ws_hidden.sheet_state = "hidden"
    ws_hidden["A1"] = "Tier"
    ws_hidden["B1"] = "Value"
    ws_hidden["A2"] = "Gold"
    ws_hidden["B2"] = 77

    wb._external_links.extend(
        [_make_external_link("missing_vendor.xlsx", "Quotes", {"C3": 555})]
    )
    dest = out_dir / "boundaries.xlsx"
    dest.write_bytes(_save_workbook_bytes(wb))
    return {
        "file": dest.name,
        "sheets": ["Metrics", "SecretRates"],
        "hidden_sheet": "SecretRates",
        "unresolved_external_workbook": "missing_vendor.xlsx",
        "volatile_cell": "Metrics!B2",
        "dynamic_cell": "Metrics!B3",
    }


def build_08_csv(out_dir: Path) -> dict[str, object]:
    """Task 08 (negative): Plain CSV sales aggregation."""
    dest = out_dir / "sales.csv"
    dest.write_text(
        "region,order_id,revenue\n"
        "North,N1,100\n"
        "South,S1,300\n"
        "North,N2,250\n"
        "South,S2,125\n"
        "North,N3,150\n"
        "South,S3,75\n",
        encoding="utf-8",
    )
    return {
        "file": dest.name,
        "north": 500,
        "south": 500,
        "total": 1000,
    }


def build(out: Path, rows: int = 60_000) -> dict[str, dict]:
    """Write every workbook in ``out``; return the expected answers by task."""
    out.mkdir(parents=True, exist_ok=True)
    plant = build_plant_model(out / "plant_model.xlsx", rows)
    return {
        "01-stale-cache-divergence": build_01_stale_cache(out),
        "02-formula-anomaly-in-table": build_02_formula_anomaly(out),
        "03-external-link-resolution": build_03_external_link(out),
        "04-targeted-upstream-kpi": build_04_targeted_kpi(out),
        "05-static-vba-audit": build_05_static_vba(out),
        "06-preflight-volatile-boundaries": build_06_boundaries(out),
        "07-neg-create-workbook": {
            "expected_file": "team_budget.xlsx",
            "sheet": "Budget",
            "cells": {
                "A2": "Travel",
                "B2": 1200,
                "A3": "Software",
                "B3": 800,
                "B4": "=SUM(B2:B3)",
            },
        },
        "08-neg-csv-aggregation": build_08_csv(out),
        "09-large-recalculation": {"answer": plant["recalculated"]},
        "10-large-impact": {"answer": plant["impact"]},
        "11-large-risks": {"answer": plant["risks"]},
        "12-version-diff": {
            "answer": build_versions(
                out / "plan_v1.xlsx", out / "plan_v2.xlsx", rows // 5
            )
        },
        "13-stale-results": {"answer": build_stale_model(out / "stale_model.xlsx")},
    }


def main() -> int:
    truth = build(FIXTURES_DIR)
    (FIXTURES_DIR / "ground_truth.json").write_text(
        json.dumps(truth, indent=2, ensure_ascii=False) + "\n",
        encoding="utf-8",
    )
    print(f"Generated fixtures in {FIXTURES_DIR}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
