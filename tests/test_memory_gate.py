"""Finding what a cycle reaches costs memory in proportion to the workbook.

The `memory` gate of scripts/check.py runs this file. Its checks pass or fail
under a kernel memory cap and never read a clock, so a slow runner cannot flip
them: the analysis budget below is far above what they need.

One circular reference among 40,000 formulas used to ask the engine for a trace
from every formula at once, about 1.6 GiB, and the analysis stopped on its
memory cap. A walk over each cell's direct dependents needs about 100 MiB, so a
cap of 512 MiB leaves a factor of three on either side.
"""

from __future__ import annotations

import zipfile
from pathlib import Path

import pytest

from linexcel import ExecutionPolicy, analyze

pytestmark = pytest.mark.slow  # the commit hook leaves it to the memory gate

MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = "http://schemas.openxmlformats.org/package/2006"
SHEET_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml"


def one_cycle_among(formulas: int, path: Path) -> Path:
    """Rows of A (input), B = A*2, C = B+A, plus E1 = F1+1 and F1 = E1+1.

    Every formula carries the value Excel would have saved; the two cells of
    the cycle carry 0. Written as XML so 40,000 formulas take a second.
    """

    def cell(ref: str, value: int, formula: str | None = None) -> str:
        code = f"<f>{formula}</f>" if formula else ""
        return f'<c r="{ref}">{code}<v>{value}</v></c>'

    rows = []
    for r in range(1, formulas // 2 + 1):
        a = r % 997 + 1
        xml = cell(f"A{r}", a) + cell(f"B{r}", a * 2, f"A{r}*2")
        xml += cell(f"C{r}", a * 3, f"B{r}+A{r}")
        if r == 1:
            xml += cell("E1", 0, "F1+1") + cell("F1", 0, "E1+1")
        rows.append(f'<row r="{r}">{xml}</row>')
    parts = {
        "[Content_Types].xml": (
            f'<Types xmlns="{PKG}/content-types">'
            '<Default Extension="rels" ContentType='
            '"application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            f'<Override PartName="/xl/workbook.xml" ContentType="{SHEET_TYPE}'
            '.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml"'
            f' ContentType="{SHEET_TYPE}.worksheet+xml"/></Types>'
        ),
        "_rels/.rels": (
            f'<Relationships xmlns="{PKG}/relationships"><Relationship Id="rId1"'
            f' Type="{REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>'
        ),
        "xl/workbook.xml": (
            f'<workbook xmlns="{MAIN}" xmlns:r="{REL}"><sheets>'
            '<sheet name="Loop" sheetId="1" r:id="rId1"/></sheets></workbook>'
        ),
        "xl/_rels/workbook.xml.rels": (
            f'<Relationships xmlns="{PKG}/relationships"><Relationship Id="rId1"'
            f' Type="{REL}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>'
        ),
        "xl/worksheets/sheet1.xml": (
            f'<worksheet xmlns="{MAIN}"><sheetData>{"".join(rows)}'
            "</sheetData></worksheet>"
        ),
    }
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as package:
        for name, xml in parts.items():
            package.writestr(name, '<?xml version="1.0" encoding="UTF-8"?>' + xml)
    return path


@pytest.fixture(scope="module")
def cycle_workbook(tmp_path_factory) -> Path:
    return one_cycle_among(40_000, tmp_path_factory.mktemp("memory") / "loop.xlsx")


def test_one_cycle_among_many_formulas_fits_a_small_worker(cycle_workbook):
    result = analyze(
        cycle_workbook,
        execution=ExecutionPolicy(seconds=600, memory_mb=512, memory_retries=0),
    )
    execution = result.graph["meta"]["execution"]
    assert execution["status"] == "completed", execution["failure"]
    # The cycle is located, not assumed everywhere: only it loses its reading.
    assert any(
        "without workbook iteration enabled: cyclic cells and their dependents" in w
        for w in result.warnings
    ), result.warnings
    nodes = {node["addr"]: node for node in result.nodes if node.get("formula")}
    assert nodes["E1"]["valueSource"] == "file"
    assert nodes["F1"]["valueSource"] == "file"
    assert nodes["C1"]["valueSource"] == "engine"
    assert nodes["C1"]["value"] == 6
