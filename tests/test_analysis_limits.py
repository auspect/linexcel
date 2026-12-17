"""Public ceilings are validated, observable, and never produce partial proofs."""

import io
import zipfile

from openpyxl import Workbook

from linexcel import analyze


def workbook(cells):
    wb = Workbook()
    wb.active.title = "S"
    for address, value in cells.items():
        wb.active[address] = value
    output = io.BytesIO()
    wb.save(output)
    return output.getvalue()


def replace_part(data, part, transform):
    output = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as source:
        with zipfile.ZipFile(output, "w") as target:
            for name in source.namelist():
                content = source.read(name)
                target.writestr(name, transform(content) if name == part else content)
    return output.getvalue()


def test_node_limit_aggregates_excess_formulas_and_zero_is_honored():
    result = analyze(workbook({"A1": "=1+2", "B1": "=3*4"}), max_nodes_per_sheet=0)
    assert any(node["kind"] == "misc" for node in result.nodes)
    assert not any(node["kind"] in {"cell", "group"} for node in result.nodes)
