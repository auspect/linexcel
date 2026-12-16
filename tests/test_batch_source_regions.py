"""Excel-saved array caches and supported 3D references recalculate in batch."""

import io
import zipfile

import pytest
from openpyxl import Workbook
from openpyxl.worksheet.formula import ArrayFormula

from linexcel import ExecutionPolicy, analyze
from linexcel.engine import _open_workbook

_DYNAMIC_ARRAY_METADATA = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
    'xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray">'
    '<metadataTypes count="1"><metadataType name="XLDAPR" '
    'minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" '
    'splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" '
    'coerce="1" cellMeta="1"/></metadataTypes><futureMetadata name="XLDAPR" '
    'count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}">'
    '<xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk>'
    '</futureMetadata><cellMetadata count="1"><bk><rc t="1" v="0"/></bk>'
    "</cellMetadata></metadata>"
)


def package(book, *, dynamic_anchors: tuple[str, ...] = ()):
    stream = io.BytesIO()
    book.save(stream)
    raw = stream.getvalue()
    if not dynamic_anchors:
        return raw
    output = io.BytesIO()
    with (
        zipfile.ZipFile(io.BytesIO(raw)) as zin,
        zipfile.ZipFile(output, "w", zipfile.ZIP_DEFLATED) as zout,
    ):
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "xl/worksheets/sheet1.xml":
                for anchor in dynamic_anchors:
                    data = data.replace(
                        f'<c r="{anchor}">'.encode(),
                        f'<c r="{anchor}" cm="1">'.encode(),
                        1,
                    )
                    data = data.replace(
                        f'<c r="{anchor}" t="n">'.encode(),
                        f'<c r="{anchor}" cm="1" t="n">'.encode(),
                        1,
                    )
            elif item.filename == "[Content_Types].xml":
                data = data.replace(
                    b"</Types>",
                    b'<Override PartName="/xl/metadata.xml" ContentType="application/'
                    b"vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata"
                    b'+xml"/></Types>',
                )
            elif item.filename == "xl/_rels/workbook.xml.rels":
                data = data.replace(
                    b"</Relationships>",
                    b'<Relationship Id="rIdMeta" Type="http://schemas.openxmlformats.'
                    b'org/officeDocument/2006/relationships/sheetMetadata" '
                    b'Target="metadata.xml"/></Relationships>',
                )
            zout.writestr(item, data)
        zout.writestr("xl/metadata.xml", _DYNAMIC_ARRAY_METADATA)
    return output.getvalue()


def dynamic_array_package(formula="=SEQUENCE(3,2)", *, sheet_name=None):
    book = array_book(formula)
    if sheet_name is not None:
        book.active.title = sheet_name
    return package(book, dynamic_anchors=("A1",))


def array_book(formula="=SEQUENCE(3,2)"):
    book = Workbook()
    sheet = book.active
    sheet["A1"] = ArrayFormula(ref="A1:B3", text=formula)
    for cell in ("B1", "A2", "B2", "A3", "B3"):
        sheet[cell] = 999
    # Excel writes the # operator as ANCHORARRAY in the stored package.
    sheet["D1"] = "=SUM(_xlfn.ANCHORARRAY(A1))"
    sheet["D2"] = "=INDEX(_xlfn.ANCHORARRAY(A1),3,2)"
    sheet["D3"] = "=D1+D2"
    sheet["E1"] = "=SUM(A2:B3)"
    return book


@pytest.mark.parametrize("targeted", [False, True])
def test_saved_array_children_are_not_inputs_or_spill_blockers(targeted):
    result = analyze(
        dynamic_array_package(),
        targets=["Sheet!D3"] if targeted else None,
        execution=ExecutionPolicy(isolated=False),
    )
    nodes = {node.get("addr"): node for node in result.nodes}
    for address, expected in (("D1", 21), ("D2", 6), ("D3", 27)):
        assert nodes[address]["value"] == expected
        assert nodes[address]["valueSource"] == "engine"
    assert nodes["D1"]["sourceFormula"] == "=SUM(_xlfn.ANCHORARRAY(A1))"


def test_target_of_only_array_children_recalculates_the_anchor():
    result = analyze(
        dynamic_array_package(),
        targets=["Sheet!E1"],
        execution=ExecutionPolicy(isolated=False),
    )
    node = next(node for node in result.nodes if node.get("addr") == "E1")
    assert node["value"] == 18
    assert node["valueSource"] == "engine"


def test_array_child_retains_its_row_and_column_labels():
    book = Workbook()
    sheet = book.active
    sheet["B4"] = "P4"
    sheet["C1"] = "Price"
    sheet["C3"] = ArrayFormula(ref="C3:C5", text="=SEQUENCE(3)")
    sheet["C4"] = 999
    sheet["C5"] = 3
    result = analyze(
        package(book, dynamic_anchors=("C3",)),
        targets=["Sheet!C4"],
        execution=ExecutionPolicy(isolated=False),
    )
    child = next(node for node in result.nodes if node.get("addr") == "C4")
    assert child["kind"] == "array_result"
    assert {(label["cell"], label["text"]) for label in child["cellLabels"]} == {
        ("B4", "P4"),
        ("C1", "Price"),
    }


@pytest.mark.parametrize("dynamic", [False, True], ids=["cse", "spill"])
@pytest.mark.parametrize("target", [None, "A2", "F1", "E1"])
def test_array_owner_survives_tracing_children(dynamic, target):
    book = array_book()
    book.active["F1"] = "=A2+1"
    result = analyze(
        package(book, dynamic_anchors=("A1",) if dynamic else ()),
        targets=[f"Sheet!{target}"] if target else None,
        execution=ExecutionPolicy(isolated=False),
    )
    nodes = {node["addr"]: node for node in result.nodes}
    edges = {(edge["source"], edge["target"]) for edge in result.edges}
    child = nodes["A2:B3" if target == "E1" else "A2"]
    assert (nodes["A1"]["id"], child["id"]) in edges
    assert child["kind"] != "input"
    assert all(
        sample["sourceValueProvenance"]["role"] == "formula_cache"
        for sample in child["values"]
    )
    if target != "E1":
        assert child["value"] == 3 and child["cachedValue"] == 999
        assert child["cachedAgreement"] == "differ"
    if target in {"E1", "F1"}:
        assert (child["id"], nodes[target]["id"]) in edges


@pytest.mark.parametrize("targeted", [False, True])
@pytest.mark.parametrize("target", ["D3", "E1"])
@pytest.mark.parametrize("formula", ["=SEQUENCE(2,2)", "=SEQUENCE(1,1)"])
def test_changed_array_extent_and_dependents_are_not_certified(
    targeted, target, formula
):
    result = analyze(
        dynamic_array_package(formula),
        targets=[f"Sheet!{target}"] if targeted else None,
        execution=ExecutionPolicy(isolated=False),
    )
    for node in result.nodes:
        if node.get("addr") in {"D1", "D2", "D3", "E1"}:
            assert node.get("valueSource") != "engine"
            assert node["value"] is None
            assert node["steps"] is None
    assert any("extent" in warning for warning in result.warnings)


@pytest.mark.parametrize("targeted", [False, True])
def test_legacy_cse_array_evaluates_in_fixed_extent_without_anchorarray(targeted):
    """<f t="array"> without XLDAPR metadata is legacy CSE, not a dynamic spill."""
    result = analyze(
        package(array_book()),
        targets=["Sheet!E1", "Sheet!D1"] if targeted else None,
        execution=ExecutionPolicy(isolated=False),
    )
    nodes = {node.get("addr"): node for node in result.nodes}
    assert nodes["E1"]["value"] == 18
    assert nodes["E1"]["valueSource"] == "engine"
    assert nodes["D1"]["value"] == "#REF!"
    assert nodes["D1"]["valueSource"] == "engine"


@pytest.mark.parametrize("targeted", [False, True])
@pytest.mark.parametrize("function, expected", [("SUM", 36), ("AVERAGE", 6)])
def test_batch_3d_aggregate_recalculates_source_order_references(
    targeted, function, expected
):
    book = Workbook()
    book.active.title = "First month"
    book.create_sheet("Middle")
    book.create_sheet("Last month")
    output = book.create_sheet("Output")
    for index, sheet in enumerate(book.worksheets[:3], 1):
        sheet["A1"] = index
        sheet["A2"] = "=5*2"
    output["A1"] = f"={function}('Last month:First month'!A1:A2)"
    output["A2"] = "=A1*2"
    result = analyze(
        package(book),
        targets=["Output!A2"] if targeted else None,
        execution=ExecutionPolicy(isolated=False),
    )
    node = next(node for node in result.nodes if node["id"] == "c:Output!A2")
    assert node["value"] == expected * 2
    assert node["valueSource"] == "engine"
    assert result.engine.get_formula("Output", 1, 1).lstrip("=") == output[
        "A1"
    ].value.lstrip("=")


@pytest.mark.parametrize("sheet_name", ["Sheet", "My Data", "O'Brien's Data"])
def test_native_private_copy_leaves_source_array_values_intact(sheet_name):
    data = dynamic_array_package(sheet_name=sheet_name)
    workbook = _open_workbook(data, parallel=False)
    workbook.evaluate_all()
    assert workbook.get_value(sheet_name, 3, 2) == 6
    from openpyxl import load_workbook

    assert load_workbook(io.BytesIO(data), data_only=True).active["B3"].value == 999
    result = analyze(data, execution=ExecutionPolicy(isolated=False))
    node = next(node for node in result.nodes if node.get("addr") == "D3")
    assert node["value"] == 27
    assert node["valueSource"] == "engine"


def test_dynamic_array_metadata_respects_fdynamic_default_and_rel_target():
    from linexcel.engine import _read_array_regions

    # Custom sheetMetadata target path (xl/metadata1.xml) must be resolved via rels.
    base = dynamic_array_package()
    renamed = io.BytesIO()
    with (
        zipfile.ZipFile(io.BytesIO(base)) as zin,
        zipfile.ZipFile(renamed, "w", zipfile.ZIP_DEFLATED) as zout,
    ):
        for item in zin.infolist():
            raw = zin.read(item.filename)
            name = item.filename
            if name == "xl/metadata.xml":
                name = "xl/metadata1.xml"
            elif name == "xl/_rels/workbook.xml.rels":
                raw = raw.replace(b'Target="metadata.xml"', b'Target="metadata1.xml"')
            elif name == "[Content_Types].xml":
                raw = raw.replace(b"/xl/metadata.xml", b"/xl/metadata1.xml")
            zout.writestr(name, raw)
    dynamic_regions, _ = _read_array_regions(renamed.getvalue())
    assert ("Sheet", 1, 1) in dynamic_regions

    # Omitted fDynamic defaults to false per MS-XLSX and formualizer 0.17.0.
    omitted = io.BytesIO()
    with (
        zipfile.ZipFile(io.BytesIO(base)) as zin,
        zipfile.ZipFile(omitted, "w", zipfile.ZIP_DEFLATED) as zout,
    ):
        for item in zin.infolist():
            raw = zin.read(item.filename)
            if item.filename == "xl/metadata.xml":
                raw = raw.replace(b'fDynamic="1" ', b"")
            zout.writestr(item, raw)
    dynamic_omitted, all_omitted = _read_array_regions(omitted.getvalue())
    assert dynamic_omitted == {}
    assert "Sheet" in all_omitted


def test_dynamic_array_on_boolean_named_sheet_verifies_spill_extent():
    data = dynamic_array_package(sheet_name="TRUE")
    result = analyze(data, execution=ExecutionPolicy(isolated=False))
    node = next(node for node in result.nodes if node.get("addr") == "D3")
    assert node["value"] == 27
    assert node["valueSource"] == "engine"
