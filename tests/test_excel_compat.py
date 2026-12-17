"""Deterministic Excel oracles, never expected values copied from file caches."""

import io
import zipfile

import pytest
from calculated import Calculated
from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName


def imported(workbook):
    output = io.BytesIO()
    workbook.save(output)
    return Calculated(output.getvalue())


def test_sumproduct_range_inputs_dependency_and_changed_source():
    wb = Workbook()
    ws = wb.active
    ws.title = "S"
    for r, value in enumerate([2, "3", True, "x", None], 1):
        ws.cell(r, 1, value)
        ws.cell(r, 2, 10)
    ws["C1"] = "=SUMPRODUCT(A1:A5,B1:B5)"
    ws["D1"] = "=C1+7"
    engine = imported(wb)
    assert engine.evaluate_cell("S", 1, 4) == 27
    assert engine.get_value("S", 1, 3) == 20


def test_error_input_propagates_through_dependents_while_equal_text_does_not():
    wb = Workbook()
    ws = wb.active
    ws.title = "S"
    ws["A1"] = "#VALUE!"
    ws["A2"] = "#VALUE!"
    ws["A2"].data_type = "s"
    ws["B1"] = '=A1&" copied"'
    ws["B2"] = '=A2&" copied"'
    ws["C1"] = '=IFERROR(B1,"handled")'
    engine = imported(wb)
    assert engine.get_value("S", 1, 2) == {"type": "Error", "kind": "Value"}
    assert engine.get_value("S", 2, 2) == "#VALUE! copied"
    assert engine.get_value("S", 1, 3) == "handled"


def test_names_constants_scope_shadowing_and_lexical_let():
    wb = Workbook()
    ws = wb.active
    ws.title = "S"
    other = wb.create_sheet("Other Sheet")
    wb.defined_names.add(DefinedName("CompanyName", attr_text='"Contoso Ltd"'))
    wb.defined_names.add(DefinedName("Rate", attr_text="4"))
    other.defined_names.add(DefinedName("Rate", attr_text="9"))
    ws["A1"] = "=CompanyName"
    ws["A2"] = '=A1&" invoice"'
    ws["B1"] = "=Rate*2"
    other["B1"] = "=Rate*2"
    ws["B2"] = "='Other Sheet'!Rate*3"
    ws["B3"] = "=LET(Rate,2,Rate*3)"
    ws["B4"] = "=LET(Rate,Rate+1,Rate*3)"
    engine = imported(wb)
    assert engine.get_value("S", 1, 1) == "Contoso Ltd"
    assert engine.get_value("S", 2, 1) == "Contoso Ltd invoice"
    assert engine.get_value("S", 1, 2) == 8
    assert engine.get_value("Other Sheet", 1, 2) == 18
    assert engine.get_value("S", 2, 2) == 27
    assert engine.get_value("S", 3, 2) == 6
    assert engine.get_value("S", 4, 2) == 15


def test_named_absolute_formula_reads_updated_dependencies():
    wb = Workbook()
    ws = wb.active
    ws.title = "S"
    ws["A1"] = 7
    wb.defined_names.add(DefinedName("Rate", attr_text="'S'!$A$1"))
    wb.defined_names.add(DefinedName("TwiceRate", attr_text="Rate*2"))
    ws["B1"] = "=TwiceRate+1"
    engine = imported(wb)
    assert engine.evaluate_cell("S", 1, 2) == 15


def test_name_scope_casefold_and_unknown_sheet_no_global_fallback():
    wb = Workbook()
    ws = wb.active
    ws.title = "S"
    other = wb.create_sheet("Other")
    wb.defined_names.add(DefinedName("Rate", attr_text="2"))
    other.defined_names.add(DefinedName("Rate", attr_text="5"))
    other["A1"] = "=other!Rate+Rate"
    other["A2"] = "=Missing!Rate"
    engine = imported(wb)
    assert engine.get_value("Other", 1, 1) == 10
    assert engine.get_value("Other", 2, 1) is None
    assert "Missing!Rate" in engine.why("Other", 2, 1)


def test_restore_empty_text_inputs_preserves_xstring_escapes():
    import zipfile

    from calculated import Calculated

    wb = Workbook()
    ws = wb.active
    ws.title = "S"
    ws["A1"] = "placeholder"
    ws["B1"] = "=LEN(A1)"
    buf = io.BytesIO()
    wb.save(buf)
    out = io.BytesIO()
    with (
        zipfile.ZipFile(io.BytesIO(buf.getvalue())) as zin,
        zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout,
    ):
        for item in zin.infolist():
            raw = zin.read(item.filename)
            if item.filename == "xl/worksheets/sheet1.xml":
                raw = raw.replace(
                    b'<c r="A1" t="inlineStr"><is><t>placeholder</t></is></c>',
                    b'<c r="A1" t="inlineStr"><is><t>line1_x000A_line2</t></is></c>',
                )
            zout.writestr(item, raw)
    engine = Calculated(out.getvalue())
    assert engine.get_value("S", 1, 1) == "line1\nline2"
    assert engine.get_value("S", 1, 2) == 11.0


def test_external_formula_with_table_row_reference_keeps_table_adaptation(tmp_path):
    from openpyxl.worksheet.table import Table

    from linexcel.analyzer import analyze_workbook
    from linexcel.execution import ExecutionPolicy

    ref_wb = Workbook()
    ref_ws = ref_wb.active
    ref_ws.title = "Data"
    ref_ws["A1"] = 5
    ref_path = tmp_path / "ref.xlsx"
    ref_wb.save(ref_path)

    wb = Workbook()
    ws = wb.active
    ws.title = "S"
    ws["A1"], ws["B1"] = "Amount", "Total"
    ws["A2"] = 12
    ws["B2"] = "=SalesTable[@Amount]+'[ref.xlsx]Data'!A1"
    ws.add_table(Table(displayName="SalesTable", ref="A1:B2"))
    buf = io.BytesIO()
    wb.save(buf)

    result = analyze_workbook(
        buf.getvalue(),
        refs_dir=tmp_path,
        execution=ExecutionPolicy(isolated=False),
    )
    nodes = {n["id"]: n for n in result["graph"]["nodes"]}
    assert nodes["c:S!B2"]["value"] == 17.0
    assert nodes["c:S!B2"]["valueSource"] == "external"


def test_3d_span_with_escaped_apostrophe_and_unicode_sheet_names():
    from linexcel.analyzer import analyze_workbook
    from linexcel.execution import ExecutionPolicy

    wb = Workbook()
    s1 = wb.active
    s1.title = "Été"
    s2 = wb.create_sheet("Q1'26")
    s3 = wb.create_sheet("Hiver")
    out = wb.create_sheet("Out")
    s1["A1"], s2["A1"], s3["A1"] = 10, 20, 30
    out["A1"] = "=SUM('Été:Q1''26'!A1)"
    out["A2"] = "=SUM(Été:Hiver!A1)"
    buf = io.BytesIO()
    wb.save(buf)
    result = analyze_workbook(buf.getvalue(), execution=ExecutionPolicy(isolated=False))
    nodes = {n["id"]: n for n in result["graph"]["nodes"]}
    assert nodes["c:Out!A1"]["value"] == 30.0
    assert nodes["c:Out!A2"]["value"] == 60.0


def test_chained_defined_names_are_bounded_natively_without_crashing():
    """formualizer 0.17.0 enforces one nesting limit across caller-relative names."""
    wb = Workbook()
    ws = wb.active
    ws.title = "S"
    ws["B1"] = 1
    wb.defined_names.add(DefinedName("DEEP_1", attr_text="B1+" + "+".join(["1"] * 100)))
    for idx in range(2, 10):
        wb.defined_names.add(
            DefinedName(
                f"DEEP_{idx}",
                attr_text=f"DEEP_{idx - 1}+" + "+".join(["1"] * 100),
            )
        )
    ws["A1"] = "=DEEP_9"
    engine = imported(wb)
    assert engine.get_value("S", 1, 1) is None
    assert engine.why("S", 1, 1)


def test_explicit_empty_text_is_not_an_absent_cell():
    wb = Workbook()
    ws = wb.active
    ws.title = "S"
    ws["A1"] = ""
    ws["B1"] = "=COUNTA(A1:A2)"
    ws["B2"] = "=ISBLANK(A1)"
    ws["B3"] = "=ISBLANK(A2)"
    engine = imported(wb)
    assert [engine.get_value("S", r, 2) for r in [1, 2, 3]] == [1, False, True]


def test_whitespace_text_survives_import_and_comparison():
    wb = Workbook()
    ws = wb.active
    ws.title = "S"
    ws["A1"] = " "
    ws["B1"] = '=A1=""'
    ws["B2"] = "=ISBLANK(A1)"
    ws["B3"] = '=IF(A1="","empty","space")'
    engine = imported(wb)
    assert [engine.get_value("S", r, 2) for r in [1, 2, 3]] == [False, False, "space"]


@pytest.mark.parametrize("epoch", ["1900", "1904"])
def test_dates_match_excel_serial_oracles_and_update_dependents(epoch):
    from openpyxl.utils.datetime import CALENDAR_MAC_1904, CALENDAR_WINDOWS_1900

    wb = Workbook()
    wb.epoch = CALENDAR_MAC_1904 if epoch == "1904" else CALENDAR_WINDOWS_1900
    ws = wb.active
    ws.title = "S"
    ws["A1"] = 2026
    ws["B1"] = "=DATE(A1,2,1)"
    ws["B2"] = f"=B1-{44592 if epoch == '1904' else 46054}"
    ws["B3"] = "=B2+1"
    formulas = [
        "=DATE(1900,2,29)",
        "=DATE(1900,3,0)",
        "=DATE(1900,1,0)",
        "=DATE(1900,1,-1)",
        "=DATE(1904,1,1)",
        "=DATE(9999,12,31)",
        "=DATE(9999,12,32)",
        '=DATE("2026","2","1")',
    ]
    for row, formula in enumerate(formulas, 5):
        ws.cell(row, 2, formula)
    engine = imported(wb)
    num = {"type": "Error", "kind": "Num"}
    expected = (
        [60, 60, 0, num, 1462, 2958465, num, 46054]
        if epoch == "1900"
        else [num, num, num, num, 0, 2957003, num, 44592]
    )
    assert [engine.get_value("S", row, 2) for row in range(5, 13)] == expected
    assert engine.get_value("S", 2, 2) == 0
    assert engine.get_value("S", 3, 2) == 1


@pytest.mark.parametrize("epoch", ["1900", "1904"])
def test_day_month_year_keep_numeric_serial_60_from_source(epoch):
    from openpyxl.utils.datetime import CALENDAR_MAC_1904, CALENDAR_WINDOWS_1900

    wb = Workbook()
    wb.epoch = CALENDAR_MAC_1904 if epoch == "1904" else CALENDAR_WINDOWS_1900
    ws = wb.active
    ws.title = "S"
    values = [0, -1, 60, 60.75, "60", "2026-02-01"]
    for row, value in enumerate(values, 1):
        ws.cell(row, 1, value).number_format = "yyyy-mm-dd"
        for col, part in enumerate(["DAY", "MONTH", "YEAR"], 2):
            ws.cell(row, col, f"={part}(A{row})")
    engine = imported(wb)
    num = {"type": "Error", "kind": "Num"}
    expected = (
        [[0, 1, 1900], [num] * 3, *([[29, 2, 1900]] * 3), [1, 2, 2026]]
        if epoch == "1900"
        else [[1, 1, 1904], [num] * 3, *([[1, 3, 1904]] * 3), [1, 2, 2026]]
    )
    assert [
        [engine.get_value("S", row, col) for col in (2, 3, 4)] for row in range(1, 7)
    ] == expected
    assert engine.get_value("S", 3, 1) == 60


def test_prefixed_xml_formula_still_gets_typed_operator_correction():
    from xml.etree import ElementTree as ET

    wb = Workbook()
    wb.active.title = "S"
    wb.active["A1"] = '=IFERROR(#N/A&"x","caught")'
    stream = io.BytesIO()
    wb.save(stream)
    result = io.BytesIO()
    with zipfile.ZipFile(stream) as source, zipfile.ZipFile(result, "w") as target:
        for entry in source.infolist():
            content = source.read(entry.filename)
            if entry.filename == "xl/worksheets/sheet1.xml":
                content = ET.tostring(ET.fromstring(content))
            target.writestr(entry, content)
    engine = Calculated(result.getvalue())
    assert engine.evaluate_cell("S", 1, 1) == "caught"


def test_false_formula_cache_is_never_a_calculation_oracle():
    wb = Workbook()
    ws = wb.active
    ws.title = "S"
    ws["A1"] = '=SUMPRODUCT({2,"3"},{10,10})'
    ws["A2"] = "=A1+1"
    stream = io.BytesIO()
    wb.save(stream)
    patched = io.BytesIO()
    with zipfile.ZipFile(stream) as source, zipfile.ZipFile(patched, "w") as target:
        for entry in source.infolist():
            content = source.read(entry.filename)
            if entry.filename == "xl/worksheets/sheet1.xml":
                content = content.replace(b"<v></v>", b"<v>999999</v>")
            target.writestr(entry, content)
    engine = Calculated(patched.getvalue())
    assert engine.evaluate_cell("S", 2, 1) == 21
