"""Deterministic Excel oracles, never expected values copied from file caches."""

import io
import zipfile

import formualizer as fz
import pytest
from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName

from linexcel.engine import _open_workbook
from linexcel.excel_compat import (
    NameBindings,
    qualify_sheet_scoped_names,
    register_excel_functions,
)


def imported(workbook):
    output = io.BytesIO()
    workbook.save(output)
    return _open_workbook(output.getvalue(), parallel=False)


def native(formula, inputs=()):
    engine = fz.Workbook()
    engine.add_sheet("S")
    register_excel_functions(engine)
    for address, value in inputs:
        engine.set_value("S", *address, value)
    engine.set_formula("S", 20, 10, formula)
    return engine.evaluate_cell("S", 20, 10)


@pytest.mark.parametrize(
    "formula,expected",
    [
        ('=SUMPRODUCT({2,"3",TRUE,"x"},{10,10,10,10})', 20),
        ('=SUMPRODUCT({2,"3"}*{10,10})', 50),
        ("=SUMPRODUCT({1,2;3,4},{5,6;7,8})", 70),
        ("=SUMPRODUCT({TRUE,FALSE})", 0),
        ('=SUMPRODUCT({"#VALUE!",4},{5,6})', 24),
        ("=SUMPRODUCT({1,2},{1;2})", {"type": "Error", "kind": "Value"}),
        ("=SUMPRODUCT({0,#N/A},{0,0})", {"type": "Error", "kind": "Na"}),
        ('=SUMPRODUCT({"x",#VALUE!},{0,0})', {"type": "Error", "kind": "Value"}),
    ],
)
def test_sumproduct_excel_typed_arrays(formula, expected):
    assert native(formula) == expected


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
    engine.set_value("S", 1, 1, 5)
    assert engine.evaluate_cell("S", 1, 4) == 57
    assert engine.get_value("S", 1, 3) == 50


@pytest.mark.parametrize(
    "formula,expected",
    [
        ('=#VALUE!&" copied"', {"type": "Error", "kind": "Value"}),
        ('="#VALUE!"&" copied"', "#VALUE! copied"),
        ('=IFERROR(#VALUE!&" copied","handled")', "handled"),
        ('=IF(FALSE,#VALUE!&" copied",1)', 1),
        ('=1&TRUE&" x"', "1TRUE x"),
        ('=1="1"', False),
        ('=1<"1"', True),
        ('="a"="A"', True),
        ("=TRUE=1", False),
        ('=TRUE>"z"', True),
        ("=A1=0", True),
        ('=A1=""', True),
        ("=A1=FALSE", True),
        ('=#N/A="#N/A"', {"type": "Error", "kind": "Na"}),
        ('=SUMPRODUCT(--({1,2}="1"))', 0),
    ],
)
def test_typed_operators(formula, expected):
    assert native(formula) == expected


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
    engine.evaluate_all()
    assert engine.get_value("S", 1, 2) == {"type": "Error", "kind": "Value"}
    assert engine.get_value("S", 2, 2) == "#VALUE! copied"
    assert engine.get_value("S", 1, 3) == "handled"
    assert "LINEXCEL" not in engine.get_formula("S", 1, 2)
    formulas = engine.sheet("S").get_formulas(fz.RangeAddress("S", 1, 2, 2, 2))
    assert all("LINEXCEL" not in row[0] for row in formulas)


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
    engine.evaluate_all()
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
    engine.set_value("S", 1, 1, 8)
    assert engine.evaluate_cell("S", 1, 2) == 17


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
    engine.evaluate_all()
    assert engine.get_value("Other", 1, 1) == 10
    assert engine.get_value("Other", 2, 1) == {"type": "Error", "kind": "Name"}


def test_sheet_scoped_name_qualifies_for_scratch_decomposition():
    from linexcel.analyzer import analyze_workbook
    from linexcel.execution import ExecutionPolicy

    wb = Workbook()
    ws = wb.active
    ws.title = "S"
    other = wb.create_sheet("Other Sheet")
    wb.defined_names.add(DefinedName("Rate", attr_text="4"))
    other.defined_names.add(DefinedName("Rate", attr_text="9"))
    other["B1"] = "=Rate*2+1"
    other["B2"] = "=LET(Rate,2,Rate*3)+1"
    output = io.BytesIO()
    wb.save(output)
    graph = analyze_workbook(
        output.getvalue(), execution=ExecutionPolicy(isolated=False)
    )["graph"]
    nodes = {
        (n.get("sheet"), n.get("addr")): n for n in graph["nodes"] if n.get("formula")
    }
    b1 = nodes[("Other Sheet", "B1")]
    assert b1["value"] == 19
    assert b1["steps"]["children"][0]["value"] == 18
    assert nodes[("Other Sheet", "B2")]["value"] == 7

    # Lexical LET bindings must never be qualified with a sheet prefix.
    names = NameBindings(["S", "Other Sheet"])
    names.sheet_scoped["other sheet"] = {"RATE"}
    assert qualify_sheet_scoped_names("=Rate*2", "Other Sheet", names) == (
        "=('Other Sheet'!Rate*2)"
    )
    assert qualify_sheet_scoped_names("=LET(Rate,2,Rate*3)", "Other Sheet", names) == (
        "=LET(Rate,2,Rate*3)"
    )


def test_targeted_analysis_traces_through_formula_defined_names():
    from linexcel.analyzer import analyze_workbook
    from linexcel.engine import boot_engine
    from linexcel.execution import ExecutionPolicy

    wb = Workbook()
    ws = wb.active
    ws.title = "S"
    ws["A1"] = "=3+4"
    other = wb.create_sheet("Other Sheet")
    other["A1"] = 2
    other["A2"] = 3
    wb.defined_names.add(DefinedName("Rate", attr_text="'S'!$A$1"))
    wb.defined_names.add(
        DefinedName("TwiceRate", attr_text="Rate*2+SUM('Other Sheet'!$A$1:$A$2)")
    )
    ws["B1"] = "=TwiceRate+1"
    output = io.BytesIO()
    wb.save(output)
    data = output.getvalue()

    session = boot_engine(data, [], targets=[("S", 1, 2)], parallel=False)
    assert session.reachable is not None
    assert ("S", 1, 1) in session.reachable
    assert ("Other Sheet", 1, 1) in session.reachable
    assert ("Other Sheet", 2, 1) in session.reachable

    graph = analyze_workbook(
        data,
        targets=["S!B1"],
        execution=ExecutionPolicy(isolated=False),
    )["graph"]
    nodes = {n["id"]: n for n in graph["nodes"]}
    assert nodes["c:S!B1"]["value"] == 20
    assert nodes["c:S!B1"]["valueSource"] == "engine"


def test_sheet_scoped_name_scratch_handles_spill_call_lambda_and_range():
    from linexcel.decompose import _scratch_eval
    from linexcel.engine import _ensure_scratch, _open_workbook

    wb = Workbook()
    ws = wb.active
    ws.title = "S"
    other = wb.create_sheet("Other Sheet")
    other["A1"] = "=SEQUENCE(3)"
    other["B1"], other["B2"], other["B3"] = 10, 20, 30
    wb.defined_names.add(DefinedName("Rate", attr_text="4"))
    wb.defined_names.add(DefinedName("MyFn", attr_text="LAMBDA(x,x*100)"))
    other.defined_names.add(DefinedName("Rate", attr_text="9"))
    other.defined_names.add(DefinedName("SpillRef", attr_text="'Other Sheet'!$A$1"))
    other.defined_names.add(DefinedName("EndCell", attr_text="'Other Sheet'!$B$3"))
    other.defined_names.add(DefinedName("MyFn", attr_text="LAMBDA(x,x*Rate)"))
    buf = io.BytesIO()
    wb.save(buf)
    engine = _open_workbook(buf.getvalue(), parallel=False)
    engine.evaluate_all()
    assert _ensure_scratch(engine)

    assert _scratch_eval(engine, "=SUM(SpillRef#)", "Other Sheet") == (6.0, True)
    assert _scratch_eval(engine, "=SUM(A1#)+Rate", "Other Sheet") == (15.0, True)
    assert _scratch_eval(engine, "=LAMBDA(x,x*Rate)(5)", "Other Sheet") == (45.0, True)
    assert _scratch_eval(engine, "=MyFn(5)", "Other Sheet") == (45.0, True)
    assert _scratch_eval(engine, "=SUM(B1:EndCell)", "Other Sheet") == (60.0, True)


def test_targeted_formula_name_scope_open_range_and_dynamic_array_fixed_point():
    from linexcel.engine import boot_engine

    # 1. Sheet-qualified formula-defined name resolves nested names in that sheet.
    wb = Workbook()
    ws = wb.active
    ws.title = "S"
    ws["A1"] = 999
    other = wb.create_sheet("Other Sheet")
    other["A1"] = 7
    wb.defined_names.add(DefinedName("Rate", attr_text="'S'!$A$1"))
    other.defined_names.add(DefinedName("Rate", attr_text="'Other Sheet'!$A$1"))
    other.defined_names.add(DefinedName("TwiceRate", attr_text="Rate*2"))
    ws["B1"] = "='Other Sheet'!TwiceRate+1"
    buf = io.BytesIO()
    wb.save(buf)
    session = boot_engine(buf.getvalue(), [], targets=[("S", 1, 2)], parallel=False)
    assert session.reachable is not None
    assert ("Other Sheet", 1, 1) in session.reachable
    assert ("S", 1, 1) not in session.reachable
    assert session.engine.get_value("S", 1, 2) == 15.0

    # 2. Whole-column range inside a formula-defined name flags incomplete trace.
    wb2 = Workbook()
    ws2 = wb2.active
    ws2.title = "S"
    ws2["A1"], ws2["A2"] = 10, 20
    wb2.defined_names.add(DefinedName("ColSum", attr_text="SUM(S!$A:$A)"))
    ws2["B1"] = "=ColSum+1"
    buf2 = io.BytesIO()
    wb2.save(buf2)
    warnings: list[str] = []
    session2 = boot_engine(
        buf2.getvalue(), warnings, targets=[("S", 1, 2)], parallel=False
    )
    assert session2.trace_incomplete is True
    assert any("budget" in w for w in warnings)
    assert session2.engine.get_value("S", 1, 2) == 31.0

    # 3. Dynamic-array anchor whose formula uses a formula-defined name is
    # expanded in the same fixed-point loop as saved-child anchor recovery.
    import zipfile

    from openpyxl.worksheet.formula import ArrayFormula

    meta_xml = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
        b' xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray">'
        b'<metadataTypes count="1">'
        b'<metadataType name="XLDAPR" minSupportedVersion="120000" copy="1"'
        b' pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1"'
        b' clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/>'
        b"</metadataTypes>"
        b'<futureMetadata name="XLDAPR" count="1"><bk><extLst>'
        b'<ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}">'
        b'<xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/>'
        b"</ext></extLst></bk></futureMetadata>"
        b'<cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata>'
        b"</metadata>"
    )
    wb3 = Workbook()
    ws3 = wb3.active
    ws3.title = "S"
    ws3["D1"] = 2
    ws3["A1"] = ArrayFormula(ref="A1:A3", text="=SEQUENCE(MyCount)")
    ws3["A2"], ws3["A3"] = 999, 999
    ws3["B1"] = "=A2+10"
    wb3.defined_names.add(DefinedName("MyCount", attr_text="S!$D$1+1"))
    buf3 = io.BytesIO()
    wb3.save(buf3)
    pkg3 = io.BytesIO()
    with (
        zipfile.ZipFile(io.BytesIO(buf3.getvalue())) as zin,
        zipfile.ZipFile(pkg3, "w", zipfile.ZIP_DEFLATED) as zout,
    ):
        for item in zin.infolist():
            raw = zin.read(item.filename)
            if item.filename == "xl/worksheets/sheet1.xml":
                raw = raw.replace(b'<c r="A1">', b'<c r="A1" cm="1">', 1).replace(
                    b'<c r="A1" t="str">', b'<c r="A1" cm="1" t="str">', 1
                )
                assert b'cm="1"' in raw
            elif item.filename == "xl/_rels/workbook.xml.rels":
                rel = (
                    b'<Relationship Id="rId99" '
                    b'Type="http://schemas.openxmlformats.org/'
                    b'officeDocument/2006/relationships/sheetMetadata" '
                    b'Target="metadata.xml"/>'
                )
                raw = raw.replace(b"</Relationships>", rel + b"</Relationships>")
            elif item.filename == "[Content_Types].xml":
                ov = (
                    b'<Override PartName="/xl/metadata.xml" '
                    b'ContentType="application/'
                    b"vnd.openxmlformats-officedocument."
                    b'spreadsheetml.sheetMetadata+xml"/>'
                )
                raw = raw.replace(b"</Types>", ov + b"</Types>")
            zout.writestr(item, raw)
        zout.writestr("xl/metadata.xml", meta_xml)
    session3 = boot_engine(pkg3.getvalue(), [], targets=[("S", 1, 2)], parallel=False)
    assert session3.reachable is not None
    assert ("S", 1, 1) in session3.reachable
    assert ("S", 1, 4) in session3.reachable
    assert session3.engine.get_value("S", 1, 2) == 12.0


def test_restore_empty_text_inputs_preserves_xstring_escapes():
    import zipfile

    from linexcel.engine import _open_workbook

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
    engine = _open_workbook(out.getvalue(), parallel=False)
    engine.evaluate_all()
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
    engine.evaluate_all()
    assert engine.get_value("S", 1, 1) == {"type": "Error", "kind": "Num"}


def test_explicit_empty_text_is_not_an_absent_cell():
    wb = Workbook()
    ws = wb.active
    ws.title = "S"
    ws["A1"] = ""
    ws["B1"] = "=COUNTA(A1:A2)"
    ws["B2"] = "=ISBLANK(A1)"
    ws["B3"] = "=ISBLANK(A2)"
    engine = imported(wb)
    engine.evaluate_all()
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
    engine.evaluate_all()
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
    engine.evaluate_all()
    num = {"type": "Error", "kind": "Num"}
    expected = (
        [60, 60, 0, num, 1462, 2958465, num, 46054]
        if epoch == "1900"
        else [num, num, num, num, 0, 2957003, num, 44592]
    )
    assert [engine.get_value("S", row, 2) for row in range(5, 13)] == expected
    assert engine.get_value("S", 2, 2) == 0
    assert engine.get_value("S", 3, 2) == 1
    engine.set_value("S", 1, 1, 2027)
    assert engine.evaluate_cell("S", 3, 2) == 366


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
    engine.evaluate_all()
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


def test_external_values_preserve_error_type_and_equal_literal_text(tmp_path):
    from linexcel.analyzer import analyze_workbook
    from linexcel.external import _typed, read_workbook_values
    from linexcel.values import SpreadsheetError

    source = Workbook()
    source.active.title = "Data"
    source.active["A1"] = "#N/A"
    source.active["A1"].data_type = "s"
    source.active["A2"] = "#N/A"
    source.save(tmp_path / "ref.xlsx")
    values = read_workbook_values(tmp_path / "ref.xlsx")
    assert type(values[("Data", 1, 1)]) is str
    assert isinstance(values[("Data", 2, 1)], SpreadsheetError)
    assert type(_typed("#N/A", "str")) is str
    assert isinstance(_typed("#N/A", "e"), SpreadsheetError)
    for row, expected in [(1, "prefix #N/A"), (2, "caught")]:
        wb = Workbook()
        wb.active.title = "S"
        wb.active["A1"] = f'=IFERROR("prefix "&\'[ref.xlsx]Data\'!A{row},"caught")'
        stream = io.BytesIO()
        wb.save(stream)
        graph = analyze_workbook(stream.getvalue(), "external.xlsx", refs_dir=tmp_path)[
            "graph"
        ]
        nodes = {node["id"]: node for node in graph["nodes"]}
        assert nodes["c:S!A1"]["value"] == expected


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
    engine = _open_workbook(result.getvalue(), parallel=False)
    assert engine.evaluate_cell("S", 1, 1) == "caught"


@pytest.mark.parametrize("reader", ["calamine", "openpyxl"])
def test_cached_phantom_day_keeps_raw_serial_without_fictitious_iso(reader):
    import datetime

    from linexcel.loader import (
        _load_cached_values_calamine,
        _load_cached_values_openpyxl,
    )
    from linexcel.resolver import _Budget, _ValueResolver
    from linexcel.values import serial_to_date_text

    wb = Workbook()
    ws = wb.active
    ws.title = "S"
    originals = [59, 60, 60.75, 60.999999999, 61]
    for row, serial in enumerate(originals, 1):
        ws.cell(row, 1, serial).number_format = "yyyy-mm-dd hh:mm:ss"
    stream = io.BytesIO()
    wb.save(stream)
    data = stream.getvalue()
    load = (
        _load_cached_values_calamine
        if reader == "calamine"
        else _load_cached_values_openpyxl
    )
    cached = load(data)
    assert cached.get("S", 1, 1) == datetime.datetime(1900, 2, 28)
    assert cached.get("S", 5, 1) == datetime.datetime(1900, 3, 1)
    engine = _open_workbook(data, parallel=False)
    resolver = _ValueResolver(engine, {"S"}, cached, [], _Budget(0), False)
    for row in (2, 3, 4):
        assert cached.get("S", row, 1) == originals[row - 1]
        fields = resolver.describe("S", row, 1)
        assert fields["value"] == fields["cachedValue"] == originals[row - 1]
        assert fields["cachedAgreement"] == "same"
        if row == 4:
            # The final fraction rounds to March 1. This real-day anchor is
            # only for display; the original phantom serial remains intact.
            assert fields["valueDate"] == "1900-02-28"
        else:
            assert "valueDate" not in fields
        assert serial_to_date_text(originals[row - 1]) is None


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
    engine = _open_workbook(patched.getvalue(), parallel=False)
    assert engine.evaluate_cell("S", 2, 1) == 21


def test_sqrt_negative_keeps_correct_num_error_not_a_foreign_cache():
    assert native("=SQRT(-1)") == {"type": "Error", "kind": "Num"}
    assert native('=IFERROR(SQRT(-1),"ok")') == "ok"


def test_step_literals_keep_error_and_text_distinct():
    from linexcel.decompose import _render_expr, typed_ast_dict

    error_ast = typed_ast_dict(fz.parse('=IFERROR(#VALUE!&"x","handled")'))
    text_ast = typed_ast_dict(fz.parse('=IFERROR("#VALUE!"&"x","handled")'))
    assert native("=" + _render_expr(error_ast)) == "handled"
    assert native("=" + _render_expr(text_ast)) == "#VALUE!x"


@pytest.mark.parametrize("cache_is_error", [True, False])
def test_cache_comparison_distinguishes_error_from_equal_text(cache_is_error):
    from linexcel.loader import load_cached_values
    from linexcel.resolver import _Budget, _ValueResolver

    wb = Workbook()
    ws = wb.active
    ws.title = "S"
    ws["A1"] = '="#VALUE!"' if cache_is_error else "=#VALUE!"
    stream = io.BytesIO()
    wb.save(stream)
    result = io.BytesIO()
    from xml.etree import ElementTree as ET

    with zipfile.ZipFile(stream) as source, zipfile.ZipFile(result, "w") as target:
        for entry in source.infolist():
            content = source.read(entry.filename)
            if entry.filename == "xl/worksheets/sheet1.xml":
                root = ET.fromstring(content)
                cell = root.find('.//{*}c[@r="A1"]')
                cell.set("t", "e" if cache_is_error else "str")
                cell.find("{*}v").text = "#VALUE!"
                content = ET.tostring(root)
            target.writestr(entry, content)
    data = result.getvalue()
    cached = load_cached_values(data)
    assert cached.is_error("S", 1, 1) is cache_is_error
    engine = _open_workbook(data, parallel=False)
    engine.evaluate_all()
    resolver = _ValueResolver(engine, {"S"}, cached, [], _Budget(0), False)
    fields = resolver.describe("S", 1, 1)
    assert fields["value"] == fields["cachedValue"] == "#VALUE!"
    assert fields["cachedAgreement"] == "differ"
    assert fields["cachedValueKind"] == ("error" if cache_is_error else "text")
    assert fields["valueKind"] == ("text" if cache_is_error else "error")
