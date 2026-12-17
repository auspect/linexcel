import io

import pytest


def build_lineage_workbook() -> bytes:
    """Rich workbook for lineage tests: stretched formulas,
    cross-sheet references, defined name, composite functions."""
    from openpyxl import Workbook
    from openpyxl.comments import Comment
    from openpyxl.workbook.defined_name import DefinedName

    wb = Workbook()
    ws = wb.active
    ws.title = "Sales"
    ws["A1"], ws["B1"], ws["C1"], ws["D1"] = "Product", "Qty", "Price", "Revenue"
    for r in range(2, 102):
        ws.cell(row=r, column=1, value=f"P{r - 1}")
        ws.cell(row=r, column=2, value=r % 7 + 1)
        ws.cell(row=r, column=3, value=10.5 + (r % 13))
        ws.cell(row=r, column=4, value=f"=B{r}*C{r}")  # stretched 100 times
    ws["A1"].comment = Comment("Exported product category", "Data team")
    ws.freeze_panes = "A2"
    ws.column_dimensions["C"].hidden = True
    ws.merge_cells("F1:G1")
    ws["F1"] = "Presentation context"

    syn = wb.create_sheet("Summary")
    syn["B1"] = "=SUM(Sales!D2:D101)"
    syn["B2"] = "=ROUND(AVERAGE(Sales!D2:D101), 2)"
    syn["B3"] = (
        "=IF(SUM(Sales!D2:D101)>TargetRate, "
        'CONCATENATE("OK: ", ROUND(B1/1000,1), "k"), "KO")'
    )

    params = wb.create_sheet("Params")
    params["A1"] = 5000
    wb.defined_names.add(DefinedName("TargetRate", attr_text="Params!$A$1"))

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


@pytest.fixture()
def lineage_excel() -> bytes:
    return build_lineage_workbook()


@pytest.fixture(autouse=True, scope="session")
def own_data_directory(tmp_path_factory):
    """Keep the indexes of the commands out of the home of who runs the tests.

    ``linexcel analyze`` and the questions build one where no ``--data-dir`` is
    given. A test that starts a process of its own has to give it one.
    """
    with pytest.MonkeyPatch.context() as patch:
        folder = tmp_path_factory.mktemp("home") / ".linexcel"
        patch.setattr("linexcel.file_index.DEFAULT_DATA_DIR", folder)
        yield folder


@pytest.fixture(autouse=True, scope="session")
def slow_browser():
    """Run every browser page on a slowed processor when asked to.

    ``LINEXCEL_CPU_THROTTLE=6`` divides the speed of each Chromium page by
    six. A test that reads the page before the page has finished passes on a
    quiet machine and fails on a busy CI runner; slowed, it fails here too,
    every time. Use it to reproduce such a failure and to prove its fix.
    """
    import os

    rate = float(os.environ.get("LINEXCEL_CPU_THROTTLE") or 1)
    if rate <= 1:
        yield
        return
    from playwright.sync_api import Browser, BrowserContext

    # A page opened from a context of its own, as a test without JavaScript
    # or with a recorded network does, is slowed as well.
    originals = {owner: owner.new_page for owner in (Browser, BrowserContext)}

    def throttling(new_page):
        def throttled(self, *args, **kwargs):
            page = new_page(self, *args, **kwargs)
            session = page.context.new_cdp_session(page)
            session.send("Emulation.setCPUThrottlingRate", {"rate": rate})
            return page

        return throttled

    for owner, new_page in originals.items():
        owner.new_page = throttling(new_page)
    try:
        yield
    finally:
        for owner, new_page in originals.items():
            owner.new_page = new_page


def build_rail_workbook():
    """Data -> Model -> Summary, with saved results written into the file.

    Summary!B3 keeps a stale saved value, Model!B4 a saved error and Summary!B5
    no saved value at all; no other sheet reads Summary.
    """
    from openpyxl import Workbook

    book = Workbook()
    data = book.active
    data.title = "Data"
    for row in [("Month", "Revenue"), ("January", 100), ("February", 250)]:
        data.append(row)
    model = book.create_sheet("Model")
    model["A2"], model["B2"] = "Total revenue", "=SUM(Data!B2:B3)"
    model["A3"], model["B3"] = "Costs", "=B2*0.4"
    model["A4"], model["B4"] = "Growth on last year", "=B2/0"
    summary = book.create_sheet("Summary")
    summary["A2"], summary["B2"] = "Net revenue", "=Model!B2"
    summary["A3"], summary["B3"] = "EBITDA", "=Model!B2-Model!B3"
    summary["A5"], summary["B5"] = "Forecast", "=Model!B2*2"
    return with_saved_results(
        book,
        {
            "Model": {"B2": "350", "B3": "140", "B4": "#DIV/0!"},
            "Summary": {"B2": "350", "B3": "999"},
        },
    )


def with_saved_results(book, saved):
    """The bytes of an openpyxl workbook, with the results Excel would have saved.

    ``saved`` maps a sheet to ``{cell: text of its result}``; openpyxl itself
    writes formulas without any.
    """
    import re
    import zipfile

    raw = io.BytesIO()
    book.save(raw)
    parts = {
        f"xl/worksheets/sheet{book.sheetnames.index(sheet) + 1}.xml": cells
        for sheet, cells in saved.items()
    }
    output = io.BytesIO()
    with (
        zipfile.ZipFile(raw) as source,
        zipfile.ZipFile(output, "w", zipfile.ZIP_DEFLATED) as target,
    ):
        for name in source.namelist():
            text = source.read(name).decode() if name in parts else source.read(name)
            for cell, value in parts.get(name, {}).items():
                number = re.fullmatch(r"-?[0-9.]+", value)
                kind = "" if number else "e" if value.startswith("#") else "str"
                kind = f' t="{kind}"' if kind else ""
                text, count = re.subn(
                    rf'<c r="{cell}"([^>]*)>(<f>.*?</f>)<v ?/>',
                    lambda m, c=cell, k=kind, v=value: (
                        f'<c r="{c}"{k}{m[1]}>{m[2]}<v>{v}</v>'
                    ),
                    text,
                )
                assert count == 1, (name, cell)
            target.writestr(name, text)
    return output.getvalue()


def build_discrepancy_workbook():
    """A board pack whose saved results are right, stale, missing or refused.

    ``Board!B4`` keeps a stale 12,345,678 where the model gives 18,574,925.91,
    and ``Board!B7`` was saved from it, so both differ; what they read does not.
    """
    import datetime

    from openpyxl import Workbook

    book = Workbook()
    board = book.active
    board.title = "Board"
    inputs, cash = book.create_sheet("Inputs"), book.create_sheet("Cash")
    inputs.append(["Quarter", "Revenue", "Costs"])
    for row in [
        ("Q1", 17000000.11, 12000000),
        ("Q2", 17500000.13, 12500000.5),
        ("Q3", 18000000.12, 13000000.25),
        ("Q4", 18228469.13, 14653542.83),
    ]:
        inputs.append(row)
    cash["A2"], cash["B2"] = "Opening cash", 0
    cash["A3"], cash["B3"] = "Net cash flow", "=SUM(Inputs!B2:B5)-SUM(Inputs!C2:C5)"
    cash["A4"], cash["B4"] = "Ending cash", "=B2+B3"
    board["A1"] = "Consolidated model: the figures of the board pack for the year"
    board["B2"] = "FY26 plan"
    rows = [
        ("Net revenue", "=SUM(Inputs!B2:B5)", "$#,##0.00"),
        ("Ending cash balance", "=Cash!B4", "$#,##0"),
        ("Free cash flow", "=Cash!B3", "$#,##0"),
        ("Cash change vs opening", "=B4-Cash!B2", "$#,##0.00"),
        ("Cash margin", "=B4/B3", "0.0%"),
        ("Prior-year baseline", "=[PriorYear.xlsx]Summary!C12", "General"),
        ("Dormant segment margin", "=1/0", "General"),
        ("Days since close", "=TODAY()-DATE(2026,1,1)", "0"),
        ("Closing date", "=DATE(2026,12,31)", "yyyy-mm-dd"),
        ("Funding status", '=IF(B4>15000000,"Funded","Short")', "General"),
        ("Cash loss if delayed", "=Cash!B2-B4", "$#,##0"),
    ]
    for row, (label, formula, number_format) in enumerate(rows, 3):
        board.cell(row, 1, label)
        board.cell(row, 2, formula).number_format = number_format
    inputs["E1"] = datetime.date(2026, 9, 30)
    inputs["E1"].number_format = "yyyy-mm-dd"
    return with_saved_results(
        book,
        {
            "Cash": {"B3": "18574925.91", "B4": "18574925.91"},
            "Board": {
                "B3": "70728469.49",
                "B4": "12345678",
                "B6": "18574925.91",
                "B7": "0.17455",
                "B11": "46022",
                "B12": "Short",
                "B13": "-18574925.91",
            },
        },
    )
