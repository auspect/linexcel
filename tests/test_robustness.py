"""Files that used to take the process down, and what happens instead now.

The rest of the suite asks whether the lineage is right. These ask whether an
answer comes back at all, on the workbooks a real user turns out to have: one
touched cell in the far corner, a linked file that is a CSV in disguise, a
folder that does not hold what the formulas name. Someone whose file kills the
tool does not open an issue. They stop using it.

``scripts/stress_scenarios.py`` covers the same ground end to end, in a
subprocess, and reports timings; this is the part that belongs in CI.
"""

import io
import zipfile
from functools import partial
from importlib.metadata import version

import formualizer as fz
import pytest
from openpyxl import Workbook
from packaging.version import Version

from linexcel import ExecutionPolicy, analyze
from linexcel.engine import MAX_AST_DEPTH, ast_depth, is_too_deep

# The graph is what is tested here, not the process that builds it.
here = ExecutionPolicy(isolated=False)
analyze = partial(analyze, execution=here)


def workbook(cells: dict[str, object], sheet: str = "S") -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = sheet
    for address, value in cells.items():
        ws[address] = value
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


@pytest.fixture(scope="module")
def stray_corner() -> bytes:
    """Three cells, and one someone touched once at the far corner.

    Excel never shrinks a used range back on its own, so this is what a
    workbook looks like after a stray click: `A1:XFD1048576`, 17 billion cells
    declared, four of them holding anything.
    """
    return workbook({"A1": 2, "A2": "=A1+1", "XFD1048576": "corner"})


@pytest.fixture(scope="module")
def corner_result(stray_corner):
    """Likewise for the full analysis."""
    return analyze(stray_corner, filename="corner.xlsx")


class TestTheFastPathIsSkippedRatherThanCrashing:
    """python-calamine builds a dense rows by columns array before returning.

    For a declared `A1:XFD1048576` that is a 512 GiB allocation, and a failed
    allocation in Rust aborts the process, with no exception and nothing to
    catch. So the size is checked first and openpyxl, which is lazy, reads the
    file.
    """

    @pytest.mark.slow
    def test_the_workbook_analyses_instead_of_taking_the_process_with_it(
        self, corner_result
    ):
        assert corner_result.stats["totalFormulas"] == 1


class TestALinkedWorkbookThatCannotBeRead:
    """The same hazard, one file away."""

    def test_one_far_cell_does_not_keep_the_file_from_being_read(
        self, tmp_path, stray_corner
    ):
        (tmp_path / "Ref.xlsx").write_bytes(stray_corner)
        result = analyze(
            workbook({"B1": "='[Ref.xlsx]S'!A1+1"}),
            filename="main.xlsx",
            refs_dir=tmp_path,
        )
        assert result.stats["externalWorkbooksRead"] == 1

    @pytest.mark.parametrize(
        ("name", "content"),
        [
            ("truncated", workbook({"A1": 1})[:200]),
            ("a CSV in disguise", b"Region,Amount\nNorth,12\n"),
            ("a real .xls", b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\x00" * 512),
            ("empty", b""),
        ],
    )
    def test_an_unreadable_linked_file_costs_a_warning_not_the_run(
        self, tmp_path, name, content
    ):
        (tmp_path / "Ref.xlsx").write_bytes(content)
        result = analyze(
            workbook({"A1": 2, "B1": "='[Ref.xlsx]Data'!B2 * A1"}),
            filename="main.xlsx",
            refs_dir=tmp_path,
        )
        assert result.stats["externalWorkbooksRead"] == 0
        assert any("Ref.xlsx" in w for w in result.warnings), name


class TestTheDecompositionIsBoundedInTime:
    """A count of evaluations cannot bound a run. Only a clock can.

    `MAX_SCRATCH_EVALS` was meant to stop the step decomposition running away,
    and `preload_steps`, added later to batch the calls, never took from it.
    Worse, the count was the wrong unit: each evaluation asks the engine to
    walk the dirty dependency graph, so on a workbook of running totals one
    call costs O(graph) and four thousand of them outlast anybody's patience.
    Someone waited three hours on an estimate of four minutes.
    """

    @staticmethod
    def running_totals(rows: int = 300) -> bytes:
        """Every cell sums everything above it, and one reference is dead."""
        wb = Workbook()
        ws = wb.active
        ws.title = "S"
        ws["Z1"] = "=Ghost!A1"
        for r in range(1, rows + 1):
            ws.cell(row=r, column=1, value=f"=SUM(A1:A{max(1, r - 1)}) + Z1")
        buf = io.BytesIO()
        wb.save(buf)
        return buf.getvalue()

    def test_a_ceiling_of_zero_still_produces_a_report(self):
        rows_plus_the_dead_one = 301
        result = analyze(self.running_totals(), filename="x.xlsx", step_seconds=0)
        assert result.stats["totalFormulas"] == rows_plus_the_dead_one
        assert len(result.nodes) > 1

    def test_the_breakdown_is_what_gets_dropped(self):
        """Not the analysis: the graph, the edges and the values are all there.

        On a workbook the engine *can* compute, so that the difference the
        ceiling makes is visible rather than hidden behind a dead reference.
        """
        book = workbook({"A1": 2, "A2": 3, "A3": "=(A1+A2)*2"})
        cut = analyze(book, filename="x.xlsx", step_seconds=0)
        whole = analyze(book, filename="x.xlsx")

        assert len(cut.nodes) == len(whole.nodes)
        assert len(cut.edges) == len(whole.edges)
        # the value of the cell survives; only its decomposition does not
        assert self.value_of(cut, "A3") == self.value_of(whole, "A3") == 10
        assert self.evaluated_steps(cut) == 0 < self.evaluated_steps(whole)
        assert any("--time-budget" in warning for warning in cut.warnings)

    @staticmethod
    def value_of(result, addr):
        return next(n["value"] for n in result.nodes if n.get("addr") == addr)

    @staticmethod
    def evaluated_steps(result) -> int:
        def walk(step):
            if not step:
                return 0
            return bool(step.get("evaluated")) + sum(
                walk(c) for c in step.get("children", [])
            )

        return sum(walk(n.get("steps")) for n in result.nodes)

    def test_the_report_says_it_stopped_and_why(self):
        # The running-totals fixture is circular at A1; its decomposition is
        # correctly unavailable before the budget is involved. Exercise the
        # budget warning on an independently calculable expression instead.
        result = analyze(
            workbook({"A1": 2, "A2": "=(A1+3)*2"}),
            filename="x.xlsx",
            step_seconds=0,
        )
        (warning,) = [w for w in result.warnings if "decomposition stopped" in w]
        assert "--time-budget" in warning


_SHEET_HEAD = (
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
    '<dimension ref="A1:J10" /><sheetData>'
)
_SHEET_TAIL = "</sheetData></worksheet>"


def workbook_with_cached_error(
    error_cell, formula: str = "1/0", sheet: str = "S"
) -> bytes:
    """A workbook holding one formula cell whose cached value is an error.

    openpyxl never writes caches, and calamine silently drops cached errors,
    so this file is built by hand: exactly the shape Excel writes for a cell
    that errored when the workbook was last saved, ``<c t="e"><f>…</f>
    <v>#DIV/0!</v></c>``.
    """
    addr_r, addr_c = error_cell[0], int(error_cell[1:])
    cell = (
        f'<c r="{error_cell}" t="e"><f>{formula}</f><v>#DIV/0!</v></c>'
        f'<c r="{chr(ord(addr_r) + 1)}{addr_c}"><f>7*7</f><v>49</v></c>'
    )
    sheet_xml = _SHEET_HEAD + f'<row r="{addr_c}">{cell}</row>' + _SHEET_TAIL
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(
            "[Content_Types].xml",
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/'
            'content-types"><Default Extension="rels" ContentType="application/'
            'vnd.openxmlformats-package.relationships+xml"/><Default '
            'Extension="xml" ContentType="application/xml"/><Override '
            'PartName="/xl/workbook.xml" ContentType="application/vnd.'
            'openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
            '<Override PartName="/xl/worksheets/sheet1.xml" ContentType='
            '"application/vnd.openxmlformats-officedocument.spreadsheetml.'
            'worksheet+xml"/></Types>',
        )
        zf.writestr(
            "_rels/.rels",
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/'
            '2006/relationships"><Relationship Id="rId1" Type="http://schemas.'
            'openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
            'Target="xl/workbook.xml"/></Relationships>',
        )
        zf.writestr(
            "xl/workbook.xml",
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/'
            '2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/'
            '2006/relationships"><sheets><sheet name="S" sheetId="1" '
            'r:id="rId1"/></sheets></workbook>',
        )
        zf.writestr(
            "xl/_rels/workbook.xml.rels",
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/'
            '2006/relationships"><Relationship Id="rId1" Type="http://schemas.'
            'openxmlformats.org/officeDocument/2006/relationships/worksheet" '
            'Target="worksheets/sheet1.xml"/></Relationships>',
        )
        zf.writestr("xl/worksheets/sheet1.xml", sheet_xml)
    return buf.getvalue()


class TestAFormulaTooDeepToEvaluate:
    """A formula past the parser or evaluator's native complexity budgets.

    ``evaluate_all`` walks the parse tree recursively, and past roughly 1,000
    nested operations that walk overflows the stack and *aborts the process*,
    a hard exit, not an exception a try/except can catch
    (https://github.com/PSU3D0/formualizer/issues/411; measured on 0.9.3: a
    700-term chain evaluates, a 1,000-term one aborts). Such formulas are
    quarantined before import/evaluation if the native parser or evaluator
    cannot safely handle them.
    """

    def test_depth_comes_from_the_parse_tree(self):
        shallow = ast_depth("=1+1")
        assert shallow is not None and shallow < 10
        moderate_depth = ast_depth("=" + "+".join(["1"] * 100))
        assert moderate_depth is not None and moderate_depth > 50
        # an unparseable formula is not depth-quarantined: the evaluation
        # failure path, which already exists, is the one that handles it
        assert ast_depth("===((") is None

    def test_the_gate_respects_the_native_parser_when_the_old_cap_allows_it(self):
        formula = "=" + "+".join(["1"] * MAX_AST_DEPTH)
        try:
            fz.parse(formula)
        except Exception as error:
            parser_limited = any(
                text in str(error)
                for text in (
                    "AST height limit exceeded",
                    "Formula nesting too deep",
                    "node limit exceeded",
                    "Formula token limit exceeded",
                    "Formula source byte limit exceeded",
                )
            )
        else:
            parser_limited = False
        assert is_too_deep(formula) is parser_limited
        assert is_too_deep("=" + "+".join(["1"] * (MAX_AST_DEPTH + 300)))

    def test_a_1200_term_chain_degrades_instead_of_crashing(self):
        deep = "=" + "+".join(["1"] * (MAX_AST_DEPTH + 300))
        result = analyze(
            workbook({"A1": deep, "B1": 5, "B2": "=B1*2"}), filename="deep.xlsx"
        )
        (warning,) = [w for w in result.warnings if "complexity limit" in w]
        assert "S!A1" in warning
        # the deep cell keeps a node: degraded, readable, and without a crash
        node = next(n for n in result.nodes if n.get("addr") == "A1")
        assert node["value"] is None
        # and the rest of the workbook is computed as if nothing happened
        assert next(n["value"] for n in result.nodes if n.get("addr") == "B2") == 10

    def test_a_moderately_deep_formula_still_evaluates(self):
        result = analyze(
            workbook({"A1": "=" + "+".join(["1"] * 100)}), filename="ok.xlsx"
        )
        assert not any("quarantined" in w for w in result.warnings)
        assert next(n["value"] for n in result.nodes if n.get("addr") == "A1") == 100


def workbook_with_chartsheet(cells: dict[str, object]) -> bytes:
    """A real workbook plus a chartsheet, by surgery on the package.

    openpyxl cannot write a chartsheet, so one is grafted on after the fact:
    a ``<sheet>`` entry whose relationship type is ``chartsheet``, and the
    minimal part it points at. That is all calamine looks at when it refuses
    the workbook with "Expecting a worksheet, got chartsheet".
    """
    src = workbook(cells)
    chartsheet_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<chartsheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/'
        '2006/main"><sheetPr/><sheetViews><sheetView workbookViewId="0"/>'
        "</sheetViews></chartsheet>"
    )
    out = io.BytesIO()
    with (
        zipfile.ZipFile(io.BytesIO(src)) as zin,
        zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout,
    ):
        for entry in zin.infolist():
            payload = zin.read(entry.filename).decode("utf-8")
            if entry.filename == "xl/workbook.xml":
                payload = payload.replace(
                    "</sheets>",
                    '<sheet name="Chart" sheetId="99" r:id="rIdChart"/></sheets>',
                )
            elif entry.filename == "xl/_rels/workbook.xml.rels":
                payload = payload.replace(
                    "</Relationships>",
                    '<Relationship Id="rIdChart" Type="http://schemas.openxmlformats.'
                    'org/officeDocument/2006/relationships/chartsheet" '
                    'Target="chartsheets/sheet1.xml"/></Relationships>',
                )
            elif entry.filename == "[Content_Types].xml":
                payload = payload.replace(
                    "</Types>",
                    '<Override PartName="/xl/chartsheets/sheet1.xml" ContentType='
                    '"application/vnd.openxmlformats-officedocument.spreadsheetml.'
                    'chartsheet+xml"/></Types>',
                )
            zout.writestr(entry, payload)
        zout.writestr("xl/chartsheets/sheet1.xml", chartsheet_xml)
        # openpyxl's chartsheet reader expects the part's rels to exist
        zout.writestr(
            "xl/chartsheets/_rels/sheet1.xml.rels",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/'
            '2006/relationships"/>',
        )
    return out.getvalue()


class TestAWorkbookWithAChartsheet:
    """One chartsheet used to cost the whole workbook its analysis.

    Older formualizer readers refused the package outright. Newer readers
    accept it, but the chartsheet still holds no worksheet cells, so linexcel
    omits it from the engine copy and names it in a warning.
    """

    def test_native_reader_chartsheet_contract(self):
        import formualizer as fz

        data = workbook_with_chartsheet({"A1": 1})
        if Version(version("formualizer")) < Version("0.12.0"):
            with pytest.raises(OSError, match="chartsheet"):
                fz.Workbook.from_bytes(data)
        else:
            engine = fz.Workbook.from_bytes(data)
            assert engine.get_value("S", 1, 1) == 1

    def test_the_analysis_skips_the_chartsheet_and_carries_on(self):
        result = analyze(
            workbook_with_chartsheet({"A1": 2, "A2": "=A1*10"}),
            filename="chart.xlsx",
        )
        assert result.stats["totalFormulas"] == 1
        # the worksheets are analysed as if the chartsheet were not there
        assert next(n["value"] for n in result.nodes if n.get("addr") == "A2") == 20
