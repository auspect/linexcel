"""Tests for value resolution: guarded errors, resilience, dates, provenance."""

import datetime
import io
import json
from typing import Any

import formualizer as fz
import pytest
from openpyxl import Workbook

from linexcel.analyzer import analyze_workbook
from linexcel.decompose import SCRATCH_SENTINEL, _collect_step_exprs, _render_expr
from linexcel.graph import _spread_cells
from linexcel.loader import CachedValues, load_cached_values
from linexcel.resolver import _Budget, _is_volatile, _ValueResolver
from linexcel.values import serial_to_date_text

SHEET = "S"


def build(
    cells: dict[str, Any], formats: dict[str, str] | None = None, sheet: str = SHEET
) -> bytes:
    """Minimal in-memory workbook: one sheet, the given cells and formats."""
    wb = Workbook()
    ws = wb.active
    ws.title = sheet
    for addr, value in cells.items():
        ws[addr] = value
    for addr, number_format in (formats or {}).items():
        ws[addr].number_format = number_format
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def graph_of(cells: dict[str, Any], formats: dict[str, str] | None = None) -> dict:
    return analyze_workbook(build(cells, formats), "values.xlsx")["graph"]


def node_of(graph: dict, node_id: str) -> dict:
    return next(n for n in graph["nodes"] if n["id"] == node_id)


class _StubEngine:
    """Engine stand-in: only reports stored values, never recalculates."""

    def __init__(
        self,
        values: dict[tuple[str, int, int], Any],
        evaluated: dict[tuple[str, int, int], Any] | None = None,
    ):
        self._values = values
        self._evaluated = evaluated or {}

    def get_value(self, sheet: str, row: int, col: int) -> Any:
        return self._values.get((sheet, row, col))

    def get_formula(self, sheet: str, row: int, col: int) -> None:
        return None

    def evaluate_cell(self, sheet: str, row: int, col: int) -> Any:
        return self._evaluated.get((sheet, row, col))


def resolver_for(
    engine_values: dict,
    cached: CachedValues,
    warnings: list,
    *,
    evaluated: dict[tuple[str, int, int], Any] | None = None,
    engine_alive: bool = True,
) -> _ValueResolver:
    resolver = _ValueResolver(
        _StubEngine(engine_values, evaluated=evaluated),
        {SHEET},
        cached,
        warnings,
        _Budget(0),
        scratch_ready=False,
        engine_alive=engine_alive,
    )
    return resolver


@pytest.mark.parametrize("stored_hour", [0, 12, 13])
def test_datetime_object_verdict_survives_resolver_serialization(stored_hour):
    raw = datetime.datetime(2026, 8, 7, 12)
    stored = datetime.datetime(2026, 8, 7, stored_hour)
    warnings = []
    resolver = resolver_for(
        {(SHEET, 1, 1): raw},
        CachedValues({(SHEET, 1, 1): stored}, {(SHEET, 1, 1)}, False),
        warnings,
    )
    fields = resolver.describe(SHEET, 1, 1)
    assert fields["value"] == "2026-08-07 12:00:00"
    assert fields["valueDate"] == "2026-08-07"
    assert fields["cachedAgreement"] == ("same" if stored_hour == 12 else "differ")
    assert bool(warnings) == (stored_hour != 12)
    if warnings:
        assert "2026-08-07 12:00:00" in warnings[0]
        assert "differs from file value" in warnings[0]


@pytest.mark.parametrize("microseconds", [0, 400, 500, 501, 1000])
def test_time_rounding_verdict_survives_resolver_serialization(microseconds):
    raw = datetime.time(12, microsecond=microseconds)
    stored = datetime.time(12)
    warnings = []
    resolver = resolver_for(
        {(SHEET, 1, 1): raw},
        CachedValues({(SHEET, 1, 1): stored}, {(SHEET, 1, 1)}, False),
        warnings,
    )
    fields = resolver.describe(SHEET, 1, 1)
    assert fields["value"] == raw.isoformat()
    assert fields["valueDate"] == raw.isoformat()
    assert fields["cachedAgreement"] == ("same" if microseconds <= 500 else "differ")
    assert bool(warnings) == (microseconds > 500)


class TestGuardedErrors:
    def test_native_missing_sheet_guard_evaluates_the_second_argument(self):
        graph = graph_of({"A1": "=IFERROR(NOSHEET!A1, 456)"})
        node = node_of(graph, "c:S!A1")
        assert node["value"] == 456
        assert node["valueSource"] == "engine"

    def test_native_error_guard_is_evaluated_by_the_engine(self):
        graph = graph_of({"A1": "=IFERROR(1/0, 42)"})
        node = node_of(graph, "c:S!A1")
        assert node["value"] == 42
        assert node["valueSource"] == "engine"

    def test_blank_operand_counts_as_zero(self):
        # A2 stays empty: Excel coerces the blank to 0, so the guard never fires
        graph = graph_of({"B1": "=IFERROR(A2+1, 7)"})
        assert node_of(graph, "c:S!B1")["value"] == 1

    def test_iserror_branch_is_evaluated(self):
        graph = graph_of({"A1": "=IF(ISERROR(1/0), 99, 0)"})
        assert node_of(graph, "c:S!A1")["value"] == 99

    def test_unguarded_missing_sheet_does_not_break_the_analysis(self):
        """The native engine reports an unresolved sheet as Excel's #REF! value."""
        graph = graph_of({"A1": "=NOSHEET!A1"})
        node = node_of(graph, "c:S!A1")
        assert node["value"] == "#REF!"
        assert node["valueSource"] == "engine"


class TestResilience:
    """One bad reference used to blank out every formula of the workbook."""

    def test_good_formulas_keep_their_values_next_to_a_broken_one(self):
        graph = graph_of(
            {
                "A1": 1,
                "B1": 2,
                "A2": "=A1*2",
                "A3": "=IFERROR(NOSHEET!A1, 456)",
                "A4": "=SUM(A1:B1)",
            }
        )
        doubled = node_of(graph, "c:S!A2")
        summed = node_of(graph, "c:S!A4")
        assert doubled["value"] == 2
        assert doubled["valueSource"] == "engine"
        assert summed["value"] == 3
        assert summed["valueSource"] == "engine"

    def test_the_graph_still_describes_every_formula(self):
        graph = graph_of({"A1": 1, "A2": "=A1*2", "A3": "=NOSHEET!A1"})
        ids = {n["id"] for n in graph["nodes"]}
        assert {"c:S!A2", "c:S!A3"} <= ids
        assert graph["meta"]["stats"]["totalFormulas"] == 2


def build_multi(sheets: dict[str, dict[str, Any]]) -> bytes:
    """In-memory workbook with several sheets, in the given order."""
    wb = Workbook()
    first = True
    for title, cells in sheets.items():
        ws = wb.active if first else wb.create_sheet(title)
        ws.title = title
        first = False
        for addr, value in cells.items():
            ws[addr] = value
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# One unguarded broken reference makes the whole-workbook evaluation fail, and
# every value is then recovered cell by cell. A scratch evaluation only reads
# constants, so a formula pointing at another formula used to read 0: =A3+A4
# came back as 0 instead of 230, and =SUM(A1:A7) counted the two constants
# only. The precedents are now recovered first and fed back into the engine.
CHAINED = {
    "Inputs": {
        "A1": 10,
        "A2": 20,
        "A3": "=A1+A2",
        "A4": "=A1*A2",
        "A5": "=IFERROR(1/0,42)",
        "A6": "=IFERROR(NOSHEET!A1,456)",
        "A7": "=A3+A4",
        "B1": "=SUM(A1:A2)",
        "B2": "=IF(ISERROR(1/0),99,0)",
        "C1": 5,
        "C2": "=C1*2",
        "D1": 7,
        "D2": "=D1+1",
        "E1": datetime.date(2026, 8, 7),
        "E2": "=E1+1",
        "E3": "=E1+7",
        "E4": datetime.date(1999, 12, 31),
    },
    "Calc": {
        "A1": 100,
        "A2": "=Inputs!A1*10",
        "A3": "=Inputs!E1",
        "B1": "=SUM(Inputs!A1:A7)",
        "B2": "=Calc!A2+Calc!A1",
        "C1": "=IFERROR(Inputs!A5+1,0)",
        "C2": "=A1/B1",
        "D1": "=Inputs!E1+1",
    },
    "Errors": {
        "A1": "=1/0",
        "A2": "=NOSHEET!A1",
        "A3": "=IFERROR(A1+1,7)",
        "B1": 1,
        "B2": "=B1+B2",
    },
}


class TestChainedRefs:
    """A formula reading another formula, across sheets and through ranges."""

    def graph(self) -> dict:
        return analyze_workbook(build_multi(CHAINED), "chained.xlsx")["graph"]

    def test_same_sheet_chain_sums_the_computed_precedents(self):
        # =A3+A4 with A3==A1+A2 and A4==A1*A2: 30 + 200
        node = node_of(self.graph(), "c:Inputs!A7")
        assert node["value"] == 230
        assert node["valueSource"] == "engine"

    def test_range_over_formula_cells_is_summed_in_full(self):
        # Inputs!A1:A7 = 10 + 20 + 30 + 200 + 42 + 456 + 230, the guarded A6
        # contributing the value of its fallback branch
        node = node_of(self.graph(), "c:Calc!B1")
        assert node["value"] == 988
        assert node["valueSource"] == "engine"

    def test_cross_sheet_reference_to_a_guarded_formula(self):
        node = node_of(self.graph(), "c:Calc!C1")
        assert node["value"] == 43
        assert node["valueSource"] == "engine"

    def test_division_by_a_chained_range_sum(self):
        node = node_of(self.graph(), "c:Calc!C2")
        assert node["value"] == pytest.approx(100 / 988, abs=1e-6)
        assert node["valueSource"] == "engine"

    def test_guard_reading_a_cell_that_holds_an_error(self):
        # Errors!A1 is =1/0: the error travels to A3, whose guard catches it
        node = node_of(self.graph(), "c:Errors!A3")
        assert node["value"] == 7
        # formualizer >=0.8.0 handles IFERROR internally, so the guard
        # may fire as "fallback" instead of "engine" depending on version
        assert node["valueSource"] in ("engine", "fallback")

    def test_cross_sheet_constant_and_qualified_self_reference(self):
        graph = self.graph()
        assert node_of(graph, "c:Calc!A2")["value"] == 100
        assert node_of(graph, "c:Calc!B2")["value"] == 200

    def test_date_serial_travels_across_sheets(self):
        graph = self.graph()
        # formualizer >=0.8.0 returns ISO date strings instead of serial numbers
        assert node_of(graph, "c:Calc!A3")["value"] in (46241, "2026-08-07")
        assert node_of(graph, "c:Calc!D1")["value"] in (46242, "2026-08-08")

    def test_the_static_date_keeps_its_valuedate(self):
        assert node_of(self.graph(), "i:Inputs!E1")["valueDate"] == "2026-08-07"

    def test_the_error_cell_stays_an_error(self):
        # As Excel spells it: the engine reports a {"type": "Error"} object, and
        # a reader of the report must never see that object rather than #DIV/0!
        assert node_of(self.graph(), "c:Errors!A1")["value"] == "#DIV/0!"

    def test_the_unguarded_broken_reference_reports_ref_error(self):
        node = node_of(self.graph(), "c:Errors!A2")
        assert node["value"] == "#REF!"
        assert node["valueSource"] == "engine"

    def test_a_self_referencing_formula_does_not_crash(self):
        # =B1+B2 written in B2: the cycle is cut, B2 reads as blank
        # formualizer >=0.8.0 may return None instead of 1 for the cycle cell
        val = node_of(self.graph(), "c:Errors!B2")["value"]
        assert val in (1, None)

    def test_native_ref_error_does_not_trigger_recovery_warnings(self):
        warnings = self.graph()["meta"]["warnings"]
        assert not any("Global evaluation incomplete" in w for w in warnings)
        assert not any(w.startswith("Values recovered cell by cell:") for w in warnings)


class TestChainedViaGuarded:
    def test_guard_catches_the_error_of_a_referenced_cell(self):
        graph = graph_of({"A1": "=1/0", "A2": "=IFERROR(A1+1, 7)", "Z1": "=NOSHEET!A1"})
        assert node_of(graph, "c:S!A2")["value"] == 7

    def test_an_error_inside_a_range_poisons_the_sum(self):
        # Excel does not skip errors in SUM: SUM({#DIV/0!, 5}) is #DIV/0!, so
        # the guard fires and the fallback branch, not 6, is what is shown
        graph = graph_of(
            {
                "A1": "=1/0",
                "A2": 5,
                "A3": "=IFERROR(SUM(A1:A2)+1, 0)",
                "Z1": "=NOSHEET!A1",
            }
        )
        node = node_of(graph, "c:S!A3")
        assert node["value"] == 0
        assert node["valueSource"] == "engine"


class TestSiblingIsolation:
    """One unguarded broken reference must not touch the cells around it."""

    def test_good_formulas_survive_on_every_sheet(self):
        graph = analyze_workbook(
            build_multi(
                {
                    "A": {"A1": 3, "A2": "=A1*4", "A3": "=A2+A1"},
                    "B": {"B1": "=NOSHEET!A1", "B2": "=A!A3*2"},
                    "C": {"C1": "=SUM(A!A1:A3)"},
                }
            ),
            "isolation.xlsx",
        )["graph"]
        assert node_of(graph, "c:A!A2")["value"] == 12
        assert node_of(graph, "c:A!A3")["value"] == 15
        assert node_of(graph, "c:B!B2")["value"] == 30
        assert node_of(graph, "c:C!C1")["value"] == 30
        assert node_of(graph, "c:B!B1")["value"] == "#REF!"


class TestNestedGuard:
    def test_nested_guards_are_evaluated_by_the_engine(self):
        # Excel lets the inner IFERROR absorb the missing sheet, giving SUM(0),
        # and returns 0. Formualizer 0.10.1 evaluates both guards natively.
        graph = graph_of({"A1": "=IFERROR(SUM(IFERROR(NOSHEET!A1,0)),1)"})
        node = node_of(graph, "c:S!A1")
        assert node["value"] == 0
        assert node["valueSource"] == "engine"


class TestDates:
    def test_static_date_cell_is_reported_as_a_date(self):
        graph = graph_of({"A1": datetime.date(2026, 8, 7), "B1": "=A1+1"})
        node = node_of(graph, "i:S!A1")
        assert node["valueDate"] == "2026-08-07"
        # a midnight datetime serializes as the bare date, never with a time
        assert node["cachedValue"] == "2026-08-07"
        # formualizer >=0.8.0 returns ISO date strings instead of serial numbers
        val = node["value"]
        assert serial_to_date_text(val) == "2026-08-07" or val == "2026-08-07"

    def test_date_formula_is_converted(self):
        graph = graph_of(
            {"A1": datetime.date(2026, 8, 7), "A2": "=A1+1"},
            {"A2": "yyyy-mm-dd"},
        )
        assert node_of(graph, "c:S!A2")["valueDate"] == "2026-08-08"

    def test_plain_number_has_no_date(self):
        graph = graph_of({"A1": 7, "A2": "=A1*2"})
        node = node_of(graph, "c:S!A2")
        assert node["value"] == 14
        assert "valueDate" not in node

    def test_serial_conversion(self):
        assert serial_to_date_text(46241.0) == "2026-08-07"
        assert serial_to_date_text(61.0) == "1900-03-01"
        # Jan/Feb 1900 are real dates: serial 1 is 1900-01-01
        assert serial_to_date_text(1.0) == "1900-01-01"
        assert serial_to_date_text(59.0) == "1900-02-28"
        # 1900's phantom leap day: no real date, so nothing is claimed
        assert serial_to_date_text(60.0) is None
        assert serial_to_date_text(0.0) is None
        assert serial_to_date_text(0.0, epoch_1904=True) == "1904-01-01"
        assert serial_to_date_text("2026-08-07") is None
        assert serial_to_date_text(True) is None

    def test_timestamp_keeps_its_time_of_day(self):
        warnings: list[str] = []
        cached = CachedValues(
            {(SHEET, 1, 1): datetime.datetime(2026, 8, 7, 15, 30)},
            {(SHEET, 1, 1)},
            False,
        )
        resolver = resolver_for({}, cached, warnings)
        assert resolver.describe(SHEET, 1, 1)["cachedValue"] == "2026-08-07 15:30:00"

    def test_cached_values_are_loaded_from_the_file(self):
        cached = load_cached_values(
            build({"A1": datetime.date(2026, 8, 7), "A2": 3}, {"A2": "0.00"})
        )
        assert cached.get(SHEET, 1, 1) == datetime.datetime(2026, 8, 7)
        assert cached.get(SHEET, 2, 1) == 3
        assert cached.is_date(SHEET, 1, 1)
        assert not cached.is_date(SHEET, 2, 1)
        assert cached.epoch_1904 is False

    def test_calamine_and_openpyxl_agree_on_values(self):
        """The calamine fast path and the openpyxl fallback must return the
        same values, date flags, and epoch flag for a representative workbook."""
        from linexcel.loader import (
            _detect_epoch_1904,
            _load_cached_values_calamine,
            _load_cached_values_openpyxl,
        )

        data = build(
            {
                "A1": datetime.date(2026, 8, 7),
                "A2": datetime.datetime(2026, 8, 7, 15, 30),
                "A3": 3,
                "B1": 3.5,
                "B2": "text",
                "B3": True,
            },
            {"A1": "yyyy-mm-dd", "A2": "yyyy-mm-dd hh:mm:ss", "A3": "0.00"},
        )
        cal = _load_cached_values_calamine(data)
        opx = _load_cached_values_openpyxl(data)
        assert set(cal._values) == set(opx._values)
        assert cal._date_cells == opx._date_cells
        for key in opx._values:
            cval, oval = cal._values[key], opx._values[key]
            # Numbers: int vs float differ in type but compare equal.
            if isinstance(cval, (int, float)) and isinstance(oval, (int, float)):
                assert cval == oval or abs(float(cval) - float(oval)) < 1e-9
            else:
                assert cval == oval, (key, cval, oval)
        assert cal.epoch_1904 == opx.epoch_1904
        assert _detect_epoch_1904(data) is False
        assert cal.epoch_1904 is False

    def test_epoch_1904_is_detected_from_the_workbook_xml(self):
        """A 1904-date-system workbook sets the epoch flag so the resolver
        interprets engine serials with the right base date."""
        from openpyxl.utils.datetime import MAC_EPOCH

        from linexcel.loader import _detect_epoch_1904

        wb = Workbook()
        wb.active.title = SHEET
        wb.epoch = MAC_EPOCH
        wb.active["A1"] = datetime.date(2026, 8, 7)
        buf = io.BytesIO()
        wb.save(buf)
        cached = load_cached_values(buf.getvalue())
        assert cached.epoch_1904 is True
        assert _detect_epoch_1904(buf.getvalue()) is True

    def test_error_cached_values_handles_attribute_ordering_and_leading_slashes(self):
        from linexcel.loader import _parse_sheet_targets

        wb_xml = (
            '<workbook xmlns:r="http://schemas.openxmlformats.org/'
            'officeDocument/2006/relationships">'
            '<sheets><sheet r:id="rId1" name="Données" sheetId="1"/>'
            '<sheet sheetId="2" name="Calculs" r:id="rId2"/></sheets></workbook>'
        )
        rels_xml = (
            '<Relationships xmlns="http://schemas.openxmlformats.org/'
            'package/2006/relationships">'
            '<Relationship Target="/xl/worksheets/sheet1.xml" Id="rId1" '
            'Type="worksheet"/>'
            '<Relationship Type="worksheet" Target="worksheets/sheet2.xml" '
            'Id="rId2"/>'
            "</Relationships>"
        )
        targets = _parse_sheet_targets(wb_xml, rels_xml)
        assert targets == {
            "Données": "xl/worksheets/sheet1.xml",
            "Calculs": "xl/worksheets/sheet2.xml",
        }


class TestVolatileFormulas:
    """A volatile cell is reported as *not* recalculated, on purpose.

    ``=TODAY()`` recomputed today can never agree with a file saved last week,
    and reporting that as a divergence blames the workbook for the calendar.
    linexcel keeps what the file stores and says why.
    """

    def test_a_volatile_cell_is_not_recalculated(self):
        node = node_of(graph_of({"A1": "=TODAY()"}), "c:S!A1")
        assert node["valueSource"] == "volatile"

    def test_the_clock_never_reaches_the_graph(self):
        """openpyxl stores no cached value, so there is nothing to show."""
        node = node_of(graph_of({"A1": "=NOW()+1"}), "c:S!A1")
        assert node["value"] is None
        assert node["valueSource"] == "volatile"

    def test_the_stored_value_is_kept_when_the_file_has_one(self):
        cached = CachedValues({(SHEET, 1, 1): 45000.0}, set(), False)
        resolver = resolver_for({(SHEET, 1, 1): 46240.0}, cached, [])
        assert resolver.value(SHEET, 1, 1, "=TODAY()") == (45000.0, "volatile", None)

    def test_no_divergence_is_reported_against_the_clock(self):
        warnings: list[str] = []
        cached = CachedValues({(SHEET, 1, 1): 45000.0}, set(), False)
        resolver = resolver_for({(SHEET, 1, 1): 46240.0}, cached, warnings)
        resolver.value(SHEET, 1, 1, "=TODAY()")
        assert warnings == []

    def test_a_volatile_cell_is_not_decomposed_either(self):
        """Steps under it would carry figures computed from today's clock."""
        node = node_of(graph_of({"A1": 1, "B1": "=A1+RAND()"}), "c:S!B1")
        assert node["valueSource"] == "volatile"
        assert node["steps"] is None

    @pytest.mark.parametrize(
        "formula",
        ["=TODAY()", "=NOW()", "=RAND()", "=RANDBETWEEN(1,6)", "=A1*rand()"],
    )
    def test_the_volatile_functions_are_recognised(self, formula):
        assert _is_volatile(formula)

    @pytest.mark.parametrize(
        "formula",
        [
            "=SUM(A1:A3)",
            # volatile to Excel, but the same value for the same workbook
            "=OFFSET(A1,1,1)",
            '=INDIRECT("A" & 2)',
            # a cell that merely talks about them
            '="uses TODAY() somewhere"',
            # a name that only starts like one
            "=TODAYS_TOTAL",
        ],
    )
    def test_a_stable_formula_is_still_recalculated(self, formula):
        assert not _is_volatile(formula)


class TestRootStep:
    """The root step is the formula itself, so the cell already answers it.

    Re-evaluating it in the scratch sheet recomputed what the workbook holds,
    and on a root like ``SUM(H2:H200001)`` that means walking 200,000 formula
    cells a second time, taking 29 s for a single node on a dense workbook.
    """

    def test_the_root_step_reports_the_value_of_the_cell(self):
        node = node_of(
            graph_of({"A1": 2, "A2": 3, "B1": "=ROUND(SUM(A1:A2) * 1.5, 2)"}),
            "c:S!B1",
        )
        assert node["valueSource"] == "engine"
        assert node["steps"]["label"] == "ROUND"
        assert node["steps"]["value"] == node["value"] == 7.5
        assert node["steps"]["evaluated"] is True

    def test_the_children_are_still_evaluated_on_their_own(self):
        """Only the root is taken from the cell; the steps below it are not."""
        steps = node_of(
            graph_of({"A1": 2, "A2": 3, "B1": "=ROUND(SUM(A1:A2) * 1.5, 2)"}),
            "c:S!B1",
        )["steps"]
        inner = steps["children"][0]
        assert inner["label"] == "*"
        assert inner["value"] == 7.5
        assert inner["children"][0]["label"] == "SUM"
        assert inner["children"][0]["value"] == 5

    def test_an_array_literal_root_no_longer_reads_as_an_error(self):
        """Typed rendering preserves the array instead of an unevaluable placeholder."""
        node = node_of(graph_of({"A1": "=SUM({1, 2, 3; 4, 5, 6})"}), "c:S!A1")
        assert node["value"] == 21
        assert node["steps"]["expr"] == "SUM({1, 2, 3; 4, 5, 6})"
        assert node["steps"]["value"] == 21

    def test_a_guarded_value_from_the_engine_leaves_the_root_evaluated(self):
        """A native IFERROR result is the root expression's computed value."""
        node = node_of(graph_of({"A1": "=IFERROR(NOSHEET!A1, 456)"}), "c:S!A1")
        assert node["valueSource"] == "engine"
        assert node["steps"]["label"] == "IFERROR"
        assert node["steps"]["evaluated"] is True

    def test_the_batch_drops_the_root_expression_but_keeps_the_rest(self):
        ast = fz.parse("=ROUND(SUM(A1:A2) * 1.5, 2)").to_dict()
        assert _collect_step_exprs(ast) == [
            "ROUND(SUM(A1:A2) * 1.5, 2)",
            "SUM(A1:A2) * 1.5",
            "SUM(A1:A2)",
        ]
        assert _collect_step_exprs(ast, skip_root=True) == [
            "SUM(A1:A2) * 1.5",
            "SUM(A1:A2)",
        ]


class _RefusingEngine:
    """Scratch engine that silently refuses one expression.

    ``set_formula`` returning without raising while leaving the cell as it was
    is what the real engine does with a reference it cannot resolve, such as a
    structured ``Table[Column]`` it never loaded or a 3D ``'A:B'!A1``. The cell
    then still holds what the previous batch wrote there.
    """

    def __init__(self, refuse: str, results: dict[str, Any]):
        self.refuse = refuse
        self.results = results
        self.cells: dict[tuple[str, int, int], Any] = {}

    def set_formula(self, sheet: str, row: int, col: int, formula: str) -> None:
        if self.refuse in formula:
            return  # silently keeps whatever the cell already held
        body = formula[1:] if formula.startswith("=") else formula
        if body.startswith('"') and body.endswith('"'):
            self.cells[(sheet, row, col)] = body[1:-1]
        else:
            self.cells[(sheet, row, col)] = self.results.get(body)

    def evaluate_cells(self, targets: list[tuple[str, int, int]]) -> list[Any]:
        return [self.cells.get(t) for t in targets]


class TestScratchIsolation:
    """Steps share the scratch row, so each cell must be cleared before use.

    ``set_formula`` does not raise on an expression the engine will not take.
    It leaves the cell alone, and the batch then read back whatever the
    *previous* node had computed in that column, reporting another cell's
    value as this step's own. Seen on a workbook whose ``SUM(Sales[Revenue])``
    step showed the text of an unrelated cell.
    """

    def resolver(self) -> _ValueResolver:
        engine = _RefusingEngine("NoTable", {"1 + 2": 3})
        return _ValueResolver(
            engine,
            {SHEET},
            CachedValues({}, set(), False),
            [],
            _Budget(10),
            scratch_ready=True,
        )

    def test_a_refused_expression_does_not_inherit_the_previous_value(self):
        resolver = self.resolver()
        resolver.preload_steps(["1 + 2"], SHEET)
        assert resolver.eval_expr("1 + 2", SHEET) == (3, True)
        # same scratch column, an expression the engine will not take
        resolver.preload_steps(["SUM(NoTable[Amount])"], SHEET)
        assert resolver.eval_expr("SUM(NoTable[Amount])", SHEET) == (None, False)

    def test_the_sentinel_is_never_reported_as_a_value(self):
        resolver = self.resolver()
        resolver.preload_steps(["SUM(NoTable[Amount])"], SHEET)
        value, evaluated = resolver.eval_expr("SUM(NoTable[Amount])", SHEET)
        assert evaluated is False
        assert value != SCRATCH_SENTINEL and value is None

    def test_a_workbook_never_ships_the_sentinel(self):
        graph = graph_of({"A1": "=1+2", "B1": "=SUM(NoSuchTable[Amount])"})
        assert SCRATCH_SENTINEL not in json.dumps(graph)


class TestStepExpressionRendering:
    """A step is evaluated by re-parsing the text it renders itself as.

    The parser keeps grouping in the shape of the tree and drops the
    parentheses, so a subtree rendered flat says something else entirely:
    ``=D2*(1-Rate)`` came back as ``D2 * 1 - Rate``, and the step reported
    2470.06 under a cell holding 1976.208.
    """

    @staticmethod
    def rendered(formula: str) -> str:
        return _render_expr(fz.parse(formula).to_dict())

    @pytest.mark.parametrize(
        ("formula", "expected"),
        [
            ("=A1*(1-B1)", "A1 * (1 - B1)"),
            ("=(A1+B1)*C1", "(A1 + B1) * C1"),
            ("=A1-(B1-C1)", "A1 - (B1 - C1)"),
            ("=A1/(B1*C1)", "A1 / (B1 * C1)"),
            ("=-(A1+B1)", "-(A1 + B1)"),
            ("=(A1>B1)*2", "(A1 > B1) * 2"),
            ("=A1&(B1&C1)", "A1 & (B1 & C1)"),
            # nothing to restore: the flat form already means what it says
            ("=A1+B1+C1", "A1 + B1 + C1"),
            ("=A1+B1*C1", "A1 + B1 * C1"),
            ("=-A1^2", "-A1 ^ 2"),
            # the one postfix operator
            ("=A1%", "A1%"),
            ("=A1%*2", "A1% * 2"),
        ],
    )
    def test_the_grouping_survives_the_round_trip(self, formula, expected):
        assert self.rendered(formula) == expected

    def test_rendering_is_stable_under_re_parsing(self):
        """Whatever comes out must parse back to the same tree."""
        for formula in ("=ROUND(SUM(A1:A3)*(1+T),2)", "=IF(A1>B1,(A1-B1)/B1,0)"):
            once = self.rendered(formula)
            assert self.rendered("=" + once) == once

    def test_a_grouped_formula_decomposes_to_the_value_of_its_cell(self):
        node = node_of(
            graph_of({"A1": 100, "B1": 0.2, "C1": "=A1*(1-B1)"}),
            "c:S!C1",
        )
        assert node["value"] == 80
        assert node["steps"]["expr"] == "A1 * (1 - B1)"
        assert node["steps"]["value"] == 80

    def test_a_grouped_child_step_is_evaluated_as_written(self):
        """The child is re-parsed on its own, so it needs its parentheses."""
        steps = node_of(
            graph_of({"A1": 10, "B1": 2, "C1": 4, "D1": "=A1/(B1*C1)*100"}),
            "c:S!D1",
        )["steps"]
        assert steps["expr"] == "A1 / (B1 * C1) * 100"
        assert steps["value"] == 125
        assert steps["children"][0]["expr"] == "A1 / (B1 * C1)"
        assert steps["children"][0]["value"] == 1.25


class TestStretchedSamples:
    """A group node stands for every cell sharing one R1C1 pattern.

    The panel shows the sampled cells one row per cell, so which cells are
    sampled decides what the reader can actually verify: the head of a stretch
    is made of near-identical neighbours, and a pattern that broke shows up
    further down.
    """

    def stretched(self, rows: int = 10) -> dict:
        wb = Workbook()
        ws = wb.active
        ws.title = SHEET
        for r in range(2, rows + 2):
            ws.cell(row=r, column=2, value=r)
            ws.cell(row=r, column=1, value=f"=B{r}*2")
        buf = io.BytesIO()
        wb.save(buf)
        return analyze_workbook(buf.getvalue(), "stretched.xlsx")["graph"]

    def test_the_sample_spans_the_whole_stretch(self):
        samples = node_of(self.stretched(), "g:S!A2#10")["samples"]
        assert [s["addr"] for s in samples] == ["A2", "A4", "A6", "A9", "A11"]

    def test_the_first_and_last_cell_are_always_sampled(self):
        samples = node_of(self.stretched(rows=500), "g:S!A2#500")["samples"]
        assert samples[0]["addr"] == "A2"
        assert samples[-1]["addr"] == "A501"

    def test_each_sample_carries_its_own_provenance(self):
        samples = node_of(self.stretched(), "g:S!A2#10")["samples"]
        assert [s["value"] for s in samples] == [4.0, 8.0, 12.0, 18.0, 22.0]
        assert {s["valueSource"] for s in samples} == {"engine"}

    def test_a_group_smaller_than_the_sample_size_is_shown_whole(self):
        samples = node_of(self.stretched(rows=3), "g:S!A2#3")["samples"]
        assert [s["addr"] for s in samples] == ["A2", "A3", "A4"]

    def test_the_sampler_keeps_reading_order(self):
        cells = [(r, c) for r in range(1, 11) for c in (1, 2)]
        picked = _spread_cells(cells, 5)
        assert picked == sorted(picked)
        assert picked[0] == (1, 1)
        assert picked[-1] == (10, 2)


class TestAGroupVerdictIsItsWorstSample:
    """A group folds many cells behind one node and one banner.

    The verdict used to be the representative cell's alone, so a group whose
    head agreed with the file showed green over a sample row that had drifted
    red. The verdict of a group is the worst verdict among its comparable
    cells. The banner can no longer be calmer than the calmest lie it hides.
    """

    @staticmethod
    def graph() -> dict:
        wb = Workbook()
        ws = wb.active
        ws.title = SHEET
        for r in range(2, 12):
            ws.cell(row=r, column=2, value=r)
            ws.cell(row=r, column=1, value=f"=B{r}*2")
        buf = io.BytesIO()
        wb.save(buf)
        # What Excel would have stored on save, with one cell holding an
        # error the recalculation does not reproduce.
        data = with_stored_results(
            buf.getvalue(),
            {**{f"A{r}": str(r * 2) for r in range(2, 12)}, "A6": "#VALUE!"},
        )
        return analyze_workbook(data, "grouped.xlsx")["graph"]

    def test_the_group_reports_the_divergence(self):
        node = node_of(self.graph(), "g:S!A2#10")
        assert node["groupCachedAgreement"] == "differ"

    def test_the_diverging_sample_carries_its_own_verdict(self):
        samples = node_of(self.graph(), "g:S!A2#10")["samples"]
        verdicts = {s["addr"]: s.get("cachedAgreement") for s in samples}
        assert verdicts["A6"] == "differ"

    def test_an_agreeing_group_stays_calm(self):
        wb = Workbook()
        ws = wb.active
        ws.title = SHEET
        for r in range(2, 12):
            ws.cell(row=r, column=2, value=r)
            ws.cell(row=r, column=1, value=f"=B{r}*2")
        buf = io.BytesIO()
        wb.save(buf)
        data = with_stored_results(
            buf.getvalue(), {f"A{r}": str(r * 2) for r in range(2, 12)}, numeric=True
        )
        graph = analyze_workbook(data, "grouped.xlsx")["graph"]
        node = node_of(graph, "g:S!A2#10")
        # A numeric formula agrees with numeric cached results. A text "4"
        # and the number 4 are different Excel values, despite their rendering.
        assert node["cachedAgreement"] in {"same", "format"}
        assert node["groupCachedAgreement"] in {"same", "format"}

    def test_representative_keeps_its_own_verdict_when_another_sample_differs(self):
        wb = Workbook()
        ws = wb.active
        ws.title = SHEET
        for row in range(2, 12):
            ws.cell(row, 2, row)
            ws.cell(row, 1, f"=B{row}*2")
        buf = io.BytesIO()
        wb.save(buf)
        data = with_stored_results(
            buf.getvalue(),
            {**{f"A{r}": str(r * 2) for r in range(2, 12)}, "A6": "999"},
            numeric=True,
        )
        node = node_of(analyze_workbook(data)["graph"], "g:S!A2#10")
        assert node["value"] == node["cachedValue"] == 4
        assert node["cachedAgreement"] == "same"
        assert node["groupCachedAgreement"] == "differ"


class TestProvenance:
    def test_formula_node_reports_the_engine(self):
        graph = graph_of({"A1": 2, "A2": "=A1*3"})
        assert node_of(graph, "c:S!A2")["valueSource"] == "engine"

    def test_guarded_node_reports_engine_provenance(self):
        graph = graph_of({"A1": 1, "A2": "=IFERROR(NOSHEET!A1, 456)"})
        assert node_of(graph, "c:S!A2")["valueSource"] == "engine"

    def test_static_cell_carries_the_file_value(self):
        graph = graph_of({"A1": datetime.date(2026, 8, 7), "B1": "=A1+1"})
        node = node_of(graph, "i:S!A1")
        assert node["cachedValue"] == "2026-08-07"
        assert node["values"][0]["source"] == "engine"
        assert node["values"][0]["date"] == "2026-08-07"

    def test_range_samples_carry_source_and_date(self):
        graph = graph_of({"A1": 1, "A2": 2, "A3": "=SUM(A1:A2)"})
        samples = node_of(graph, "i:S!A1:A2")["values"]
        assert [s["addr"] for s in samples] == ["A1", "A2"]
        assert {s["source"] for s in samples} == {"engine"}
        assert all(s["date"] is None for s in samples)

    def test_step_inputs_carry_the_date(self):
        graph = graph_of(
            {"A1": datetime.date(2026, 8, 7), "A2": "=A1+1"},
            {"A2": "yyyy-mm-dd"},
        )
        steps = node_of(graph, "c:S!A2")["steps"]
        assert steps["inputs"][0] == {
            "ref": "A1",
            "value": 46241.0,
            "date": "2026-08-07",
        } or steps["inputs"][0] == {
            "ref": "A1",
            "value": "2026-08-07",
            "date": "2026-08-07",
        }

    # A workbook written by openpyxl carries no cached value for formula cells,
    # and its constants always agree with what the engine recomputes, so the
    # divergence warning cannot be produced from a built file: it is exercised
    # here on the resolver itself, which is where the comparison happens.
    def test_date_divergence_is_warned(self):
        warnings: list[str] = []
        cached = CachedValues(
            {(SHEET, 1, 1): datetime.datetime(2026, 8, 7)}, {(SHEET, 1, 1)}, False
        )
        resolver = resolver_for({(SHEET, 1, 1): 46240.0}, cached, warnings)
        value, source, date_text = resolver.value(SHEET, 1, 1)
        assert (value, source, date_text) == (46240.0, "engine", "2026-08-06")
        assert warnings == [
            "S!A1: recalculated 46240.0 differs from file value 2026-08-07"
        ]

    def test_number_divergence_respects_the_float_tolerance(self):
        warnings: list[str] = []
        cached = CachedValues({(SHEET, 1, 1): 5.0}, set(), False)
        resolver = resolver_for({(SHEET, 1, 1): 5.0000000001}, cached, warnings)
        assert resolver.value(SHEET, 1, 1)[0] == 5.0000000001
        assert warnings == []

        warnings.clear()
        resolver = resolver_for({(SHEET, 1, 1): 6.0}, cached, warnings)
        assert resolver.value(SHEET, 1, 1)[0] == 6.0
        assert warnings == ["S!A1: recalculated 6.0 differs from file value 5.0"]

        # Large floats differing only by floating-point roundoff (e.g. 4B sum)
        warnings.clear()
        cached_large = CachedValues({(SHEET, 1, 1): 4_171_793_037.02}, set(), False)
        resolver = resolver_for(
            {(SHEET, 1, 1): 4_171_793_037.020002}, cached_large, warnings
        )
        assert resolver.value(SHEET, 1, 1)[0] == 4_171_793_037.020002
        assert warnings == []

    def test_file_value_is_used_when_the_engine_has_nothing(self):
        warnings: list[str] = []
        cached = CachedValues({(SHEET, 2, 1): "KO"}, set(), False)
        resolver = resolver_for({}, cached, warnings)
        assert resolver.value(SHEET, 2, 1) == ("KO", "file", None)
        assert warnings == []


def error(kind: str) -> dict:
    """An engine error value, shaped as formualizer reports it."""
    return {"type": "Error", "kind": kind}


class TestErrorValues:
    """The engine reports errors as a dict; a report must show Excel's text.

    Left alone it reaches the panel as ``{'type': 'Error', 'kind': 'Na'}``,
    which is Python source where the reader is looking for ``#N/A``, and,
    worse, never equals the ``#N/A`` the file stores, so two identical readings
    are announced as a disagreement.
    """

    @pytest.mark.parametrize(
        ("formula", "text"),
        [
            ("=1/0", "#DIV/0!"),
            ("=NA()", "#N/A"),
            ("=SQRT(-1)", "#NUM!"),
            ('="a"+1', "#VALUE!"),
            ("=NoSuchFunction(1)", "#NAME?"),
        ],
    )
    def test_an_error_reads_as_the_text_excel_shows(self, formula, text):
        assert node_of(graph_of({"A1": formula}), "c:S!A1")["value"] == text

    def test_the_same_error_on_both_sides_is_not_a_divergence(self):
        warnings: list[str] = []
        cached = CachedValues({(SHEET, 1, 1): "#DIV/0!"}, set(), False)
        resolver = resolver_for({(SHEET, 1, 1): error("Div")}, cached, warnings)
        assert resolver.value(SHEET, 1, 1) == ("#DIV/0!", "engine", None)
        assert warnings == []

    def test_a_different_error_is_a_divergence_named_in_excel_terms(self):
        warnings: list[str] = []
        cached = CachedValues({(SHEET, 1, 1): "#VALUE!"}, set(), False)
        resolver = resolver_for({(SHEET, 1, 1): error("Num")}, cached, warnings)
        assert resolver.value(SHEET, 1, 1)[0] == "#NUM!"
        assert warnings == ["S!A1: recalculated #NUM! differs from file value #VALUE!"]

    def test_an_error_recalculated_over_a_number_is_a_divergence(self):
        warnings: list[str] = []
        cached = CachedValues({(SHEET, 1, 1): 31}, set(), False)
        resolver = resolver_for({(SHEET, 1, 1): error("Ref")}, cached, warnings)
        assert resolver.value(SHEET, 1, 1)[0] == "#REF!"
        assert warnings == ["S!A1: recalculated #REF! differs from file value 31"]


class TestUncomputableFormulas:
    """A limit of the engine is not a value of the cell.

    ``NImpl`` means the engine met a function or operator it does not implement,
    such as the range intersection below, and ``Circ`` a reference cycle. Showing
    either as "the value linexcel recalculated" claims a recalculation that
    never happened, and puts it against the file's own figure as if the
    workbook were wrong.
    """

    def test_an_unimplemented_formula_keeps_the_value_stored_in_the_file(self):
        warnings: list[str] = []
        cached = CachedValues({(SHEET, 1, 1): 31}, set(), False)
        resolver = resolver_for({(SHEET, 1, 1): error("NImpl")}, cached, warnings)
        assert resolver.value(SHEET, 1, 1) == (31, "file", None)
        assert warnings == []
        assert resolver.uncomputed_warning() == (
            "1 cell(s) could not be computed by the engine and keep the "
            "value stored in the file: S!A1"
        )

    def test_a_per_cell_recovery_limit_is_named_in_the_warning(self, monkeypatch):
        warnings: list[str] = []
        cached = CachedValues({(SHEET, 1, 1): 31}, set(), False)
        resolver = resolver_for(
            {},
            cached,
            warnings,
            evaluated={(SHEET, 1, 1): error("NImpl")},
        )
        monkeypatch.setattr(resolver, "_eval_formula", lambda *_args: (None, None))
        assert resolver.value(SHEET, 1, 1, "=UNSUPPORTED()") == (31, "file", None)
        assert resolver.uncomputed_warning() == (
            "1 cell(s) could not be computed by the engine and keep the "
            "value stored in the file: S!A1"
        )

    def test_a_scratch_recovery_limit_is_named_in_the_warning(self, monkeypatch):
        warnings: list[str] = []
        cached = CachedValues({(SHEET, 1, 1): 31}, set(), False)
        resolver = resolver_for({}, cached, warnings, engine_alive=False)
        monkeypatch.setattr(
            resolver, "_eval_raw", lambda *_args: (error("NImpl"), True)
        )
        assert resolver.value(SHEET, 1, 1, "=UNSUPPORTED()") == (31, "file", None)
        assert resolver.uncomputed_warning() == (
            "1 cell(s) could not be computed by the engine and keep the "
            "value stored in the file: S!A1"
        )

    def test_a_reference_cycle_is_not_reported_as_a_value(self):
        cached = CachedValues({(SHEET, 1, 1): "#VALUE!"}, set(), False)
        resolver = resolver_for({(SHEET, 1, 1): error("Circ")}, cached, [])
        assert resolver.value(SHEET, 1, 1) == ("#VALUE!", "file", None)

    def test_an_unknown_error_kind_is_not_invented_into_a_value(self):
        cached = CachedValues({(SHEET, 1, 1): 7}, set(), False)
        resolver = resolver_for({(SHEET, 1, 1): error("SomethingNew")}, cached, [])
        assert resolver.value(SHEET, 1, 1) == (7, "file", None)

    def test_a_spill_error_falls_back_to_the_stored_value(self):
        """formualizer does not compute dynamic-array overflow, so it reports
        #SPILL! even when Excel stored a real value. The file's value must win."""
        cached = CachedValues({(SHEET, 1, 1): 7}, set(), False)
        resolver = resolver_for({(SHEET, 1, 1): error("Spill")}, cached, [])
        assert resolver.value(SHEET, 1, 1) == (7, "file", None)

    def test_the_range_intersection_operator_evaluates_natively(self):
        # formualizer 0.17.0 implements Excel's space intersection operator (#655).
        graph = graph_of(
            {
                "A1": 1,
                "A2": 2,
                "A3": 3,
                "B1": "=SUM(A1:A3 A2:A3)",
                "B2": "=SUM(A1:A2 C1:C2)",
            }
        )
        assert node_of(graph, "c:S!B1")["value"] == 5.0
        assert node_of(graph, "c:S!B1")["valueSource"] == "engine"
        assert node_of(graph, "c:S!B2")["value"] == "#NULL!"
        assert node_of(graph, "c:S!B2")["valueSource"] == "engine"

    @staticmethod
    def _graph_with_nimpl(monkeypatch):
        """Inject a deterministic NImpl error from the native engine."""
        import linexcel.engine as eng
        from linexcel.execution import ExecutionPolicy

        real_open = eng._open_workbook

        def open_with_unimpl(data, parallel):
            workbook = real_open(data, parallel)
            workbook.register_function(
                "TEST_UNIMPL",
                lambda *_args: error("NImpl"),
                min_args=0,
                max_args=255,
            )
            return workbook

        monkeypatch.setattr(eng, "_open_workbook", open_with_unimpl)
        return analyze_workbook(
            build({"A1": 1, "B1": "=TEST_UNIMPL(A1)"}),
            "values.xlsx",
            execution=ExecutionPolicy(isolated=False),
        )["graph"]

    def test_an_unimplemented_formula_claims_no_value(self, monkeypatch):
        # A workbook openpyxl wrote caches nothing, so there is no file value to
        # fall back to either: the cell must simply claim none.
        graph = self._graph_with_nimpl(monkeypatch)
        node = node_of(graph, "c:S!B1")
        assert node["value"] is None
        assert "valueSource" not in node

    def test_the_unimplemented_cells_are_named_in_the_warnings(self, monkeypatch):
        graph = self._graph_with_nimpl(monkeypatch)
        assert any(
            "could not be computed by the engine" in w and "S!B1" in w
            for w in graph["meta"]["warnings"]
        )

    def test_an_unimplemented_step_reads_as_not_evaluated(self, monkeypatch):
        steps = node_of(self._graph_with_nimpl(monkeypatch), "c:S!B1")["steps"]
        assert steps["evaluated"] is False
        assert steps["value"] is None


class TestReadingsAgree:
    """One rule for "do these two readings of a cell say the same thing?".

    It used to be two, and they contradicted each other: Python returned "no
    difference" for every pair of strings, missing a recalculated `non` over
    a stored `oui`, while the viewer called any difference a disagreement,
    which lit up a French workbook over `6,7 €`.
    """

    from linexcel.values import readings_agree as _agree

    @pytest.mark.parametrize(
        ("recalculated", "stored", "verdict"),
        [
            # the same value, written by two machines with different habits
            ("6.7 €", "6,7 €", "format"),
            ("6.7", "6,7", "format"),
            ("Total : 1234.5", "Total : 1 234,5", "format"),  # espace insécable
            ("1234.5", "1.234,5", "format"),  # German grouping
            ("1234.5", "1'234.5", "format"),  # Swiss grouping
            ("A 1,5 B", "A 1.5 B", "format"),
            ("ID 9007199254740993", "ID 9 007 199 254 740 993", "format"),
            ("Value 0.0000000001", "Value 0,0000000001", "format"),
            ("1" + "0" * 400, "1" + "0" * 400 + ",0", "format"),
            # the same value, written the same way
            ("Réf. 12", "Réf. 12", "same"),
            (6.7, 6.7, "same"),
            (1_234_567_890, 1_234_567_891, "same"),  # numeric tolerance retained
            # genuinely not the same
            ("oui", "non", "differ"),
            ("6.7 €", "6.8 €", "differ"),
            (6.7, 6.8, "differ"),
            ("ID 1234567890", "ID 1234567891", "differ"),
            ("Value 0.0000000001", "Value 0.0000000002", "differ"),
            (".1", ".01", "differ"),
            (",1", ",01", "differ"),
            ("Rate -.1", "Rate -.01", "differ"),
            ("Rate +.1", "Rate +.01", "differ"),
            ("Rate .50", "Rate .5", "format"),
            ("Rate ,50", "Rate 0.5", "format"),
            ("Rate .1", "Rate ,1", "format"),
            ("Rate -.1", "Rate -0,1", "format"),
            ("Rate -.1", "Rate .1", "differ"),
            # Punctuation attached to a word is not a leading decimal mark.
            ("A,1", "A1", "differ"),
            ("A.1", "A0.1", "differ"),
            ("A.1", "A.01", "differ"),
            ("A.01", "A.1", "differ"),
            ("A,1", "A,01", "differ"),
            ("A.50", "A.5", "differ"),
            ("Réf.1", "Réf.01", "differ"),
            ("编号.1", "编号.01", "differ"),
            ("A_.1", "A_.01", "differ"),
            ("A..1", "A..01", "differ"),
            ("A.1 total 6.7", "A.01 total 6,7", "differ"),
            ("A.1 total 6.7", "A.1 total 6,7", "format"),
            ("A.01 total 6.7", "A.01 total 6,7", "format"),
            ("A,01 total .50", "A,01 total 0,5", "format"),
            ("A.01", "A.01", "same"),
            # Alphanumeric identifiers must retain their literal digits.
            ("v1.0", "v01.0", "differ"),
            ("v01.0", "v1.0", "differ"),
            ("A1", "A01", "differ"),
            ("v1.0", "v1,0", "differ"),
            ("v1.00", "v1.0", "differ"),
            ("Réf1", "Réf01", "differ"),
            ("编号1", "编号01", "differ"),
            ("A_1", "A_01", "differ"),
            ("1.0beta", "01.0beta", "differ"),
            ("1_tag", "01_tag", "differ"),
            ("1号", "01号", "differ"),
            ("v1.0 total 6.7", "v01.0 total 6,7", "differ"),
            ("v1.0 total 6.7", "v1.0 total 6,7", "format"),
            ("01beta total .50", "01beta total 0,5", "format"),
            ("v01.0", "v01.0", "same"),
            ("v 1.0", "v 01,0", "format"),
            # Without unit metadata, attached unit text is ambiguous too.
            ("6.7kg", "6,7kg", "differ"),
            ("USD6.7", "USD6,7", "differ"),
            ("6.7 kg", "6,7 kg", "format"),
            ("ID 9007199254740992", "ID 9007199254740993", "differ"),
            ("ID 9007199254740992", "ID 9 007 199 254 740 993", "differ"),
            ("1" + "0" * 400, "2" + "0" * 400, "differ"),
            ("A 6.7 B 1234567890", "A 6,7 B 1234567891", "differ"),
            # a comma that separates words, not decimals
            ("oui, non", "oui. non", "differ"),
            # the text around the numbers has to match
            ("6.7 €", "6,7 $", "differ"),
            # an error is a value the cell genuinely holds
            ("#DIV/0!", "#DIV/0!", "same"),
            ("#VALUE!", "du texte", "differ"),
            ("#VALUE!", 377775.83, "differ"),
        ],
    )
    def test_the_verdict(self, recalculated, stored, verdict):
        from linexcel.values import readings_agree

        assert readings_agree(recalculated, stored, None) == verdict

    @pytest.mark.parametrize("space", [" ", "\u00a0", "\u202f"])
    @pytest.mark.parametrize(
        ("left", "right", "verdict"),
        [
            ("v01{space}6.7", "v01{space}6,7", "format"),
            ("6.7{space}01beta", "6,7{space}01beta", "format"),
            ("v01{space}1 234.5", "v01{space}1234,5", "format"),
            ("1 234.5{space}01beta", "1234,5{space}01beta", "format"),
            ("v01{space}6.7{space}02beta", "v01{space}6,7{space}02beta", "format"),
            ("A-01{space}6.7", "A-01{space}6,7", "format"),
            ("v01{space}6.7", "v1{space}6,7", "differ"),
            ("6.7{space}01beta", "6,7{space}1beta", "differ"),
            ("v01{space}6.7", "v01{space}6,8", "differ"),
            ("v01{space}6.7", "v01\t6,7", "differ"),
            # Valid digit grouping attached to a word remains ambiguous.
            ("v1{space}234.5", "v1{space}234,5", "differ"),
            ("USD1{space}234.5", "USD1{space}234,5", "differ"),
        ],
    )
    def test_identifier_beside_separate_amount(self, space, left, right, verdict):
        from linexcel.values import readings_agree

        left, right = left.format(space=space), right.format(space=space)
        assert readings_agree(left, right, None) == verdict
        assert readings_agree(right, left, None) == verdict

    @pytest.mark.parametrize("space", [" ", "\u00a0", "\u202f"])
    @pytest.mark.parametrize(
        ("left", "right", "verdict"),
        [
            ("v01{space}6.7{space}8.9", "v01{space}6,7{space}8,9", "format"),
            ("6.7{space}8.9{space}01beta", "6,7{space}8,9{space}01beta", "format"),
            (
                "v01{space}6.7{space}8.9{space}02b",
                "v01{space}6,7{space}8,9{space}02b",
                "format",
            ),
            ("6.7{space}8.9", "6,7{space}8,9", "format"),
            ("6.7{space}8.9{space}0.5", "6,7{space}8,9{space}0,50", "format"),
            ("v01{space}6.7{space}8.9", "v1{space}6,7{space}8,9", "differ"),
            ("6.7{space}8.9{space}01beta", "6,7{space}8,9{space}1beta", "differ"),
            ("v01{space}6.7{space}8.9", "v01{space}6,8{space}8,9", "differ"),
            ("v01{space}6.7{space}8.9", "v01{space}6,7{space}8,8", "differ"),
            ("6.7{space}8.9", "6,7\t8,9", "differ"),
            ("6.7{space}8.9", "6,7{space}8,9{space}0,5", "differ"),
            # Valid digit groups remain conservative.
            ("v1{space}234.5", "v1{space}234,5", "differ"),
            ("6{space}7.8{space}9.1", "6{space}7,8{space}9,1", "format"),
            ("1.234{space}567", "1234567", "format"),
        ],
    )
    def test_consecutive_decimal_amounts(self, space, left, right, verdict):
        from linexcel.values import readings_agree

        left, right = left.format(space=space), right.format(space=space)
        assert readings_agree(left, right, None) == verdict
        assert readings_agree(right, left, None) == verdict

    @pytest.mark.parametrize("space", [" ", "\u00a0", "\u202f"])
    @pytest.mark.parametrize(
        ("left", "right", "verdict"),
        [
            ("v01{space}6{space}8.9", "v01{space}6{space}8,9", "format"),
            ("6{space}8.9{space}01beta", "6{space}8,9{space}01beta", "format"),
            (
                "v01{space}6{space}8.9{space}02b",
                "v01{space}6{space}8,9{space}02b",
                "format",
            ),
            ("8.9{space}6", "8,9{space}6", "format"),
            ("6{space}8.9{space}2", "6{space}8,9{space}2", "format"),
            ("6{space}8{space}9.1", "6{space}8{space}9,1", "format"),
            ("v01{space}6{space}8.9", "v1{space}6{space}8,9", "differ"),
            ("6{space}8.9{space}01beta", "6{space}8,9{space}1beta", "differ"),
            ("v01{space}6{space}8.9", "v01{space}7{space}8,9", "differ"),
            ("v01{space}6{space}8.9", "v01{space}6{space}8,8", "differ"),
            ("6{space}8.9", "6\t8,9", "differ"),
            ("6{space}8.9", "68,9", "differ"),
            ("6{space}8.9", "6{space}8,9{space}2", "differ"),
            ("1{space}234.5{space}6.7", "1{space}234,5{space}6,7", "differ"),
            ("6.7{space}1{space}234", "6,7{space}1{space}234", "differ"),
            ("1{space}234.5", "1234,5", "format"),
            ("v1{space}234.5", "v1{space}234,5", "differ"),
        ],
    )
    def test_mixed_integer_decimal_amounts(self, space, left, right, verdict):
        from linexcel.values import readings_agree

        left, right = left.format(space=space), right.format(space=space)
        assert readings_agree(left, right, None) == verdict
        assert readings_agree(right, left, None) == verdict

    @pytest.mark.parametrize(
        ("left", "right", "verdict"),
        [
            ("#1", "1#", "differ"),
            ("##1", "1##", "differ"),
            ("#1#2", "1##2", "differ"),
            ("#1#2", "1#2#", "differ"),
            ("#6.7", "6,7#", "differ"),
            ("#1,234", "1234#", "differ"),
            ("#1.2.3", "1.2.3#", "differ"),
            ("#6.7#", "#6,7#", "format"),
            ("#1#6.7", "#1#6,7", "format"),
            ("#1.2.3; 6.7", "#1.2.3; 6,7", "format"),
            ("#6.7#", "#6,8#", "differ"),
            ("#1#", "#1#", "same"),
            ("#", "##", "differ"),
        ],
    )
    def test_literal_hash_positions_survive_numeric_comparison(
        self, left, right, verdict
    ):
        from linexcel.values import readings_agree

        assert readings_agree(left, right, None) == verdict
        assert readings_agree(right, left, None) == verdict

    @pytest.mark.parametrize(
        "fragment",
        ["1.2.3", "127.0.0.1", "1,2,3", "1'2", "1 234.5 6.7", "1\u00a0234.5 6.7"],
    )
    @pytest.mark.parametrize("position", ["before", "after"])
    def test_unchanged_numeric_fragment_beside_amount(self, fragment, position):
        from linexcel.values import readings_agree

        def text(value):
            return (
                f"{fragment}; total {value}"
                if position == "before"
                else f"total {value}; {fragment}"
            )

        assert readings_agree(text("6.7"), text("6,7"), None) == "format"
        assert readings_agree(text("6,7"), text("6.7"), None) == "format"
        assert readings_agree(text("6.7"), text("6,8"), None) == "differ"
        assert readings_agree(text("6.7"), text("6.7"), None) == "same"
        changed = text("6,7").replace(fragment, fragment + "0")
        assert readings_agree(text("6.7"), changed, None) == "differ"
        assert readings_agree(changed, text("6.7"), None) == "differ"

    @pytest.mark.parametrize("mark", ["\u0301", "\u093e", "\u20dd"])
    @pytest.mark.parametrize(
        ("left", "right", "verdict"),
        [
            ("e{mark}1", "e{mark}01", "differ"),
            ("e{mark}01", "e{mark}1", "differ"),
            ("1{mark}x", "01{mark}x", "differ"),
            ("e{mark}1.0", "e{mark}1,0", "differ"),
            ("e{mark}.1", "e{mark}.01", "differ"),
            ("e{mark}1 total 6.7", "e{mark}1 total 6,7", "format"),
            ("e{mark} 6.7", "e{mark} 6,7", "format"),
            ("e{mark} .50", "e{mark} 0,5", "format"),
            ("6.7 e{mark}", "6,7 e{mark}", "format"),
            ("e{mark}01", "e{mark}01", "same"),
        ],
    )
    def test_combining_marks_preserve_identifier_digits(
        self, mark, left, right, verdict
    ):
        from linexcel.values import readings_agree

        assert (
            readings_agree(left.format(mark=mark), right.format(mark=mark), None)
            == verdict
        )

    @pytest.mark.parametrize("joiner", ["\u200c", "\u200d"])
    @pytest.mark.parametrize(
        ("left", "right", "verdict"),
        [
            ("A{joiner}1", "A{joiner}01", "differ"),
            ("A{joiner}01", "A{joiner}1", "differ"),
            ("1{joiner}x", "01{joiner}x", "differ"),
            ("A{joiner}1.0", "A{joiner}1,0", "differ"),
            ("A{joiner}.1", "A{joiner}.01", "differ"),
            ("A{joiner}1 total 6.7", "A{joiner}1 total 6,7", "format"),
            ("A{joiner} 6.7", "A{joiner} 6,7", "format"),
            ("A{joiner} .50", "A{joiner} 0,5", "format"),
            ("6.7 A{joiner}", "6,7 A{joiner}", "format"),
            ("A{joiner}01", "A{joiner}01", "same"),
        ],
    )
    def test_join_controls_preserve_identifier_digits(
        self, joiner, left, right, verdict
    ):
        from linexcel.values import readings_agree

        assert (
            readings_agree(
                left.format(joiner=joiner), right.format(joiner=joiner), None
            )
            == verdict
        )

    @pytest.mark.parametrize(
        "control",
        ["\u2060", "\u200e", "\u200f", "\u2066", "\u200b", "\ufeff", "\u00ad"],
    )
    @pytest.mark.parametrize(
        ("left", "right", "verdict"),
        [
            ("A{c}1", "A{c}01", "differ"),
            ("A{c}01", "A{c}1", "differ"),
            ("1{c}x", "01{c}x", "differ"),
            ("A{c}1.0", "A{c}1,0", "differ"),
            ("A{c}.1", "A{c}.01", "differ"),
            ("A{c}1 total 6.7", "A{c}1 total 6,7", "format"),
            ("A{c} 6.7", "A{c} 6,7", "format"),
            ("A{c} .50", "A{c} 0,5", "format"),
            ("6.7 {c}x", "6,7 {c}x", "format"),
            ("A{c}01", "A{c}01", "same"),
        ],
    )
    def test_format_controls_preserve_adjacent_digits(
        self, control, left, right, verdict
    ):
        from linexcel.values import readings_agree

        assert (
            readings_agree(left.format(c=control), right.format(c=control), None)
            == verdict
        )

    @pytest.mark.parametrize(
        ("left", "right", "verdict"),
        [
            ("A-1", "A-01", "differ"),
            ("A-1.0", "A-1,0", "differ"),
            ("A-.1", "A-.01", "differ"),
            ("A--1", "A--01", "differ"),
            ("1-beta", "01-beta", "differ"),
            ("1--beta", "01--beta", "differ"),
            ("1.0-beta", "1,0-beta", "differ"),
            ("编号-1", "编号-01", "differ"),
            ("e\u0301-1", "e\u0301-01", "differ"),
            ("A\u2060-1", "A\u2060-01", "differ"),
            ("1-\u200dx", "01-\u200dx", "differ"),
            ("A-1 total 6.7", "A-01 total 6,7", "differ"),
            ("A-01 total 6.7", "A-01 total 6,7", "format"),
            ("01-beta total .50", "01-beta total 0,5", "format"),
            ("A-01", "A-01", "same"),
            ("-6.7 €", "-6,7 €", "format"),
            ("-.50", "-0,5", "format"),
            ("A -6.7", "A -6,7", "format"),
            ("A- 6.7", "A- 6,7", "format"),
            ("A\u00a0-6.7", "A\u00a0-6,7", "format"),
            ("A\u202f-6.7", "A\u202f-6,7", "format"),
            ("6.7 - beta", "6,7 - beta", "format"),
            ("-1234.5", "-1 234,5", "format"),
            ("-6.7", "6,7", "differ"),
            ("-6.7", "+6,7", "differ"),
            ("-6.7", "-6,8", "differ"),
        ],
    )
    def test_hyphenated_identifiers_and_signed_quantities(self, left, right, verdict):
        from linexcel.values import readings_agree

        assert readings_agree(left, right, None) == verdict
        assert readings_agree(right, left, None) == verdict

    @pytest.mark.parametrize(
        ("left", "right", "verdict"),
        [
            ("A+1", "A+01", "differ"),
            ("A+1.0", "A+1,0", "differ"),
            ("A+.1", "A+.01", "differ"),
            ("A++1", "A++01", "differ"),
            ("A+-1", "A+-01", "differ"),
            ("A-+1", "A-+01", "differ"),
            ("1+beta", "01+beta", "differ"),
            ("1++beta", "01++beta", "differ"),
            ("1+-beta", "01+-beta", "differ"),
            ("1.0+beta", "1,0+beta", "differ"),
            ("编号+1", "编号+01", "differ"),
            ("e\u0301+1", "e\u0301+01", "differ"),
            ("A\u2060+1", "A\u2060+01", "differ"),
            ("1+\u200dx", "01+\u200dx", "differ"),
            ("1+6.7", "1+6,7", "differ"),
            ("A+1 total 6.7", "A+01 total 6,7", "differ"),
            ("A+01 total 6.7", "A+01 total 6,7", "format"),
            ("01+beta total .50", "01+beta total 0,5", "format"),
            ("A+01", "A+01", "same"),
            ("+6.7 €", "+6,7 €", "format"),
            ("+.50", "+0,5", "format"),
            ("A +6.7", "A +6,7", "format"),
            ("A+ 6.7", "A+ 6,7", "format"),
            ("A\u00a0+6.7", "A\u00a0+6,7", "format"),
            ("A\u202f+6.7", "A\u202f+6,7", "format"),
            ("6.7 + beta", "6,7 + beta", "format"),
            ("+1234.5", "+1 234,5", "format"),
            ("+6.7", "6,7", "differ"),
            ("+6.7", "-6,7", "differ"),
            ("+6.7", "+6,8", "differ"),
        ],
    )
    def test_plus_identifiers_and_signed_quantities(self, left, right, verdict):
        from linexcel.values import readings_agree

        assert readings_agree(left, right, None) == verdict
        assert readings_agree(right, left, None) == verdict

    @pytest.mark.parametrize(
        ("left", "right", "verdict"),
        [
            ("A/1", "A/01", "differ"),
            ("A/1.0", "A/1,0", "differ"),
            ("A/.1", "A/.01", "differ"),
            ("A//1", "A//01", "differ"),
            ("A/-1", "A/-01", "differ"),
            ("A+/1", "A+/01", "differ"),
            ("1/beta", "01/beta", "differ"),
            ("1//beta", "01//beta", "differ"),
            ("1/-beta", "01/-beta", "differ"),
            ("1.0/beta", "1,0/beta", "differ"),
            ("编号/1", "编号/01", "differ"),
            ("e\u0301/1", "e\u0301/01", "differ"),
            ("A\u2060/1", "A\u2060/01", "differ"),
            ("1/\u200dx", "01/\u200dx", "differ"),
            ("1/2", "01/2", "differ"),
            ("1/6.7", "1/6,7", "differ"),
            ("1/2/2026", "01/02/2026", "differ"),
            ("A/1 total 6.7", "A/01 total 6,7", "differ"),
            ("A/01 total 6.7", "A/01 total 6,7", "format"),
            ("01/beta total .50", "01/beta total 0,5", "format"),
            ("A/01", "A/01", "same"),
            ("A / 6.7", "A / 6,7", "format"),
            ("A/ 6.7", "A/ 6,7", "format"),
            ("A /6.7", "A /6,7", "differ"),
            ("6.7 / beta", "6,7 / beta", "format"),
            ("A\u00a0/6.7", "A\u00a0/6,7", "differ"),
            ("A\u202f/6.7", "A\u202f/6,7", "differ"),
            ("/6.7/", "/6,7/", "differ"),
            ("A /-1234.5", "A /-1 234,5", "differ"),
            ("A /6.7", "A /6,8", "differ"),
        ],
    )
    def test_slash_identifiers_and_separate_quantities(self, left, right, verdict):
        from linexcel.values import readings_agree

        assert readings_agree(left, right, None) == verdict
        assert readings_agree(right, left, None) == verdict

    @pytest.mark.parametrize(
        ("left", "right", "verdict"),
        [
            ("A\\1", "A\\01", "differ"),
            ("A\\1.0", "A\\1,0", "differ"),
            ("A\\.1", "A\\.01", "differ"),
            ("A\\\\1", "A\\\\01", "differ"),
            ("A/\\1", "A/\\01", "differ"),
            ("1\\/beta", "01\\/beta", "differ"),
            ("A\\-1", "A\\-01", "differ"),
            ("A+\\1", "A+\\01", "differ"),
            ("1\\beta", "01\\beta", "differ"),
            ("1\\\\beta", "01\\\\beta", "differ"),
            ("1\\-beta", "01\\-beta", "differ"),
            ("1.0\\beta", "1,0\\beta", "differ"),
            ("编号\\1", "编号\\01", "differ"),
            ("e\u0301\\1", "e\u0301\\01", "differ"),
            ("A\u2060\\1", "A\u2060\\01", "differ"),
            ("1\\\u200dx", "01\\\u200dx", "differ"),
            ("1\\2", "01\\2", "differ"),
            ("1\\6.7", "1\\6,7", "differ"),
            ("1\\2\\2026", "01\\02\\2026", "differ"),
            ("A\\1 total 6.7", "A\\01 total 6,7", "differ"),
            ("A\\01 total 6.7", "A\\01 total 6,7", "format"),
            ("01\\beta total .50", "01\\beta total 0,5", "format"),
            ("A\\01", "A\\01", "same"),
            ("A \\ 6.7", "A \\ 6,7", "format"),
            ("A\\ 6.7", "A\\ 6,7", "format"),
            ("A \\6.7", "A \\6,7", "differ"),
            ("6.7 \\ beta", "6,7 \\ beta", "format"),
            ("A\u00a0\\6.7", "A\u00a0\\6,7", "differ"),
            ("A\u202f\\6.7", "A\u202f\\6,7", "differ"),
            ("\\6.7\\", "\\6,7\\", "differ"),
            ("A \\-1234.5", "A \\-1 234,5", "differ"),
            ("A \\6.7", "A \\6,8", "differ"),
        ],
    )
    def test_backslash_identifiers_and_separate_quantities(self, left, right, verdict):
        from linexcel.values import readings_agree

        assert readings_agree(left, right, None) == verdict
        assert readings_agree(right, left, None) == verdict

    @pytest.mark.parametrize(
        ("left", "right", "verdict"),
        [
            (r"C:\1", r"C:\01", "differ"),
            (r"C:\6.7", r"C:\6,7", "differ"),
            (r"C:\.50", r"C:\0,5", "differ"),
            (r"\1", r"\01", "differ"),
            (r"\\1", r"\\01", "differ"),
            (r"\6.7", r"\6,7", "differ"),
            (r"\-1", r"\-01", "differ"),
            (r"\/+1", r"\/+01", "differ"),
            (r".\1", r".\01", "differ"),
            (r"..\1", r"..\01", "differ"),
            (r"A.\1", r"A.\01", "differ"),
            ("1\\", "01\\", "differ"),
            ("6.7\\", "6,7\\", "differ"),
            ("1-/\\", "01-/\\", "differ"),
            (r"(\1)", r"(\01)", "differ"),
            (r"C:\01 total 6.7", r"C:\01 total 6,7", "format"),
            (r"\01 total .50", r"\01 total 0,5", "format"),
            (r"C:\01", r"C:\01", "same"),
            (r"\01", r"\01", "same"),
            (r"C:\ 6.7", r"C:\ 6,7", "format"),
            (r"\ 6.7", r"\ 6,7", "format"),
            ("6.7 \\", "6,7 \\", "format"),
            ("\\\u00a06.7", "\\\u00a06,7", "format"),
            ("\\\u202f6.7", "\\\u202f6,7", "format"),
            (r"C:\ 6.7", r"C:\ 6,8", "differ"),
            (r"\1 total 6.7", r"\01 total 6,7", "differ"),
        ],
    )
    def test_rooted_path_components_remain_literal(self, left, right, verdict):
        from linexcel.values import readings_agree

        assert readings_agree(left, right, None) == verdict
        assert readings_agree(right, left, None) == verdict

    @pytest.mark.parametrize(
        ("left", "right", "verdict"),
        [
            ("C:/1", "C:/01", "differ"),
            ("C:/6.7", "C:/6,7", "differ"),
            ("C:/.50", "C:/0,5", "differ"),
            ("/1", "/01", "differ"),
            ("//1", "//01", "differ"),
            ("/6.7", "/6,7", "differ"),
            ("/-1", "/-01", "differ"),
            ("/+-1", "/+-01", "differ"),
            ("./1", "./01", "differ"),
            ("../1", "../01", "differ"),
            ("A./1", "A./01", "differ"),
            ("1/", "01/", "differ"),
            ("6.7/", "6,7/", "differ"),
            ("1-//", "01-//", "differ"),
            ("(/1)", "(/01)", "differ"),
            ("C:/01 total 6.7", "C:/01 total 6,7", "format"),
            ("/01 total .50", "/01 total 0,5", "format"),
            ("C:/01", "C:/01", "same"),
            ("/01", "/01", "same"),
            ("C:/ 6.7", "C:/ 6,7", "format"),
            ("/ 6.7", "/ 6,7", "format"),
            ("6.7 /", "6,7 /", "format"),
            ("/\u00a06.7", "/\u00a06,7", "format"),
            ("/\u202f6.7", "/\u202f6,7", "format"),
            ("C:/ 6.7", "C:/ 6,8", "differ"),
            ("/1 total 6.7", "/01 total 6,7", "differ"),
        ],
    )
    def test_forward_slash_rooted_path_components_remain_literal(
        self, left, right, verdict
    ):
        from linexcel.values import readings_agree

        assert readings_agree(left, right, None) == verdict
        assert readings_agree(right, left, None) == verdict

    @pytest.mark.parametrize(
        ("left", "right", "verdict"),
        [
            ("1:2", "01:2", "differ"),
            ("1:2", "1:02", "differ"),
            ("12:01", "12:1", "differ"),
            ("01:02:03", "1:2:3", "differ"),
            ("A:1", "A:01", "differ"),
            ("1:beta", "01:beta", "differ"),
            ("A::1", "A::01", "differ"),
            ("A:-1", "A:-01", "differ"),
            ("1+:beta", "01+:beta", "differ"),
            ("A:6.7", "A:6,7", "differ"),
            ("6.7:2", "6,7:2", "differ"),
            ("1:6.7", "1:6,7", "differ"),
            ("e\u0301:1", "e\u0301:01", "differ"),
            ("A\u2060:1", "A\u2060:01", "differ"),
            ("A:01 total 6.7", "A:01 total 6,7", "format"),
            ("12:01 total .50", "12:01 total 0,5", "format"),
            ("12:01", "12:01", "same"),
            ("A:01", "A:01", "same"),
            ("Total: 6.7", "Total: 6,7", "format"),
            ("6.7 : total", "6,7 : total", "format"),
            (":6.7", ":6,7", "format"),
            ("6.7:", "6,7:", "format"),
            ("Total:\u00a06.7", "Total:\u00a06,7", "format"),
            ("Total:\u202f6.7", "Total:\u202f6,7", "format"),
            ("Total: -6.7", "Total: -6,7", "format"),
            ("Total: 6.7", "Total: 6,8", "differ"),
            ("A:1 total 6.7", "A:01 total 6,7", "differ"),
        ],
    )
    def test_colon_connected_digits_remain_literal(self, left, right, verdict):
        from linexcel.values import readings_agree

        assert readings_agree(left, right, None) == verdict
        assert readings_agree(right, left, None) == verdict

    @pytest.mark.parametrize(
        "dash",
        [
            "\u2010",
            "\u2011",
            "\u2012",
            "\u2013",
            "\u2014",
            "\u2015",
            "\u2212",
            "\u00b1",
            "\u2213",
            "\u00d7",
            "\u00f7",
            "\u22c5",
            "\u00b7",
            "\u2219",
            "\u2022",
            "\u2027",
            "\u2236",
            "\u2237",
            "\u2217",
            "*",
            "^",
            "=",
            "<",
            ">",
            "<=",
            ">=",
            "<>",
            "≤",
            "≥",
            "≠",
            "≡",
            "\ufe63",
            "\uff0d",
            "\U00010ead",
        ],
    )
    @pytest.mark.parametrize(
        ("left", "right", "verdict"),
        [
            ("A{d}1", "A{d}01", "differ"),
            ("1{d}beta", "01{d}beta", "differ"),
            ("1{d}2", "01{d}2", "differ"),
            ("1{d}2", "1{d}02", "differ"),
            ("A{d}6.7", "A{d}6,7", "differ"),
            ("A{d}+-1", "A{d}+-01", "differ"),
            ("1-+{d}beta", "01-+{d}beta", "differ"),
            ("e\u0301{d}1", "e\u0301{d}01", "differ"),
            ("A\u2060{d}1", "A\u2060{d}01", "differ"),
            ("A{d}01 total 6.7", "A{d}01 total 6,7", "format"),
            ("A{d}01", "A{d}01", "same"),
            ("{d}6.7 €", "{d}6,7 €", "format"),
            ("A {d}6.7", "A {d}6,7", "format"),
            ("A{d} 6.7", "A{d} 6,7", "format"),
            ("6.7 {d} beta", "6,7 {d} beta", "format"),
            ("A{d}\u00a06.7", "A{d}\u00a06,7", "format"),
            ("A{d}\u202f6.7", "A{d}\u202f6,7", "format"),
            ("A {d} 6.7", "A {d} 6,8", "differ"),
        ],
    )
    def test_unicode_dash_identifiers_and_separate_quantities(
        self, dash, left, right, verdict
    ):
        from linexcel.values import readings_agree

        left, right = left.format(d=dash), right.format(d=dash)
        assert readings_agree(left, right, None) == verdict
        assert readings_agree(right, left, None) == verdict

    def test_a_recalculated_error_over_a_stored_number_is_a_divergence(self):
        """The case a human found as a green banner over a red row.

        describe() compares the *jsonable* form of the engine value, where an
        error has already become the text Excel shows. That text over a stored
        number used to fall through to "same" for being of mixed types, as if
        ``#VALUE!`` and ``377775.83`` could be two spellings of one value.
        """
        from linexcel.values import readings_agree

        assert readings_agree("#VALUE!", 377775.83, None) == "differ"

    def test_a_text_disagreement_is_finally_reported(self):
        """It never was: the old comparison returned False for any two strings."""
        from linexcel.values import readings_agree

        assert readings_agree("oui", "non", None) == "differ"

    def test_a_number_of_digits_that_differs_is_not_a_formatting_quirk(self):
        from linexcel.values import readings_agree

        assert readings_agree("1 2", "12", None) == "differ"


def with_stored_results(
    data: bytes, cells: dict[str, str], *, numeric: bool = False
) -> bytes:
    """Give formula cells the result a spreadsheet application would have stored.

    openpyxl writes formulas and an empty ``<v/>``: a generated fixture has no
    stored results at all, so the whole file-against-recalculated comparison
    has nothing to compare. Filling that element is what a real Excel does on
    save, and it is the only way to exercise the comparison without one,
    including the case that started this, a French Excel storing ``6,7 €``.
    """
    import re as _re
    import zipfile
    from xml.sax.saxutils import escape

    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for item in src.infolist():
            blob = src.read(item.filename)
            if item.filename == "xl/worksheets/sheet1.xml":
                xml = blob.decode("utf-8")
                cell_type = "n" if numeric else "str"
                for address, text in cells.items():
                    xml = _re.sub(
                        rf'<c r="{address}"([^>]*)>(<f>.*?</f>)\s*<v\s*/>',
                        # Cached text can contain backslashes; a replacement
                        # template would interpret them as escapes/backrefs.
                        lambda m: (
                            f'<c r="{address}"{m[1]} t="{cell_type}">'
                            f"{m[2]}<v>{escape(text)}</v>"
                        ),
                        xml,
                    )
                blob = xml.encode("utf-8")
            dst.writestr(item, blob)
    return out.getvalue()


@pytest.mark.parametrize("slow_reader", [False, True])
@pytest.mark.parametrize(
    ("recalculated", "stored", "verdict"),
    [
        ("#1", "1#", "differ"),
        ("1#", "#1", "differ"),
        ("#1#2", "1##2", "differ"),
        ("#6.7", "6,7#", "differ"),
        ("#1.2.3", "1.2.3#", "differ"),
        ("#6.7#", "#6,7#", "format"),
        ("#1.2.3; 6.7", "#1.2.3; 6,7", "format"),
        ("#6.7#", "#6,8#", "differ"),
        ("Version 1.2.3 total 6.7", "Version 1.2.3 total 6,7", "format"),
        ("Version 1.2.3 total 6.7", "Version 1.2.4 total 6,7", "differ"),
        ("Version 1.2.3 total 6.7", "Version 1.2.3 total 6,8", "differ"),
        ("1,2,3; 6.7", "1,2,3; 6,7", "format"),
        ("6.7; 1'2", "6,7; 1'2", "format"),
        ("127.0.0.1: 6.7", "127.0.0.1: 6,7", "format"),
        ("127.0.0.1: 6.7", "127.00.0.1: 6,7", "differ"),
        ("1 234.5 6.7; 8.9", "1 234.5 6.7; 8,9", "format"),
        ("1 234.5 6.7; 8.9", "1 234,5 6,7; 8,9", "differ"),
        ("v01 6 8.9", "v01 6 8,9", "format"),
        ("6 8.9 01beta", "6 8,9 01beta", "format"),
        ("v01 6 8.9", "v1 6 8,9", "differ"),
        ("v01 6 8.9", "v01 7 8,9", "differ"),
        ("v01 6 8.9", "v01 6 8,8", "differ"),
        ("1 234.5 6.7", "1 234,5 6,7", "differ"),
        ("ID 1234567890", "ID 1234567891", "differ"),
        ("Value 0.0000000001", "Value 0.0000000002", "differ"),
        ("Rate .1", "Rate .01", "differ"),
        ("Rate -,1", "Rate -,01", "differ"),
        ("Rate .50", "Rate 0,5", "format"),
        ("A.1", "A.01", "differ"),
        ("A,1", "A,01", "differ"),
        ("A.50", "A.5", "differ"),
        ("A.1 total 6.7", "A.01 total 6,7", "differ"),
        ("A.01 total 6.7", "A.01 total 6,7", "format"),
        ("v1.0", "v01.0", "differ"),
        ("A1", "A01", "differ"),
        ("1.0beta", "01.0beta", "differ"),
        ("v1.0 total 6.7", "v01.0 total 6,7", "differ"),
        ("v1.0 total 6.7", "v1.0 total 6,7", "format"),
        ("A-1", "A-01", "differ"),
        ("1-beta", "01-beta", "differ"),
        ("A\u2060-1", "A\u2060-01", "differ"),
        ("A-01 total 6.7", "A-01 total 6,7", "format"),
        ("-6.7 €", "-6,7 €", "format"),
        ("A -6.7", "A -6,7", "format"),
        (r"C:\1", r"C:\01", "differ"),
        (r"\1", r"\01", "differ"),
        (r"C:\6.7", r"C:\6,7", "differ"),
        ("1\\", "01\\", "differ"),
        (r"C:\01 total 6.7", r"C:\01 total 6,7", "format"),
        (r"\01 total .50", r"\01 total 0,5", "format"),
        (r"C:\ 6.7", r"C:\ 6,7", "format"),
        ("C:/1", "C:/01", "differ"),
        ("/1", "/01", "differ"),
        ("C:/6.7", "C:/6,7", "differ"),
        ("1/", "01/", "differ"),
        ("C:/01 total 6.7", "C:/01 total 6,7", "format"),
        ("/01 total .50", "/01 total 0,5", "format"),
        ("C:/ 6.7", "C:/ 6,7", "format"),
        (r"A\1", r"A\01", "differ"),
        (r"1\beta", r"01\beta", "differ"),
        (r"A/\-1", r"A/\-01", "differ"),
        ("A\u2060\\1", "A\u2060\\01", "differ"),
        (r"1\2", r"01\2", "differ"),
        (r"A\01 total 6.7", r"A\01 total 6,7", "format"),
        (r"A \ 6.7", r"A \ 6,7", "format"),
        ("A/1", "A/01", "differ"),
        ("1/beta", "01/beta", "differ"),
        ("A/-1", "A/-01", "differ"),
        ("A\u2060/1", "A\u2060/01", "differ"),
        ("1/2", "01/2", "differ"),
        ("A/01 total 6.7", "A/01 total 6,7", "format"),
        ("A / 6.7", "A / 6,7", "format"),
        ("A+1", "A+01", "differ"),
        ("1+beta", "01+beta", "differ"),
        ("A+-1", "A+-01", "differ"),
        ("A\u2060+1", "A\u2060+01", "differ"),
        ("A+01 total 6.7", "A+01 total 6,7", "format"),
        ("+6.7 €", "+6,7 €", "format"),
        ("A +6.7", "A +6,7", "format"),
        ("e\u03011", "e\u030101", "differ"),
        ("1\u0301x", "01\u0301x", "differ"),
        ("का1", "का01", "differ"),
        ("A\u20dd1", "A\u20dd01", "differ"),
        ("e\u03011 total 6.7", "e\u03011 total 6,7", "format"),
        ("A\u20601", "A\u206001", "differ"),
        ("A\u200e1", "A\u200e01", "differ"),
        ("1\u200fx", "01\u200fx", "differ"),
        ("A\u2066.1", "A\u2066.01", "differ"),
        ("A\u20601 total 6.7", "A\u20601 total 6,7", "format"),
        ("A\u200c1", "A\u200c01", "differ"),
        ("A\u200d1", "A\u200d01", "differ"),
        ("1\u200cx", "01\u200cx", "differ"),
        ("1\u200dx", "01\u200dx", "differ"),
        ("A\u200d1 total 6.7", "A\u200d1 total 6,7", "format"),
        ("1:2", "01:2", "differ"),
        ("12:01", "12:1", "differ"),
        ("A:1", "A:01", "differ"),
        ("1:beta", "01:beta", "differ"),
        ("A:-1", "A:-01", "differ"),
        ("A:6.7", "A:6,7", "differ"),
        ("A:01 total 6.7", "A:01 total 6,7", "format"),
        ("Total: 6.7", "Total: 6,7", "format"),
        ("A–1", "A–01", "differ"),
        ("1—beta", "01—beta", "differ"),
        ("A‑6.7", "A‑6,7", "differ"),
        ("1–2", "1–02", "differ"),
        ("A–+-1", "A–+-01", "differ"),
        ("A–01 total 6.7", "A–01 total 6,7", "format"),
        ("A –6.7", "A –6,7", "format"),
        ("A– 6.7", "A– 6,7", "format"),
        ("A−1", "A−01", "differ"),
        ("1−beta", "01−beta", "differ"),
        ("A−6.7", "A−6,7", "differ"),
        ("1−2", "1−02", "differ"),
        ("A−+-1", "A−+-01", "differ"),
        ("A−01 total 6.7", "A−01 total 6,7", "format"),
        ("A −6.7", "A −6,7", "format"),
        ("A− 6.7", "A− 6,7", "format"),
        ("A±1", "A±01", "differ"),
        ("1±beta", "01±beta", "differ"),
        ("A±6.7", "A±6,7", "differ"),
        ("1±2", "1±02", "differ"),
        ("A±+-1", "A±+-01", "differ"),
        ("A±01 total 6.7", "A±01 total 6,7", "format"),
        ("A ±6.7", "A ±6,7", "format"),
        ("A± 6.7", "A± 6,7", "format"),
        ("A∓1", "A∓01", "differ"),
        ("1∓beta", "01∓beta", "differ"),
        ("A∓6.7", "A∓6,7", "differ"),
        ("1∓2", "1∓02", "differ"),
        ("A∓+-1", "A∓+-01", "differ"),
        ("A∓01 total 6.7", "A∓01 total 6,7", "format"),
        ("A ∓6.7", "A ∓6,7", "format"),
        ("A∓ 6.7", "A∓ 6,7", "format"),
        ("A×1", "A×01", "differ"),
        ("1×beta", "01×beta", "differ"),
        ("A×6.7", "A×6,7", "differ"),
        ("1×2", "1×02", "differ"),
        ("A×+-1", "A×+-01", "differ"),
        ("A×01 total 6.7", "A×01 total 6,7", "format"),
        ("A ×6.7", "A ×6,7", "format"),
        ("A× 6.7", "A× 6,7", "format"),
        ("A÷1", "A÷01", "differ"),
        ("1÷beta", "01÷beta", "differ"),
        ("A÷6.7", "A÷6,7", "differ"),
        ("1÷2", "1÷02", "differ"),
        ("A÷+-1", "A÷+-01", "differ"),
        ("A÷01 total 6.7", "A÷01 total 6,7", "format"),
        ("A ÷6.7", "A ÷6,7", "format"),
        ("A÷ 6.7", "A÷ 6,7", "format"),
        ("A⋅1", "A⋅01", "differ"),
        ("1⋅beta", "01⋅beta", "differ"),
        ("A⋅6.7", "A⋅6,7", "differ"),
        ("1⋅2", "1⋅02", "differ"),
        ("A⋅+-1", "A⋅+-01", "differ"),
        ("A⋅01 total 6.7", "A⋅01 total 6,7", "format"),
        ("A ⋅6.7", "A ⋅6,7", "format"),
        ("A⋅ 6.7", "A⋅ 6,7", "format"),
        ("A·1", "A·01", "differ"),
        ("1·beta", "01·beta", "differ"),
        ("A·6.7", "A·6,7", "differ"),
        ("1·2", "1·02", "differ"),
        ("A·+-1", "A·+-01", "differ"),
        ("A·01 total 6.7", "A·01 total 6,7", "format"),
        ("A ·6.7", "A ·6,7", "format"),
        ("A· 6.7", "A· 6,7", "format"),
        ("A∙1", "A∙01", "differ"),
        ("1∙beta", "01∙beta", "differ"),
        ("A∙6.7", "A∙6,7", "differ"),
        ("1∙2", "1∙02", "differ"),
        ("A∙+-1", "A∙+-01", "differ"),
        ("A∙01 total 6.7", "A∙01 total 6,7", "format"),
        ("A ∙6.7", "A ∙6,7", "format"),
        ("A∙ 6.7", "A∙ 6,7", "format"),
        ("A•1", "A•01", "differ"),
        ("1•beta", "01•beta", "differ"),
        ("A•6.7", "A•6,7", "differ"),
        ("1•2", "1•02", "differ"),
        ("A•+-1", "A•+-01", "differ"),
        ("A•01 total 6.7", "A•01 total 6,7", "format"),
        ("A •6.7", "A •6,7", "format"),
        ("A• 6.7", "A• 6,7", "format"),
        ("A∶1", "A∶01", "differ"),
        ("1∶beta", "01∶beta", "differ"),
        ("A∶6.7", "A∶6,7", "differ"),
        ("1∶2", "1∶02", "differ"),
        ("A∶+-1", "A∶+-01", "differ"),
        ("A∶01 total 6.7", "A∶01 total 6,7", "format"),
        ("A ∶6.7", "A ∶6,7", "format"),
        ("A∶ 6.7", "A∶ 6,7", "format"),
        ("A∷1", "A∷01", "differ"),
        ("1∷beta", "01∷beta", "differ"),
        ("A∷6.7", "A∷6,7", "differ"),
        ("1∷2", "1∷02", "differ"),
        ("A∷+-1", "A∷+-01", "differ"),
        ("A∷01 total 6.7", "A∷01 total 6,7", "format"),
        ("A ∷6.7", "A ∷6,7", "format"),
        ("A∷ 6.7", "A∷ 6,7", "format"),
        ("A∗1", "A∗01", "differ"),
        ("1∗beta", "01∗beta", "differ"),
        ("A∗6.7", "A∗6,7", "differ"),
        ("1∗2", "1∗02", "differ"),
        ("A∗+-1", "A∗+-01", "differ"),
        ("A∗01 total 6.7", "A∗01 total 6,7", "format"),
        ("A ∗6.7", "A ∗6,7", "format"),
        ("A∗ 6.7", "A∗ 6,7", "format"),
        ("A*1", "A*01", "differ"),
        ("1*beta", "01*beta", "differ"),
        ("A*6.7", "A*6,7", "differ"),
        ("1*2", "1*02", "differ"),
        ("A*+-1", "A*+-01", "differ"),
        ("A*01 total 6.7", "A*01 total 6,7", "format"),
        ("A *6.7", "A *6,7", "format"),
        ("A* 6.7", "A* 6,7", "format"),
        ("A^1", "A^01", "differ"),
        ("1^beta", "01^beta", "differ"),
        ("A^6.7", "A^6,7", "differ"),
        ("1^2", "1^02", "differ"),
        ("A^+-1", "A^+-01", "differ"),
        ("A^01 total 6.7", "A^01 total 6,7", "format"),
        ("A ^6.7", "A ^6,7", "format"),
        ("A^ 6.7", "A^ 6,7", "format"),
        ("v01 6.7", "v01 6,7", "format"),
        ("6.7 01beta", "6,7 01beta", "format"),
        ("v01 1 234.5", "v01 1234,5", "format"),
        ("v01 6.7", "v1 6,7", "differ"),
        ("v01 6.7", "v01 6,8", "differ"),
        ("v01 6.7 8.9", "v01 6,7 8,9", "format"),
        ("6.7 8.9 01beta", "6,7 8,9 01beta", "format"),
        ("v01 6.7 8.9", "v1 6,7 8,9", "differ"),
        ("v01 6.7 8.9", "v01 6,7 8,8", "differ"),
        ("A≠1", "A≠01", "differ"),
        ("1≠beta", "01≠beta", "differ"),
        ("A≠6.7", "A≠6,7", "differ"),
        ("1≠2", "1≠02", "differ"),
        ("A≠+-1", "A≠+-01", "differ"),
        ("A≠01 total 6.7", "A≠01 total 6,7", "format"),
        ("A ≠6.7", "A ≠6,7", "format"),
        ("A≠ 6.7", "A≠ 6,7", "format"),
        ("A≡1", "A≡01", "differ"),
        ("1≡beta", "01≡beta", "differ"),
        ("A≡6.7", "A≡6,7", "differ"),
        ("1≡2", "1≡02", "differ"),
        ("A≡+-1", "A≡+-01", "differ"),
        ("A≡01 total 6.7", "A≡01 total 6,7", "format"),
        ("A ≡6.7", "A ≡6,7", "format"),
        ("A≡ 6.7", "A≡ 6,7", "format"),
        ("A≤1", "A≤01", "differ"),
        ("1≤beta", "01≤beta", "differ"),
        ("A≤6.7", "A≤6,7", "differ"),
        ("1≤2", "1≤02", "differ"),
        ("A≤+-1", "A≤+-01", "differ"),
        ("A≤01 total 6.7", "A≤01 total 6,7", "format"),
        ("A ≤6.7", "A ≤6,7", "format"),
        ("A≤ 6.7", "A≤ 6,7", "format"),
        ("A≥1", "A≥01", "differ"),
        ("1≥beta", "01≥beta", "differ"),
        ("A≥6.7", "A≥6,7", "differ"),
        ("1≥2", "1≥02", "differ"),
        ("A≥+-1", "A≥+-01", "differ"),
        ("A≥01 total 6.7", "A≥01 total 6,7", "format"),
        ("A ≥6.7", "A ≥6,7", "format"),
        ("A≥ 6.7", "A≥ 6,7", "format"),
        ("A<1", "A<01", "differ"),
        ("1<beta", "01<beta", "differ"),
        ("A<6.7", "A<6,7", "differ"),
        ("1<2", "1<02", "differ"),
        ("A<+-1", "A<+-01", "differ"),
        ("A<01 total 6.7", "A<01 total 6,7", "format"),
        ("A <6.7", "A <6,7", "format"),
        ("A< 6.7", "A< 6,7", "format"),
        ("A>1", "A>01", "differ"),
        ("1>beta", "01>beta", "differ"),
        ("A>6.7", "A>6,7", "differ"),
        ("1>2", "1>02", "differ"),
        ("A>+-1", "A>+-01", "differ"),
        ("A>01 total 6.7", "A>01 total 6,7", "format"),
        ("A >6.7", "A >6,7", "format"),
        ("A> 6.7", "A> 6,7", "format"),
        ("A<=1", "A<=01", "differ"),
        ("1<=beta", "01<=beta", "differ"),
        ("A<=6.7", "A<=6,7", "differ"),
        ("1<=2", "1<=02", "differ"),
        ("A<=+-1", "A<=+-01", "differ"),
        ("A<=01 total 6.7", "A<=01 total 6,7", "format"),
        ("A <=6.7", "A <=6,7", "format"),
        ("A<= 6.7", "A<= 6,7", "format"),
        ("A>=1", "A>=01", "differ"),
        ("1>=beta", "01>=beta", "differ"),
        ("A>=6.7", "A>=6,7", "differ"),
        ("1>=2", "1>=02", "differ"),
        ("A>=+-1", "A>=+-01", "differ"),
        ("A>=01 total 6.7", "A>=01 total 6,7", "format"),
        ("A >=6.7", "A >=6,7", "format"),
        ("A>= 6.7", "A>= 6,7", "format"),
        ("A<>1", "A<>01", "differ"),
        ("1<>beta", "01<>beta", "differ"),
        ("A<>6.7", "A<>6,7", "differ"),
        ("1<>2", "1<>02", "differ"),
        ("A<>+-1", "A<>+-01", "differ"),
        ("A<>01 total 6.7", "A<>01 total 6,7", "format"),
        ("A <>6.7", "A <>6,7", "format"),
        ("A<> 6.7", "A<> 6,7", "format"),
        ("A=1", "A=01", "differ"),
        ("1=beta", "01=beta", "differ"),
        ("A=6.7", "A=6,7", "differ"),
        ("1=2", "1=02", "differ"),
        ("A=+-1", "A=+-01", "differ"),
        ("A=01 total 6.7", "A=01 total 6,7", "format"),
        ("A =6.7", "A =6,7", "format"),
        ("A= 6.7", "A= 6,7", "format"),
        ("A‧1", "A‧01", "differ"),
        ("1‧beta", "01‧beta", "differ"),
        ("A‧6.7", "A‧6,7", "differ"),
        ("1‧2", "1‧02", "differ"),
        ("A‧+-1", "A‧+-01", "differ"),
        ("A‧01 total 6.7", "A‧01 total 6,7", "format"),
        ("A ‧6.7", "A ‧6,7", "format"),
        ("A‧ 6.7", "A‧ 6,7", "format"),
        ("ID 9007199254740992", "ID 9 007 199 254 740 993", "differ"),
        ("ID 9007199254740993", "ID 9 007 199 254 740 993", "format"),
    ],
)
def test_text_digits_cache_verdict_and_warnings(
    recalculated, stored, verdict, slow_reader, monkeypatch
):
    from linexcel import ExecutionPolicy

    if slow_reader:
        monkeypatch.setattr("linexcel.loader.MAX_DENSE_CELLS", 0)
    data = with_stored_results(build({"A1": recalculated, "B1": "=A1"}), {"B1": stored})
    graph = analyze_workbook(data, execution=ExecutionPolicy(isolated=False))["graph"]
    node = node_of(graph, "c:S!B1")
    assert node["valueSource"] == "engine"
    assert node["value"] == recalculated
    assert node["cachedValue"] == stored
    assert node["cachedAgreement"] == verdict
    warnings = [w for w in graph["meta"]["warnings"] if "S!B1:" in w]
    assert bool(warnings) == (verdict == "differ")
    if warnings:
        assert recalculated in warnings[0] and stored in warnings[0]


class TestAFrenchWorkbookEndToEnd:
    """The case a human found by saving a file in Excel and opening the report."""

    @staticmethod
    def workbook() -> bytes:
        from openpyxl import Workbook

        wb = Workbook()
        ws = wb.active
        ws.title = "S"
        ws["A1"] = 6.7
        ws["B1"] = '=A1&" €"'
        ws["B2"] = '=IF(A1>5,"oui","non")'
        buf = io.BytesIO()
        wb.save(buf)
        # what a French Excel would have written into the file
        return with_stored_results(buf.getvalue(), {"B1": "6,7 €", "B2": "non"})

    def test_a_comma_against_a_dot_is_not_a_divergence(self):
        from linexcel import analyze

        result = analyze(self.workbook(), filename="fr.xlsx")
        node = next(n for n in result.nodes if n.get("addr") == "B1")
        assert node["value"] == "6.7 €"
        assert node["cachedValue"] == "6,7 €"
        assert node["cachedAgreement"] == "format"

    def test_and_raises_no_warning(self):
        from linexcel import analyze

        result = analyze(self.workbook(), filename="fr.xlsx")
        assert not [w for w in result.warnings if "B1" in w]

    def test_a_text_that_really_differs_is_reported(self):
        """Which it never was: the old rule ignored every pair of strings."""
        from linexcel import analyze

        result = analyze(self.workbook(), filename="fr.xlsx")
        node = next(n for n in result.nodes if n.get("addr") == "B2")
        assert node["cachedAgreement"] == "differ"
        (warning,) = [w for w in result.warnings if "B2" in w]
        assert "oui" in warning and "non" in warning


@pytest.mark.parametrize("days", [-1, 0, 1])
@pytest.mark.parametrize("offset", [-1000, -500, -250, 0, 250, 500, 1000])
@pytest.mark.parametrize("as_text", [False, True])
def test_duration_verdict_survives_resolver_serialization(days, offset, as_text):
    stored = datetime.timedelta(days=days)
    raw = stored + datetime.timedelta(microseconds=offset)
    warnings = []
    resolver = resolver_for(
        {(SHEET, 1, 1): str(raw) if as_text else raw},
        CachedValues({(SHEET, 1, 1): stored}, set(), False),
        warnings,
    )
    fields = resolver.describe(SHEET, 1, 1)
    agrees = not as_text and abs(offset) <= 500
    assert fields["value"] == str(raw)
    assert fields["cachedValue"] == str(stored)
    assert fields["valueSource"] == "engine"
    assert fields["cachedAgreement"] == ("same" if agrees else "differ")
    assert bool(warnings) == (not agrees)
    assert "valueDate" not in fields


@pytest.mark.parametrize("days", [-1, 0, 1])
def test_typed_duration_does_not_match_literal_cache_text(days):
    raw = datetime.timedelta(days=days)
    warnings = []
    resolver = resolver_for(
        {(SHEET, 1, 1): raw},
        CachedValues({(SHEET, 1, 1): str(raw)}, set(), False),
        warnings,
    )
    fields = resolver.describe(SHEET, 1, 1)
    assert fields["value"] == fields["cachedValue"] == str(raw)
    assert fields["cachedAgreement"] == "differ"
    assert bool(warnings)


@pytest.mark.parametrize(
    "stored",
    [
        datetime.date(2026, 8, 7),
        datetime.datetime(2026, 8, 7),
        datetime.datetime(2026, 8, 7, 12, 34, 56, 123000),
        datetime.time(0),
        datetime.time(12, 34, 56, 123000),
    ],
)
@pytest.mark.parametrize("source", ["engine", "file", "volatile"])
def test_temporal_cache_retains_type_against_literal_text(stored, source):
    from linexcel.values import _date_text_of, _fmt_value, _jsonable

    key = (SHEET, 1, 1)
    text = _fmt_value(stored)
    warnings = []
    resolver = resolver_for(
        {key: text} if source != "file" else {},
        CachedValues({key: stored}, {key}, False),
        warnings,
        engine_alive=source != "file",
    )
    fields = resolver.describe(
        SHEET, 1, 1, formula="=NOW()" if source == "volatile" else None
    )
    assert fields["cachedValue"] == text
    assert fields["value"] == (text if source == "engine" else _jsonable(stored))
    assert fields["valueSource"] == source
    assert fields["cachedAgreement"] == ("differ" if source == "engine" else "same")
    assert bool(warnings) == (source == "engine")
    if source == "engine":
        assert "valueDate" not in fields
        assert fields["valueKind"] == "text"
    else:
        assert fields["valueDate"] == _date_text_of(stored)


@pytest.mark.parametrize(
    "raw",
    [
        datetime.date(2026, 8, 7),
        datetime.datetime(2026, 8, 7),
        datetime.datetime(2026, 8, 7, 12, 34, 56, 123000),
        datetime.time(0),
        datetime.time(12, 34, 56, 123000),
    ],
)
@pytest.mark.parametrize("source", ["engine", "file", "volatile"])
def test_temporal_result_does_not_retype_literal_cache(raw, source):
    from linexcel.values import _date_text_of, _fmt_value, _jsonable

    key = (SHEET, 1, 1)
    text = _fmt_value(raw)
    warnings = []
    resolver = resolver_for(
        {key: raw} if source != "file" else {},
        CachedValues({key: text}, {key}, False),
        warnings,
        engine_alive=source != "file",
    )
    fields = resolver.describe(
        SHEET, 1, 1, formula="=NOW()" if source == "volatile" else None
    )
    assert fields["cachedValue"] == text
    assert fields["value"] == (_jsonable(raw) if source == "engine" else text)
    assert fields["valueSource"] == source
    assert fields["cachedAgreement"] == ("differ" if source == "engine" else "same")
    assert bool(warnings) == (source == "engine")
    if source == "engine":
        assert fields["valueDate"] == _date_text_of(raw)
    else:
        assert "valueDate" not in fields


@pytest.mark.parametrize("slow_reader", [False, True])
@pytest.mark.parametrize("epoch_1904", [False, True])
@pytest.mark.parametrize(
    ("serial", "stored"),
    [(46054, "2026-02-01"), (46054.5, "2026-02-01 12:00:00")],
)
def test_date_formatted_formula_does_not_agree_with_literal_cache(
    slow_reader, epoch_1904, serial, stored, monkeypatch
):
    from linexcel import ExecutionPolicy

    if slow_reader:
        monkeypatch.setattr("linexcel.loader.MAX_DENSE_CELLS", 0)
    wb = Workbook()
    if epoch_1904:
        wb.epoch = datetime.datetime(1904, 1, 1)
    ws = wb.active
    ws.title = SHEET
    ws["A1"] = serial - (1462 if epoch_1904 else 0)
    ws["B1"] = "=A1"
    ws["B1"].number_format = "yyyy-mm-dd hh:mm:ss"
    buf = io.BytesIO()
    wb.save(buf)
    data = with_stored_results(buf.getvalue(), {"B1": stored})
    graph = analyze_workbook(data, execution=ExecutionPolicy(isolated=False))["graph"]
    node = node_of(graph, "c:S!B1")
    assert node["valueSource"] == "engine"
    assert node["cachedValue"] == stored
    assert node["cachedAgreement"] == "differ"
    assert any(
        "S!B1:" in w and "differs from file" in w for w in graph["meta"]["warnings"]
    )


@pytest.mark.parametrize("raw", [float("nan"), float("inf"), float("-inf")])
@pytest.mark.parametrize(
    "cache_kind", ["same_number", "opposite_number", "text", "finite"]
)
def test_nonfinite_verdict_retains_numeric_types(raw, cache_kind):
    import math

    stored = {
        "same_number": raw,
        "opposite_number": -raw,
        "text": str(raw),
        "finite": 42,
    }[cache_kind]
    warnings = []
    resolver = resolver_for(
        {(SHEET, 1, 1): raw},
        CachedValues({(SHEET, 1, 1): stored}, set(), False),
        warnings,
    )
    fields = resolver.describe(SHEET, 1, 1)
    agrees = cache_kind == "same_number" and not math.isnan(raw)
    assert fields["value"] == str(raw)
    assert fields["cachedAgreement"] == ("same" if agrees else "differ")
    assert bool(warnings) == (not agrees)
    # Display serialization must still produce valid JSON.
    json.dumps(fields, allow_nan=False)


@pytest.mark.parametrize("stored", [float("nan"), float("inf"), float("-inf")])
def test_literal_result_does_not_agree_with_nonfinite_numeric_cache(stored):
    warnings = []
    resolver = resolver_for(
        {(SHEET, 1, 1): str(stored)},
        CachedValues({(SHEET, 1, 1): stored}, set(), False),
        warnings,
    )
    fields = resolver.describe(SHEET, 1, 1)
    assert fields["value"] == fields["cachedValue"] == str(stored)
    assert fields["cachedAgreement"] == "differ"
    assert warnings


@pytest.mark.parametrize(
    "raw",
    [
        float("nan"),
        float("inf"),
        float("-inf"),
        datetime.date(2026, 8, 7),
        datetime.datetime(2026, 8, 7, 12, 34, 56),
        datetime.time(12, 34, 56),
        datetime.timedelta(days=2, seconds=3),
        42,
        1.5,
        True,
    ],
)
@pytest.mark.parametrize("source", ["engine", "file", "volatile"])
@pytest.mark.parametrize("literal_text", [False, True])
def test_report_value_kinds_preserve_source_types(raw, source, literal_text):
    from linexcel.values import _jsonable

    key = (SHEET, 1, 1)
    if literal_text:
        raw = str(_jsonable(raw))
    resolver = resolver_for(
        {key: raw} if source != "file" else {},
        CachedValues({key: raw}, set(), False, error_cells=set()),
        [],
        engine_alive=source != "file",
    )
    fields = resolver.describe(
        SHEET, 1, 1, formula="=NOW()" if source == "volatile" else None
    )
    assert fields["valueSource"] == source
    expected_kind = "text" if literal_text else "value"
    assert fields["valueKind"] == expected_kind
    assert fields["cachedValueKind"] == expected_kind
    json.dumps(fields, allow_nan=False)


@pytest.mark.parametrize(
    ("raw", "kind"),
    [
        ("#DIV/0!", "text"),
        ({"type": "Error", "kind": "Div"}, "error"),
        ("", "text"),
        ("hello", "text"),
        (42, "value"),
        (False, "value"),
        (float("nan"), "value"),
        (float("inf"), "value"),
        (datetime.date(2026, 8, 7), "value"),
        (datetime.datetime(2026, 8, 7, 12, 34), "value"),
        (datetime.time(12, 34), "value"),
        (datetime.timedelta(days=2), "value"),
    ],
)
def test_uncached_result_retains_value_kind(raw, kind):
    warnings = []
    resolver = resolver_for(
        {(SHEET, 1, 1): raw}, CachedValues({}, set(), False), warnings
    )
    for _ in range(2):
        fields = resolver.describe(SHEET, 1, 1)
        assert fields["valueKind"] == kind
        assert fields["valueSource"] == "engine"
        assert "cachedValue" not in fields
        assert "cachedValueKind" not in fields
        assert "cachedAgreement" not in fields
        json.dumps(fields, allow_nan=False)
    assert not warnings


@pytest.mark.parametrize("sheet", [SHEET, None])
def test_missing_result_has_no_value_kind(sheet):
    resolver = resolver_for({}, CachedValues({}, set(), False), [])
    fields = resolver.describe(sheet, 1, 1)
    assert fields["value"] is None
    assert "valueKind" not in fields


def test_uncached_graph_distinguishes_error_from_error_like_text():
    graph = graph_of({"A1": '="#DIV/0!"', "A2": "=1/0"})
    text = node_of(graph, "c:S!A1")
    error = node_of(graph, "c:S!A2")
    assert text["value"] == error["value"] == "#DIV/0!"
    assert text["valueKind"] == "text"
    assert error["valueKind"] == "error"
    assert "cachedValue" not in text
    assert "cachedValue" not in error
