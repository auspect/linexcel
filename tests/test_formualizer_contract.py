"""Independent engine and linexcel integration contracts for Formualizer."""

import io
import math

import formualizer as fz
import pytest
from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName

from linexcel.engine import _open_workbook


def imported(book):
    stream = io.BytesIO()
    book.save(stream)
    return _open_workbook(stream.getvalue(), parallel=False)


def native_formula(formula):
    engine = fz.Workbook()
    engine.add_sheet("S")
    engine.set_formula("S", 1, 1, formula)
    return engine.evaluate_cell("S", 1, 1)


def raw_workbook(formulas, values=()):
    engine = fz.Workbook()
    engine.add_sheet("S")
    for (row, column), value in values:
        engine.set_value("S", row, column, value)
    for (row, column), formula in formulas.items():
        engine.set_formula("S", row, column, formula)
    engine.evaluate_all()
    return engine


def test_missing_sheet_error_is_catchable_and_uncaught_reference_stays_ref():
    book = Workbook()
    sheet = book.active
    sheet.title = "S"
    sheet["A1"] = "=IFERROR(NoSheet!A1,456)"
    sheet["A2"] = "=NoSheet!A1"

    engine = imported(book)
    engine.evaluate_all()

    assert engine.get_value("S", 1, 1) == 456
    assert engine.get_value("S", 2, 1) == {"type": "Error", "kind": "Ref"}


def test_iferror_applies_fallback_elementwise_to_array_errors():
    # The second argument supplies [8, 9, 10] as the fallback array. Only the
    # middle element of the first array is an Excel error.
    engine = raw_workbook({(1, 1): "=IFERROR({1,#N/A,3},{8,9,10})"})

    assert [engine.get_value("S", 1, column) for column in range(1, 4)] == [1, 9, 3]


def test_power_and_exp_overflow_are_catchable_num_errors():
    assert native_formula("=IFERROR(POWER(1E308,2),456)") == 456
    assert native_formula("=IFERROR(EXP(1000),789)") == 789
    assert native_formula("=POWER(1E308,2)") == {"type": "Error", "kind": "Num"}
    assert native_formula("=EXP(1000)") == {"type": "Error", "kind": "Num"}


def test_cumulative_loan_interest_and_principal_match_an_amortization_oracle():
    rate, periods, principal = 0.01, 4, 1000
    payment = rate * principal / (1 - (1 + rate) ** -periods)
    balance = principal
    interest_total = 0
    principal_total = 0
    for _ in range(periods):
        interest = balance * rate
        paid_principal = payment - interest
        interest_total += interest
        principal_total += paid_principal
        balance -= paid_principal

    assert native_formula("=CUMIPMT(0.01,4,1000,1,4,0)") == pytest.approx(
        -interest_total
    )
    assert native_formula("=CUMPRINC(0.01,4,1000,1,4,0)") == pytest.approx(
        -principal_total
    )


@pytest.mark.parametrize(
    ("formula", "expected"),
    [
        # 2x2: chi-square 20/3, df=1, survival function erfc(sqrt(x / 2)).
        (
            "=CHISQ.TEST({10,20;20,10},{15,15;15,15})",
            math.erfc(math.sqrt(10 / 3)),
        ),
        # 2x3: chi-square 20/3, df=2, survival function exp(-x / 2).
        (
            "=CHISQ.TEST({10,20,30;20,10,30},{15,15,30;15,15,30})",
            math.exp(-10 / 3),
        ),
        # 1x3: chi-square 10, df=2, survival function exp(-x / 2).
        (
            "=CHISQ.TEST({10,20,30},{20,20,20})",
            math.exp(-5),
        ),
    ],
)
def test_chisq_test_degrees_of_freedom_match_analytic_oracle(formula, expected):
    assert native_formula(formula) == pytest.approx(expected)


def test_sumif_tilde_escaped_wildcard_matches_a_literal_star():
    engine = raw_workbook(
        {(1, 3): '=SUMIF(A1:A3,"~*",B1:B3)'},
        values=[
            ((1, 1), "*"),
            ((1, 2), 7),
            ((2, 1), "x"),
            ((2, 2), 20),
            ((3, 1), "~*"),
            ((3, 2), 30),
        ],
    )

    # Only A1 is the literal '*'; A2 and A3 are not exact matches.
    assert engine.get_value("S", 1, 3) == 7


def test_spill_reader_and_dependent_recalculate_after_shape_change():
    book = Workbook()
    sheet = book.active
    sheet.title = "S"
    sheet["B1"] = 2
    sheet["A1"] = "=SEQUENCE(B1)"
    sheet["C1"] = "=A3"
    sheet["D1"] = "=C1+10"

    engine = imported(book)
    engine.evaluate_all()
    assert engine.get_value("S", 1, 3) == 0
    assert engine.get_value("S", 1, 4) == 10

    engine.set_value("S", 1, 2, 3)
    engine.evaluate_all()
    assert engine.get_value("S", 1, 3) == 3
    assert engine.get_value("S", 1, 4) == 13


def dependents_book():
    book = Workbook()
    loop = book.active
    loop.title = "Loop"
    loop["A1"] = 3
    loop["E1"] = "=F1+1"
    loop["F1"] = "=E1+1"
    loop["G1"] = "=F1*2"
    loop["H1"] = "=SUM(E1:E5)"
    loop["I1"] = "=Loopy+1"
    loop["J1"] = "=SUM(F:F)"
    loop["K1"] = "=A1*2"
    book.defined_names["Loopy"] = DefinedName("Loopy", attr_text="Loop!$F$1")
    book.create_sheet("Next sheet")["A1"] = "=Loop!G1"
    book.create_sheet("Tab")["A1"] = "=SUM(Loop!E:E)"
    stream = io.BytesIO()
    book.save(stream)
    return fz.Workbook.from_bytes(stream.getvalue())


def direct_dependents(engine, address):
    report = engine.dependents(address, max_results=1000, max_work=100_000)
    assert not report.truncation.incomplete
    return [dependent.cell for dependent in report.dependents]


def test_dependents_of_a_loaded_workbook_need_its_dependency_graph_built_first():
    """linexcel's dependent walk calls get_eval_plan first (engine._walk_dependents)."""
    engine = dependents_book()
    with pytest.raises(fz.DependencyStateUnavailableError):
        engine.dependents("Loop!F1")
    engine.get_eval_plan([])
    assert direct_dependents(engine, "Loop!F1") == ["Loop!E1", "Loop!G1", "Loop!J1"]


def test_dependents_cross_ranges_whole_columns_and_quoted_sheets():
    """formualizer 0.17.1: what the dependent walk of engine.py relies on."""
    engine = dependents_book()
    engine.get_eval_plan([])
    assert direct_dependents(engine, "Loop!E1") == ["Loop!F1", "Loop!H1", "Tab!A1"]
    assert direct_dependents(engine, "Loop!E3") == ["Loop!H1", "Tab!A1"]
    assert direct_dependents(engine, "Loop!G1") == ["'Next sheet'!A1"]
    assert direct_dependents(engine, "Loop!A1") == ["Loop!K1"]
    with pytest.raises(fz.SheetNotFoundError):
        engine.dependents("Gone!A1")


@pytest.mark.xfail(
    strict=True,
    reason="formualizer 0.17.1 reports no dependent through a defined name; "
    "precedents() resolves the same name. A cycle read through a name is "
    "therefore not followed to its readers.",
)
def test_dependents_report_a_reader_through_a_defined_name():
    engine = dependents_book()
    engine.get_eval_plan([])
    assert "Loop!I1" in direct_dependents(engine, "Loop!F1")


def test_the_dependent_walk_counts_each_cell_once_whatever_its_sheet_name():
    """Roots are written by quote_sheet, dependents by the engine: one cell each.

    formualizer 0.17.1 leaves 'Données' and 'Résumé' unquoted and quotes
    'Data.1' and 'TRUE', the reverse of quote_sheet.
    """
    from linexcel.engine import _walk_dependents
    from linexcel.refs import parse_ref, quote_sheet

    names = ["Données", "Résumé", "Data.1", "TRUE", "Plain"]
    book = Workbook()
    book.active.title = names[0]
    for name in names[1:]:
        book.create_sheet(name)
    for name, following in zip(names, names[1:] + names[:1], strict=True):
        book[name]["A1"] = 1
        book[name]["B1"] = "=A1+1"
        book[name]["C1"] = f"={quote_sheet(following)}!B1+1"
    stream = io.BytesIO()
    book.save(stream)
    engine = fz.Workbook.from_bytes(stream.getvalue())
    roots = [f"{quote_sheet(name)}!{cell}" for name in names for cell in ("B1", "C1")]
    reached = _walk_dependents(engine, roots)
    cells = [parse_ref(address) for address in reached.cells]
    positions = [(cell.sheet, cell.r1, cell.c1) for cell in cells]
    assert sorted(positions) == sorted(
        (name, 1, column) for name in names for column in (2, 3)
    )


def test_the_dependent_walk_asks_the_engine_for_no_more_than_its_budget_left(
    monkeypatch,
):
    """Each call may return one link past what is left, enough to refuse."""
    import linexcel.engine as engine_module

    book = Workbook()
    sheet = book.active
    sheet["A1"] = 1
    for row in range(1, 6):
        sheet[f"B{row}"] = "=$A$1+1"
        sheet[f"C{row}"] = f"=B{row}*2"
    stream = io.BytesIO()
    book.save(stream)
    engine = fz.Workbook.from_bytes(stream.getvalue())

    class Recorded:
        def __init__(self):
            self.asked = []
            self.returned = 0

        def get_eval_plan(self, cells):
            return engine.get_eval_plan(cells)

        def dependents(self, address, *, max_results, max_work):
            report = engine.dependents(
                address, max_results=max_results, max_work=max_work
            )
            if max_results:
                self.asked.append((self.returned, max_results))
                self.returned += len(report.dependents)
            return report

    monkeypatch.setattr(engine_module, "TRACE_MAX_LINKS", 7)
    recorded = Recorded()
    with pytest.raises(ValueError):
        engine_module._walk_dependents(recorded, ["Sheet!A1"])
    assert recorded.asked
    assert all(asked == 7 - before + 1 for before, asked in recorded.asked)
