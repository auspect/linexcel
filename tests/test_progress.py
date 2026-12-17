"""Saying what is happening, and saying it in the right place.

Two rules the tests below exist to hold. Nothing is printed unless asked:
``analyze()`` is a library call, and one that writes to a terminal nobody
pointed it at is one people wrap in ``redirect_stderr``. And nothing is
printed to **stdout**, ever. `--json -` and `-o -` write the payload there,
so a progress bar in that stream corrupts a pipe rather than decorating it.
"""

import io

import pytest
from openpyxl import Workbook

from linexcel import analyze


def workbook(cells: dict[str, object], sheet: str = "S") -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = sheet
    for address, value in cells.items():
        ws[address] = value
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


@pytest.fixture
def small() -> bytes:
    return workbook({"A1": 2, "A2": 3, "A3": "=A1*A2"})


class TestSilenceByDefault:
    def test_analysing_a_workbook_is_silent(self, small, capsys):
        analyze(small, filename="s.xlsx")
        assert capsys.readouterr() == ("", "")


class TestWhereItWrites:
    def test_verbose_analysis_leaves_stdout_clean(self, small, capsys):
        """`--json -` writes the graph to stdout; progress must not join it."""
        analyze(small, filename="s.xlsx", verbose=True)
        out, err = capsys.readouterr()
        assert out == ""
        assert "[linexcel]" in err

    def test_every_phase_is_still_reported(self, small, capsys):
        analyze(small, filename="s.xlsx", verbose=True)
        err = capsys.readouterr().err
        for phase in ("index", "formulas", "lineage", "results", "steps", "report"):
            assert phase in err, phase
