"""Targeted analysis (--target): the graph of what feeds some cells, only."""

import io
from functools import partial

import pytest
from openpyxl import Workbook

from linexcel import ExecutionPolicy
from linexcel import analyze as _analyze

# The graph is what is tested here, not the process that builds it.
analyze = partial(_analyze, execution=ExecutionPolicy(isolated=False))


def workbook(cells: dict[str, object], sheet: str = "S") -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = sheet
    for address, value in cells.items():
        ws[address] = value
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def two_sheet_workbook() -> bytes:
    """Data feeds Out!C1; Out!D1 is a separate branch the target never touches."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    ws["A1"] = 10
    ws["A2"] = 20
    ws["B1"] = "=A1*2"
    ws["B2"] = "=B1+A2"
    out = wb.create_sheet("Out")
    out["C1"] = "=Data!B2*3"
    out["D1"] = "=SUM(Data!A1:A2)"
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


class TestTargetedAnalysis:
    """--target: only the upstream subgraph is evaluated and graphed."""

    def test_the_graph_is_the_upstream_subgraph(self):
        result = analyze(two_sheet_workbook(), filename="t.xlsx", targets=["Out!C1"])
        ids = {n["id"] for n in result.nodes}
        assert ids == {
            "c:Out!C1",
            "c:Data!B1",
            "c:Data!B2",
            "i:Data!A1",
            "i:Data!A2",
        }
        edges = {(e["source"], e["target"]) for e in result.edges}
        assert ("c:Data!B2", "c:Out!C1") in edges
        assert ("c:Data!B1", "c:Data!B2") in edges
        # The off-target branch is omitted, not just unevaluated.
        assert all("D1" not in i for i in ids)

    def test_off_target_cells_are_not_evaluated(self):
        result = analyze(two_sheet_workbook(), filename="t.xlsx", targets=["Out!C1"])
        # The target path carries recomputed values...
        c1 = next(n for n in result.nodes if n["id"] == "c:Out!C1")
        assert c1["value"] == 120
        assert c1["valueSource"] == "engine"
        # ...and the off-target formula is nowhere in the report.
        assert "D1" not in {n.get("addr") for n in result.nodes}

    def test_several_targets_union_their_subgraphs(self):
        result = analyze(
            two_sheet_workbook(), filename="t.xlsx", targets=["Out!C1,Out!D1"]
        )
        ids = {n["id"] for n in result.nodes}
        assert "c:Out!C1" in ids and "c:Out!D1" in ids
        d1 = next(n for n in result.nodes if n["id"] == "c:Out!D1")
        assert d1["value"] == 30

    def test_a_constant_target_still_gets_a_node(self):
        result = analyze(two_sheet_workbook(), filename="t.xlsx", targets=["Data!A1"])
        node = next(n for n in result.nodes if n["id"] == "i:Data!A1")
        assert node["value"] == 10

    def test_the_mode_is_announced_and_recorded(self):
        result = analyze(two_sheet_workbook(), filename="t.xlsx", targets=["Out!C1"])
        assert result.graph["targets"] == ["Out!C1"]
        (warning,) = [w for w in result.warnings if w.startswith("Targeted analysis")]
        assert "Out!C1" in warning
        assert "only what feeds them" in warning

    def test_no_target_keeps_the_whole_workbook(self):
        """Default behaviour is untouched: everything is evaluated."""
        result = analyze(two_sheet_workbook(), filename="t.xlsx")
        assert "targets" not in result.graph
        assert not [w for w in result.warnings if w.startswith("Targeted")]
        assert next(n for n in result.nodes if n["id"] == "c:Out!D1")["value"] == 30

    def test_a_sheet_with_a_space_in_its_name(self):
        wb = Workbook()
        ws = wb.active
        ws.title = "My Sheet"
        ws["A1"] = 5
        ws["B1"] = "=A1*2"
        buf = io.BytesIO()
        wb.save(buf)
        result = analyze(buf.getvalue(), filename="t.xlsx", targets=["My Sheet!B1"])
        ids = {n["id"] for n in result.nodes}
        assert "c:My Sheet!B1" in ids
        # Input node ids keep the formula spelling, sheet name quoted.
        assert "i:'My Sheet'!A1" in ids

    def test_an_unqualified_target_is_rejected(self):
        with pytest.raises(ValueError, match="sheet-qualified"):
            analyze(two_sheet_workbook(), filename="t.xlsx", targets=["C1"])

    def test_a_range_is_not_a_target(self):
        with pytest.raises(ValueError, match="Invalid target"):
            analyze(two_sheet_workbook(), filename="t.xlsx", targets=["Out!C1:D1"])

    def test_an_unknown_sheet_is_rejected(self):
        with pytest.raises(ValueError, match="No sheet is named"):
            analyze(two_sheet_workbook(), filename="t.xlsx", targets=["Gone!A1"])

    def test_duplicate_targets_are_collapsed(self):
        result = analyze(
            two_sheet_workbook(),
            filename="t.xlsx",
            targets=["Out!C1", "Out!C1"],
        )
        assert result.graph["targets"] == ["Out!C1"]


class TestTargetedWithABrokenPrecedent:
    """A reference to a missing sheet is refused without blocking siblings."""

    @staticmethod
    def _workbook() -> bytes:
        wb = Workbook()
        ws = wb.active
        ws.title = "Data"
        ws["A1"] = 3
        ws["B1"] = "=A1*2"
        ws["B2"] = "=B1+NoSheet!A1"  # the blocker, on the path of C1
        ws["C1"] = "=B2*10"
        ws["D1"] = "=A1+100"  # a clean second target
        buf = io.BytesIO()
        wb.save(buf)
        return buf.getvalue()

    def test_a_target_past_a_missing_sheet_is_refused_and_the_other_calculated(self):
        result = analyze(
            self._workbook(), filename="t.xlsx", targets=["Data!D1", "Data!C1"]
        )
        d1 = next(n for n in result.nodes if n["id"] == "c:Data!D1")
        c1 = next(n for n in result.nodes if n["id"] == "c:Data!C1")
        assert d1["value"] == 103
        assert c1["value"] is None
        assert "NoSheet!A1" in c1["notCalculated"]

    def test_the_broken_cell_stays_on_the_graph(self):
        result = analyze(self._workbook(), filename="t.xlsx", targets=["Data!C1"])
        ids = {n["id"] for n in result.nodes}
        assert "c:Data!B2" in ids
