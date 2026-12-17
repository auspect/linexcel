"""Regression tests for inverted and anchor-crossing range precedents."""

from __future__ import annotations

from pathlib import Path

from openpyxl import Workbook

from linexcel import analyze
from linexcel.refs import MAX_COL, MAX_ROW, Rect, parse_ref, parse_ref_detailed


def _wired_cells(
    graph: dict, target_id: str, max_row: int = 20, max_col: int = 20
) -> set[tuple[int, int]]:
    wired: set[tuple[int, int]] = set()
    for edge in graph["edges"]:
        if edge["target"] != target_id:
            continue
        source = edge["source"]
        if ":" not in source:
            continue
        rect = parse_ref(source.split(":", 1)[1])
        if rect is None:
            continue
        for row in range(rect.r1, min(rect.r2, max_row) + 1):
            for col in range(rect.c1, min(rect.c2, max_col) + 1):
                wired.add((row, col))
    return wired


class TestParseRefDetailedNormalization:
    def test_reversed_columns_normalized_with_anchors_preserved(self):
        detail = parse_ref_detailed("B5:A7", "S")
        assert detail is not None
        assert detail.rect == parse_ref("B5:A7", "S") == Rect("S", 5, 1, 7, 2)
        assert detail.rect.ncells == 6
        assert detail.rect.clipped(10, 10) == Rect("S", 5, 1, 7, 2)

        anchored = parse_ref_detailed("$B$5:A7", "S")
        assert anchored is not None
        assert anchored.rect == Rect("S", 5, 1, 7, 2)
        assert (anchored.row1_abs, anchored.row2_abs) == (True, False)
        assert (anchored.col1_abs, anchored.col2_abs) == (False, True)

    def test_reversed_rows_and_both_axes_preserve_anchors(self):
        rows_rev = parse_ref_detailed("A7:$B$5", "S")
        assert rows_rev is not None
        assert rows_rev.rect == Rect("S", 5, 1, 7, 2)
        assert (rows_rev.row1_abs, rows_rev.row2_abs) == (True, False)
        assert (rows_rev.col1_abs, rows_rev.col2_abs) == (False, True)

        both_rev = parse_ref_detailed("$B$7:A5", "S")
        assert both_rev is not None
        assert both_rev.rect == Rect("S", 5, 1, 7, 2)
        assert (both_rev.row1_abs, both_rev.row2_abs) == (False, True)
        assert (both_rev.col1_abs, both_rev.col2_abs) == (False, True)

    def test_reversed_whole_columns_and_rows_preserve_anchors(self):
        cols = parse_ref_detailed("$B:A", "S")
        assert cols is not None
        assert cols.rect == Rect("S", 1, 1, MAX_ROW, 2)
        assert (cols.col1_abs, cols.col2_abs) == (False, True)

        rows = parse_ref_detailed("$7:5", "S")
        assert rows is not None
        assert rows.rect == Rect("S", 5, 1, 7, MAX_COL)
        assert (rows.row1_abs, rows.row2_abs) == (False, True)


class TestAnalyzeRangePrecedents:
    def test_ten_row_anchored_end_crossed_wires_all_precedents(self, tmp_path: Path):
        path = tmp_path / "anchored_end_crossed.xlsx"
        book = Workbook()
        sheet = book.active
        assert sheet is not None
        sheet.title = "S"
        for row in range(1, 11):
            sheet.cell(row=row, column=1, value=row)
            sheet.cell(row=row, column=2, value=f"=SUM(A{row}:$A$5)")
        book.save(path)

        graph = analyze(path).graph
        groups = {n["id"]: n for n in graph["nodes"] if n.get("kind") == "group"}
        # One formula copied ten times, whose range turns over at its anchor:
        # B1 reads A1:A5 and B10 reads A5:A10.
        assert set(groups) == {"g:S!B1#10"}
        assert _wired_cells(graph, "g:S!B1#10") == {(row, 1) for row in range(1, 11)}
        samples = {s["addr"]: s["value"] for s in groups["g:S!B1#10"]["samples"]}
        assert (samples["B1"], samples["B10"]) == (15.0, 45.0)

    def test_lone_formula_reversed_columns_wires_precedents(self, tmp_path: Path):
        path = tmp_path / "lone_reversed_cols.xlsx"
        book = Workbook()
        sheet = book.active
        assert sheet is not None
        sheet.title = "S"
        value = 1
        for row in range(1, 8):
            for col in (1, 2):
                sheet.cell(row=row, column=col, value=value)
                value += 1
        sheet.cell(row=1, column=4, value="=SUM(B5:A7)")
        book.save(path)

        graph = analyze(path).graph
        expected = {(row, col) for row in range(5, 8) for col in (1, 2)}
        assert _wired_cells(graph, "c:S!D1") == expected

    def test_column_anchored_and_high_to_low_groups_wire_all_precedents(
        self, tmp_path: Path
    ):
        path = tmp_path / "column_shapes.xlsx"
        book = Workbook()
        sheet = book.active
        assert sheet is not None
        sheet.title = "S"
        for row in range(1, 4):
            for col in range(1, 5):
                sheet.cell(row=row, column=col, value=row * 10 + col)
        # Columns: one end anchored, one end moving
        sheet.cell(row=5, column=1, value="=SUM(C$1:$C$1)")
        sheet.cell(row=5, column=2, value="=SUM(D$1:$C$1)")
        # Columns: both ends moving, written high to low
        sheet.cell(row=6, column=1, value="=SUM(B$2:A$3)")
        sheet.cell(row=6, column=2, value="=SUM(C$2:B$3)")
        book.save(path)

        graph = analyze(path).graph
        # A5 reads C1 alone, and B5 D1 down to C1.
        assert _wired_cells(graph, "g:S!A5#2") == {(1, 3), (1, 4)}
        assert _wired_cells(graph, "g:S!A6#2") == {
            (row, col) for row in (2, 3) for col in (1, 2, 3)
        }
