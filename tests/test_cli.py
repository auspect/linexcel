import io
import json
import os

import pytest

from linexcel.cli import main
from linexcel.result import LineageResult


@pytest.fixture()
def workbook_path(lineage_excel: bytes, tmp_path):
    path = tmp_path / "book.xlsx"
    path.write_bytes(lineage_excel)
    return path


def test_analyze_writes_html_next_to_workbook(workbook_path):
    assert main(["analyze", str(workbook_path)]) == 0
    html = workbook_path.with_name("book_lineage.html")
    assert "<html" in html.read_text(encoding="utf-8").lower()


def test_analyze_json_output(workbook_path, tmp_path):
    out = tmp_path / "graph.json"
    assert main(["analyze", str(workbook_path), "--no-html", "--json", str(out)]) == 0
    graph = json.loads(out.read_text(encoding="utf-8"))
    assert graph["nodes"] and graph["edges"]


def test_json_file_and_stdout_keep_their_exact_text(workbook_path, tmp_path, capsys):
    """Indented by two, text not escaped to ASCII, lines ending as text files do."""
    out = tmp_path / "graph.json"
    assert main(["analyze", str(workbook_path), "--no-html", "--json", str(out)]) == 0
    written = out.read_bytes().decode("utf-8")
    text = json.dumps(json.loads(written), ensure_ascii=False, indent=2)
    assert written == text.replace("\n", os.linesep)
    capsys.readouterr()
    assert main(["analyze", str(workbook_path), "--no-html", "--json", "-"]) == 0
    printed = capsys.readouterr().out
    assert (
        printed == json.dumps(json.loads(printed), ensure_ascii=False, indent=2) + "\n"
    )


def test_saving_json_leaves_other_files_of_the_folder_alone(tmp_path):
    neighbour = tmp_path / "graph.json.partial"
    neighbour.write_text("another program's file", encoding="utf-8")
    saved = LineageResult({"nodes": [], "edges": []}, None).save_json(
        tmp_path / "graph.json"
    )
    assert json.loads(saved.read_text(encoding="utf-8")) == {"nodes": [], "edges": []}
    assert neighbour.read_text(encoding="utf-8") == "another program's file"
    assert sorted(path.name for path in tmp_path.iterdir()) == [
        "graph.json",
        "graph.json.partial",
    ]


@pytest.mark.parametrize("indent", [None, 0, 1, 2])
def test_written_json_is_the_text_of_to_json(indent, tmp_path):
    graph = {
        "meta": {
            "filename": "Café\nbudget.xlsx",
            "empty": {},
            "byRow": {1: "first"},
            "stats": {"sheets": [{"name": "S", "totalNodes": 2}]},
            "path": tmp_path,
        },
        "nodes": [
            {"id": "S!A1", "value": 1.5, "steps": [["=", 1]], "range": (1, 2)},
            {"id": "S!A2", "value": None, "tags": [], "text": 'a "quote"'},
        ],
        "edges": [],
        "sheets": ["S"],
    }
    result = LineageResult(graph, None)
    out = io.StringIO()
    result.write_json(out, indent=indent)
    assert out.getvalue() == result.to_json(indent=indent)
    saved = result.save_json(tmp_path / "graph.json", indent=indent)
    assert saved.read_text(encoding="utf-8") == result.to_json(indent=indent)


@pytest.mark.skipif(os.name != "nt", reason="The Windows Job reports the peak")
def test_diagnostics_record_the_peak_memory_of_the_worker(workbook_path, tmp_path):
    diagnostics = tmp_path / "execution.json"
    argv = ["analyze", str(workbook_path), "--no-html", "--diagnostics"]
    assert main([*argv, str(diagnostics)]) == 0
    execution = json.loads(diagnostics.read_text(encoding="utf-8"))
    assert 10 < execution["memoryPeakMiB"] < execution["memoryLimitMiB"]


class _TooLarge:
    def __str__(self):
        raise MemoryError


def test_running_out_of_memory_after_the_analysis_names_the_limit(
    workbook_path, tmp_path, monkeypatch, capsys
):
    """The process writing the reports is not under --memory-mb; it says so."""
    import linexcel

    analyze = linexcel.analyze

    def analyze_then_grow(*args, **kwargs):
        result = analyze(*args, **kwargs)
        result.graph["nodes"].append({"value": _TooLarge()})
        return result

    monkeypatch.setattr(linexcel, "analyze", analyze_then_grow)
    out = tmp_path / "graph.json"
    out.write_text("earlier graph", encoding="utf-8")
    argv = ["analyze", str(workbook_path), "--no-html", "--json", str(out)]
    assert main(argv) == 2
    error = capsys.readouterr().err
    assert error.startswith("linexcel: memory_limit:")
    for named in ("--memory-mb", "--no-html", "--target"):
        assert named in error
    assert out.read_text(encoding="utf-8") == "earlier graph"
    assert sorted(path.name for path in tmp_path.iterdir()) == [
        "book.xlsx",
        "graph.json",
    ]


def test_running_out_of_memory_reading_the_worker_graph_names_the_limit(
    workbook_path, monkeypatch, capsys
):
    """Reading the worker's result back is the parent's work too."""
    from linexcel import execution

    read_json = execution._read_json

    def read_without_memory(path):
        if path.name == "result.json":
            raise MemoryError
        return read_json(path)

    monkeypatch.setattr(execution, "_read_json", read_without_memory)
    assert main(["analyze", str(workbook_path), "--no-html", "--json", "-"]) == 2
    captured = capsys.readouterr()
    assert captured.err.startswith("linexcel: memory_limit:")
    assert "--memory-mb" in captured.err
    assert captured.out == ""


def test_deterministic_only_is_the_default(workbook_path, tmp_path, monkeypatch):
    # An AI call in the default mode would reach aidoc; make that fatal.
    def _fail(*args, **kwargs):
        raise AssertionError("no AI call expected without --ai-docs")

    monkeypatch.setattr("linexcel.aidoc.document_nodes", _fail)
    argv = ["analyze", str(workbook_path), "-o", str(tmp_path / "o.html")]
    assert main(argv) == 0
    assert main([*argv, "--deterministic-only"]) == 0


def test_ai_docs_without_provider_exits_2(workbook_path, capsys, monkeypatch):
    for var in ("LINEXCEL_AI_BASE_URL", "OPENAI_BASE_URL"):
        monkeypatch.delenv(var, raising=False)
    code = main(["analyze", str(workbook_path), "--no-html", "--ai-docs"])
    assert code == 2
    assert "provider" in capsys.readouterr().err.lower()


def test_vision_docs_without_screenshots_exits_2(workbook_path, capsys):
    """There is nothing to look at until the sheets have been rendered."""
    code = main(["analyze", str(workbook_path), "--no-html", "--vision-docs"])
    assert code == 2
    assert "--screenshots" in capsys.readouterr().err


def test_vision_docs_is_refused_in_deterministic_mode(workbook_path, tmp_path, capsys):
    code = main(
        [
            "analyze",
            str(workbook_path),
            "--no-html",
            "--screenshots",
            str(tmp_path / "shots"),
            "--vision-docs",
            "--deterministic-only",
        ]
    )
    assert code == 2
    assert "--deterministic-only" in capsys.readouterr().err


def test_screenshots_are_rendered_and_embedded(workbook_path, tmp_path, monkeypatch):
    """The flag renders the sheets and puts them in the report, no AI involved."""
    shots = {"Sales": [tmp_path / "Sales.png"]}
    shots["Sales"][0].write_bytes(b"\x89PNG\r\n\x1a\n")
    monkeypatch.setattr(
        "linexcel.result.LineageResult.save_screenshots",
        lambda self, output_dir, **kwargs: shots,
    )
    out = tmp_path / "o.html"
    argv = [
        "analyze",
        str(workbook_path),
        "-o",
        str(out),
        "--screenshots",
        str(tmp_path),
    ]
    assert main(argv) == 0
    assert "data:image/png;base64," in out.read_text(encoding="utf-8")


def test_bad_workbook_exits_2(tmp_path, capsys):
    path = tmp_path / "not_excel.xlsx"
    path.write_text("plain text", encoding="utf-8")
    assert main(["analyze", str(path), "--no-html"]) == 2
    assert "not an Excel file" in capsys.readouterr().err


class TestDryRun:
    """`--dry-run` answers "is this going to be long?" without finding out."""

    def test_it_writes_no_report(self, workbook_path, capsys):
        assert main(["analyze", str(workbook_path), "--dry-run"]) == 0
        assert not workbook_path.with_name("book_lineage.html").exists()

    def test_it_names_the_sheets_and_their_declared_size(self, workbook_path, capsys):
        main(["analyze", str(workbook_path), "--dry-run"])
        out = capsys.readouterr().out
        assert "Sales" in out
        assert "cells declared" in out

    def test_it_goes_to_stdout_so_it_can_be_piped(self, workbook_path, capsys):
        main(["analyze", str(workbook_path), "--dry-run"])
        captured = capsys.readouterr()
        assert captured.out
        assert "cells declared" not in captured.err

    def test_it_says_which_ceilings_will_apply(self, workbook_path, capsys):
        main(["analyze", str(workbook_path), "--dry-run"])
        assert "ceilings:" in capsys.readouterr().out


def test_cli_no_heuristic_duration(workbook_path, capsys):
    assert main(["analyze", str(workbook_path), "--no-html"]) == 0
    assert "should take" not in capsys.readouterr().err


def test_dry_run_states_unknown_duration(workbook_path, capsys):
    assert main(["analyze", str(workbook_path), "--dry-run"]) == 0
    assert "duration is unknown" in capsys.readouterr().out


def test_budget_expiry_returns_partial_report(workbook_path, tmp_path):
    out = tmp_path / "partial.json"
    assert (
        main(
            [
                "analyze",
                str(workbook_path),
                "--no-html",
                "--json",
                str(out),
                "--analysis-seconds",
                "0",
            ]
        )
        == 3
    )
    assert json.loads(out.read_text())["meta"]["execution"]["status"] == "timed_out"


class TestTargetOption:
    """--target SHEET!A1: the analysis is the upstream subgraph, and nothing else."""

    def test_the_graph_is_limited_to_the_upstream_subgraph(
        self, workbook_path, tmp_path
    ):
        out = tmp_path / "g.json"
        argv = [
            "analyze",
            str(workbook_path),
            "--no-html",
            "--json",
            str(out),
            "--target",
            "Summary!B1",
        ]
        assert main(argv) == 0
        graph = json.loads(out.read_text(encoding="utf-8"))
        assert graph["targets"] == ["Summary!B1"]
        ids = {n["id"] for n in graph["nodes"]}
        assert "c:Summary!B1" in ids
        assert "g:Sales!D2#100" in ids
        # The neighbouring formulas the target does not read are omitted.
        assert "c:Summary!B2" not in ids
        assert "c:Summary!B3" not in ids

    def test_several_targets_comma_separated_and_repeated(
        self, workbook_path, tmp_path
    ):
        out = tmp_path / "g.json"
        argv = [
            "analyze",
            str(workbook_path),
            "--no-html",
            "--json",
            str(out),
            "--target",
            "Summary!B1,Summary!B2",
            "--target",
            "Summary!B3",
        ]
        assert main(argv) == 0
        graph = json.loads(out.read_text(encoding="utf-8"))
        assert graph["targets"] == ["Summary!B1", "Summary!B2", "Summary!B3"]
        ids = {n["id"] for n in graph["nodes"]}
        assert {"c:Summary!B1", "c:Summary!B2", "c:Summary!B3"} <= ids

    def test_an_invalid_target_exits_2(self, workbook_path, capsys):
        code = main(["analyze", str(workbook_path), "--no-html", "--target", "B1"])
        assert code == 2
        assert "Invalid target" in capsys.readouterr().err

    def test_a_target_on_an_unknown_sheet_exits_2(self, workbook_path, capsys):
        code = main(["analyze", str(workbook_path), "--no-html", "--target", "Gone!A1"])
        assert code == 2
        assert "does not have" in capsys.readouterr().err
