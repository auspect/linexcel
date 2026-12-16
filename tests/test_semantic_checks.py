"""Capability mismatches annotate risk; they do not rewrite workbook results."""

import copy
import io

import pytest
from openpyxl import Workbook
from openpyxl.utils.datetime import CALENDAR_MAC_1904
from openpyxl.workbook.defined_name import DefinedName

from linexcel import ExecutionPolicy, analyze
from linexcel.semantic_checks import annotate_semantic_risks, engine_capabilities


def test_real_probe_matrix_includes_both_epochs_and_known_comparison_gap():
    report = engine_capabilities()
    assert len(report["checks"]) == 32
    assert {check["epoch"] for check in report["checks"]} == {"1900", "1904"}
    assert all(
        "expected" in check and "observed" in check for check in report["checks"]
    )
    # This is diagnostic, so a future fixed engine should naturally stop
    # reporting a mismatch instead of being required to retain its bug.
    for check in report["checks"]:
        if check["id"].startswith("number_text_eq"):
            assert check["expected"] is False
            assert check["status"] == (
                "passed" if check["observed"] is False else "known_mismatch"
            )
        if check["id"] == "date_serial_subtraction:1900":
            assert check["formula"] == "=DATE(2026,2,1)-46054"
            assert check["expected"] == 0
            if check["observedType"] == "date":
                assert check["observed"]["type"] == "date"
                assert check["status"] == "known_mismatch"


def test_risks_propagate_through_guards_but_preserve_results_and_sources():
    graph = {
        "meta": {},
        "nodes": [
            {"id": "a", "formula": '=10<" "', "value": False, "valueSource": "engine"},
            {
                "id": "b",
                "formula": "=IFERROR(A1,5)",
                "value": False,
                "valueSource": "engine",
            },
            {"id": "c", "formula": "=2+3", "value": 5, "valueSource": "engine"},
        ],
        "edges": [{"source": "a", "target": "b", "kind": "dep"}],
    }
    original = copy.deepcopy(graph)
    annotate_semantic_risks(
        graph,
        capabilities={
            "status": "known_mismatch",
            "checks": [
                {"feature": "mixed_type_comparison", "status": "known_mismatch"},
            ],
        },
    )
    assert graph["nodes"][0]["verification"] == "unverified_engine_semantics"
    assert graph["nodes"][1]["semanticRisks"][0]["origin"] == "dependency"
    assert "verification" not in graph["nodes"][2]
    for before, after in zip(original["nodes"], graph["nodes"]):
        assert (before["value"], before["valueSource"]) == (
            after["value"],
            after["valueSource"],
        )


def test_passed_probes_do_not_certify_a_graph_or_invent_risks():
    graph = {"meta": {}, "nodes": [{"id": "a", "formula": "=A1>2"}], "edges": []}
    annotate_semantic_risks(
        graph, capabilities={"status": "probes_passed", "checks": []}
    )
    assert "verification" not in graph["nodes"][0]
    assert not graph["meta"].get("warnings")


def test_date_risk_requires_a_failed_date_probe_and_date_provenance():
    graph = {
        "nodes": [
            {"id": "date", "valueDate": "2024-01-01"},
            {"id": "calc", "formula": "=A1+1"},
            {"id": "numeric", "formula": "=1+1"},
        ],
        "edges": [{"source": "date", "target": "calc", "kind": "dep"}],
    }
    annotate_semantic_risks(
        graph,
        capabilities={
            "checks": [
                {"feature": "typed_date_arithmetic", "status": "known_mismatch"},
            ]
        },
    )
    assert graph["nodes"][1]["semanticRisks"][0]["feature"] == "typed_date_arithmetic"
    assert "verification" not in graph["nodes"][2]


def test_mixed_type_mismatch_does_not_flag_proven_same_type_literals():
    graph = {
        "nodes": [
            {"id": "numeric", "formula": "=IF(2<3,4,5)"},
            {"id": "text", "formula": '=IF("a"="b",4,5)'},
            {"id": "unknown", "formula": "=IF(A1<3,4,5)"},
        ]
    }
    annotate_semantic_risks(
        graph,
        capabilities={
            "checks": [
                {"feature": "mixed_type_comparison", "status": "known_mismatch"},
            ]
        },
    )
    assert "verification" not in graph["nodes"][0]
    assert "verification" not in graph["nodes"][1]
    assert graph["nodes"][2]["verification"] == "unverified_engine_semantics"


def test_long_unsafe_formula_is_not_parsed_by_risk_annotation():
    graph = {"nodes": [{"id": "deep", "formula": "=" + "+".join(["1"] * 3000)}]}
    annotate_semantic_risks(
        graph,
        capabilities={
            "checks": [
                {"feature": "mixed_type_comparison", "status": "known_mismatch"},
            ]
        },
    )
    assert "verification" not in graph["nodes"][0]


def test_date_serial_arithmetic_is_flagged_without_date_input_nodes():
    graph = {"nodes": [{"id": "a", "formula": "=DATE(2026,2,1)-46054"}]}
    annotate_semantic_risks(
        graph,
        capabilities={
            "checks": [
                {"feature": "typed_date_arithmetic", "status": "known_mismatch"},
            ]
        },
    )
    assert graph["nodes"][0]["semanticRisks"][0]["feature"] == "typed_date_arithmetic"


def test_each_risk_keeps_its_own_formula_or_dependency_origin():
    graph = {
        "nodes": [
            {"id": "date", "formula": "=DATE(2026,2,1)-46054"},
            {"id": "comparison", "formula": '=A1<" "'},
        ],
        "edges": [{"source": "date", "target": "comparison", "kind": "dep"}],
    }
    annotate_semantic_risks(
        graph,
        capabilities={
            "checks": [
                {"feature": "typed_date_arithmetic", "status": "known_mismatch"},
                {"feature": "mixed_type_comparison", "status": "known_mismatch"},
            ]
        },
    )
    reasons = {
        risk["feature"]: risk["origin"] for risk in graph["nodes"][1]["semanticRisks"]
    }
    assert reasons == {
        "mixed_type_comparison": "formula",
        "typed_date_arithmetic": "dependency",
    }


# Versioned synthetic observations: LibreOffice 26.2.4.2, formualizer 0.9.3,
# 2026-09-19. Public inputs contain no corpus data. These are independent
# observations, not an assertion that LibreOffice is an Excel oracle in all
# circumstances. Error kinds remain explicit, never compared as arbitrary text.
ORACLE_EXTENSION_VERSION = 1
ORACLE_EXTENSION_CASES = (
    ("blank_numeric", "=A1=0", True, "confirmed"),
    ("blank_empty_string", '=A1=""', True, "confirmed"),
    ("blank_isblank", "=ISBLANK(A1)", True, "confirmed"),
    ("empty_result_isblank", "=ISBLANK(A2)", False, "confirmed"),
    ("empty_result_numeric", "=A2=0", False, "confirmed"),
    ("true_numeric", "=TRUE=1", False, "unresolved_expectation"),
    ("false_numeric", "=FALSE=0", False, "unresolved_expectation"),
    ("boolean_order", "=TRUE>1", True, "unresolved_expectation"),
    ("guard_division", "=IFERROR(1/0,7)", 7, "confirmed"),
    ("detect_division", "=ISERROR(1/0)", True, "confirmed"),
    ("division_error", "=1/0", "#DIV/0!", "confirmed"),
    ("lazy_branch", "=IF(FALSE,1/0,7)", 7, "confirmed"),
    ("indirect_other_sheet", '=INDIRECT("Data!A1")+1', 11, "confirmed"),
    ("offset_other_sheet", "=OFFSET(Data!A1,1,0)", 20, "confirmed"),
    ("global_constant", "=GlobalRate*10", 20, "confirmed"),
    ("local_shadows_global", "=ScopedRate*10", 30, "confirmed"),
    ("global_reference", "=InputAmount+1", 11, "confirmed"),
    (
        "global_text_constant",
        "=CompanyName",
        "Synthetic Company",
        "confirmed",
    ),
    (
        "undefined_name",
        "=NotDefined+1",
        "NotDefined",
        "refused",
    ),
    (
        "let_local_binding",
        "=_xlfn.LET(total,Data!A1+Data!A2,total/2)",
        15,
        "confirmed",
    ),
    (
        "indirect_missing_guard",
        '=IFERROR(INDIRECT("Missing!A1"),7)',
        "Missing",
        "refused",
    ),
)


def _name_workbook(epoch="1900"):
    workbook = Workbook()
    if epoch == "1904":
        workbook.epoch = CALENDAR_MAC_1904
    sheet = workbook.active
    sheet.title = "Probe"
    sheet["A2"] = '=""'
    data = workbook.create_sheet("Data")
    data["A1"], data["A2"] = 10, 20
    workbook.defined_names.add(DefinedName("GlobalRate", attr_text="2"))
    workbook.defined_names.add(
        DefinedName("CompanyName", attr_text='"Synthetic Company"')
    )
    workbook.defined_names.add(DefinedName("ScopedRate", attr_text="9"))
    sheet.defined_names.add(DefinedName("ScopedRate", attr_text="3"))
    workbook.defined_names.add(DefinedName("InputAmount", attr_text="Data!$A$1"))
    return workbook, sheet


@pytest.mark.parametrize("epoch", ["1900", "1904"])
def test_versioned_oracle_extension_preserves_confirmed_and_unresolved_cases(epoch):
    workbook, sheet = _name_workbook(epoch)
    for row, (_key, formula, _expected, _status) in enumerate(
        ORACLE_EXTENSION_CASES, 1
    ):
        sheet.cell(row, 3, formula)
    output = io.BytesIO()
    workbook.save(output)
    result = analyze(output.getvalue(), execution=ExecutionPolicy(isolated=False))
    cells = {
        c["addr"]: c
        for n in result.nodes
        for c in [n, *(n.get("samples") or [])]
        if "addr" in c
    }
    for row, (key, _formula, expected, status) in enumerate(ORACLE_EXTENSION_CASES, 1):
        node = cells[f"C{row}"]
        value = node["value"]
        if status == "unresolved_expectation":
            # LibreOffice and the engine both returned the opposite boolean to
            # the provisional expectation: neither is proof of what Excel does.
            assert isinstance(value, bool), key
        elif status == "refused":
            # What the index cannot find is not calculated, whatever guards it.
            assert value is None, key
            assert expected in node["notCalculated"], key
        else:
            assert value == expected, key
            assert isinstance(value, bool) == isinstance(expected, bool), key
