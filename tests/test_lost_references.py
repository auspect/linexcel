"""What Excel leaves of a formula when the cells or the sheet it read are deleted.

``#REF!A1`` is what remains of ``Gone!A1``, and ``Data!#REF!`` of a cell of Data.
Neither names a cell any more: nothing is read there, and the error is the value.
"""

import io

import pytest
from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from test_agent_cli import Agent
from test_kept_links import _saved, both

from linexcel import ExecutionPolicy
from linexcel.analyzer import analyze_workbook
from linexcel.link_facts import reference_facts
from linexcel.structured_refs import formula_tokens


def workbook(formulas, names=None):
    book = Workbook()
    sheet = book.active
    sheet.title = "S"
    for row in (1, 2, 3):
        sheet.cell(row, 1, row)
        sheet.cell(row, 2, row * 10)
    book.create_sheet("Data")["A1"] = 5
    for row, formula in enumerate(formulas, 1):
        sheet.cell(row, 4, formula)
    for name, text in (names or {}).items():
        book.defined_names.add(DefinedName(name, attr_text=text))
    stream = io.BytesIO()
    book.save(stream)
    return stream.getvalue()


@pytest.mark.parametrize(
    "formula, lost",
    [
        ("=#REF!A1", "#REF!A1"),
        ("=#REF!$A$1+2", "#REF!$A$1"),
        ("=SUM(#REF!A1:B2)", "#REF!A1:B2"),
        ("=SUM(#REF!A:A)", "#REF!A:A"),
        ("=SUM(Data!#REF!)", "Data!#REF!"),
        ("='My Sheet'!#REF!*2", "'My Sheet'!#REF!"),
        ("=SUM(#REF!#REF!,1)", "#REF!#REF!"),
        ("=SUM(#REF!:#REF!)", "#REF!:#REF!"),
        ("=SUM(Data!#REF!:A3)", "Data!#REF!:A3"),
        ("=SUM(Table1[#REF!])", "Table1[#REF!]"),
        ("='[1]S'!#REF!", "'[1]S'!#REF!"),
        ("=#REF!", "#REF!"),
    ],
)
def test_a_lost_reference_is_one_error_as_it_is_written(formula, lost):
    tokens = formula_tokens(formula)
    (found,) = [t for t in tokens if t.subtype in {"ERROR", "RANGE"}]
    assert (found.subtype, found.value) == ("ERROR", lost)
    assert "=" + "".join(token.value for token in tokens) == formula


def test_what_only_looks_like_a_lost_reference_is_kept():
    tokens = formula_tokens("=IF(A1=\"#REF!B2\",'#REF!'!C3,SUM(#REF!,D4))")
    assert [t.value for t in tokens if t.subtype == "RANGE"] == [
        "A1",
        "'#REF!'!C3",
        "D4",
    ]


def test_a_lost_reference_reads_no_cell_and_gives_its_error(tmp_path):
    formulas = {
        "=#REF!A1": ("#REF!", set()),
        "=SUM(#REF!A1:B2)": ("#REF!", set()),
        "=SUM(Data!#REF!)": ("#REF!", set()),
        "=IFERROR(Data!#REF!,0)": (0, set()),
        "=IF(A1=1,A2,Data!#REF!)": (2, {"i:S!A1", "i:S!A2"}),
        "=IFERROR(#REF!A1,A3)": (3, {"i:S!A3"}),
        "=IFERROR(Lost,7)+IFERROR(Gone,8)": (15, {"n:Lost", "n:Gone"}),
    }
    data = workbook(formulas, {"Lost": "#REF!$A$1", "Gone": "Data!#REF!"})
    # ``calc`` and ``analyze`` agree.
    found = both(tmp_path, data)
    assert [found[f"S!D{n}"][0] for n in range(1, 8)] == [
        value for value, _ in formulas.values()
    ]
    graph = analyze_workbook(data, execution=ExecutionPolicy(isolated=False))["graph"]
    for row, (_, sources) in enumerate(formulas.values(), 1):
        edges = {e["source"] for e in graph["edges"] if e["target"] == f"c:S!D{row}"}
        assert edges == sources, row
    # Nothing is left to find out about these formulas.
    coverage = graph["meta"]["analysisCoverage"]
    assert coverage["dependencyCompleteness"] == "not_certified"


def test_a_stale_value_over_a_lost_reference_is_said(tmp_path):
    data = _saved(workbook(["=IFERROR(Data!#REF!,0)"]), "D1", 999)
    graph = analyze_workbook(data, execution=ExecutionPolicy(isolated=False))["graph"]
    (node,) = [n for n in graph["nodes"] if n["kind"] == "cell"]
    assert (node["value"], node["cachedValue"]) == (0, 999)
    assert node["cachedAgreement"] == "differ"
    assert any("S!D1: recalculated 0" in said for said in graph["meta"]["warnings"])


def test_trace_and_diff_of_a_lost_reference(tmp_path):
    agent = Agent(tmp_path)
    (tmp_path / "lost.xlsx").write_bytes(workbook(["=#REF!A1", "=A1"]))
    (tmp_path / "then.xlsx").write_bytes(workbook(["=#REF!A2", "=A1"]))
    up = agent.run("trace", "lost.xlsx", "S!D1")
    assert [item["id"] for item in up["items"]] == ["S!D1"]
    down = agent.run("trace", "lost.xlsx", "S!A1", "--direction", "dependents")
    assert [item["id"] for item in down["items"]] == ["S!A1", "S!D2"]
    assert down["coverage"]["complete"] is True
    # Two lost references are still told apart by what they were.
    (changed,) = agent.run("diff", "lost.xlsx", "then.xlsx")["items"]
    assert changed["id"] == "S!D1"
    lost = agent.run("risks", "lost.xlsx", "--kind", "error")["items"]
    assert "S!D1" in [item["id"] for item in lost]


def test_a_lost_place_in_another_workbook_still_names_it():
    (fact,) = reference_facts("='[Rates.xlsx]S'!#REF!", {})
    assert (fact["filename"], fact["supported"]) == ("Rates.xlsx", False)
