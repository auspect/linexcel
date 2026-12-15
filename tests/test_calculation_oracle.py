"""Hand-calculated answers through analyze JSON and serve's public routes.

Compare both paths to the workbook, not just to each other. A source is one
formula hop away, through any intervening name or range. The ranges here fit
entirely in the report's samples. No large-range completeness is inferred.
"""

import base64
import io
import json
import re
import subprocess
import sys
from dataclasses import dataclass, replace
from functools import cache
from zipfile import ZIP_DEFLATED, ZipFile

import pytest
from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.worksheet.table import Table
from test_batch_source_regions import package
from test_external import _link, workbook
from test_serve_lineage_correctness import (
    call,
    evaluate,
    finish,
    neighborhood,
    node_detail,
)

from linexcel.web import create_app


@dataclass(frozen=True)
class Case:
    cell: str
    formula: str
    value: int | str
    sources: tuple[str, ...]
    saved: int | str | None = None
    array: str | None = None
    refusal: str | None = None

    @property
    def address(self):
        return "S!" + self.cell


OTHER = "'Other sheet'!B2"
EXTERNAL = "[rates.xlsx]Rates!A1"
RANGE = ("S!A1", "S!A2", "S!A3")
DYNAMIC = (
    Case("C4", "=INDIRECT(G2)", 4, ("S!G2", "S!A4")),
    # F2 supplies the location, F3 the value.
    Case("F1", "=OFFSET(F2,1,0)", 42, ("S!F2", "S!F3")),
    Case("F4", '=INDIRECT("A5")', 5, ("S!A5",)),
)
LINK = Case("C5", "='[1]Rates'!A1+1", 8, (EXTERNAL,), 8, refusal="rates.xlsx")
BOOK = (
    Case("B1", "=SUM(A1:A3)", 6, RANGE, 6),
    Case("B2", "=B1*2", 12, ("S!B1",), 999),
    Case("B4", "=A4/G4", "#DIV/0!", ("S!A4", "S!G4"), "#DIV/0!"),
    Case("B5", "=IFERROR(B4,7)", 7, ("S!B4",)),
    Case("C1", "=Rate*2", 10, (OTHER,)),
    Case("C2", "='Other sheet'!B2+A1", 6, (OTHER, "S!A1")),
    Case("C3", "=SUM(Lines[Qty])", 60, ("Rows!A2", "Rows!A3", "Rows!A4")),
    LINK,
    Case("D1", "=LET(x,A2,x*3)", 6, ("S!A2",)),
    Case("D2", "=_xlfn.LET(_xlpm.x,A2,_xlpm.x*3)", 6, ("S!A2",)),
    Case(
        "D3",
        "=_xlfn.LET(_xlpm.f,_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1),_xlpm.f(A2))",
        3,
        ("S!A2",),
    ),
    Case("D4", "=LET(Rate,A2,Rate*3)", 6, ("S!A2",)),
    Case("E1", "=SUM(A1:A3*2)", 12, RANGE, 12, "E1"),
    Case("E2", "=A1:A2*2", 2, ("S!A1", "S!A2"), 2, "E2:E3"),
    Case("E4", "=E3+1", 5, ("S!E3",)),
    Case("F5", "=NoSheet!A1", "#REF!", ("NoSheet!A1",), refusal="NoSheet"),
    *DYNAMIC,
)
LEGACY = Case(
    "B3", "=A:A", 3, (*RANGE, "S!A4", "S!A5"), refusal="implicit intersection"
)
SHADOW = (
    Case("B1", "=LET(Rate,A2,Rate*3)", 6, ("S!A2",)),
    Case("B2", "=_xlfn.LET(_xlpm.Rate,A2,_xlpm.Rate*3)", 6, ("S!A2",)),
    Case("B3", "=Rate*3", 15, ("S!A1",)),
    Case("B4", "=LET(Rate,Rate+1,Rate*3)", 18, ("S!A1",)),
    Case("B5", "=LET(Rate,A2,LET(Rate,Rate+1,Rate*2)+Rate)", 8, ("S!A2",)),
    Case("B6", "=LET(Rate,A2,rAtE*2)+Rate", 9, ("S!A2", "S!A1")),
    Case("B7", "=LAMBDA(Rate,Rate*3)(Rate)", 15, ("S!A1",)),
    Case("B8", "=LET(x,Rate,Rate,A2,x*Rate)", 10, ("S!A1", "S!A2")),
    Case("B9", "=LET(Rate,A2,LAMBDA(Rate,Rate*3)(Rate+1))", 9, ("S!A2",)),
)
CASES = {
    "book": BOOK,
    "dynamic": DYNAMIC,
    "supplied": (replace(LINK, value=10, refusal=None),),
    "implicit": (LEGACY,),
    "cached": (replace(LEGACY, saved=3),),
    "shadow": SHADOW,
}

# Some reference operators cannot be recalculated by serve. The graph must
# still expose the inputs it can resolve, even after a scope parsing error.
OPERATORS = (
    Case(
        "B1",
        "=_xlfn.LET(_xlpm.first,INDEX(A1:A5,2),_xlpm.last,INDEX(A1:A5,4),"
        "SUM(_xlpm.first:_xlpm.last))",
        9,
        (*RANGE, "S!A4", "S!A5", "_xlpm.first:_xlpm.last"),
        refusal="_xlpm.first:_xlpm.last",
    ),
    Case(
        "B2",
        "=_xlfn.LET(_xlpm.s,A1:A3,SUM(_xlpm.s A2:A5))",
        5,
        (*RANGE, "S!A4", "S!A5", "_xlpm.s"),
        refusal="Local names",
    ),
    Case(
        "B3",
        "=_xlfn.LET(_xlpm.s,A1:A3,SUM((_xlpm.s,A4:A5)))",
        15,
        (*RANGE, "S!A4", "S!A5"),
    ),
    Case("B4", "=LET(x,A2,SUM(x#))", "#REF!", ("S!A2",), refusal="x#"),
    Case("B5", "=LET(x,A2,@x)", 2, ("S!A2", "@x"), refusal="@x"),
    Case(
        "B6",
        "=LET(Rate,A2,SUM(Rate:A4))+Rate+A5",
        15,
        ("S!A1", "S!A2", "S!A5", "Rate:A4"),
        refusal="Local names",
    ),
)


def _write(path, book, cases):
    """Set deliberate saved facts without asking an evaluator for any answer."""
    for case in cases:
        book.active[case.cell] = (
            ArrayFormula(case.array, case.formula) if case.array else case.formula
        )
    with (
        ZipFile(io.BytesIO(package(book))) as source,
        ZipFile(path, "w", ZIP_DEFLATED) as out,
    ):
        for part in source.namelist():
            data = source.read(part)
            if part == "xl/worksheets/sheet1.xml":
                for case in cases:
                    if case.saved is None:
                        continue
                    kind = "e" if isinstance(case.saved, str) else "n"
                    cell = case.cell
                    data, count = re.subn(
                        rf'<c r="{cell}"[^>]*>(<f.*?</f>)<v(?:\s*/>|></v>)'.encode(),
                        rf'<c r="{cell}" t="{kind}">\1<v>{case.saved}</v>'.encode(),
                        data,
                    )
                    assert count == 1
            out.writestr(part, data)


@pytest.fixture(scope="module")
def books(tmp_path_factory):
    root = tmp_path_factory.mktemp("oracle")
    book = Workbook()
    sheet = book.active
    sheet.title = "S"
    for i in range(1, 6):
        sheet[f"A{i}"] = i
    _write(root / "implicit.xlsx", book, CASES["implicit"])
    _write(root / "cached.xlsx", book, CASES["cached"])
    del sheet["B3"]
    sheet["G2"], sheet["F3"] = "A4", 42
    _write(root / "dynamic.xlsx", book, DYNAMIC)
    sheet["E3"], sheet["G4"] = 4, 0
    book.create_sheet("Other sheet")["B2"] = 5
    book.defined_names.add(DefinedName("Rate", attr_text="'Other sheet'!$B$2"))
    rows = book.create_sheet("Rows")
    for value in ["Qty", 10, 20, 30]:
        rows.append([value])
    rows.add_table(Table(displayName="Lines", ref="A1:A4"))
    book._external_links.append(_link("rates.xlsx", "Rates", {"A1": 7}))
    _write(root / "book.xlsx", book, BOOK)
    (root / "refs").mkdir()
    (root / "refs/rates.xlsx").write_bytes(workbook({"A1": 9}, "Rates"))

    shadow = Workbook()
    shadow.active.title = "S"
    shadow.active["A1"], shadow.active["A2"] = 5, 2
    shadow.defined_names.add(DefinedName("Rate", attr_text="S!$A$1"))
    _write(root / "shadow.xlsx", shadow, SHADOW)
    operators = Workbook()
    operators.active.title = "S"
    operators.defined_names.add(DefinedName("Rate", attr_text="S!$A$1"))
    for i in range(1, 6):
        operators.active[f"A{i}"] = i
    _write(root / "operators.xlsx", operators, OPERATORS)
    return root


def _analyze(path, *args):
    run = subprocess.run(
        [
            sys.executable,
            "-m",
            "linexcel",
            "analyze",
            path,
            "--json",
            "-",
            "--no-html",
            *args,
        ],
        capture_output=True,
        timeout=90,
    )
    assert run.returncode == 0, run.stderr
    return json.loads(run.stdout)


@pytest.fixture(scope="module")
def report(books):
    @cache
    def read(name, target=None):
        if name == "supplied":
            return _analyze(books / "book.xlsx", "--refs-dir", books / "refs")
        args = ("--target", target) if target else ()
        return _analyze(books / f"{name}.xlsx", *args)

    return read


@pytest.fixture(scope="module")
def project(books):
    app = create_app(books / "web", resolve_user=lambda env: "oracle", max_workers=1)

    def upload(path):
        return {"name": path.name, "data": base64.b64encode(path.read_bytes()).decode()}

    @cache
    def load(name):
        source = "book" if name == "supplied" else name
        body = {"workbook": upload(books / f"{source}.xlsx")}
        if name == "supplied":
            body["references"] = [upload(books / "refs/rates.xlsx")]
        status, response = call(app, "POST", "/api/projects", body)
        assert status == 200, response
        task = finish(app, response["task"]["id"])
        assert task["status"] == "succeeded", task
        return app, response["project"]["id"]

    try:
        yield load
    finally:
        app.close()


def _node(graph, key):
    return next(node for node in graph["nodes"] if node["id"] == key)


def _sources(graph, key):
    """Follow actual edges, retaining unresolved boundaries as such."""
    if "pagination" in graph:
        assert not graph["pagination"]["truncated"]
    sources = set()
    for edge in graph["edges"]:
        if edge["target"] != key:
            continue
        source = edge["source"]
        node = _node(graph, source)
        if node["kind"] in {"name", "range"}:
            sources.update(_sources(graph, source))
        elif node["kind"] == "input" and ":" in node.get("addr", ""):
            assert node["count"] == len(node["values"])
            sources.update(node["sheet"] + "!" + row["addr"] for row in node["values"])
        elif source in {
            "external-unresolved:rates.xlsx:Rates!A1",
            "external:rates.xlsx:Rates!A1",
        }:
            sources.add(EXTERNAL)
        else:
            sources.add(
                source.removeprefix("unresolved:S:")
                .removeprefix("c:")
                .removeprefix("i:")
                .removeprefix("x:")
            )
    return sources


ALL = [
    pytest.param(name, case, id=f"{name}-{case.cell}")
    for name, cases in CASES.items()
    for case in cases
]


@pytest.mark.parametrize("name,case", ALL)
def test_analyze_formula_and_result(report, name, case):
    graph = report(name)
    node = _node(graph, "c:" + case.address)
    assert node["sourceFormula"] == case.formula
    assert node.get("cachedValue") == case.saved
    if case.array:
        assert node["formulaProvenance"]["xmlAttributes"]["ref"] == case.array
    if name == "book" and case in DYNAMIC and node["value"] is None:
        assert any(
            case.address in warning and "Dynamic" in warning
            for warning in graph["meta"]["warnings"]
        )
        return
    assert node["value"] == case.value
    assert node["valueSource"] == ("external" if EXTERNAL in case.sources else "engine")
    if case.saved is not None:
        assert node["cachedAgreement"] == (
            "same" if case.value == case.saved else "differ"
        )
    if case.saved == "#DIV/0!":
        assert node["cachedValueKind"] == node["valueKind"] == "error"
    if EXTERNAL in case.sources:
        link = _node(graph, "x:" + EXTERNAL)
        expected = (7, "external-cache") if name == "book" else (9, "external")
        assert (link["value"], link["valueSource"]) == expected


def _check_sources(graph, case):
    actual = _sources(graph, "c:" + case.address)
    # Only the last (dynamic) address has a known gap. A lost anchor,
    # missing address input or spurious source must still fail today.
    required = case.sources[:-1] if case in DYNAMIC else case.sources
    assert set(required) <= actual <= set(case.sources)


@pytest.mark.parametrize("name,case", ALL)
def test_analyze_sources(report, name, case):
    _check_sources(report(name), case)


@pytest.mark.parametrize("case", DYNAMIC, ids=lambda c: c.cell)
def test_analyze_target_result(report, case):
    graph = report("dynamic", case.address)
    node = _node(graph, "c:" + case.address)
    assert node["sourceFormula"] == case.formula
    assert node.get("cachedValue") is None
    assert node["value"] == case.value
    assert node["valueSource"] == "engine"


@pytest.mark.parametrize("case", DYNAMIC, ids=lambda c: c.cell)
def test_analyze_target_sources(report, case):
    _check_sources(report("dynamic", case.address), case)


@pytest.mark.xfail(
    strict=True,
    raises=AssertionError,
    reason="#148: analyze omits the cell read by OFFSET or INDIRECT",
)
@pytest.mark.parametrize("name", ["book", "dynamic", "target"])
@pytest.mark.parametrize("case", DYNAMIC, ids=lambda c: c.cell)
def test_analyze_dynamic_source(report, name, case):
    graph = report("dynamic", case.address) if name == "target" else report(name)
    assert case.sources[-1] in _sources(graph, "c:" + case.address)


@pytest.mark.xfail(
    strict=True,
    raises=AssertionError,
    reason="An unrelated external link suppresses all dynamic recalculations",
)
@pytest.mark.parametrize("case", DYNAMIC, ids=lambda c: c.cell)
def test_analyze_dynamic_value_with_unrelated_link(report, case):
    assert _node(report("book"), "c:" + case.address)["value"] == case.value


@pytest.mark.parametrize("name,case", ALL)
def test_serve_formula_and_result(project, name, case):
    app, pid = project(name)
    node = node_detail(app, pid, case.address)
    assert node["sourceFormula"] == case.formula
    result = evaluate(app, pid, case.address)
    assert result["cachedValue"] == case.saved
    if case.refusal:
        assert result["status"] == "unsupported"
        assert result["value"] is result["provenance"] is None
        assert any(case.refusal in message for message in result["diagnostics"])
        return
    assert result["status"] == "completed", result["diagnostics"]
    assert result["value"] == case.value
    assert result["provenance"] == "targeted_recalculation"
    if case.saved is not None:
        assert result["comparison"] == (
            "equal" if case.value == case.saved else "different"
        )
    if case.saved == "#DIV/0!":
        assert node["cachedValueKind"] == result["valueKind"] == "error"


@pytest.mark.parametrize("name,case", ALL)
def test_serve_sources(project, name, case):
    graph = neighborhood(*project(name), case.address, depth=4)
    assert _sources(graph, case.address) == set(case.sources)


@pytest.mark.parametrize(
    "name,source",
    [
        (name, source)
        for name, cases in CASES.items()
        for source in sorted({s for case in cases for s in case.sources})
        if source not in {EXTERNAL, "NoSheet!A1"}
    ],
)
def test_serve_consumers(project, name, source):
    graph = neighborhood(*project(name), source, depth=3)
    assert {c.address for c in CASES[name] if source in _sources(graph, c.address)} == {
        c.address for c in CASES[name] if source in c.sources
    }


def test_serve_array_child(project):
    graph = neighborhood(*project("book"), "S!E3")
    assert _sources(graph, "S!E3") == {"S!E2"}
    assert _node(graph, "S!E3")["sourceValueProvenance"]["role"] == "formula_cache"


@pytest.mark.parametrize("case", OPERATORS, ids=lambda c: c.cell)
def test_serve_local_reference_operators(project, case):
    app, pid = project("operators")
    graph = neighborhood(app, pid, case.address, depth=4)
    assert _sources(graph, case.address) == set(case.sources)
    reverse = neighborhood(app, pid, "S!A2", depth=3)
    assert "S!A2" in _sources(reverse, case.address)
    result = evaluate(app, pid, case.address)
    if case.refusal:
        assert result["status"] == "unsupported"
        assert any(case.refusal in message for message in result["diagnostics"])
    else:
        assert result["status"] == "completed"
        assert result["value"] == case.value


def test_analyze_array_child(report):
    graph = report("book")
    child = next(node for node in graph["nodes"] if node["label"] == "S!E3")
    assert _sources(graph, child["id"]) == {"S!E2"}
    assert child["kind"] == "array_result"
    assert child["sourceValueProvenance"]["role"] == "formula_cache"
