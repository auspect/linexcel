"""What a node dossier keeps when it is too long. No model, no network."""

from __future__ import annotations

import json

import pytest

from linexcel import aidoc
from linexcel.web_ai import MAX_DOSSIER_CHARS, MAX_STEPS_CHARS, evidence, generate


def cell(name: str, formula: str | None, value: float, dependencies=()) -> dict:
    """A node with the proof metadata that a real index gives it."""
    return {
        "id": f"S!{name}",
        "kind": "cell" if formula else "input",
        "sheet": "S",
        "cell": name,
        "formula": formula,
        "sourceFormula": formula,
        "cachedValue": value,
        "cachedValueKind": "scalar",
        "valueSource": "saved_cache" if formula else "saved_input",
        "sourceValueProvenance": {"workbookSha256": "a" * 64, "cell": name},
        "context": {"nearbyLabels": [{"cell": "A1", "text": "x" * 200}]},
        "dependencies": list(dependencies),
    }


def dossier(precedents: list[dict], *, calculated: bool = True) -> dict:
    target = cell("Z1", "=SUM(A1:A9)", 45, [node["id"] for node in precedents])
    steps = [
        {
            "nodeId": node["id"],
            "kind": node["kind"],
            "formula": node["formula"],
            "calculatedValue": node["cachedValue"],
            "evaluationStatus": "calculated",
            "formulaProvenance": {"workbookSha256": "a" * 64, "padding": "p" * 900},
        }
        for node in [target, *precedents]
    ]
    evaluation = {
        "id": "calc",
        "finishedAt": 1,
        "result": {
            "status": "completed",
            "value": 45,
            "steps": steps,
            "stepTotal": 226,
        },
    }
    graph = {"nodes": [target, *precedents], "meta": {"sha256": "abc"}}
    return evidence(graph, target["id"], [evaluation] if calculated else [])


def size(value) -> int:
    return len(json.dumps(value, ensure_ascii=False))


def test_a_long_dossier_keeps_the_facts_of_every_precedent():
    """Issue 158: four precedents were dropped for the size of their metadata."""
    sent = dossier([cell(f"A{i}", f"=B{i}*2", i) for i in range(1, 7)])
    assert size(sent) <= MAX_DOSSIER_CHARS
    assert sent["omittedPrecedents"] == 0
    assert [
        (p["id"], p["sourceFormula"], p["cachedValue"]) for p in sent["precedents"]
    ] == [(f"S!A{i}", f"=B{i}*2", i) for i in range(1, 7)]
    last = sent["precedents"][-1]
    assert last["detailsOmittedForSize"] is True
    assert "sourceValueProvenance" not in last


def test_a_short_dossier_keeps_the_metadata_of_its_precedents():
    sent = dossier([cell("A1", None, 1)], calculated=False)
    assert "detailsOmittedForSize" not in sent["precedents"][0]
    assert sent["precedents"][0]["sourceValueProvenance"]["cell"] == "A1"


def test_steps_then_long_texts_give_their_place_to_precedents():
    long = "=" + "+".join(f"B{i}" for i in range(1, 250))
    sent = dossier([cell(f"A{i}", long, i) for i in range(1, 13)])
    calculation = sent["latestCalculation"]
    assert size(sent) <= MAX_DOSSIER_CHARS
    assert calculation["value"] == 45
    assert (calculation["dependencySteps"], calculation["omittedSteps"]) == ([], 226)
    assert sent["omittedPrecedents"] == 0 and len(sent["precedents"]) == 12
    formulas = [p["sourceFormula"] for p in sent["precedents"]]
    # The first precedents keep their formula; the last ones say it is left out.
    assert formulas[0] == long
    assert formulas[-1]["omitted"] is True


def test_precedents_that_still_do_not_fit_are_counted():
    texts = [
        {**cell(f"A{i}", None, 0), "cachedValue": "v" * 450, "value": "w" * 450}
        for i in range(1, 13)
    ]
    sent = dossier(texts)
    assert size(sent) <= MAX_DOSSIER_CHARS
    assert 0 < len(sent["precedents"]) < 12
    assert sent["omittedPrecedents"] == 12 - len(sent["precedents"])
    assert sent["latestCalculation"]["dependencySteps"] == []
    assert sent["latestCalculation"]["value"] == 45


def test_steps_carry_values_without_repeating_their_provenance():
    sent = dossier([cell("A1", "=B1*2", 1), cell("A2", None, 2)])
    calculation = sent["latestCalculation"]
    steps = calculation["dependencySteps"]
    assert size(steps) <= MAX_STEPS_CHARS
    assert [step["nodeId"] for step in steps] == ["S!Z1", "S!A1", "S!A2"]
    assert steps[1] == {
        "nodeId": "S!A1",
        "kind": "cell",
        "formula": "=B1*2",
        "calculatedValue": 1,
        "evaluationStatus": "calculated",
    }
    assert calculation["omittedSteps"] == 223


def test_long_formulas_of_precedents_stay_before_steps():
    long = "=" + "+".join(f"B{i}" for i in range(1, 150))
    assert 500 < len(long) < 1000
    sent = dossier([cell(f"A{i}", long, i) for i in range(1, 5)])
    assert size(sent) <= MAX_DOSSIER_CHARS
    assert [p["sourceFormula"] for p in sent["precedents"]] == [long] * 4


def test_the_code_of_a_vba_precedent_stays_before_steps():
    code = "Function Rate(x)\n" + "  ' note\n" * 200 + "End Function"
    vba = {
        "id": "vba:Module1.Rate",
        "kind": "vba",
        "module": "Module1",
        "proc": "Rate",
        "code": code,
    }
    inputs = [cell(f"A{i}", f"=B{i}*2", i) for i in range(1, 7)]
    vba_step = {"formula": None, "cachedValue": None, "dependencies": []}
    sent = dossier([*inputs, {**vba_step, **vba}])
    assert size(sent) <= MAX_DOSSIER_CHARS
    assert sent["omittedPrecedents"] == 0
    assert sent["precedents"][-1]["code"] == code
    assert sent["precedents"][-1]["code_status"] == "supplied_excerpt"


def test_a_step_without_value_says_where_it_comes_from():
    blank = {**cell("A1", None, 0), "cachedValue": None}
    target = cell("Z1", "=A1", 0, ["S!A1"])
    step = {"nodeId": "S!A1", "kind": "input", "valueSource": "saved_blank"}
    evaluation = {"id": "c", "result": {"steps": [step], "stepTotal": 1}}
    sent = evidence({"nodes": [target, blank]}, "S!Z1", [evaluation])
    assert sent["latestCalculation"]["dependencySteps"] == [step]


@pytest.mark.parametrize("language", ["en", "fr"])
def test_the_model_is_told_that_omitted_is_not_undetermined(monkeypatch, language):
    systems = []

    class Provider:
        def generate_with_usage(self, system, user, **kwargs):
            systems.append(system)
            return "A card.", aidoc.TokenUsage(100, 50, 1)

        def generate(self, system, user, **kwargs):
            return self.generate_with_usage(system, user, **kwargs)[0]

    monkeypatch.setattr(aidoc, "_resolve_provider", lambda **kwargs: Provider())
    config = {"baseUrl": "http://private.test/v1", "model": "m", "visionModel": "v"}
    generate(dossier([cell("A1", None, 1)]), config, {"language": language}, 60000)
    # The review reads the same rule as the draft.
    assert len(systems) == 2
    for system in systems:
        assert "left out of this request for its size" in system
