"""The report of ``analyze`` is whole in each of its nine languages.

Its sentences are written in French and English where they are used. A sentence
without its seven other languages fails here, not in front of a reader.
"""

import ast
import re
from pathlib import Path

import pytest

import linexcel
from linexcel.discrepancies import VERDICTS
from linexcel.i18n import LANGUAGES, UI_STRINGS, Translator
from linexcel.report_strings import REPORT_LANGUAGES, REPORT_STRINGS
from linexcel.report_table import verdict_words

MODULES = ("report_table", "report_cells", "viewer")
SOURCE = Path(linexcel.__file__).parent


def _translator(node):
    return getattr(node, "id", getattr(node, "attr", None)) == "tr"


def sentences():
    """``{English: French}`` of every sentence that the report can say."""
    found = {}
    for name in MODULES:
        for call in ast.walk(ast.parse((SOURCE / f"{name}.py").read_text("utf-8"))):
            if not isinstance(call, ast.Call):
                continue
            said = [a.value for a in call.args if isinstance(a, ast.Constant)]
            said = [text for text in said if isinstance(text, str)]
            if _translator(call.func) and said:
                assert len(said) == 2, f"{name}:{call.lineno}"
                found[said[1]] = said[0]
            elif getattr(call.func, "attr", "") == "count" and len(said) == 4:
                found |= {said[2]: said[0], said[3]: said[1]}
    for code in VERDICTS:
        words = {lang: verdict_words(code, Translator(lang)) for lang in ("fr", "en")}
        found[words["en"]] = words["fr"]
    return found


def test_every_sentence_is_written_in_every_language():
    asked = sentences()
    assert len(asked) > 60, "the scan no longer finds the sentences"
    assert set(asked) == set(REPORT_STRINGS)
    assert set(REPORT_LANGUAGES) | {"en", "fr"} == set(LANGUAGES)
    for english, others in REPORT_STRINGS.items():
        assert len(others) == len(REPORT_LANGUAGES), english


def test_a_translation_keeps_the_values_of_its_sentence():
    for english, french in sentences().items():
        wanted = set(re.findall(r"\{(\w+)\}", english))
        for text in (french, *REPORT_STRINGS[english]):
            assert set(re.findall(r"\{(\w+)\}", text)) == wanted, text


def test_no_string_of_the_interface_is_left_unused():
    written = "".join(
        (SOURCE / f"{name}.py").read_text("utf-8") for name in (*MODULES, "web_report")
    )
    made = ("kind_", "external_read_", "execution_")  # Their end is a value.
    left = {
        key for key in UI_STRINGS["en"] if f'"{key}"' not in written.replace("'", '"')
    }
    assert {key for key in left if not key.startswith(made)} == set()


@pytest.mark.parametrize(
    "language,said", [("fr", "1 234"), ("en", "1,234"), ("de", "1.234")]
)
def test_numbers_are_written_as_in_the_language(language, said):
    assert Translator(language).number(1234) == said
