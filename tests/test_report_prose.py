"""What a model writes is shown as prose, and can never be anything else."""

import html
import re

import pytest
from report_helpers import text_of

from linexcel.aidoc import _qualify_documentation
from linexcel.documentation_proof import render_formula_tokens
from linexcel.report_prose import prose


def code_of(markup, tag="(?:code|pre)"):
    found = re.findall(f"<{tag}>(.*?)</{tag}>", markup, re.S)
    return [html.unescape(text) for text in found]


def test_headings_nested_lists_and_code():
    shown = prose(
        "# Workbook `example.xlsx`\n\n"
        "- Outer\n  - Inner **bold**\n  - Another child\n- Next\n\n"
        "1. First step\n2. Second step\n\n"
        '```excel\n=IF(A1<2,"<tag>","ok")\n```'
    )
    assert "<h4>Workbook <code>example.xlsx</code></h4>" in shown
    assert (
        "<ul><li>Outer<ul><li>Inner <strong>bold</strong></li><li>Another child</li>"
        "</ul></li><li>Next</li></ul>"
    ) in shown
    assert "<ol><li>First step</li><li>Second step</li></ol>" in shown
    assert code_of(shown)[-1] == '=IF(A1<2,"<tag>","ok")'


def test_code_keeps_its_operators_inside_emphasised_words():
    shown = prose(
        "Formula `C4 * D4` (R1C1: `RC[-2] * RC[-1]`).\n\n"
        '`**literal**` and `<img src=x onerror="evil()">`.\n\n'
        "**before `A1*B1` after** and *before `x` after*.\n\n"
        "Literal marker \x000\x00 and `2*3` with `4*5`."
    )
    assert code_of(shown) == [
        "C4 * D4",
        "RC[-2] * RC[-1]",
        "**literal**",
        '<img src=x onerror="evil()">',
        "A1*B1",
        "x",
        "2*3",
        "4*5",
    ]
    assert "<strong>before <code>A1*B1</code> after</strong>" in shown
    assert "<em>before <code>x</code> after</em>" in shown
    assert "<img" not in shown


def test_a_table_keeps_its_headings_alignment_and_escaped_bars():
    shown = prose("| Cell | Total |\n|:---|---:|\n| A1 \\| A2 | `1` |\n")
    assert '<th>Cell</th><th style="text-align:right">Total</th>' in shown
    assert '<td>A1 | A2</td><td style="text-align:right"><code>1</code></td>' in shown


def test_a_qualification_is_a_quote_of_its_own():
    shown = prose(
        "> **Qualification.** Check this formula quotation against the source.\n"
        ">\n"
        '> `=IF(A1>0,A1,0)` and <img src=x onerror="evil()">\n\n'
        "Ordinary prose with `A1 > 0` follows.\n\n"
        "```text\n> literal code marker\n```"
    )
    quote, _, rest = shown.partition("</blockquote>")
    assert quote.startswith("<blockquote><p><strong>Qualification.</strong>")
    assert quote.count("<p>") == 2
    assert "<code>=IF(A1&gt;0,A1,0)</code>" in quote
    assert "<img" not in shown
    assert "Ordinary prose" in rest
    assert code_of(rest)[-1] == "> literal code marker"


@pytest.mark.parametrize(
    "markdown",
    [
        "<details open><summary>Unsafe</summary>\n<img src=x onerror=evil()>\n"
        "</details>",
        "<details><summary>Unclosed</summary>\n- Body",
        "```html\n<details><summary>Code</summary>\n</details>\n```",
        "<details><summary><script>evil()</script></summary>\n</details>",
    ],
)
def test_only_a_balanced_disclosure_without_attributes_is_one(markdown):
    shown = prose(markdown)
    assert "<details" not in shown and "<img" not in shown and "<script" not in shown


def test_a_disclosure_opens_on_what_the_program_read_in_an_image():
    read = (
        "“Q\\*3 &amp;lt;b&amp;gt;” — `visible` · p1/r2-c3 · "
        "pixels `[0, 1, 2, 3]` · crop `0123456789ab`"
    )
    shown = prose(f"<details><summary>Read & kept</summary>\n{read}\n</details>")
    assert shown.startswith("<details><summary>Read &amp; kept</summary>")
    assert shown.endswith("</details>")
    assert "<code>visible</code>" in shown
    assert "\\*" not in shown and "Q*3" in shown


def test_the_blocks_of_a_formula_proof_stay_apart():
    source, canonical = "=" + "(" * 40 + "1+2" + ")" * 40, "=1 + 2"
    markdown, _ = render_formula_tokens(
        "## Proof\n\n- Original: `{{SOURCE_FORMULA}}`\n"
        "- XML: ``{{STORED_XML_FORMULA}}``\n"
        "\n```text\n{{CANONICAL_FORMULA}}\n```\n\nEnd of proof.",
        {
            "source_formula": source,
            "formula_provenance": {"xmlText": source[1:]},
            "canonical_formula": canonical,
        },
    )
    shown = prose(markdown)
    assert code_of(shown, "pre") == [source, source[1:], canonical]
    assert "End of proof." in shown
    assert "{{" not in shown and "```" not in shown


@pytest.mark.ai
@pytest.mark.parametrize("backticks", [False, True])
def test_an_excerpt_that_is_doubted_is_shown_as_it_was_written(backticks):
    quote = '=IF(A1,"**bold** <img src=x>&",B1)'
    if backticks:
        quote = quote.replace("**bold**", "`**bold**`")
    checks = [{"status": "not_source_supported", "quotation": quote}]
    shown = prose(
        _qualify_documentation(
            "Original response.", {"status": "qualified", "checks": checks}, "en"
        )
    )
    quoted = shown.split("Original response.")[0]
    assert "<img" not in shown
    if backticks:
        assert code_of(quoted) == []
        assert "Quotation 1: excerpt omitted (Markdown delimiters)." in text_of(quoted)
    else:
        assert "".join(code_of(quoted)).strip() == quote
    assert "Original response." in shown
