"""One set of colours for the application, the report and DESIGN.md.

The application reads its tokens from `frontend/src/app.css`, the report of
`linexcel analyze` from `src/linexcel/assets/report.css`, and both draw the
graph with `frontend/src/flow.css`. Nothing shares the values at build time:
these tests fail when a file states another value, when the graph reads a
token one of its two pages does not define, when a stylesheet of the
application writes a colour instead of naming a token, or when the template of
the data view writes a colour that is not one of the application.
"""

import re
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
APP = ROOT / "frontend" / "src" / "app.css"
FLOW = ROOT / "frontend" / "src" / "flow.css"
LIBRARY = ROOT / "frontend" / "src" / "library-search.css"
REPORT = ROOT / "src" / "linexcel" / "assets" / "report.css"
DATA_VIEW = ROOT / "src" / "linexcel" / "assets" / "datasette" / "base.html"
DESIGN = ROOT / "DESIGN.md"

# A literal colour outside `:root`, by (file name, declaration) -> reason.
LITERALS = {
    ("app.css", "background: #fff"): "the sheet grid keeps the workbook's own white",
    ("app.css", "color: #000"): "the sheet grid keeps the workbook's own black",
    (
        "app.css",
        "mask: radial-gradient(circle 1.6px, #000 98%, transparent) 0 0 / 33.3% 100%",
    ): "a mask: its black is opacity, not a colour of the page",
}
COLOUR = re.compile(r"#[0-9a-fA-F]{3,8}\b|\b(?:rgb|rgba|hsl|hsla|oklch)\(")


def _css(path):
    text = path.read_text(encoding="utf-8")
    return re.sub(r"/\*.*?\*/", "", text, flags=re.DOTALL)


def _root(path):
    """The custom properties of the first `:root` block, by name."""
    block = re.search(r":root\s*\{(.*?)\n\}|:root\s*\{(.*?)\}", _css(path), re.DOTALL)
    assert block, path
    body = block.group(1) or block.group(2)
    # The report's sheet has no space after a comma, and the other quote.
    return {
        name: re.sub(r"\s*,\s*", ",", re.sub(r"\s+", " ", value))
        .strip()
        .lower()
        .replace("'", '"')
        for name, value in re.findall(r"--([\w-]+)\s*:\s*([^;]+);", body)
    }


def _design_colours():
    front = DESIGN.read_text(encoding="utf-8").split("---")[1]
    block = re.search(r"^colors:\n((?:  .*\n)+)", front, re.MULTILINE)
    assert block
    return dict(
        re.findall(r'^  ([\w-]+): "(#[0-9a-fA-F]{6})"$', block[1], re.MULTILINE)
    )


def test_design_md_states_the_colours_of_the_application():
    app = _root(APP)
    design = _design_colours()
    assert len(design) >= 13
    assert {name: app.get(name) for name in design} == {
        name: value.lower() for name, value in design.items()
    }


def test_the_report_and_the_application_give_a_token_the_same_value():
    app, report = _root(APP), _root(REPORT)
    shared = sorted(set(app) & set(report))
    assert len(shared) >= 20, shared
    assert {name: report[name] for name in shared} == {
        name: app[name] for name in shared
    }


def test_the_graph_reads_only_tokens_that_both_of_its_pages_define():
    used = set(re.findall(r"var\(--([\w-]+)", _css(FLOW)))
    # Set by the graph library or by its own script, with a fallback where read.
    used -= {
        "xy-edge-stroke-selected",
        "xy-edge-stroke-selected-default",
        "graph-stage-width",
    }
    assert used
    for page in (APP, REPORT):
        missing = sorted(used - set(_root(page)))
        assert not missing, (page.name, missing)


def test_the_data_view_writes_only_colours_of_the_application():
    """Datasette's pages are a document of their own, in a frame: they cannot
    read the tokens of the application, so their template repeats three."""
    app = _root(APP)
    page = DATA_VIEW.read_text(encoding="utf-8")
    style = re.search(r"<style>(.*?)</style>", page, re.DOTALL)[1]
    style = re.sub(r"/\*.*?\*/", "", style, flags=re.DOTALL)
    written = set(re.findall(r"#[0-9a-fA-F]{3,8}\b", style))
    assert written == {app["ink"], app["accent"], app["on-accent"]}


def test_a_stylesheet_of_the_application_names_a_token_for_each_colour():
    found = {}
    for path in (APP, FLOW, LIBRARY):
        text = _css(path)
        # Tokens are defined in `:root`; an icon is a picture, with its own strokes.
        text = re.sub(r":root\s*\{.*?\n\}", "", text, count=1, flags=re.DOTALL)
        text = re.sub(r"url\([^)]*\)", "", text)
        for declaration in re.findall(r"[\w-]+\s*:\s*[^;{}]+", text):
            if COLOUR.search(declaration):
                found[(path.name, re.sub(r"\s+", " ", declaration).strip())] = ""
    assert sorted(found) == sorted(LITERALS)
