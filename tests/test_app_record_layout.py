"""What lines up and what stays whole in the record of a cell and in the list
that stands for the graph.

The rows of the dependencies are laid out one by one. A column of values was
as wide as what each row held, so "Not available" and a number did not share
an edge from one row to the next. In a lane of the list, 150 px wide beside
the record of a tablet, a formula was cut anywhere, inside a reference.
"""

import re

import pytest
import test_app_layout_invariants as layout
from test_app_short_windows import open_cell

playwright = pytest.importorskip("playwright.sync_api")
browser = layout.browser
live_app = layout.live_app

# The right edges of the two columns of values, for the header and each row,
# with what the row holds.
EDGES = """() => {
  const rows = '.step-columns, .step-list > .step-card > summary';
  return [...document.querySelectorAll(rows)].map(row => {
    const values = [...row.children].slice(-2);
    return {
      edges: values.map(cell => Math.round(cell.getBoundingClientRect().right)),
      texts: values.map(cell => cell.textContent.trim()),
    };
  });
}"""
# The lines a formula of the list is drawn on, and whether the page may
# translate it.
LINES = """() => {
  const formula = document.querySelector('#graph-list .graph-node.center small');
  const lines = new Map();
  const range = document.createRange();
  const texts = document.createNodeIterator(formula, NodeFilter.SHOW_TEXT);
  for (let node = texts.nextNode(); node; node = texts.nextNode())
    for (let at = 0; at < node.length; at += 1) {
      range.setStart(node, at);
      range.setEnd(node, at + 1);
      const top = Math.round(range.getBoundingClientRect().top);
      lines.set(top, (lines.get(top) || '') + node.data[at]);
    }
  return {
    lines: [...lines.values()],
    whole: formula.textContent,
    kept: formula.hasAttribute('data-no-i18n'),
  };
}"""


# The texts of the panel at the bottom of the graph that the credit of the graph
# library covers, in its right corner.
COVERED = """() => {
  const canvas = document.querySelector('#graph-canvas');
  const credit = canvas.querySelector('.react-flow__attribution')
    .getBoundingClientRect();
  const panel = canvas.querySelector('.graph-status-panel');
  const texts = document.createNodeIterator(panel, NodeFilter.SHOW_TEXT);
  const range = document.createRange();
  const covered = [];
  for (let node = texts.nextNode(); node; node = texts.nextNode()) {
    if (!node.data.trim() || !node.parentElement.checkVisibility()) continue;
    range.selectNodeContents(node);
    for (const box of range.getClientRects())
      if (Math.min(box.right, credit.right) > Math.max(box.left, credit.left)
          && Math.min(box.bottom, credit.bottom) > Math.max(box.top, credit.top))
        covered.push(node.data.trim());
  }
  return covered;
}"""
WIDTH = "document.querySelector('#graph-canvas').clientWidth"


@pytest.mark.parametrize(
    "language, heading",
    [
        ("fr", "Résultats intermédiaires · dépendances"),
        ("en", "Intermediate results · dependency cells"),
    ],
)
def test_the_values_of_the_dependencies_share_their_edges(
    browser, live_app, language, heading
):
    page, errors = open_cell(browser, live_app, language=language)
    try:
        # What the cell depends on, as the line that counts them says: in
        # French "cellules dépendantes" names the cells that use it.
        title = page.locator(".inspector-decomposition h3")
        assert " ".join(title.inner_text().split()) == heading
        rows = page.evaluate(EDGES)
        # The words a value is most often, and a number, are both there.
        texts = {text for row in rows[1:] for text in row["texts"]}
        assert any(re.fullmatch(r"-?[\d.,]+", text) for text in texts), texts
        assert any(re.search(r"[a-z]{4}", text) for text in texts), texts
        assert len(rows) >= 4 and len({tuple(row["edges"]) for row in rows}) == 1, rows
        assert errors == []
    finally:
        page.close()


def test_the_key_of_the_graph_wraps_before_the_credit(browser, live_app):
    """The record at its widest leaves the graph 467 px: the end of the key,
    "Calculation dependency", went under the credit in the corner."""
    page, errors = open_cell(browser, live_app, language="en")
    try:
        page.locator("#graph-canvas .graph-legend").wait_for()
        assert page.evaluate(COVERED) == []
        before = page.evaluate(WIDTH)
        page.locator("#graph-reader-width").evaluate(
            "slider => { slider.value = slider.max; slider.oninput(); }"
        )
        page.wait_for_function(f"width => {WIDTH} < width - 200", arg=before)
        assert page.evaluate(WIDTH) < 500
        assert page.evaluate(COVERED) == []
        assert errors == []
    finally:
        page.close()


def test_a_formula_of_the_list_breaks_after_a_separator(browser, live_app):
    page, errors = open_cell(browser, live_app, (824, 768), "en")
    try:
        page.locator("#graph-list > summary").click()
        formula = page.locator("#graph-list .graph-node.center small").first
        playwright.expect(formula).to_contain_text("AVERAGE")
        found = page.evaluate(LINES)
        # Nothing is added to the formula, and the English page leaves it alone.
        assert found["whole"] == "=ROUND(AVERAGE(Sales!D2:D101), 2)", found
        assert found["kept"], found
        # Seventeen letters fit in the lane: the line ended inside `Sales`. It
        # ends after an operator, a separator or a space.
        assert len(found["lines"]) >= 2, found
        ends = [line[-1] for line in found["lines"][:-1]]
        assert all(end in ",;:(*+-/&=<> " for end in ends), found
        assert errors == []
    finally:
        page.close()
