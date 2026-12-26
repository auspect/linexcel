"""The pages of Datasette inside the application, on a real server.

Datasette titles a page by the internal name of its table, `sheet_001`, and
writes it in English. In the application these pages carry the name of the
sheet, speak the language of the interface and look like the rest of it. What
the workbook holds is left alone, even where it is a word of Datasette.
"""

import io

import pytest
import test_app_shell_browser as shell
from openpyxl import Workbook

playwright = pytest.importorskip("playwright.sync_api")
browser = shell.browser
expect = playwright.expect

# What Datasette says around the data: without the title, the names of columns and the
# definition of the table; with the words of its fields and buttons.
CHROME = """() => {
  const page = document.body.cloneNode(true);
  const data = 'script, h1, table, pre, .sheet, .db-table em';
  for (const part of page.querySelectorAll(data + ', [lang]'))
    if (part.matches(data)
        || part.lang !== document.documentElement.lang) part.remove();
  const fields = [...page.querySelectorAll('input[type=submit]')].map(e => e.value)
    .concat([...page.querySelectorAll('[aria-label]')].map(e => e.ariaLabel));
  return (page.textContent + ' ' + fields.join(' ')).replace(/\\s+/g, ' ').trim();
}"""
ENGLISH = [
    "home", "rows", "column", "Apply", "This data", "advanced", "Advanced",
    "shape", "default", "array", "newline", "download", "Export CSV",
    "Suggested", "Powered", "Queries", "contains", "ends with", "starts with",
    "is null", "is blank", "Sort", "Facet by", "Hide", "Show", "Next page",
    "Remove", "Column to filter", "Comparison", "Value to", "Excel rows",
    "Saved data", "Source cells",
]  # fmt: skip
CELLS = (
    "() => [...document.querySelectorAll('td, th')].map(cell => cell.innerText.trim())"
)


def words_of_datasette():
    """A workbook whose sheets and values are words of Datasette's own pages."""
    book = Workbook()
    first = book.active
    first.title = "home"
    first.append(["Apply", "advanced", "3 rows"])
    first.append(["home", "contains", 1234])
    book.create_sheet("All cells").append(["default", "Next page"])
    raw = io.BytesIO()
    book.save(raw)
    return raw.getvalue()


@pytest.fixture(scope="module")
def words(tmp_path_factory):
    """The address of the application and the workbook, imported once."""
    for _, url, upload in shell.serve(tmp_path_factory.mktemp("data-view")):
        yield url, upload("words.xlsx", words_of_datasette())["id"]


def open_data(browser, words, language, size=shell.DESKTOP):
    url, project = words
    page = shell.open_page(browser, url, size, f"lang={language}&project={project}")
    page.locator("#project-title").get_by_text("words").wait_for()
    page.locator("#tab-data").click()
    page.locator("#data-mode").select_option("datasette", timeout=20000)
    frame = page.frame_locator("#data-frame")
    frame.locator("table.rows-and-columns").wait_for()
    return page, frame


def english_words(text):
    return [word for word in ENGLISH if word in text]


@pytest.mark.parametrize("size", [shell.DESKTOP, (824, 768)])
@pytest.mark.parametrize("language", ["en", "fr"])
def test_the_data_view_speaks_the_language_of_the_interface(
    browser, words, language, size
):
    page, frame = open_data(browser, words, language, size)
    try:
        expect(frame.locator("h1")).to_have_text("home")
        described = {
            "en": "Excel rows and saved values of the sheet. No recalculation.",
            "fr": "Lignes Excel et valeurs enregistrées de la feuille. Aucun recalcul.",
        }[language]
        assert frame.locator(".metadata-description").inner_text().strip() == described
        chrome = frame.locator("body").evaluate(CHROME)
        counted = {"en": "2 rows", "fr": "2 lignes"}[language]
        assert counted in chrome, chrome
        if language == "fr":
            assert english_words(chrome) == [], chrome
        else:
            assert "Apply" in chrome and "This data as" in chrome, chrome
        # The data are the workbook's: "Apply" stays "Apply".
        shown = frame.locator("body").evaluate(CELLS)
        for value in ("Apply", "advanced", "3 rows", "home", "contains", "1234"):
            assert value in shown, shown
        # The look of the application: its type and sizes, and no red bar.
        looks = frame.locator("h1").evaluate(
            """title => ({
              type: getComputedStyle(document.body).fontFamily,
              size: getComputedStyle(title).fontSize,
              bar: getComputedStyle(title.parentElement).borderLeftWidth,
            })"""
        )
        assert looks == {
            "type": page.evaluate("getComputedStyle(document.body).fontFamily"),
            "size": "18px",
            "bar": "0px",
        }
        assert page.evaluate("document.documentElement.scrollWidth <= innerWidth")
        assert not page.failures
    finally:
        page.close()


def test_a_change_of_language_keeps_the_filter_being_written(browser, words):
    page, frame = open_data(browser, words, "fr")
    try:
        value = frame.locator("input[name=_filter_value]")
        button = frame.locator("form.filters input[type=submit]")
        value.fill("home")
        for language, word, count in (
            ("en", "Apply", "2 rows"),
            ("fr", "Appliquer", "2 lignes"),
            ("en", "Apply", "2 rows"),
        ):
            page.locator("#ui-language").select_option(language)
            expect(button).to_have_value(word)
            expect(frame.locator("section.content > h3").first).to_have_text(count)
            expect(frame.locator("html")).to_have_attribute("lang", language)
            expect(value).to_have_value("home")
        # A page asked for after the change speaks the new language as well.
        frame.locator("select[name=_filter_column]").select_option("A")
        button.click()
        frame.locator("select[name=_filter_column_1]").wait_for()
        heading = frame.locator("section.content > h3").first
        for language, sentence in (
            ("en", '1 row where A = "home" sorted by row'),
            ("fr", "1 ligne où A = «\xa0home\xa0», triée par row"),
        ):
            page.locator("#ui-language").select_option(language)
            expect(heading).to_have_text(sentence, use_inner_text=True)
        assert not page.failures
    finally:
        page.close()


FILTERS = [
    (
        "A__contains=o&_sort_desc=C",
        '1 row where A contains "o" sorted by C descending',
        "1 ligne où A contient « o », triée par C par ordre décroissant",
    ),
    (
        "row__gte=1&B__notnull=1&C=3+rows",
        '1 row where B is not null, C = "3 rows" and row ≥ 1',
        "1 ligne où B n’est pas NULL, C = « 3 rows » et row ≥ 1",
    ),
    ("_sort=B", "2 rows sorted by B", "2 lignes triées par B"),
    # A value that reads as an order: the English stays, the French would be a guess.
    (
        "A__not=sorted+by+x",
        '2 rows where A != "sorted by x"',
        '2 lignes where A != "sorted by x"',
    ),
]


@pytest.mark.parametrize(("query", "english", "french"), FILTERS)
def test_the_sentence_of_a_filter_is_in_both_languages(
    browser, words, query, english, french
):
    """Datasette composes it in English with the values: the French one is made
    of the fields of the form under it."""
    url, project = words
    page = shell.open_page(browser, url, shell.DESKTOP, f"project={project}")
    try:
        page.locator("#project-title").get_by_text("words").wait_for()
        page.locator("#tab-data").click()
        page.locator("#data-open[href]").wait_for(state="attached")
        address = page.locator("#data-open").get_attribute("href").split("#")[0]
        for language, sentence in (("en", english), ("fr", french)):
            page.goto(f"{address}?{query}#lang={language}")
            page.reload()
            title = page.locator("section.content > h3").first.inner_text()
            assert " ".join(title.split()) == sentence
            assert page.title() == "home"
        assert not page.failures
    finally:
        page.close()


def test_a_page_opened_apart_keeps_the_language_and_the_sheet_names(browser, words):
    """From the link beside the frame, then by the links of Datasette itself: a
    row, the tables, the first page. None of them names a sheet `sheet_001`."""
    page, _ = open_data(browser, words, "fr")
    try:
        link = page.locator("#data-open").get_attribute("href")
        page.goto(link)
        expect(page.locator("h1")).to_have_text("home")
        assert english_words(page.evaluate(CHROME)) == []

        page.locator("td.type-pk a").nth(1).click()
        expect(page.locator("h1")).to_have_text("home: 2")
        crumbs = page.locator(".crumbs a")
        assert crumbs.all_inner_texts() == ["accueil", "source", "home"]
        assert english_words(page.evaluate(CHROME)) == []
        bar = "title => getComputedStyle(title).borderLeftWidth"
        assert page.locator("h1").evaluate(bar) == "0px"

        crumbs.nth(1).click()
        expect(page.locator("h1")).to_have_text("Données du classeur")
        # A sheet named as the table of all cells keeps its name.
        names = page.locator(".db-table h3 a").all_inner_texts()
        assert sorted(names) == [
            "All cells",
            "Métadonnées de l’import",
            "Toutes les cellules",
            "home",
        ], names
        assert english_words(page.evaluate(CHROME)) == []

        crumbs.first.click()
        expect(page.locator("h1")).to_have_text("Données Excel")
        chrome = page.evaluate(CHROME)
        assert "lignes dans" in chrome and english_words(chrome) == [], chrome
        assert not page.failures
    finally:
        page.close()
