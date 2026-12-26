# Product

<!-- impeccable:product-schema 1 -->

Written on 24 December 2026. Three statements are marked **confirmed**: the
owner answered them that day. Everything else is read from the repository, with
its source named. Where this file and the repository differ on such a fact, the
repository is right and this file is stale.

## Platform

web

## Users

**Primary, confirmed.** The reviewer of an inherited workbook: a finance,
controlling, audit or actuarial analyst who receives a workbook someone else
built and must explain or challenge a figure before relying on it.

Their situation, as the repository describes it: a desktop browser on their own
machine, and a workbook that can weigh tens of megabytes, read other workbooks,
and hold VBA and Power Query. Its content is private (`README.md`, `AGENTS.md`).

Their job: find where a figure comes from, check that it recomputes, see what an
input feeds, record what does not match, and hand the findings to someone who
does not have linexcel (`docs/index.md`, "What would you like to investigate?").

**Not confirmed as audiences.** The owner who maintains a model, and the
developer who takes over its logic. Both were offered as the primary user and
neither was chosen. The repository serves the second through the command line,
the Python API, an MCP server and an agent skill. Whether either one shapes
interface decisions is undecided.

## Product Purpose

linexcel is data lineage analysis for Excel workbooks. It reads every formula,
groups the copies of a stretched formula, builds the dependency graph across
cells, ranges, defined names, tables, external links, VBA and Power Query, and
recomputes formulas to compare each result with the value the file saved. It
runs without Excel.

It exists so that a figure in a workbook can be traced to its sources and
checked on the reader's own machine, with no model in the chain of proof.

Success, worded from the two confirmed answers above and below: the reviewer can
state where a figure comes from, whether it recomputes to the saved value, and
what linexcel could not establish, then hand that over as a file that opens
anywhere.

## Positioning

**Evidence you can check, confirmed.** Every figure shows what the file saved
beside what linexcel recomputed, with its formula, its sources and each limit
named. A model may search or phrase, never supply a fact.

What this rests on in the product (`README.md`):

- Saved value, recomputed value and AI-written text are three distinct things,
  each named, each stated when it is missing. An engine result that is
  unavailable is never filled from the cache.
- A comparison with a saved value is evidence, not proof of Excel
  compatibility. The engine can differ from Excel and the product says so.
- What is not followed is named: a linked file that is missing, a reference
  left unresolved, a formula not analyzed, a volatile formula not recalculated.
- The deterministic features need no AI package, provider or account. The
  product stays useful with no AI configured.

## Operating Context

- **Open.** `linexcel serve` starts a local application on loopback. The
  reviewer uploads the main workbook and optional reference workbooks, or opens
  a local path. A large workbook is indexed once on disk, in minutes for tens of
  megabytes. An import that runs out of time publishes what it read.
- **Investigate.** A workbook has three views: **Lineage** (one cell with its
  sources and uses, the map of the sheets, or the list of cells), **Sheets**
  (the values as Excel shows them, Datasette filters and exports, the sheet
  images) and **Health** (diagnostics and operations). An index beside them
  lists the cells to check (discrepancies, errors, unresolved references, no
  saved value), then the labeled results.
- **Check.** Selecting a formula starts a targeted, budgeted calculation of
  that cell and its dependencies. The result sits beside the saved value.
- **Search.** Search runs across the loaded workbooks and follows external
  links without AI. Optional questions to a model propose source cells; the
  reader still confirms relevance.
- **Share.** Selected findings leave as a static offline HTML investigation. It
  opens on a table of discrepancies (expected and computed values, the
  difference, a verdict, the trace of each cell) and reads with JavaScript
  disabled. `linexcel analyze` writes a standalone report of a whole workbook,
  which also displays inline in marimo and Jupyter.
- **Environment.** A desktop browser on the reviewer's machine. Reports are
  opened from `file://` with no network, or inside a sandboxed notebook frame.
  A host can embed the application as a WSGI app behind its own authentication.
- **Alongside.** Excel workbooks (`.xlsx`, `.xlsm`) and add-ins (`.xlam`,
  `.xla`); LibreOffice and Poppler for sheet captures; Datasette for the data
  browser; an OpenAI-compatible endpoint, local Ollama by default, only when AI
  is enabled.

## Capabilities and Constraints

**Surfaces that exist.**

- The application of `linexcel serve`: `src/linexcel/assets/app.html`, with
  sources in `frontend/src/`.
- The standalone report of `linexcel analyze` (`src/linexcel/viewer.py`) and the
  investigation exported from the application (`src/linexcel/web_report.py`).
  They share the graph and `src/linexcel/assets/report.css`.
- The documentation site: MkDocs Material, `docs/`, published at
  https://auspect.github.io/linexcel/.
- No marketing or landing page exists.

**Entry points that are not visual.** Bounded command-line questions
(`inspect`, `sheets`, `cell`, `calc`, `trace`, `links`, `risks`, `diff`,
`index`), `linexcel mcp`, the agent skill in `skills/linexcel`, and the Python
API (`analyze`, `read_macros`).

**Constraints that tests, gates or the page's security policy enforce**
(`AGENTS.md`, `frontend/README.md`, `.claude/agents/viewer-ui.md`).

- Offline and whole. A page makes no external request and uses no CDN. The
  graph bundle (React, React Flow, Dagre) is committed and served under a
  content security policy. The user's machine needs no Node.
- The report reads without JavaScript, except its lineage view, and works from
  `file://`.
- Workbook text, file names and model output are untrusted and escaped.
- Desktop. At 1440 and 824 px every control can be clicked at its centre and
  nothing scrolls sideways. Phone sizes and macOS are not tested.
- Languages. The application in French and English. The report in nine: `en`,
  `fr`, `es`, `de`, `it`, `pt`, `nl`, `ja`, `zh`. English and French are written
  by hand; the other seven were produced with AI assistance and are not reviewed
  by native speakers (`docs/guide/languages.md`). The sidebar and the settings
  of the English interface show no French.
- Bounded views. Pages of at most 200 nodes, graph views of at most 32 groups
  or cells plus the rest of the workbook, a report that draws 2,000 formulas by
  default and must hold up to 20,000 nodes. A bound that is reached is stated.
- An operation stopped by a limit names the limit, its value and the setting or
  option that raises it, in French and English.
- The README captures in `imgs/` are generated from the sources and checked on
  every commit. A change to the interface means capturing them again.
- AI is asked for explicitly, one action at a time. Importing, selecting,
  recalculating and rendering never call a model. The host configures the
  endpoint; the browser cannot override it. A remote model needs consent for
  each question.

**Terminology** (`README.md`, `docs/guide/html.md`).

- *Saved value*: what the file stores. *Recalculated*, or *Linexcel
  calculation*: what the engine returned. *Discrepancy*: the two differ.
  *Verdict*: the outcome stated for a cell.
- *Sources and uses* of a cell in the application; *precedents and dependents*
  in the report of `analyze`.
- *Stretched formula*, *formula group*: the copies of one R1C1 pattern.
- *Not analyzed*, *not recalculated*, *unknown*: what was not established.
- *Investigation*: the report shared from the application. *Workspace*,
  *project*, *revision*: what holds the imported sources and their results.

**Undecided.** Whether the model owner and the developer are audiences the
interface must serve (see Users).

## Brand Commitments

- **Name.** `linexcel`, lowercase, for the package, the command and in prose.
  `Linexcel` in the interface, beside a letter mark "L"; the window title reads
  "Linexcel · Excel workspace", "Linexcel · Atelier Excel" in French. Published
  on GitHub under `auspect` and on PyPI, under the MIT licence.
- **One-line description**, the same in the README, the documentation and the
  package: "Data lineage analysis for Excel workbooks."
- **Voice, enforced.** A message about a stopped operation names the limit, its
  value and what raises it. French and English are each written by hand.
- **Voice, observed in the interface and not yet confirmed as a rule.** Plain
  declarative sentences that say what happened, what remains available and what
  to do next.
- **Visual system.** Recorded in `DESIGN.md`. This file does not repeat it.
- **Not established.** No logo beyond the letter mark, no tagline, no brand
  guidelines.

## Evidence on Hand

- **Captures of the real product**, generated and checked on every commit:
  `imgs/app_graph.png`, `imgs/app_graph_documented.png`,
  `imgs/app_node_documented.png`, `imgs/app_captures.png`,
  `imgs/app_import.png`, `imgs/viewer_graph.png`,
  `imgs/viewer_node_documented.png`, `imgs/viewer_sheets_context.png` and
  `imgs/viewer_workbook_overview.png`, with `imgs/manifest.json` and
  `imgs/app_manifest.json`.
- **Synthetic workbooks that may be shown**: the generated fixtures of
  `validation_workbooks.py` (sales and stress) and `tests/fixtures/`. The
  application captures use a generated B2B commercial review.
- **Measured costs**, on one Windows 11 machine with an SSD
  (`docs/guide/large-workbooks.md`): a 20 MB workbook imports in 3 min 17 s and
  317 MiB of disk, an 89 MB workbook in 13 min 42 s and 1.1 GiB.
- **Documentation**: `README.md`, `docs/guide/`, the published site and its
  `llms.txt`.
- **A running product**: `uv run linexcel serve --open` from this checkout.
- **Absent, not to be invented**: testimonials, customer names or logos, case
  studies, press, pricing, usage figures, comparisons with other tools, and any
  claim of full Excel compatibility. Real workbooks and validation reports are
  private: none appears in a committed file or in a capture.

## Product Principles

1. **Evidence before explanation.** A figure appears with what the file saved,
   what linexcel recomputed, its formula and its sources. Prose, a model's
   included, comes after and stays apart.
2. **Say what is not known.** A limit reached, a file not read, a formula not
   analyzed, a value not recomputed: each is named where the reader would
   otherwise assume. Nothing is filled in.
3. **Deterministic first.** Lineage needs no model, account or network. AI is an
   optional layer that may search or phrase, never supply a fact.
4. **The workbook stays on the machine.** Nothing is sent until the reader
   names a provider, and what is sent is disclosed.
5. **A finding must travel.** What the reviewer establishes leaves as a file
   that opens offline, for a reader who does not have linexcel.

## Accessibility & Inclusion

**Target, confirmed: WCAG 2.2 AA** for new and changed screens. It is a target,
not a claim of conformance. The application of `linexcel serve` was measured
against it on 24 December 2026, with automated checks and keyboard walks in
Chromium; no screen reader, no real Windows contrast theme and no other browser
was used, and the report of `linexcel analyze` was not measured
(`docs/guide/acceptance.md`).

In place today, each held by a browser test:

- The graph is operated from the keyboard (arrows to move, plus and minus to
  zoom, zero to fit), and a list right after it gives the same navigation
  without the canvas.
- In the lineage view the focus is never dropped to the top of the page, and
  what changes away from the focus (the results of a search, the cell chosen,
  what a recalculation found) is said once in a status region.
- A window zoomed to 200% or 400% keeps the record of a cell readable: under
  600 px of height it scrolls as one piece, under 420 px the page scrolls as a
  document.
- Under a Windows contrast theme the chosen view, row and tab, the role of a
  card and the icons are drawn in the colours of the theme.
- The edge of a field is at 3:1 or more against the page, and the buttons of
  the data view at 4.5:1 or more. Text contrast is tested there and on the
  breadcrumb of the graph only.

Also in place:

- Each stylesheet has focus styles. Under `prefers-reduced-motion`, the
  application runs no animation and no transition.
- French and English are both written by hand and both checked at acceptance
  (`AGENTS.md`).
