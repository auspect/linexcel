# Changelog

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

### Changed

- The documentation site builds with Sphinx (`dirhtml`, warnings fatal), MyST,
  `sphinx-design`, and Furo styled with the `DESIGN.md` tokens in
  `docs/_static/design-tokens.css` (checked by `tests/test_design_tokens.py`),
  replacing MkDocs Material, `mkdocstrings`, and `mkdocs-llmstxt`. API reference
  pages use Sphinx's native `autodoc`, `napoleon`, and `viewcode`, while
  `scripts/build_llms.py` uses `griffe2md` and `docs/llms.toml` to emit
  `llms.txt` and per-page `.../index.md` files during each build.

## [2.1.0] — 2026-12-27

### Changed

- The English interface of `linexcel serve` translates what changes on the page.
  It read the whole page again after every change, and the page changed every two
  seconds: an open page that did nothing kept a processor busy 6% of the time, and
  now leaves it idle. Choosing a cell took 1.2 s of processor time on the sales
  workbook of the validation and takes 0.2 s. French, the language the page is
  written in, is no longer watched at all.
- The record of a cell has its actions under its formula, before its tabs: the
  bar they had at the bottom is gone. The copy button says what it copies, **Copy
  formula**, **Copy reference** or **Copy displayed code**. The list that stands
  for the graph, "Accessible alternative", is under the graph and comes right
  after it with the Tab key; the rows of the dependencies are one Tab stop, then
  the arrow keys, Home and End. In a record less than 400 px wide these rows
  leave out the saved value, which the opened row gives. Their saved and
  recomputed values share their edges from one row to the next, with a gutter
  between them, and a long formula of the list breaks after an operator or a
  separator, not inside a reference or a range. A source that is not a formula
  shows its value under its name.
- A record, the list of operations and a tooltip name a defined name and a cell of
  another workbook as Excel does, `RebateRate` or `'[rates.xlsx]Rates'!B2`, where
  they showed the identifier of the index (`name:*:RebateRate`).
- A field has an edge that can be seen: 3.6:1 against the page, where it was
  1.6:1 and WCAG 2.2 asks for 3:1.
- The data view of `linexcel serve` (Datasette) reads as a part of the
  application: its type, its green in place of a blue whose buttons were white at
  3.97:1, under the 4.5:1 that text needs, and the language of the interface. A
  table is titled by its sheet, not `sheet_001`, and the filter fields have names.
- The first list of the sidebar of `linexcel serve` is called **Cells to check**:
  it also holds the cells with no saved value, which "Discrepancies & errors" did
  not say. A cell of both lists is marked in the one it was chosen from.
- The key of the graph of `linexcel serve` names what the view draws, in small
  cards: the sheets on the sheet map, a group and the rest of the workbook, or the
  sources, the center and the dependents of a cell. It says what the number on a
  link counts.
- The sheet grid of `linexcel serve` names the columns and rows that Excel hides,
  and says what `∅` stands for when it shows one.
- A browser keeps the graph bundle of `linexcel serve` (700 KB) and only asks
  whether it changed; it was sent again on each page load. The page and the API,
  which can hold workbook content, still answer `no-store`. The application does
  not compress what it sends: the standalone server only answers the machine it
  runs on, and a host that embeds it compresses for all its routes.
- A check of the running operations draws the page again when one of them changed,
  not every two seconds. A page in a tab that is not shown asks nothing, and asks
  again as soon as it is shown.
- A browser that has a workbook to open shows "Opening the workbook…" until it is
  drawn, and keeps the place of the sidebar. It showed the welcome card first,
  then replaced it, and the page moved 212 px to the right when the sidebar came.
- A limit of the search in the library that left labels out says what it left
  out and its value, for example "row labels left out: too many label columns
  (server limit: 4 per header)", where it said "header row-label scan limited".
- Server API, limit, upload, backup, report, presentation, cursor and AI error
  messages of `linexcel serve` now default to English, and the French interface
  translates every server error message to French.
- Lock the `formualizer` engine to `0.18.0`; the minimum stays `0.17.0`. Values
  the engine calculates change where 0.18.0 follows Excel more closely, among
  them: `REGEXEXTRACT` is calculated; text is compared and sorted in an
  approximation of Excel's order, so an approximate `MATCH`, `VLOOKUP` or
  `HLOOKUP` in a column sorted by character code can return `#N/A`, and a text
  key such as `"10"` no longer matches numbers there; `LEN` counts an emoji
  once; `TEXT` keeps the accounting sections and the spaces of a number format;
  and `IRR` and `MIRR` skip blank cells. Saved values are unchanged.
- Update the build-only Vite dependency to 8.4.4 and rebuild the offline graph
  bundles of `linexcel serve` and of the report. They draw the same graphs. The
  build escapes the NUL characters that this version writes raw: a browser
  refused the script of a report that held one, and its graph stayed empty.

### Fixed

- The graph of `linexcel serve` was framed with cards under its status and its
  key: by 54 px in a window of 824×768 with the list under the graph open, and
  more with a status of several lines. The cards end above everything that floats
  over the bottom of the graph, in both languages, also with the fit button.
- With the sidebar of `linexcel serve` folded, the search field of the graph cut its
  French words at 1440 px. The buttons beside it are icons up to 1500 px in French.
  The list of sheets shows "Choose a sheet…" whole in both languages.
- The AI documentation of `linexcel serve` was asked for in French whatever the
  interface spoke. It is asked for in the language of the interface until another
  one is chosen in **Settings**, and the tab names that language, where it wrote
  `fr`. A documentation already written in another language stays one click away.
- `linexcel serve` in a zoomed page. At 200% on a laptop the record of a cell kept
  28 px for its values, under a heading and a bar that did not scroll; at 400% it
  kept one. Under 600 px of height the record now scrolls as one piece. Under
  420 px the page scrolls as a document, the graph, the list that stands for it,
  then the record, and the wheel scrolls the page also over the graph (Ctrl and
  the wheel, a pinch and the buttons zoom it). In French the three names of the
  lineage display did not fit in 320 px and the last was cut. At that width the
  menu of actions went 16 px past the left edge of the page; it opens inside it.
  At 200% the header names the workbook again: in French it had no room left.
- `linexcel serve` with a keyboard. **Recalculate** lost the focus as it started,
  because the button was disabled and then replaced; so did a result chosen in
  the search of the graph, a card of the list that stands for the graph, a row of
  the list of cells, **Explore this sheet**, Escape in the menu of actions, and an
  import that was refused. While an operation ran, the list of operations was
  written again every two seconds and **Cancel** could not keep the focus. The
  focus now stays on the control, or goes to the title of the record or to the
  control that asked.
- `linexcel serve` with a screen reader. The results of a search of the graph,
  the cell that was chosen and what a recalculation found were not said; they are
  said once. The status of the connection was rewritten with the same words every
  two seconds, and "Recalculating…" each time the page was drawn.
- `linexcel serve` under a Windows contrast theme. The icons of the graph toolbar
  were empty boxes, and the chosen view, row, segment and tab, the role of a card
  of the graph and the focus of a field could not be told from the rest.
- A disclosure of `linexcel serve` is at least 24 px tall; twenty of them were 21
  px or less. So is the link that credits the graph library, in the application
  and in the report of `linexcel analyze`: the map of a large graph stands 10 px
  higher to leave it room, and the key of a narrow graph wraps before it. The
  preview of the result of an operation can be scrolled with the keyboard. A
  result of the library is named by what it shows, so that speech input finds
  it. An address in a row of dependencies is no longer cut when the spacing of
  the text is widened.
- A capture of a sheet in `linexcel serve` went back to its top when two
  operations ended within the time its image takes to load again: the second
  redraw read the scroll of an image not yet loaded. It keeps its place.
- The import form of `linexcel serve` said "Structural import completed.", the
  state of the workbook that was open, beside the refusal of the import just
  attempted. A blank cell of the sheet grid read "Raw value: null". A request that
  did not reach the server read "Failed to fetch". The check of the storage gave
  its sizes in "MiB"; it gives them in GB, as the line under the workspaces does.
  In French the heading over the dependencies of a record read "cellules
  dépendantes", which names the cells that use a result: it reads
  "dépendances", as the count under it.
- In `linexcel serve` an operation gave its status twice, the notice that settings
  apply to the next operations stood beside the backup and the check of the
  server, which hold no setting, and the dialog of the report had no close button.
  Counts have a plural ("source(s)" stood for both), English has one spelling
  ("labeled", "canceled"), and in French the status of an operation agrees with
  its name.
- The AI document of a cell in `linexcel serve` could say that its precedents were
  "not determined by lineage" while the graph beside it showed them. When the
  evidence was too long for one request, the precedents were the first to go. They
  now lose their technical details first, and stay with their formula or code,
  value and labels as long as these fit. The values of the calculation steps are
  sent too, in a short form. The model is told to name what was left out for size
  as such.

### Security

- The `docs` extra installs `mkdocs-llmstxt` from Python 3.11.5 only. Python
  3.11.0 to 3.11.4 got `soupsieve` 2.10 through it, a version with three known
  denial-of-service flaws whose fixes need Python 3.11.5. The other extras and
  the minimum Python, 3.11, are unchanged.
- The dependencies locked in this repository are taken seven days after their
  release, so that a malicious one has time to be found. A security fix can pass
  sooner, after review. What `pip install linexcel` installs is unchanged.

## [2.0.0] — 2026-12-17

**Breaking changes in 2.0.** `linexcel analyze` now writes the report of
`linexcel serve`, for the whole workbook, built from the index that the other
commands use. What a 1.x user must know first:

- The Cytoscape viewer of the old HTML report is gone, with its dark theme and its
  Organic layout. The file keeps its name and its command, `book_lineage.html`, but
  it is a new page: a script that read its markup, or the scripts it embedded, finds
  something else.
- Seven Python names are removed, as the others are, without an earlier warning
  in a published release: `LineageResult.engine`,
  `ExecutionPolicy(memory_retries=...)`, `max_cells_per_sheet`,
  `max_chain_depth` and `max_dense_cells` of `linexcel.analyze()`,
  `linexcel.analyzer.inspect_workbook()` (and `linexcel.structure.inspect_workbook()`)
  and `linexcel.i18n.ui_payload()`. The second argument of `LineageResult(...)`,
  `engine`, is gone too, and the other arguments after `graph` are keyword-only: the
  call `LineageResult(graph, None, "my-id")` of 1.x raises `TypeError`.
- The old analysis is gone with them, with no deprecation: the Python modules
  `linexcel.loader`, `graph`, `resolver`, `sweep`, `tables`, `recovery`, `progress`
  and `excel_compat`, and the public names of 14 other modules.
- The option `--memory-retries` of `linexcel analyze` is refused. When the analysis
  runs out of memory, 1.23 retried and wrote a partial report with the saved values;
  2.0 writes no file and exits with status 3. Allow more with `--memory-mb` (the
  error prints the command to run), or ask for less with `--target`.
- Some results are not calculated any more. In a file without saved results,
  `=SUM(A1:INDEX(A:A,5))` and `=SUM(OFFSET(A1,0,0,COUNTA(A:A),1))` gave 15 in 1.23.
  They now have no value, and `notCalculated` says why: the range is computed, as
  `linexcel calc` refuses it. With a saved result, the node keeps that value.
- `linexcel analyze` now keeps an index of the workbook, as the other commands do, in
  `cli/` of its data directory, `~/.linexcel` unless `--data-dir` says otherwise (the
  Python `linexcel.analyze()` keeps nothing). It is reused until the workbook
  changes. To remove it, delete `~/.linexcel/cli/`, or pass `--data-dir` of a folder
  that you delete afterwards.
- The graph JSON loses fields: twelve of `meta.execution`, three of
  `meta.analysisLimits`, `rawXmlValue` in the provenance of typed values, and
  several fields of the report of a `.xlam` add-in. Each has its replacement, or
  none, under Removed.

The commands of 1.23, the other options of `linexcel analyze`, `save_html()`,
`to_html()` and `linexcel.viewer.render_html()` are otherwise as they were.

Indexes: the index schema is still 6, but the command line rebuilds each of its
indexes once, on first use, since the index is tied to the version of linexcel. A
`linexcel serve` project imported with 1.23 keeps its 1.23 index, with the false links
that Fixed says are corrected (a lost reference such as `#REF!A1` read as a cell): import
the workbook again to get the corrected links.

### Removed

- The Cytoscape viewer of the report of `linexcel analyze`, with its dark theme and its
  Organic layout. The report has the colours of the application, light only, and
  the layout of its graph. Callers of `save_html()`, `to_html()` and
  `linexcel.viewer.render_html()` have nothing to change: they get the new report.
- Seven Python names, with their tests and the module `linexcel._deprecated` that
  held their warnings. No published release warned about them:
  - `LineageResult.engine`, and the second argument of `LineageResult(...)`, which
    was its engine: read the values of `result.nodes`, or run `linexcel calc`.
    `ExecutionPolicy(isolated=False)` still analyzes in this process, and no longer
    builds a live formualizer workbook.
  - `ExecutionPolicy(memory_retries=...)`: allow more with `memory_mb`. An analysis
    that runs out of memory gives its error and an empty graph, not a smaller graph
    with the saved values.
  - `max_cells_per_sheet` of `linexcel.analyze()`: use `max_nodes_per_sheet`. The
    `cellsPerSheet` it wrote to `meta.analysisLimits` goes with it.
  - `max_chain_depth` and `max_dense_cells` of `linexcel.analyze()`: use the limits of
    `ExecutionPolicy`. They no longer bound anything, for the reader they bounded is
    gone.
  - `linexcel.analyzer.inspect_workbook()` and `linexcel.structure.inspect_workbook()`:
    run `linexcel inspect`.
  - `linexcel.i18n.ui_payload()`: use `linexcel.i18n.Translator(language).ui(key)`.
  `linexcel.i18n.UI_STRINGS` keeps 93 of its 168 keys per language.
- The option `--memory-retries` of `linexcel analyze`: the command now refuses it as an
  unknown option. The sample of cells it read after a memory failure is no longer
  needed, for `linexcel cell` reads any cell.
- Python modules of the old analysis: `linexcel.loader` (`load_cached_values`,
  `CachedValues`, `declared_cells`: read `result.nodes`, or run `linexcel cell`),
  `linexcel.graph`, `sweep` and `tables` (use `linexcel.analyze()` and read
  `result.graph`), `linexcel.resolver` and `excel_compat` (run `linexcel calc`),
  `linexcel.recovery` (`linexcel cell`) and `linexcel.progress` (use
  `linexcel.analyze(verbose=True)`, or `linexcel analyze -v`).
- Public names of 14 modules that still exist, defined in 1.23 and not any more:
  - `linexcel.cell_labels.enrich_graph_labels`: read `cellLabels` in `result.nodes`.
  - `linexcel.formula_source.enrich_graph_sources`: read `formulaProvenance` in
    `result.nodes`.
  - `linexcel.decompose`: `GUARD_FUNCTIONS`, `SCRATCH_SENTINEL`, `SCRATCH_SHEET`;
    read `steps` in `result.nodes`.
  - `linexcel.engine`: `EngineSession`, `boot_engine` and its limits (`TRACE_MAX_*`,
    `SCAN_CHUNK_*`, `PARALLEL_EVALUATION`, `CHAIN_LAYERS_WARNING`): run
    `linexcel calc`. `linexcel.visibility.batch_visibility_resolver` goes the same
    way.
  - `linexcel.execution`: `run_isolated`, `DIAGNOSTIC_BYTES`: use
    `linexcel.analyze(execution=ExecutionPolicy(...))`.
  - `linexcel.external`: `read_workbook_values`, `resolve_books`,
    `MAX_EXTERNAL_CELLS`, and the `path`, `resolved`, `value` and `values` of
    `ExternalBook`: use `linexcel.analyze(refs_dir=...)`, or run `linexcel links`.
  - `linexcel.limits.limit_or_default`: use `linexcel.limits.validate_limits`.
  - `linexcel.macros.analyze_macro_addin`: use `linexcel.analyze()`, or
    `linexcel.read_macros()` for the source.
  - `linexcel.refs.stretch_ref` and `linexcel.structured_refs`
    (`batch_table_resolver`, `member_rectangles`, `MAX_ROW_RUNS`): run
    `linexcel trace`, which follows each cell of a copied formula.
  - `linexcel.report_table`: `Translate`, `count`: nothing replaces them.
  - `linexcel.rewrite.qualify_sheet`: compare formulas with
    `linexcel.rewrite.canonical_r1c1`.
  - `linexcel.structure`: `Structure`, `read_structure`, `count_formulas`,
    `estimate_seconds`, `sheet_bytes`, `MAX_NODES_PER_SHEET`: run `linexcel inspect`.
  - The limits that `linexcel.analyzer` re-exported (`MAX_CELLS_PER_SHEET`,
    `MAX_CHAIN_DEPTH`, `MAX_DENSE_CELLS`, `MAX_SCRATCH_EVALS`,
    `CHAIN_LAYERS_WARNING`) are gone with the readers they bounded.
- Twelve fields of `meta.execution` in the graph of `linexcel analyze --json`:
  `failure`, `diagnostic`, `diagnosticTruncated`, `exitCode`, `operation`,
  `engineAvailable` and `attempts` (read `error`, which names the limit and gives
  the command to run next, and `status`); `phase`, `completedPhases` and
  `phaseMetrics` (read `phaseSeconds`); `memoryLimitMiB` (read `memoryBudgetMiB`);
  and `recovery`, which goes with `--memory-retries`.
- `meta.analysisLimits.cellsPerSheet`, `denseCells` and `recoveryDepth`: read
  `nodes` and `nodesPerSheet`. `meta.engineCapabilities.definedNames` and
  `meta.sourceEvidence` are gone too.
- `rawXmlValue` in `sourceValueProvenance`, both in the typed values of a range and in
  `nodes[].sourceValueProvenance` of a single input cell: the index no longer stores the
  XML spelling of a value. The provenance is the sheet plus the value; read `value`.
- Fields of the report of a `.xlam` add-in (`linexcel analyze Addin.xlam --json`):
  of its nodes `name`, `value`, `provenance`, `diagnostics`, `dependencies`,
  `reference` and `referenceType`; of `meta.analysisCoverage`, `worksheetCells` and
  `evaluation`. The ids of the references it could not resolve changed from
  `vba-ref:<hash>` to `x:VBA:<file>:implicit_active_workbook:<sheet>!<cell>`.

### Changed

- `ExecutionPolicy()` has `seconds=None` and `memory_mb=None` where 1.23 had `120.0`
  and `2048`: `None` takes the default of the command, 120 seconds for the analysis
  and a quarter of the machine's memory, at least 1,024 MiB. `seconds=0` is refused with
  a `ValueError`, where 1.23 accepted it.
- **The report of `linexcel analyze` is the one of `linexcel serve`, for the whole
  workbook.** The command, its options and the name of the file are the same:
  `linexcel analyze book.xlsx` still writes `book_lineage.html`, one offline file.
  What is in it changes:
  - It opens on the table of discrepancies: the cells whose result differs from the
    saved one, by how much, and where the difference starts. Cells that cannot be
    calculated, or have no saved result, follow.
  - The lineage comes next: the list of the nodes, the graph of the application
    around the one you choose, and its record. The Back button of the browser goes
    back through the nodes opened. Links to a node (`#node=...`) keep working.
  - Then the sheets, the external workbooks and the coverage. All of it but the
    lineage reads without JavaScript.
  - Results are written in the number formats of the workbook.
  - In French, the reason of a refused calculation is in French.
  - The file is 250 to 400 KB smaller.
  - The colours are the light ones of the application: there is no dark theme, and
    no Organic layout (see Removed).
- `linexcel analyze` and `linexcel.analyze()` read the index of `linexcel serve` and
  of the questions, and calculate with the evaluator of `linexcel calc`: one answer
  for a cell, wherever it is asked. The graph keeps its shape and the names of its
  nodes. What changes in it:
  - `OFFSET` and `INDIRECT` are linked to the cells they lead to, and an unrelated
    link to another workbook no longer keeps them from being calculated.
  - A formula that `calc` refuses keeps its saved value, where `analyze` gave a
    result of its own. That is one that reads a sheet or a name that does not exist;
    a function the engine lacks, which was `#NAME?`; an implicit intersection that
    does not give the saved result; a circular reference that does not converge, or
    does only from its saved values.
  - These gave a right result and are refused too, as by `calc`: a range with a
    computed end, such as `A1:INDEX(A:A,5)` or `A1:OFFSET(A1,4,0)`; an `OFFSET` whose
    size is a function, as in `OFFSET(A1,0,0,COUNTA(A:A),1)`, also behind a defined
    name; `CELL`, `SHEET` and `SHEETS`; an array formula that depends on more than
    20,000 formulas. Each says why in `notCalculated`, which the report shows.
  - Typed values have the `valueSource` `file`, not `engine`: they are read, not
    calculated. `formula` is spelled as in the file, not as the engine rewrites it.
  - What a copied formula reads in another workbook is one node for all its cells,
    such as `x:[Rates.xlsx]Data!A1:A40`.
  - Each sheet of `meta.stats.sheets` also has its `formulas` and `inputs`.
  - The warning about long dependency chains is gone: chains of any length are
    followed.
  - `meta.execution` has the `error` that stopped the analysis, with the command to
    run next, and `phaseSeconds`. They replace `failure`, `diagnostic`, `operation`,
    `attempts` and `phaseMetrics`, which are gone (see Removed).
- Building the index of a workbook is two to ten times faster, in `linexcel index`,
  `linexcel analyze`, the other commands and `linexcel serve`, and its content is the
  same. One formula copied a million times is indexed in 48 seconds instead of
  8 minutes, and its first `linexcel analyze` takes 67 seconds, within the default 120.
  A workbook of a million cells, 400,000 of them formulas, takes 24 seconds instead
  of 3 minutes. A formula copied down or across is analyzed once and its copies are
  written from it, so a workbook whose formulas all differ, or read another
  workbook, gains about twice. The memory of a build no longer grows with the
  formulas: 55 MiB instead of 151 for that million. Nor does it hold the styles of
  the workbook. An import keeps less time in reserve, since the analysis is faster.
- `linexcel analyze` and `linexcel.analyze()` still stop after 120 seconds, and their
  memory is a quarter of the machine's, at least 1,024 MiB, as for the other commands.
  A command that a limit stops names the limit, prints the command that allows more,
  writes what it has and exits with status 3. When it has nothing, it writes no
  report. `--analysis-seconds` is still accepted for
  `--seconds`.
- The first `linexcel analyze` of a workbook builds its index, in four fifths of the
  time allowed at most; when that is not enough, the message says how much to allow. A
  second one reuses the index, as do the questions that follow.
- `linexcel calc` and `linexcel serve` calculate a formula that reads a workbook that
  was not supplied from the values Excel kept of it, as `linexcel analyze` does, and
  say so: `linkCache` names the workbooks, the coverage of `calc` is not complete,
  and the report and the application tell it beside the result. Such a result has
  the `valueSource` `external-cache` in the graph. Without a kept value for every
  cell that is read, the formula is still refused, and the first missing cell named.
  This also holds for a link through a defined name, which can now be calculated
  from a supplied workbook too.
- A calculation reads the chain below a link once, not once for each stale cell
  behind it: 9,000 cells with 25 stale results take 2.8 seconds, not 6.1.

### Added

- `linexcel analyze --nodes` (Python: `max_nodes`) sets the most formulas that get a
  node of their own, 2,000 by default. The sheets share them, the others are counted
  in one node of their sheet, and a warning names the limit. The command also takes
  `--seconds`, `--storage-mb` and `--data-dir`, as the other commands do.
- A formula that is not calculated says why in `notCalculated`, in the graph and in
  its samples, with the reason that `linexcel calc` gives.
- `linexcel.analyze()` gives a `RuntimeWarning` when a limit stops the analysis
  before it has anything to show. The result has no nodes, as before; the warning
  names the limit and the `ExecutionPolicy` that allows more, with the other values
  the caller had set.
- In the report of `linexcel analyze`, a search by address finds the copied formula
  that holds the cell: `Sales!J20` opens `Sales!J6:J45`. Search also reads the
  labels of the cells.
- The report of `linexcel serve` shows the stored formula and the canonical one when
  they differ, the description a model made of a capture, the capture at its own
  size, how many cells the workbook has and the limits of the analysis.
- The graph of `linexcel analyze --json` gives the `numberFormat` of each cell, the
  number behind a saved date in `cachedSerial`, and `meta.dateSystem`.

### Fixed

- A date and time in a format that the report does not write itself keeps its time,
  which the table of discrepancies dropped.
- An import that runs out of disk or memory while it resolves the references of a
  formula fails, and leaves the previous index. It could take the error for a reference
  it could not resolve, and publish as complete an index that lacked cells.
- A reference that Excel lost is an error and nothing else. `#REF!A1`, left by a
  deleted sheet, is no longer taken for the cell `A1` of the sheet that holds the
  formula, in `trace`, `cell`, `serve` and the report. A formula with `Data!#REF!`,
  left by deleted cells, is calculated: `=IFERROR(Data!#REF!,0)` gives 0.
- `linexcel diff` no longer lists as changed a formula with a lost reference such as
  `Data!#REF!` when its sheet was renamed.
- The report compares with the saved value a result that rests on another workbook,
  supplied or not: a stale total is marked, and is among the discrepancies.
- `linexcel trace` no longer calls its answer complete when a formula reads all
  between two references and a function gives one of them, as
  `INDEX(A:A,1):INDEX(C:C,9)` reads column B. For `A1:INDEX(C:C,9)` it now lists `A1`.

## [1.23.0] — 2026-12-17

This release adds bounded commands for scripts and coding agents (`inspect`,
`index`, `sheets`, `cell`, `trace`, `links`, `calc`, `risks`, `diff`), an MCP
server that asks the same questions and an installable skill that tells an
agent which one to use, fixes an out-of-memory failure on
workbooks with a circular reference, and gives the web application three views
in place of seven tabs. **Projects of `linexcel serve` must be reimported once**
(see Changed).

### Added

- `linexcel inspect`, `index`, `sheets` and `cell`: four commands for scripts
  and coding agents. Each answers one question about a workbook path with one
  JSON line of at most 25 items and 16 KiB, with a cursor for the rest. An
  error is a JSON line as well: it names the limit that stopped the work and
  gives a command to run next. The first question builds the index of
  `linexcel serve`, in the same isolated worker; it is reused until the bytes
  of the workbook change. A build stops by itself after 50 seconds, keeps what
  it read and says how much time the rest needs. See
  [Ask one question at a time](docs/guide/cli.md#ask-one-question-at-a-time).
  `linexcel analyze` is unchanged.
- `linexcel trace`, `links` and `calc`, in the same form. `trace` lists what a
  cell reads, or what depends on it, nearest first: through ranges, names,
  tables, array formulas and the places `OFFSET` and `INDIRECT` lead to. It
  reports circular references, and says what it could not follow. `links` lists
  the other workbooks and the sheets that read each other, then the formulas
  behind one of them. `calc` calculates one cell in an isolated process and
  compares the result with the saved one; a cell it cannot calculate exits with
  status 3 and keeps its formula and saved value.
- `linexcel risks book.xlsx` lists what deserves a second look in a workbook:
  numbers typed inside formulas, typed numbers no formula reads, cells that
  break a copied formula, saved errors and lost references, links to other
  workbooks, `OFFSET` and `INDIRECT`, and volatile functions. `--kind` keeps
  some of them, and `--kind stale` calculates the workbook to list the saved
  results that are out of date. A finding repeated by a copied formula is given
  once, with the number of its cells. On a workbook of one million copied
  formulas already indexed, the whole answer is 510 bytes and takes a peak of
  42 MiB. See
  [What deserves a second look](docs/guide/cli.md#what-deserves-a-second-look).
- `linexcel diff old.xlsx new.xlsx` lists what changed between two versions of
  a workbook: typed values, formulas, defined names, rows and sheets, and saved
  results on request. Inserted or deleted rows are one change, and a formula is
  listed only when it is not what Excel would have made of the old one.
  `--renamed OLD=NEW` pairs a sheet that changed its name. Two versions of a
  workbook of one million copied formulas, already indexed, are compared in 40
  seconds with a peak of 62 MiB. Rows are found again though every one of them
  got the value of a new period, or another line number; when nothing names
  them for sure, or they were sorted, a warning names the sheet. See
  [What changed between two versions](docs/guide/cli.md#what-changed-between-two-versions).
- Install `linexcel[mcp]` to use `linexcel mcp` over standard input and output.
  Coding agents can ask the same bounded questions as the CLI, including
  `risks` and `diff`: `inspect`, `index`, `sheets`, `cell`, `trace`, `links`,
  `calc`, follow a cursor and retry a failed call with the arguments in the
  error. Index builds and calculations in one data directory wait their turn,
  from the CLI as well, so they share one worker memory budget. Existing
  indexes stay readable.
  [Configure Copilot, Claude Code or Codex](docs/guide/mcp.md).
- A linexcel skill for coding agents, in `skills/linexcel/`. It says which
  command answers which question about a workbook, and how to follow a cursor,
  a limit or an error. Any agent that reads the Agent Skills format can use it:
  `gh skill install auspect/linexcel linexcel`. See
  [Install the skill](docs/guide/agent-skill.md). `llms.txt` now starts with
  the same commands.
- Beside the views of the web application, an index of what to open first:
  discrepancies and errors (recalculations that differ from the saved value,
  saved Excel errors, unresolved references, formulas without a saved value),
  then labelled results, then the formulas with a label on sheets that read
  other sheets at least as often as they are read. Each line opens its cell;
  the counts say what is left out. `GET /api/projects/<id>/highlights?limit=N`
  gives the same facts, read from the index with a bound on the rows scanned.
- The header of `linexcel serve` has a **Report (N)** button, which counts the
  cells chosen for the investigation report. **Add to report** puts a cell in
  it without leaving the cell, and becomes **Remove from report**. The button
  opens the list, where a cell is removed or added by its reference; a
  reference that is not in the workbook is refused at once. The list is kept in
  the browser, for each workbook. It replaces a text box to fill with one exact
  reference per line.
- Workspace search in `linexcel serve` indexes the human labels around a cell
  (row labels, column headers, merged headings, table headers and single-cell
  defined names) and formatted or rounded numeric values. It ranks exact typed
  references first, then formula cells above non-text inputs and defined names,
  and literal text labels last. Rows show the matching label beside each cell
  coordinate (and the saved value beside formulas on numeric queries), and
  capped counts read `at least N` / `au moins N` · may be incomplete.
  `GET /api/projects/<id>/nodes` takes a bounded cursor
  (`pagination.cursor`, and `pagination.partial` when a broad label or table
  expansion reaches its cap); a malformed, oversized or mismatched cursor, or a
  `cursor` with an `offset`, is an HTTP 400, and an index that changed since
  the cursor was issued is an HTTP 409.
- Library Search results and the selected lineage header offer **Open in
  workspace** / **Ouvrir dans l’espace de travail**: it closes Library Search,
  opens the workbook and jumps straight to the matching cell (desktop and
  390 px phone, English and French).
- `DESIGN.md`: the colours, type and geometry of the interface, for anyone, or
  any agent, that changes it.
- Build-time `llms.txt` and per-page rendered Markdown (`.../index.md`) via
  `mkdocs-llmstxt` (in the `docs` extra), without `llms-full.txt`.
  `scripts/verify_llms.py` is the `llms` gate of `scripts/check.py`, `ci.yml`
  and `docs.yml`. `docs/formualizer_upgrade_plan.md` is listed under Audits and
  `Optional`, archived `docs/history/pre-1.15/*` references use their published
  site URLs, and `README.md` and `docs/index.md` link to
  `https://auspect.github.io/linexcel/llms.txt`.
- On Windows, `linexcel analyze --diagnostics FILE` and the graph's
  `meta.execution` give the analysis worker's peak memory, `memoryPeakMiB`, as
  `linexcel serve` already did.
- `LineageResult.write_json(out, indent=...)` writes the graph to an open text
  file, and `save_json` takes `indent` (default 1, as before).
- CI job and `scripts/check.py` gate `memory`: one circular reference among
  40,000 formulas must be analysed under a 512 MiB worker cap, on Linux and
  Windows.

### Changed

- **Projects imported by an earlier version must be reimported once.**
  `linexcel serve` rebuilds their dependencies with the new `LET` and `LAMBDA`
  scoping rules (index schema 6). A project shows a reimport button and keeps
  its original workbook; until then, views that need the index show a notice
  and library search omits the project. See
  [The disk index](docs/guide/cli.md#the-disk-index).
- The web application has three views instead of seven tabs. **Lineage** holds
  the graph of a cell, the map of the sheets and the list of cells, beside one
  record of the selected cell; **Sheets** holds the sheet grid, Datasette and
  the sheet images; **Health** holds diagnostics, operations and the optional AI
  overview of the workbook. Settings move to the header. A link with
  `tab=nodes` opens the list of cells.
- A dialog, opened from the name of the workbook in the header, replaces the
  280 px sidebar: it switches between workbooks, imports one and shows the
  storage in use.
- Opening a workbook shows the map of its sheets, where it showed the list of
  cells; a cell is still calculated only when it is chosen.
- The styles of the application are one sheet, `frontend/src/app.css`, with the
  colours, sizes and radii of `DESIGN.md`. Sources and uses in the graph are told
  apart by the edge of their card, not by a state colour.
- Between 651 and 1,100 px, the sheet and depth controls of the graph are in its
  options; they were hidden.
- The list of cells and the graph share one cell inspector: it shows the
  cell's nearby human label beside its coordinate, clickable formula reference
  chips that jump to each direct precedent, and full wrapped saved and engine
  values and verdicts on 390 px screens (no hidden formula or ellipsized
  figure). Dependency steps are ordered by hop distance from the target cell
  (breadth-first in `evaluate_node` as well as in the browser), so direct
  sources always precede deeper leaves, even past the 200-step cap.
- The **Sheet grid**, which was called *Browse data with Datasette*, shows its
  values whole. A column is at least 88 px wide and widens until its numbers
  and dates fit; `$70,728,469.49` read `$70,728,4`. Negative amounts and
  accounting formats read as in Excel (`-$12.00`, `(1,235)`), and a number
  without a format keeps the 15 digits Excel keeps, not `18574926.910000008`.
- The investigation report of `linexcel serve` opens on a table of
  discrepancies: for each cell its label, the expected (saved) and the computed
  value as the workbook displays them, the difference and a verdict. One
  sentence says where the difference starts, or why there is nothing to
  compare, and opens the trace of the cell, source by source. The report left
  these discrepancies out. It also lists those that a calculation met in cells
  nobody chose, and says how many it leaves out. The table sorts by verdict,
  amount, percentage or place, still without JavaScript. The report uses the
  colours, type sizes and corner radii of the application.
- A targeted calculation records which of the cells it read differ from their
  saved result and where the differences start, in the `differences` field of
  the result.
- Continuous integration no longer runs the tests on macOS, and the browser
  tests, the layout invariants and the validation scripts no longer check phone
  sizes (390 px and narrower); the responsive rules of the application are
  untouched. Linux (Python 3.11 to 3.14) and Windows are unchanged.
- Update React Flow to 13.1.0, Dagre to 3.1.5 and the build-only Vite
  dependency to 8.4.2, rebuild the offline graph bundle of `linexcel serve` and
  give its versions in `THIRD_PARTY_NOTICES.md`. Dagre 3.1.5 now aligns the two
  cards of a cycle between adjacent ranks.

### Fixed

- One circular reference made `linexcel analyze` run out of memory on a
  workbook of about 45,000 formulas or more: finding the cells the cycle
  reaches asked the engine for a trace from every formula at once, and its
  memory grew with the formulas times the cells reached. One walk over each
  cell's direct dependents replaces it there, and for external links and for
  formulas the engine cannot compute. One cycle among 100,000 formulas
  stopped on the 2 GiB worker cap; it now completes with a peak of 158 MiB,
  and among 300,000 formulas with 349 MiB. The graphs are unchanged.
- `linexcel analyze --json` no longer builds the whole JSON text in memory
  before writing it; the text is unchanged. A graph of 100,000 distinct
  formulas ended with a bare `MemoryError` there. If the process that writes the
  reports still runs out of memory, it says which limit it met, that
  `--memory-mb` does not raise it, and what to leave out (`--no-html`,
  `--target`), and exits with 2. A JSON file is written whole or not at all.
- `linexcel serve` respects local `LET` and `LAMBDA` names when indexing and
  recalculating a formula. A local `Rate` can shadow a workbook name without
  adding a false dependency or returning `#VALUE!`. Both `serve` and `analyze`
  keep real workbook reads in initializers and outside the local scope. Excel's
  `_xlpm.` parameters no longer appear as sources in reports. When a formula
  builds a range from local names that `serve` cannot resolve, the graph still
  shows the known sources and the calculation explains which reference it could
  not follow.
- Recalculating a cell in `linexcel serve` no longer gives `#NAME?` as a result
  when the calculation calls a function the engine does not have, such as
  `MMULT`, `VDB` or `FILTERXML`, in the formula itself or behind a defined
  name. It is refused and names the function; one in a branch that is not taken
  changes nothing.
- Indexing a workbook with many links to another one no longer slows down with
  the square of their number.
- `linexcel analyze` links referenced array results to the formula that owns
  them. Targeted reports retain the owner and individual result cells keep
  their row and column labels. Saved results of legacy arrays and dynamic
  spills are identified as formula caches. For a single cell, the report
  compares saved and recalculated values when both are available. For a
  range, it shows one value per sampled cell.
- A question of the CLI whose reply cannot be written, because the disk is full
  or memory runs out, says so instead of ending on a traceback or on nothing. A
  full disk is no longer reported as a damaged index.
- On Python 3.11 and 3.12, an operation of `linexcel serve` or a question of
  the CLI no longer fails with `FileNotFoundError` when another one deletes its
  temporary files at that moment.
- On Windows, an import no longer fails with an internal error when a scanner
  still holds the file that was just sent.
- A file that is not a workbook is refused in the language of the interface, in
  view, and is no longer left as an upload to resume: the next file imports
  without **Discard this upload**. An interrupted upload can still be resumed,
  also when the server gave up waiting for a block: it answers 408, no longer 400.
- A search or a page of nodes no longer holds up the other requests of
  `linexcel serve`: it reads the index without the lock of the server. An import
  or a deletion that needs the index stops the search first, and the search then
  answers from the new index. The page sends one search at a time, and only the
  last text typed while one runs. One that gets no answer within 30 seconds
  ends as a failure with **Retry**; it kept every later one waiting.
- A workspace search checks the labels of at most 10,000 cells, reads each
  neighbouring cell about once, and skips the blank rows of a table declared
  down to the last row of its sheet. On a ledger of 20,000 rows, a page at offset
  40,000 takes about a second.
- Workspace search in the list of cells and the graph disables stale result
  rows and guards clicks by request sequence, so rapid typing followed by Enter
  or a click never selects an earlier entry. Enter in an empty box opens
  nothing, and text typed while the first import runs is searched when it ends.
  A failed request (for example HTTP 503) shows the failure with a Retry
  action that gives the focus back to the search box. On HTTP 409 for a stale
  cursor, page 1 is reloaded and the page says so.
- A number typed the French way in the search (`23 053 536,99`,
  `23.053.536,99`, `57,6 %`) shows the saved value it found, as its English
  spelling does.
- Searching a cell from the workbook graph overview (or selecting a cell outside
  the currently displayed overview group) exits overview mode into that cell's
  lineage neighborhood with depth controls enabled, clearing the pending
  loading overlay even when the cell has no indexed relationships. Clicking a
  cell already displayed inside an open overview group keeps the group and its
  breadcrumb trail while opening the inspector beside it.
- The graph toolbar precedes the canvas in tab order and its edges are no
  longer tab stops, so keyboard focus reaches search within three Tab presses.
  On phones, toolbar actions collapse to 44 px icon squares on one row leaving
  at least 120 px for search, the MiniMap is omitted on phones and on graphs of
  fewer than 15 nodes, and breadcrumb separators reach a 4.5:1 contrast.
- Library Search no longer refreshes its status twice while a file is attached
  to a scope.
- The Welcome screen has one filled button, above the fold, on a desktop and on
  a phone. The desktop showed only the one of the import form; a phone, none.

## [1.22.1] — 2026-12-11

### Changed

- CI runs every browser test at full speed and on pages slowed four times.
  Seven files and one test of an eighth never ran in CI: the test job, without
  Playwright, skips them, and two of the files carried the `ai` marker although
  they call no model. A page opened from a browser context of its own is
  slowed too, and `tests/test_check_gates.py` fails on a browser test left out of the job or
  marked `ai`. Tests that read a page after a fixed pause, or a request list
  that the connection check can interleave, wait for the state they read.
- Update React Flow to 13.0.3 and the build-only Vite dependency to 8.4.0,
  rebuild the offline graph bundle of `linexcel serve` and give its versions in
  `THIRD_PARTY_NOTICES.md`. Keep Dagre 3.1.3: Dependabot no longer proposes
  3.1.4, which lays out denser graphs differently.
- Lock the `formualizer` engine to `0.17.1`; the minimum stays `0.17.0`. Values
  the engine calculates change where 0.17.1 follows Excel more closely, among
  them: `TEXTJOIN` with its `ignore_empty` argument left out skips empty text;
  `EDATE` and `EOMONTH` outside Excel's date range return `#NUM!`; a number
  below `1E-18` in magnitude joined to text is written in scientific notation;
  imported defined names such as `S!$A$1:S!$A$3`, or calling `COUNTIF` or
  `TRANSPOSE`, evaluate instead of `#NAME?`; the 32,767-character text limit
  counts UTF-16 units, so an emoji counts twice; and a dense copy of a
  whole-column text result over the engine's text budget is `#NUM!`. Saved
  values are unchanged.

### Fixed

- The web application refuses a new workbook or reference whose name holds a
  character Windows cannot write in a file name (`<`, `>`, `"`, `|`, `?`, `*`),
  or DEL, as an invalid file name (400): Windows failed the write of such a
  reference with a server error. A workspace or backup that already holds such
  a name, from Linux or macOS, still backs up and restores. A workspace whose
  files could not all be written, or whose import could not be queued, no
  longer leaves its directory behind.
- The stored result of a task and the files of a resumed upload are read
  through the same directory guard as exports, reports and captures: a record
  or upload manifest naming a path outside its own directory is refused, and a
  restarted server drops such an upload instead of truncating the file it names.
- The searches of the Nodes and Graph tabs find a reference typed the way it
  reads: `Cross Refs!B15` without the quotes its sheet name needs,
  `Cross Refs!$B$15` with the `$` of a formula, in lower case, or only begun,
  such as `Cross Refs!B` while it is being typed. The cell such a reference
  names comes first, followed by what the search finds besides, such as a
  formula that writes `'Cross Refs'!B15`; a reference typed exactly as its id
  still finds its cell alone. The server reads the query of an indexed
  workbook as the page reads one of a workbook held in memory.
- A formula not analyzed within the import's time budget is explained once in
  the Nodes tab after its recalculation is refused, as in the Graph tab: the
  refusal no longer repeats the same explanation in a second banner, nor in
  its coverage and limits.
- Settings › Operation limits keeps a value when it is committed (the field
  left, Enter, Done, the dialog closed, a reset or a proposed budget), not at
  every keystroke: typing 999, above the maximum, over 25 minutes and pressing
  Escape gives back 25, not the 9 typed on the way. Operations receive the kept values, also one that starts while a
  field is being edited, and the budget line of the Diagnostics tab shows them,
  in Mio in French and MiB in English.
- In the graph, the arrow keys move a selected card without moving the camera
  as well; on another card or on the canvas they still move the camera. The
  relationship list beside the graph keeps the workbook's names, formulas and
  values as they are written: in English, a defined name called "Modifier" no
  longer reads "Change".
- Switching the interface language while an Excel presentation is open in the
  Data tab rewrites its status line, notices, selected cell, cell tooltips and
  the line saying where the data come from in the new language; the status and
  source lines stayed in the language they were drawn in.
- The two directions of a circular reference in the graph run apart for their
  whole length, also between cards at different heights and in the corridor
  around the cards, where they shared one stroke; they leave and reach the card
  border instead of stopping 4 px off it. On the stacked graph of a phone they
  no longer cross. A count is moved off a card it would cover, and on a phone
  two counts on links into the same card sit side by side in the gap above it
  instead of one being pushed into the corridor where the view may cut it.
- A graph is framed when it opens, also when React Flow becomes ready after
  the frame in which the graph asks for its framing. The view could stay at
  zoom 1 on the top left corner of the graph, with cards cut off or out of
  view: seen when the Graph tab opened on a cell selected in the Nodes tab, on
  a phone, and after a language switch in the library search.
- Restoring a backup on Windows no longer fails when a scanner or indexer
  still holds a file just written in the restored workspace: publishing the
  workspace waits up to two seconds for the file to be released, as deleting
  a task's scratch already did. A denied access that lasts, or any other
  failure, is still reported and publishes nothing.

## [1.22.0] — 2026-12-08

### Changed

- Raise the minimum and locked `formualizer` engine version to `0.17.0`.
  Range intersections (such as `=SUM(D2:D10 D5:D20)`), reversed ranges (such as
  `=SUM(A7:$A$5)` and `=SUM(B:A)`), iterative calculation seeding from saved
  values, legacy CSE arrays versus dynamic arrays (`XLDAPR`), `SUMPRODUCT`,
  typed comparisons, concatenation error propagation, `DATE`/`DAY`/`MONTH`/`YEAR`,
  `NORMDIST`, and chartsheet loading now run natively in the engine without
  Python compatibility callbacks or workbook ZIP rewrites.
- Load sparse indexed range inputs into the engine with `Workbook.set_cells`
  instead of chunked `set_values_batch` calls, keeping bulk input loading
  linear on large sheets.

### Fixed

- Preserve the workbook's `cycle_policy = "error"` setting when iterative
  calculation is disabled: setting `iterate_max_iterations` no longer silently
  re-enables iteration in `formualizer`.
- Convert literal integers outside IEEE-754's exact 53-bit range (`±2^53`) to
  `float` before passing them to `formualizer` during indexed evaluation,
  matching Excel's numeric representation and avoiding `ValueError`.
- Keep targeted analysis (`--target`) tracing through formula-defined names and
  dynamic-array anchors in one fixed point, marking open or over-budget ranges
  inside formula-defined names as incomplete traces instead of omitting inputs
  silently.
- Preserve decoded OOXML ST_Xstring escapes (such as `_x000A_` newlines) when
  restoring empty or whitespace-only text inputs, handle postfix `#` spill
  references, `LAMBDA` calls and `Cell:ScopedName` ranges during step
  decomposition, keep row-relative `Table[@Col]` adaptations when substituting
  external workbook links, expand 3D sheet spans containing escaped apostrophes
  or non-ASCII letters, and verify dynamic-array spill extents on sheets named
  `TRUE` or `FALSE`.

## [1.21.1] — 2026-11-30

### Changed

- The graph of the web application runs on React Flow 13.0.2. Framing, cards,
  links, colours and controls are where they were, on a desktop and on a phone,
  also when the system is in dark mode. Two things differ: a click on a card
  that moves the pointer by a pixel or two now selects it instead of doing
  nothing, and after an arrow key a screen reader hears the position the card
  reached, not the one it left.

### Fixed

- Keep active limits visible while editing invalid settings, explain formulas
  whose dependencies could not be analyzed before recalculation starts, and
  show the partial-import notice on the Graph tab on phones.
- Match the accessible neighborhood list to the graph's cards and links.
  Use neighborhood-specific zoom guidance, accept unquoted sheet names in
  cell searches, show readable cell addresses and clear the sheet picker for
  workbook-level names.
- Separate the arrows of circular dependencies in the workbook graph, and
  move a relationship count along its link when another link or another
  count would be drawn over it. Give the mobile sheet picker its own row
  and open the reader when a graph card is activated with Enter or Space.
- Correct the Diagnostics formula count, Data labels and French typography
  in the web application.

### Security

- The web application no longer hands out the cache key of an AI result. The
  key is derived from the provider's API key; it was part of every task the
  API returned and of every backup. It now stays on the server: responses and
  backups leave it out, and a key found in a restored archive is dropped.
  Cached AI results keep working, also after a restart. A backup made
  before this version still holds the keys in its manifest.
- Every path the web application builds from a value of a request (project,
  task, reference file, capture) goes through one function that refuses a
  path leaving its directory. The identifiers were already checked where they
  enter; no traversal was found.
- A workbook or reference named after a Windows device is refused in the
  forms the check missed: `NUL .xlsx`, `CONIN$.xlsx`, `COM0.xlsx`, `LPT¹.xlsx`.
  So is an extension that only matched through Unicode case folding
  (`book.xlſx`). The rule also applies to a restored backup and to an import
  from a path on the server. The check no longer uses a regular expression
  that could backtrack.
- `linexcel serve` hands a plain function to its HTTP server, so code scanning
  follows requests from the real entry point instead of from a test.

## [1.21.0] — 2026-11-22

### Added

- Describe each block of at least 10,000 saved values without formulas as a
  data region node, with its header names, a type per column, a fingerprint
  and a preview. A range that reads a region names it with the exact
  sub-range read, and the neighbourhood shows the link.
- Offer to reimport a workbook whose sheets were not all read within the
  import's time budget. Diagnostics says how long the sheets were read and
  how much of them was read, and proposes a reimport with an estimated
  budget, with a margin, at most 3600 s. On the public DGT election table,
  a budget of 600 s read 64 % of its only sheet in 356 s; the proposed 1200 s
  imported it completely in 580 s (measured with the earlier rule, which
  kept 60 % of the budget for reading; see "Publish an import whose formula
  analysis outlasts its time budget" below for the current rule).
- Set the default time budget of imports, graph constructions, sheet captures
  and reports with `linexcel serve --import-seconds N` (1 to 3600; default
  3600 s, as since 1.20.0). The **Long operations** field of the settings
  starts at that value, and each user can still choose their own. A budget
  that Diagnostics proposes goes in that field when you accept it.

### Fixed

- Label an import that published a partial index as partial in Operations and
  in the import form of `linexcel serve`, pointing to Diagnostics in French
  and English. Because project snapshots omit task results until loaded, both
  read as a completed import with "Workbook ready to explore." while
  Diagnostics reported a partial import. Complete imports read unchanged.
- Keep the outcome of an operation in `linexcel serve` when Windows still
  holds one of its files for a moment after it stops. The operation ended as
  `persistence_error` with a sharing violation, whatever had happened to it:
  an import stopped by the storage quota lost its message that way. The
  cleanup now waits up to two seconds for the file.
- Translate the calculation status beside "Linexcel result" in the node
  card: a refused calculation read "Linexcel result · Non pris en charge" in
  the English interface.
- Show a cell read only through a range as used. In the graph of
  `linexcel serve`, `C5` read by `=SUM(C2:C11)` had no neighbour; it now links
  to the range `C2:C11`, labelled as range membership, and through it to the
  formula. A range lists its member cells. The neighbourhood stays bounded and
  says when cells were left out.
- Keep every other reference of a formula when one cannot be resolved.
  `=B!A1+A:B!A1+C!A2` kept only `B!A1` under "Formula tokenization failed"; it
  now keeps `B!A1` and `C!A2`, and the diagnostic names `A:B!A1` with the real
  reason. Calculation of such a formula is still refused.
- Calculate `LET` and `LAMBDA` formulas in `linexcel serve`, including the
  `_xlfn.LET(_xlpm.x,…)` spelling Excel saves. Their variable names no longer
  appear as unresolved references. A name that is neither bound nor defined
  is still refused.
- Import a workbook whose styles part is damaged, or whose defined name has an
  invalid `localSheetId`, instead of failing the whole import. The workbook is
  marked partial with a diagnostic naming the part or the name. With unreadable
  styles, the saved value of every styled cell is unknown rather than guessed;
  a formula reading the skipped name is refused. A negative `localSheetId` no
  longer scopes a name to the last sheet.
- Refuse, with a named reason, to calculate an ordinary formula that reads a
  multi-cell reference where Excel applies implicit intersection, such as
  `=A1:A5*10` or `=SUM(A1:A3*2)` in a cell without array-formula metadata. The
  engine evaluates these as arrays, and the result was shown as a difference
  from the saved value. A result equal to the saved value is still shown. The
  Excel semantics themselves are not implemented yet.
- Calculate formulas over large tables faster in `linexcel serve`. The values
  of a range now reach the calculation engine in blocks of rows instead of
  one cell at a time. On a 20 MB workbook, a `SUMIFS` over four ledger
  columns of 250,000 rows took 164 s and now takes 57 s, with the same value.
- Remove a fixed delay from every calculation of a large workbook. Reading
  the inputs of a calculation went through the whole workbook index: on a
  workbook of 2.7 million cells, a small calculation took 3.7 s and now takes
  0.04 s. Selecting a cell calculates it, so this delay was paid on every
  click.
- Show a cell's neighbourhood in the graph faster on Windows: 0.6–1 s before,
  0.02–0.16 s now on the public TAG and ATB models. Each read of the workbook
  index used to lock and unlock the file.
- Mark the import partial when the workbook declares a shared-string or
  styles part that the file does not contain. It used to be reported as
  complete, although every text cell, or every styled value, was unreadable.
  The Diagnostics tab names the missing part; the cells stay unknown, never
  empty, and the Excel presentation shows them as unknown (∅) instead of
  blank cells.
- Say that no index was published after an import that the storage quota
  stopped. The Nodes, Graph, Diagnostics and Data tabs suggested a refresh,
  and Diagnostics said "Import complete". The message of the quota itself
  came with 1.20.0.
- Say why the Excel presentation of a sheet cannot be shown when its part is
  missing from the file or the import read it only partly, instead of
  "Feuille introuvable" and without advising a retry that cannot help; on a
  phone the reason is no longer hidden in the collapsed data options. Import
  diagnostics in the Diagnostics tab get advice about the file instead of the
  advice about formulas.
- Name the phase of a running operation in words in Operations, for example
  "Graph construction" instead of `build_graph`.
- Show the Excel presentation of workbooks whose styles part is very large.
  Every sheet of the public DfT TAG data book was refused because its 7 MB
  of named styles exceeded a 4 MiB cap; the styles are now read as a stream,
  still bounded by the number of styles kept.

### Changed

- Store literal values in per-sheet grids: index schema 5. **Projects
  imported by an earlier version must be reimported**; they say so and keep
  their workbook, and their old index is deleted only when you launch the
  reimport. Calculations read their inputs from the grid. Every cell
  reads back as before, except that the XML spelling of a stored literal
  (`rawXmlValue`) is no longer kept: its provenance is its sheet plus the
  value. In the Data tab, `raw_xml_value` is empty for those cells.
  On the public corpus, the index of the DGT election table (103 MB, 18
  million values) takes 92 MB instead of 10,969 MB and imports in 569 s
  instead of 1,310 s; the ONS population tables take 26 MB instead of
  6,717 MB (321 s instead of 733 s); the generated fpna model 357 MB instead
  of 2,022 MB (188 s instead of 265 s), where `Forecast!D2` is calculated in
  6.6 s instead of 57 s and `Summary!B2` in 1.5 s instead of 16 s. Models
  made mostly of formulas gain less: ATB 369 MB instead of 454 MB, TAG
  139 MB instead of 169 MB. Searching the node list compares each stored
  value in Python instead of SQLite, so it stays slower than with schema 4:
  on fpna a search for "EUR" takes about 3.8 s instead of 1.8 to 2.2 s, and
  a search with no match about 3.8 s instead of 3.5 to 3.7 s (see the next
  entry).
- Search the node list with less work per literal cell. A query without a
  digit is tested against a cell's address once per sheet and column, ASCII
  text is folded with `str.lower`, and a text value is compared directly.
  The results are unchanged: same totals, pages and values on 21 searches of
  the fpna model, and the case folding still matches SQLite's `LIKE`. On fpna
  (2.7 million cells), best of 9 searches each, alternated with the previous
  code: "EUR" 3.79 s instead of 5.55 s, "acc" 3.78 s instead of 5.56 s,
  "2024-03" 3.61 s instead of 4.24 s, "12.5" 3.58 s instead of 4.22 s, no
  match 3.75 s instead of 4.37 s.
- Publish the sheets an import reads within its time budget and the storage
  quota. An import stopped there published nothing; the sheet in progress and
  the following ones are now marked "Sheet not imported" with the reason, and
  a formula reading them is refused rather than calculated on absent cells.
- Publish an import whose formula analysis outlasts its time budget. The
  budget was checked only while sheets were read; on ATB, a model of
  233,000 formulas (reading 29 s, dependencies 93 s), budgets of 25, 60 and
  120 s timed out and published nothing. Reading now stops as soon as the
  time left does not cover the analysis at its fastest (0.30 ms a formula,
  no margin) of the formulas of the sheets read whole, instead of at a fixed 60 %
  of the budget, so a sheet of values alone may use most of the budget. The
  sheet being read does not count its own formulas: a sheet that can be
  read is published with its values, its formulas analyzed as far as time
  allows, instead of being rolled back. The analysis checks the
  deadline before each formula: the formulas it did not reach keep "Formula
  not analyzed", their sheets are published as partial for the time budget
  with the count left, every value is kept, and a calculation reaching such a
  formula is refused. Data regions are described only when their predicted
  time fits ("Data regions skipped: budget"). The end of the budget is
  kept for links, VBA, counts and publication: 5 s, or 20 µs a formula read
  when more (20 s for a million formulas: that end grows by about 7.5 µs a
  formula, and a generated million-formula import cut by the analysis
  safety net timed out with 5 s) (measured on the corpus: 0.07
  to 0.40 s after the last phase, 1.2 to 2.2 s with the worker's start and
  exit). Measured through serve on 17 November: ATB at 25 s published 6
  complete sheets, 2 partial (14,036 formulas not analyzed) and proposed
  180 s, which imported it completely in 127 s; at 60 s and 120 s it
  published partial indexes using the budget to within 3.5 s and 2.9 s; at
  180 s it was complete in 129 s (151 s before this step). The DGT election
  table imported completely in 520 s at 600 s, its regions skipped; the
  generated fpna model completely in 209 s. No task timed out. A first
  reserve, 1.25 x 0.65 ms a formula, had left 29 to 40 % of ATB's budget
  unused and its proposed 180 s short of a complete import.
- Propose a reimport budget that counts the whole import. It extrapolated
  the reading alone; it now adds the analysis of every formula and the
  regions, at the rates measured on the import when enough work was done to
  measure them, else at cautious rates, and Diagnostics says "Uncertain
  estimate" when less than 20 % was read or an unmeasured rate weighs more
  than a quarter. The proposal is never less than what the reimport's own
  reading check needs to read every sheet: on the energy model, the 180 s
  proposed after 25 s, counting the analysis at the rate measured but not
  the reading reserve, still stopped reading. Each index records its phase
  times and counts (`importTimings`).
- Say what an import that still ran out of time published. A step that
  cannot be stopped (links, VBA, publication) can still exceed the budget;
  since 1.20.0 the error named the time limit and its setting. It now also
  says that no new index was published and whether the previous one remains
  available. It proposes twice the budget, or the longest duration when
  twice would pass it, saying that this is not an estimate; Diagnostics
  offers the reimport. At the longest duration it proposes none.
- Say that a partial import's lists of uses may be incomplete. A formula not
  imported or not analyzed is missing from the uses of the cells it reads;
  the partial import banner now says so, and the node list and the Data tab
  say that the import is partial, as the graph already did. The node card
  says it under the list of uses, and the graph's notice below the
  dependents it draws (hidden at phone width by the graph package).
  Diagnostics names the budget that stopped the reading, the analysis or
  the regions, and after a timeout says that the sheets it lists are those
  of the previous index.
- Prepare the Data tab's browsing copy in the background. The first opening
  of the tab copied the whole workbook inside the request and blocked every
  other request meanwhile: 75 s on the public ATB model; the copy of a 50 MB
  table takes 12 minutes. The tab now says that the view is being prepared, the
  operation appears in Operations, and the view opens by itself when it is
  ready. If the preparation fails, for example on the storage quota, the tab
  says why and Refresh data starts it again; when storage is already full, the
  tab says that the preparation could not start. Cancelling the preparation
  in Operations is shown as a cancel, not as a failure.

- Accept a duration from one second in the **Long operations** field of the
  settings. It started at one minute in 1.20.0. An import with a short
  duration publishes what it read, and a duration that Diagnostics proposes
  can be under a minute. Zero is refused.
- Update Dagre to 3.1.3 and the build-only Vite dependency to 8.3.8, and
  rebuild the offline graph bundle of `linexcel serve`. The graph looks the
  same. Dagre 3 alone drew the sources of a cell last to first, `Errors!B12`
  reading B8 down to B2: the layout now keeps cards that share their links
  in the order the server gives those links, whatever the library chooses.
  `THIRD_PARTY_NOTICES.md` gives the bundled versions.

### Documentation

- Update [Open a large workbook in the web application](https://auspect.github.io/linexcel/guide/large-workbooks/)
  for the per-sheet grids: the indexes of the 6, 20, 50 and 89 MB workbooks
  take 134 MiB to 1.1 GiB, where 1.20.0 took 161 MiB to 8.2 GiB, and import
  in 1 min 11 s to 13 min 42 s, where 1.20.0 took 1 min 10 s to 21 min 6 s. The page
  also covers `--import-seconds`, what an import that runs out of time
  publishes, and the reimport that a workspace of an earlier version asks
  for. Two README sentences still gave the limits of 1.19: 600 seconds for
  an import and 512 MiB of memory for an operation.
- Measure import, calculation and the Data tab of `linexcel serve` on large
  public workbooks, and what happens with damaged ones, in
  `docs/reading_resilience_data_node.md`. A 103 MB data table takes 22 minutes
  to import and an 11 GB index; the first opening of the Data tab blocks every
  other request while it copies the workbook. The note inventories every
  reading cap, separates protections against hostile files from convenience
  limits, and proposes replacements. No limit or behaviour changes in this
  release.
- Add an isolated data node prototype under `prototypes/data_node/`, outside
  the package: one node per formula-free table, with its headers, column
  types, number formats and fingerprint, stored 60 to 260 times smaller than
  today's per-cell index, and formulas pointing to the sub-range they read.

## [1.20.0] — 2026-11-21

### Added

- Show the disk space that the workspaces of `linexcel serve` use, and the
  space the server may use, under the workspace list: "Local storage · 2.3 GB
  of 148 GB". The line follows imports and deletions without a reload.
- Gather the settings of `linexcel serve` in one **Settings** dialog, opened
  from the bottom of the sidebar: operation limits, AI documentation, backup
  and recovery, and feature availability. The sidebar keeps the workspaces and
  the import form. On a phone the dialog fills the screen.
- Show the limits that apply above the **Import** button, for example
  "Limits: 60 min · 120 s · 7.5 GB", with **Change** beside them. The limits
  read in minutes, seconds and GB instead of seconds and MiB, and **Restore
  recommended values** puts the server's values back.

### Changed

- Set the memory and disk limits of `linexcel serve` from the machine when
  `--memory-mb` or `--max-storage-mb` is absent. Memory is half of the physical
  memory in whole GiB, and at least 2,048 MiB. Disk space is what the data
  directory already uses plus the free space of its disk, minus a reserve of
  10% of the disk and at most 10 GiB. Both limits were 2,048 MiB on every
  machine. A 20 MB workbook, whose index takes 1.9 GiB, failed after four
  minutes when the data directory already held another workspace. On a
  machine with 31 GiB of memory and 158 GiB of free disk space, the limits
  are now 15,360 MiB of memory and 148 GiB of disk space. The server prints
  them under its address. `linexcel doctor` uses the same disk limit, and
  `create_app()` keeps the values its host passes.
- Give imports, graph constructions, sheet captures and investigation reports
  60 minutes by default in `linexcel serve`, instead of 10 minutes, and
  2 minutes for captures. A 50 MB workbook took 11 minutes to import and was
  stopped at 10. A targeted calculation keeps 120 seconds. The default memory
  of one operation is the server memory divided by the number of workers,
  instead of 1,024 MiB. A request that names no budget gets the same values;
  it got 512 MiB.
- Run the same checks in CI and in the commit hook, through
  `scripts/check.py`, and run CI on every pull request whatever its base
  branch. CI also runs the exhaustive range-lineage check of
  `.agents/skills/check-group-precedents`. The capture hooks run on every
  commit instead of matching a list of files that had left out the frontend
  bundle.

### Fixed

- Name the limit that stopped an operation in `linexcel serve`. The
  **Operations** tab showed the bare codes `storage_limit` and `timeout`. It
  now shows the value of the limit and the setting or launch option that
  raises it, in French and English. The memory message was French in the
  English interface. An import over the size limit now names its limit and
  `--max-upload-mb`. A backup, a restore or a data view refused for lack of
  space names the quota and `--max-storage-mb`. A failed capture is shown as
  an error in the **Captures** tab.
- Report sheet captures stopped by the memory limit on Windows as a memory
  limit. LibreOffice stopped by the 1,024 MiB limit while rendering a 6 MB
  workbook was shown as "LibreOffice failed with exit code 3221225725
  (0xC00000FD) … Native stack overflow". The task now ends as `memory_limit`
  whatever the exit code of the renderer, and records the peak memory of the
  worker and its child processes as `memoryPeakMiB`.
- Check the disk quota at most once per second while an operation runs, and
  less often when one pass is slow. The server read the size of every file of
  the data directory twenty times per second. One pass took 0.9 s with 2,500
  files.
- Show the connection status in the chosen language as soon as the language
  changes. It kept the previous language until the next refresh, two seconds
  later.

### Documentation

- Add [Open a large workbook in the web application](https://auspect.github.io/linexcel/guide/large-workbooks/):
  what an import of 6, 20, 50 and 89 MB costs in time, disk space and memory, the
  default limits, the message of each limit and the option that raises it.

## [1.19.4] — 2026-11-19

### Fixed

- Link a formula to the cells of a range written with the higher column first
  in `linexcel analyze`. `=SUM(B5:A7)` had no precedent in the graph, and its
  decomposition reported a range of zero cells. It now links to `A5:B7`. A
  group of formulas copied from such a range (`=SUM(B$2:A$3)` filled right)
  lost the outer column on each side and now links to all of them. Excel
  reorders the ends of a range itself when a formula is entered or filled, so
  this entry and the next concern workbooks written by other tools.
- Link a group of copied formulas to every cell its formulas read when one end
  of a range is anchored with `$` and the other end moves past it. Ten rows
  holding `=SUM(A1:$A$5)` to `=SUM(A10:$A$5)` linked their group to `A1:A5`
  only, and `A6:A10` were missing from the lineage. The same happened across
  columns. The group now links to the smallest range that holds what its
  formulas read.
- Keep a cell selected in the local application (`linexcel serve`) when the
  user selects it while the workbook overview is still loading, as happens
  right after an import. The overview used to replace the selection when it
  arrived, so the reader closed and no calculation was shown. Selecting a cell
  or choosing a sheet now cancels the pending overview, and its task stays
  listed in Operations. Opening the Graph tab with a cell already selected no
  longer loads the overview on its own. The Overview button still does.
- Show English text where the English interface of the local application
  still showed French: the status of a node that has no calculation yet
  (`À la sélection`), the source of a value in a dependency card (`Inconnue`,
  `Entrée du classeur`, `Cellule vide`, `Recalcul ciblé`), the words of the
  hidden-location notice (`feuille`, `ligne`, `colonne`), the active limits
  line of the Diagnostics tab, and thirteen other labels, placeholders and
  notices.

## [1.19.3] — 2026-11-18

### Changed

- Building from source requires hatchling 1.33.0 or later, and the `docs`
  extra requires mkdocstrings 1.0.8 or later.

### Fixed

- Follow declared table references in the dependency graph of
  `linexcel analyze`. `=SUM(SalesTable[Revenue])` had a single unresolved node
  named after the reference as its only precedent, although its value was
  calculated; it now links to the cells of the column. A formula copied down a
  table column is one group in the graph: it links to the rows its cells read
  in each column it names, as one range when those rows form more than eight
  separate runs. A targeted analysis (`--target`) goes up through such a
  reference to the cells the table holds, when it traced them. A reference
  stays an unresolved node, as before, when the table resolver refuses it,
  when it takes part in a range operator (`Table[Jan]:Table[Mar]`,
  `INDEX(Table[Jan],1):INDEX(Table[Mar],3)`), and when none of the cells it
  reads is on the graph: a table without cells, or cells a targeted analysis
  did not trace.

## [1.19.2] — 2026-11-13

### Fixed

- Use absolute documentation and repository links in the README so they also
  work in the PyPI project description. Add a direct documentation link to the
  package metadata.
- Generate signed PyPI publish attestations for both the wheel and source
  distribution using the release workflow's trusted publishing identity.
  Earlier uploaded files retain their original provenance status.
- Include the third-party notices in license metadata, replace the deprecated
  license classifier with SPDX metadata, and add issue, changelog and security
  links. Shorten the package summary and use workbook-focused search keywords.
- Declare the bundled JavaScript licenses in the distribution's SPDX expression
  and complete the corresponding notices, including the Apache-licensed SVD
  helper embedded in the standalone viewer's layout library.
- Refresh the Python lockfile, including security fixes in certifi, setuptools
  and urllib3. Keep formualizer 0.14.0, the latest released engine, and add
  a versioned regression for its known copied-COUNTIF literal-criteria issue.
- Update React and React DOM to 19.3.1 and React Flow to 12.12.1, rebuild the
  bundled graph, and update its third-party notices and screenshots. Add weekly
  Dependabot checks for the frontend dependencies.

## [1.19.1] — 2026-11-11

### Fixed

- Float the graph options below their button on screens wider than a phone.
  Inside the toolbar row the open panel made the toolbar some 390 px tall and
  covered the top of the graph. **Focus center** then fitted the selection into
  the little space left and showed a tiny cluster.
- Say what a range card holds, such as "40 cells · no value of its own", where
  it read "Not available" beside a calculation that had succeeded. A formula
  whose result was not saved in the file reads "No saved value".
- Show each occurrence's saved value beside its address in search results, so
  the number a label points to is visible without opening it. **Show next
  page** is hidden when every occurrence is already listed.
- List twelve member cells on a collapsed workbook card of a lineage, then a
  count, where it listed all of them. A range address no longer repeats its
  sheet name, as in `Ledger!Ledger!$H$6:$H$45`.
- Say beside a proposed answer when the model's search was partial: the cited
  cells are reread by linexcel, but other relevant cells may exist. The last
  line of the trace adds that its verdict is about the model's search.
  "Verified" above an answer and "search incomplete" at the end of its trace
  read as a contradiction.
- Mark the result of a calculation on formula cells as coming from saved
  values, not recalculated, on the result line itself.
- Show a question's total time in the trace footer, with its steps and tokens.

## [1.19.0] — 2026-11-11

### Changed

- Show each AI proposal's source graph beside its cells: directed dependencies,
  saved values, formulas, provenance and stop boundaries are recomputed by
  linexcel. New calculations include a versioned server-authored Python recipe,
  operand snapshots and a code digest; the model cannot supply result numbers
  or executable code.
- Freeze questions to a user-selected workbook/revision or exact filenames
  named in the question. A missing, duplicate or conflicting name requires a
  selection before any model request. Once a source is selected, a name absent
  from the library, such as an external link target, is only text and never
  widens the selection. Short run-local cell IDs let the model refer to
  evidence without recopying canonical revision handles.
- Open library search directly in its query field, with scope, object types and
  temporary attachments under **Advanced search**. The collapsed summary keeps
  the selected scope visible. An explicit **Back to workbook** button and Escape
  return to the previous workbook view without losing its selected tab.
- Show **Ask AI a question** beside direct search only when an AI provider is
  configured. It carries the query into an editable question without sending it,
  explains the bounded evidence tools, and provides a clear return to search.
  Direct search continues to work without AI.
- Give library questions their own cumulative token allowance,
  `linexcel serve --ai-question-token-budget` (default 64,000). The 16,000-token
  documentation budget no longer applies to questions. Every tool step resends
  the history, so in a real-user trial that budget stopped four of eight
  questions without an answer after three to seven steps.
- Send the question model a compact view of each tool result: cell identity,
  labels, saved value, formula and stop reasons, at most 24 KiB. Revision
  hashes, XML provenance, per-sheet catalog coverage and the folder an external
  link had on its author's machine no longer leave the server. A lineage is cut
  to its 60 nearest cells for the model and the trace says so. The answer shown
  to the reader is still reread in full. In a trial with `gpt-6.1-terra`, the
  same questions that used 30,000 to 105,000 tokens without an answer were
  answered with 7,000 to 27,000.
- Let the model correct a misnamed sheet, a range over 25 cells or a proposal
  that cites a range instead of cells. It receives a fixed code and hint, up to
  three times, and the trace shows each refused call. Any other invalid call
  still ends the search at once.
- While a question runs, show the elapsed time and what it waits for: the
  model's first response or the latest tool step. When a search stops on a
  token, step, time or result limit, name that limit and state that this does
  not prove absence.
- Format displayed numbers to Excel's 15 significant digits, so a saved
  `6600.000000000001` reads as `6600`. Exports and calculation receipts keep
  the stored value.
- Lock formualizer 0.14.0. A saved dynamic-array spill is now recalculated,
  where 0.13.0 read it back as `#SPILL!` and linexcel kept the saved value. The
  declared minimum stays 0.10.1.

### Fixed

- Keep a verified answer whatever the size of its lineage. The reread cells
  and lineage were counted against the 512 KiB budget of model-facing results,
  so an answer citing two cells with long lineages was discarded as "result
  size limit" after the model had found it.
- Do not send a request that would exceed the question's token allowance. The
  estimate counted words and missed JSON by a factor of three or more; one
  request of 102,000 tokens passed a 64,000-token allowance. Requests are now
  estimated from their size and from the provider's previous count.
- Show the consent step at once after a large import. Preparing a question
  waited for the library's search index rebuild, up to two minutes with no
  explanation. A submitted question now waits for that rebuild before its time
  allowance starts, and says so.
- Find a saved number by the value the sheet displays. `6600` finds a cell
  saved as `6600.000000000001`, and `967.5` or `967,5` finds `967.538`: a number
  matches the saved values that round to it at the decimals typed. Thousands
  separators are accepted. Numbers without an indexed label are found too, read
  from the workbooks and listed without a label; in a wide statistical table
  that is most of them. Search required exact equality on labelled numbers and
  reported a complete search with no result.
- Find a cell by its address. `B5` or `Synthèse!B5` lists that cell when no
  text matches the query, so labels such as `Q4` are still searched as text.
- Name the sheet groups of a large workbook's overview by their sheets. A sheet
  called `CO2` or `TAG1` was read as a cell coordinate, so a group of 32 sheets
  was titled `CO2 … CO2`. Cards now read "Sheet group, A to Z", the notice says
  that sheets are grouped alphabetically, and sheetless objects read "No sheet"
  rather than `∅`. Existing overviews are rebuilt on first use.
- Keep the data grid and its horizontal scrollbar inside the panel that scrolls
  them. In an 824 × 768 window the grid was taller than its panel, so its
  scrollbar and its first rows were never on screen together.
- Show the graph's loading message in the middle of the canvas. At the top it
  covered the cell search and the sheet picker for as long as a large workbook
  was loading.
- Say what would let an answer's lineage continue past an external workbook:
  the named file must be imported and be among the question's sources.
- Translate a sheet's hidden state in static reports, where a French report
  read `Visibilité: hidden`, and use each language's label separator.
- Select every workbook a question names, including one followed by the full
  stop that ends the sentence. "… via consolidation.xlsx jusqu’à budget.xlsx."
  froze two of the three files, so the lineage stopped one workbook short.
- Say, above an answer that cites formula cells, that their values are those
  saved in the file and that Excel may show others after recalculating.
- Return a clear conflict that names the workbook when a question targets one
  whose import is still writing its index. The server answered with an internal
  error.
- Accept questions that name a reference attached to a workbook in scope, or an
  external link target it declares, such as `consolidation.xlsx` behind
  `rapport.xlsx`. Those names were rejected as missing workbooks even though
  lineage reaches them. They remain text and never select a source.
- Lead an answer with its lineage limits, such as an external workbook that
  could not be found or a cache-only value, instead of "lineage verified"
  above evidence that contradicted it.
- Open the selected cell's neighbourhood from **See in graph**. When the
  workbook overview was showing, it collapsed the precedents into
  "Rest of workbook".
- Leave search with Escape after a click on plain text moved focus to the page,
  and translate server messages in the English search and question views. The
  workspace retention line now follows a change of interface language, and
  French labels in the search and question views take a space before a colon.
- Show the remote AI consent step right below the question and move focus to
  it, without selecting its Allow button. It appeared below the help text,
  often out of view, while the search button was already disabled.
- Keep the graph legend clear of the zoom controls and minimap. On a narrow
  canvas it hid the zoom-out and fit buttons. The workbook graph notice now
  uses singular forms for one node, link or group.
- Distinguish a source reference invented or altered by the question model from
  a changed workbook or scope. Unissued references still stop the question
  without a proposal; the trace explains the invalid model reference and the
  evidence instructions require handles to be copied exactly.

### Documentation

- Add a formualizer skill for coding agents in `.agents/skills/formualizer/`.
  A belief about the engine is written down and checked against the installed
  version, its type stubs, the upstream changelog and a probe before it
  justifies code or a workaround. Its inventory script lists the engine APIs
  linexcel does not use and the comments that assert an engine limit. Its first
  use corrected a comment about saved dynamic-array spills and led to the
  0.14.0 lock.
- Record the November 2026 trial of library questions with `gpt-6.1-terra`,
  one run per question, in the question-model notes.

## [1.18.1] — 2026-11-10

### Fixed

- Stop listing false downstream readers. A local range reached through one member
  no longer pulls in the readers of its other cells, while a selected range still
  finds every overlapping reader.
- Show saved legacy-array and dynamic-spill values in worksheet presentation,
  source-data grids and exports, where they appeared blank, with cache provenance.
  Nothing is recalculated.
- Connect a blank member of a declared array to its anchor without expanding huge
  outputs. Overlapping array declarations now report unresolved ownership and keep
  their saved values, including in graph views of existing indexes.
- Follow the external book's declared relationship when Excel writes alternate URLs,
  match HTTP(S) links by URL path and keep the original Target. Conflicting
  relationship IDs stay unresolved rather than guessed.
- Make the workspace menu usable from the search view: it opened hidden and froze
  the page at mobile width.
- Stop the trace summary covering mobile filters, size the search view under the
  actual header, and correct the mobile graph's edge label and minimap.
- Name each search limit, use correct French and English singular and plural counts,
  stop marking every overview card as selected, and tolerate an unidentified
  revision in the trace.

### Documentation

- Record the trials with workbooks authored in real Excel, and what they leave
  unproven: shared external formulas and live cloud links.

### Security

- Update the build-only Vite dependency to 7.3.8, clearing `npm audit`. The fixed
  advisories concern Vite's development server, which is not part of a Python
  installation. The offline React Flow bundle is rebuilt with this version.

## [1.18.0] — 2026-11-09

### Added

- Search every loaded workbook without a model: `linexcel library` commands, a
  library API and a French-first "Rechercher" view. Results give value,
  provenance, formula and source-attributed labels. Each workbook revision is
  identified by project and content SHA-256, so same-name files stay distinct.
  Catalog budgets are named and reported: a capped or partial search says so,
  and no hit never means absent. Numeric lookup covers labelled cells only.
- Follow lineage across loaded workbooks, upstream and downstream. External A1
  cells and ranges resolve by unique file name or by a durable user pin; cached
  values are diagnostics and never identify a workbook. Each result states where
  the trail stops and why (valid origin, missing or ambiguous workbook,
  unsupported reference, macro, Power Query, cycle, budget), and downstream
  results disclose possible unresolved readers. External names, structured
  references, whole rows or columns, 3-D and dynamic references stop at a typed
  boundary. Link fixtures are generated OOXML: no Excel-authored external-link
  file has been tested yet.
- Show that lineage on a graph grouped by workbook revision, with stop reasons,
  accessible evidence outside the canvas, a trace that is always reachable, link
  pinning, and files attached for one search that join the library only when
  kept. Temporary attachments expire after 24 hours.
- Ask optional questions over the same evidence. A separate tool-calling provider
  has bounded read-only tools, re-authorized on every call. The model only points
  at cells returned during that run; the server re-reads values and computes the
  lineage, and shows a proposed answer whose relevance is left to confirm. When
  nothing is found, only the trace is shown. Calculations are typed operations
  over named cells. Remote models need single-use consent for each question,
  bound to the disclosed endpoint and model. Search and lineage work with no
  model configured.
- Export question traces to a user-run local Phoenix with the optional `tracing`
  extra: no question or workbook content, loopback only unless explicitly
  allowed, and a collector failure cannot fail a question.
- Attach deterministic, source-attributed row, column, table and defined-name
  labels to node evidence, independent of any model.
- Add user guides for library search, cross-workbook lineage, questions and local
  question models.

### Changed

- Rebuild the dashboard graph on an offline React Flow bundle, with a workbook
  overview that drills from sheets to formula groups to cells, a minimap and an
  accessible relationship list. Python installations need neither Node nor a CDN.
- Use the full screen width, with a collapsible sidebar and a graph focus mode.
- Show a formula's decomposition automatically when a node is opened, reusing
  completed results and dropping superseded requests.
- Give each kind of control its own look in one visual system, with bottom-sheet
  graph options and 44px controls on phones.

### Fixed

- Work with models that reject `temperature` or `max_tokens`, such as GPT-6, by
  retrying only when an HTTP 400 names the parameter. Receipts record the
  parameters actually sent.

### Security

- Refuse HTTP redirects on documentation, vision and question requests. A local
  endpoint could otherwise have forwarded workbook content to a remote host.

## [1.17.1] — 2026-11-07

### Fixed

- Compare complete Excel dates, times and elapsed durations with an absolute
  0.5 ms cache-rounding tolerance across analysis, targeted recalculation and
  corpus validation. Preserve negative dates, both workbook calendars,
  midnight rollover and Excel's fictitious February 29, 1900; real time and
  day differences remain visible in verdicts and warnings.
- Preserve temporal caches through both readers, including ISO dates with
  General format, quoted or escaped elapsed-time literals, and serials outside
  Python's calendar or duration range. Large durations no longer gain a second
  during fallback conversion; recovered numeric durations retain temporal
  comparison precision instead of hiding second-level differences.
- Compare large fractional duration caches without converting their whole-day
  components to seconds, avoiding false discrepancies from lost precision.
  Restore Calamine duration fractions from OOXML too, preserving milliseconds
  near the duration limits consistently with the fallback reader.
- Recover from a Calamine Rust panic by falling back to openpyxl. Cache
  retention limits and real Excel errors remain intact; keyboard interrupts,
  process exits and asynchronous cancellation still propagate. Reader fallback
  is reported, although upstream panic and conversion diagnostics can still
  appear on stderr after successful recovery.
- Keep result and cache types through report serialization, including uncached
  results. Literal text no longer agrees with dates, times, durations,
  non-finite numbers or spreadsheet errors solely because they display alike;
  NaN remains unequal to itself. Report verdicts agree with analysis warnings.
- Distinguish changed digits from regional number formatting in text. Identifiers,
  versions, paths, Unicode marks and joiners, arithmetic/comparison connectors
  and literal `#` positions remain significant. Standalone amounts and mixed
  amount lists retain formatting tolerance beside unchanged identifiers;
  ambiguous digit grouping is compared conservatively.
- Display consistent dates and times, including milliseconds and calendar
  rollover, in graph annotations, detail cards and source-range samples.
  Elapsed formats retain numeric day values without invented calendar dates;
  richer elapsed-time display remains limited.
- Scope grouped verdicts to cells actually compared, distinguishing compared,
  displayed and total counts in all nine languages. File-only and uncached
  samples no longer imply verification of an entire group.
- Render one value card and comparison verdict for formula-bearing defined-name
  nodes supplied to the viewer, preserving their formula and targets. Standard
  workbook analysis does not currently emit these formula-bearing name nodes.
- Refresh README viewer screenshots from the validated synthetic workbook.
- Exclude local gnhf run logs and validation artifacts explicitly from source
  distributions, including when they are present in the release checkout.
- Honor expired web-task deadlines and pending cancellation before sampling
  worker memory; live-budget supervision errors still stop the worker.
  Recheck termination after the child exits during sampling or the final wait,
  so completed results cannot bypass an expired deadline.
- Avoid returning Cytoscape collections from browser-test click dispatches.
  Assertions retain their coverage without costly object serialization and
  intermittent browser failures.

### Changed

- Validate both generated workbooks in all nine report languages by default.
  Browser regressions cover group verdicts, provenance and temporal display
  at desktop and mobile widths; AI documentation and vision remain optional.
- Share ordinary numeric comparison tolerance between full analysis, targeted
  recalculation and corpus validation, including dependency results.
- Refresh the locked Python toolchain and optional dependencies, including
  Pillow 13, Playwright 1.64.1 and MkDocs Material 9.8.0.
- Update the locked Formualizer engine to 0.13.0 while retaining linexcel's
  bounded external readings and their provenance. Supplied reference files
  take precedence over link caches; unavailable inputs and their dependents
  retain file caches rather than claiming error-guard fallback results.
  Dynamic reference provenance remains unverified when external inputs are
  present; targeted runs do not read additional named reference files to
  compensate for an incomplete dynamic closure.
- Keep chartsheet omission diagnostics accurate for both older readers that
  reject chartsheets and newer readers that accept them.

## [1.17.0] — 2026-11-02

### Added

- Retain standalone local projects until explicit deletion by default, with a
  durable local identity, expiring single-use browser links and explicit legacy
  workspace recovery. Add `session-link` and `doctor` commands.
- Download and restore versioned workspace archives with verified inventories,
  source hashes, fresh project identities and index reconstruction. Retained
  task results remain historical after restoration.
- Export selected investigations as static offline HTML, including source
  formulas, saved/calculated values, dated documentation, bounded relationships
  and selected captures. Essential content works without JavaScript.
- Version the JSON export envelope and include implementation fingerprints in
  repeatable capacity measurements using actually populated workbooks.
- Exercise installed wheel and sdist distributions through import, targeted
  calculation and both export formats; extend CI to Python 3.14 and macOS.
- Add a reproducible synthetic native Excel comparison bundle with Windows
  execution, typed result receipts and bounded comparisons. Native execution
  remains a separate validation requirement.
- Extend indexed calculation with bounded source table/name/3D resolution,
  supplied external formula closures, visibility aggregates, declared array
  regions, checked dynamic references and convergent source-enabled iteration.
  Record replayable UTC/random context and a versioned capability registry
  distinguishing tested subsets from native Excel certification.

### Fixed

- Start isolated analysis and application workers on macOS without applying a
  virtual-address limit below the interpreter's existing reservations. Supervise
  process-group resident memory from the parent, terminate over-budget workers
  and their descendants, and report the sampled limit and observed peak honestly.
  Keep Linux address-space caps and Windows Job limits in place.
- Compare stable report content separately from memory telemetry in platform
  tests, isolate mocked oracle commands from system diagnostics, and wait for
  completed graph-sheet selection before checking browser fallback requests.
- Preserve native Excel error types independently of localized display text in
  the Windows oracle; repair generated table/external-link inputs and declare
  modern formula assignments explicitly.
- Recalculate Excel-saved spill dependents without treating saved array results
  as user inputs. Apply source visibility masks and bounded 3D aggregate
  expansion in batch calculations, including their displayed intermediate steps.
- Resolve declared table references during batch calculation, and refuse
  `FORMULATEXT` readings that would expose normalized engine syntax as source text.
- Preserve external ranges and their element types instead of reading only the
  first cell; carry external-value provenance through dependent calculations.
- Allow local acceptance without optional AI documentation or vision. Record
  skipped stages explicitly while retaining workbook, screenshot, language and
  independent visual-review requirements.
- Require Datasette 0.65.5 or newer; the previously declared 0.65 minimum
  imports `pkg_resources`, which current setuptools no longer supplies.
- Drain and stop Datasette's internal writer and close its memory connections
  when projects leave the cache or the application closes. Keep failed shutdowns
  retryable and withdraw the local server announcement before releasing the
  workspace lock, without removing a replacement server's announcement.
- Isolate unreadable project/task manifests and retain recovery evidence instead
  of preventing the entire local workspace from starting.
- Include all calculation helper modules and report styling in result-cache
  identity, preventing reuse after those implementations change.
- Add explicit A1 row/column anchor evidence to documentation dossiers and
  strengthen the v6 review rubric for reference anchors and cache provenance.
- Fold mobile workspace controls, preserve Data-to-cell return state, keep
  focal graph labels readable and expose report selection and upload resume.
  Avoid a Chromium renderer crash during graph bounding-box updates.
- Refresh visible capture results when import and capture finish between UI
  polls, preserving successful images without a tab change.
- Share visibility-function registrations within one calculation and prevent
  unsupported engine readings from becoming apparent results through aggregate
  error handling or inline fallbacks.
- Forward an explicitly selected reasoning effort even when it is the only AI
  response option, and include it in the server's documentation cache identity.

### Documentation

- Separate pipeline generation from factual and visual acceptance in validation
  manifests. Document local recovery, archive and investigation-report limits.
- Mark historical calculation experiments as evidence of their recorded engine
  versions rather than the current application support contract.

### Changed

- Exclude optional AI documentation, provider and vision tests from default
  pytest, required CI and commit hooks. Keep them available through `-m ai` and
  a separate manual workflow, without model credentials or release dependencies.
  Required tests run without the AI SDK and retain deterministic workbook,
  rendering, provenance and no-AI safety coverage.
- Replace the synthetic showcase workbook in `validation_workbooks.py` with a
  realistic four-sheet B2B commercial and margin review
  (`fy26_commercial_review.xlsx`: `Summary`, `Sales`, `Catalog`, `Assumptions`),
  combining an executive KPI scorecard, regional plan vs. actuals, a 40-order
  enterprise ledger, an 8-SKU pricing catalog, defined policy rates, charts,
  comments, frozen panes, merged banners and hidden baseline/cost columns.
- Update manual validation, screenshot capture harnesses (`Summary!C10`) and
  showcase/browser regression tests for the new commercial review workbook.
- Refresh the application and viewer README captures from the new showcase
  without requiring AI documentation. Record the selected capture mode and
  check fixture and capture-script freshness alongside viewer sources. Preserve
  readable Windows file permissions when publishing screenshots.

## [1.16.0] — 2026-10-23

### Added

- Add an Excel presentation to the Data tab alongside Datasette filters and
  exports: extract direct styles, theme/indexed colors, row/column dimensions,
  hidden cells and merged ranges from the source OOXML. Browse bounded areas
  with common number/date formatting and keyboard-accessible source details.
- Open the local application with `serve --open`; use `--port 0` to select a
  free port and report its actual mounted URL.
- Configure llama.cpp template thinking explicitly in `serve` and manual
  acceptance, separately from gateway thinking settings, and include it in
  documentation cache identity.
- Propose seven source-grounded agent workflows for workbook audits, KPI
  explanations, version comparisons, SQL migration, reconciliation, handover
  documentation and calculation discrepancies.

### Fixed

- Match acceptance completions through exact prompt/content fingerprints and
  unique local receipt indices, retaining raw provider IDs when a runtime
  recycles them. Reject ambiguous or reused vision receipts.
- Bound glibc allocation arenas in Linux worker subprocesses to reduce
  virtual-address pressure on hosts with many CPU cores, including repeated
  imports for external and quarantined workbooks. Honor explicit settings.
- Validate serve ports before creating storage and provide a recovery hint for
  an occupied port. A failed browser launch leaves the copyable URL available.
- Use exclusive Windows server sockets so an occupied local port receives the
  same recovery hint without reclassifying genuine permission errors.
- Discard malformed AI table rows without losing the surrounding documentation
  or other valid tables.
- Recognize structured AI fences only as complete Markdown blocks, preserving
  prose and formula proofs after inline mentions of table or claim blocks.
- Reframe exported graphs after changing sheets, including equal-sized subsets
  and mobile layouts whose canvas resizes when the node reader closes. Keep
  labels readable in small filtered views of a larger workbook, and discard
  delayed frames after history or camera changes so Back restores its viewport.
- Lay out the current visible nodes after applying graph filters, preventing
  overlapping cards when changing sheets, node types or calculation differences.
- Describe input and named-reference values read through the engine as readings
  rather than recalculations in the exported viewer.
- Scope calculation guidance to Nodes and Graph, support arrow/Home/End
  navigation between the main tabs, and provide a skip link to the workbook.
- Keep formatted presentation separate from raw Datasette values and exports;
  distinguish missing caches, unsupported formats and canonical formula
  fallbacks. Bound XML, format codes and response size, reject entity
  declarations, and discard stale replies after project or sheet changes.

### Documentation

- Explain the presentation limits: approximate browser geometry, complex number
  formats, conditional formatting, number-format colors, charts, frozen panes
  and print layout do not establish an exact Excel rendering.

## [1.15.0] — 2026-10-16

### Added

- Browse imported worksheet data in `serve` with an embedded, read-only Datasette
  instance: Excel column letters, saved values, filtering, sorting and cell-level
  formula/source provenance, protected by the workspace's existing ownership.

- Preserve original OOXML formula text, canonical engine formulas and
  decomposition separately, with file/part/cell fingerprints and shared-formula
  translation status. Expose these sources in exported and live viewers.
- Add versioned factual-review instructions across all prompt languages and
  typed claim-to-evidence checks; distinguish these checks from semantic review.
- Generate documentation through an initial draft and a bounded specialized
  review against the same exact source dossier. Retain both prompts, responses,
  checks and cumulative usage; a failed review cannot become a reviewed draft.
- Journal received validation completions and their usage immediately, including
  rejected responses, so an interrupted language does not erase completed calls.
- Supply explicit engine/cache readings, reference intersection and union
  facts, node/group identities, directed topology and omission scopes to the
  factual-review v5 rubric. Check explicitly bound scalar arithmetic claims
  without presenting these checks as certification of arbitrary prose.
- Identify literal 3D references across worksheets without inventing their
  sheet or cell counts; keep opaque decomposition counters separate from
  established range geometry.
- Measure XML/presentation spelling, literal cached strings and separate VBA
  full/graph/excerpt bounds; retain exact sent dossier JSON and its hash
  independently of the parsed evidence fingerprint.
- Require explicit claim ledgers in new dossiers, flag missing, empty
  or multiple ledgers, and distinguish presentation formulas from stored XML
  in validation-report field roles.
- Insert original, stored XML and canonical formula proofs deterministically
  from focal-node fields or an exact retained overview node ID, with separate
  insertion hashes and bounds,
  rather than asking the model to copy long source expressions.
- Read `.xlam` and legacy `.xla` VBA through the public `read_macros` API and
  `linexcel macros` command. Include static add-in sources in `serve`; add-in
  reports explicitly omit worksheet calculation and context.
- Add a pinned public Excel corpus downloader and `--corpus-manifest` acceptance
  replay. Verify source hashes before and after analysis and keep local source,
  image, model and review evidence separate.
- Add a prioritized continuous-improvement plan, open-issue evidence gates,
  a Markdown cleanup inventory and a specialized factual-review methodology.
  Study Excelize as an optional formatted-value oracle before adopting a reader.
- Allow manual acceptance to load an explicitly selected `.env` and use a
  separate vision endpoint. Authenticate gateway model discovery without
  forwarding gateway credentials to a separate loopback runtime.
- Add explicit `--reasoning-split` acceptance configuration for compatible
  providers, keeping their reasoning blocks out of displayed documentation.
- Add opt-in streamed text and vision responses with final token usage; require
  a complete `stop` finish and close interrupted streams. Expose `--api-stream`
  in manual acceptance without changing the default provider behavior.
- Add explicit `--api-thinking` manual-validation configuration for providers
  supporting it and retain final response text in completion receipts,
  including rejected length-limited responses.
- Expose response limits, streaming, reasoning split and thinking settings in
  `serve`; accept the generic gateway API key only for remote endpoints and
  invalidate completed documentation caches when response settings change.

### Changed

- Refresh the locked environment with Dependabot's Formualizer 0.11.1,
  python-calamine 0.8.3, OpenAI SDK 3.28.0, Playwright 1.63.0, Ruff 0.17.0
  and ty 0.0.86 updates, retaining the declared minimum versions.
- Cover the engine update with versioned native and integration contracts for
  literal criteria, power associativity, logical error propagation and
  AGGREGATE's error-handling options; retain the lazy metadata guards.
- Update pinned GitHub Actions to setup-uv 10.3.0, upload-artifact 7.0.2 and
  download-artifact 8.0.2 while preserving the expanded browser test coverage.

### Fixed

- Use the current generator annotation for progress context managers so the
  updated type checker accepts them without changing progress reporting.
- Keep a stable lazy graph canvas, common-node positions and camera while
  selecting nodes, polling calculations or returning from another tab; restore
  bounded navigation snapshots on Back instead of rebuilding the whole view.
- Calculate each visited formula cell immediately in its own targeted worker,
  including the first graph selection. Old manual-mode preferences no longer
  suppress calculation; source inputs and static VBA remain read-only.
- Keep result-loading and calculation failures local to their node; a delayed
  stored result cannot interrupt a newer selection or prevent recalculation.
- Retry refused or failed calculations without falling back to an older result,
  share active work only before cancellation, and publish terminal task status
  atomically with its metadata.
- Show source formulas once in the graph reader, move canonical/XML proofs into
  an expandable section, and shorten graph controls and help text.
- Keep primary graph navigation compact on mobile and move secondary controls
  into accessible options; make local exploration available from dense views.
- Synchronize the canvas hit-test geometry after readability notices move it,
  preserving native card clicks, camera and positions at desktop/mobile sizes.
- Reset a newly selected source reader to its heading and restore its scroll
  on Back; clear graph hover highlights when the pointer leaves the canvas.
- Distinguish active cell, source input and static VBA guidance instead of
  referring to the removed recalculation-mode switch; scope dense-view and
  empty-graph guidance to static procedures when inspecting add-ins.
- Keep the graph sheet picker complete, in workbook order and mounted during
  refreshes; report selection progress and explain cells without relationships.
- Explore graph neighborhoods from 1 to 20 levels with accessible increment
  controls, mixed-direction paths and truthful node-budget/loading notices.
- Open the Captures tab immediately, show loading and retry errors locally,
  and recover older saved images when recent capture results are empty.
- Keep lazy graph counts and edges within the actual loaded neighborhood;
  prevent range memberships outside that neighborhood from crashing the canvas.
- Preserve native renderer exit codes in capture failures and start with an
  explicit 1024 MiB budget, bounded by server limits. Retain requested lower
  budgets, worker memory isolation and the macro-disabled rendering profile.
- Preserve literal string differences in the viewer's separator-heuristic label;
  the label no longer claims numerical or textual equality.
- Inspect large sheet images through complete, native-size evidence crops with
  image hashes and coordinates; bound observations to the regions actually sent.
- Isolate each native vision crop in its own request so a neighboring image
  cannot supply its quotations.
- Retry invalid vision JSON once with a complete new response; retain both
  attempts, crop identity, receipts and token usage, without trimming output.
- Preserve apostrophes and literal HTML entities in visual quotations in the
  live and exported viewers.
- Keep a searchable, paginated source reader available when the exported
  viewer's graph library fails to load, with explicit bounds on relation lists.
- Resolve misplaced focal formula tokens in workbook overviews to explicit
  missing evidence, without borrowing source text from a sampled node.
- Remove code wrappers around formula placeholders before inserting standalone
  source blocks, preserving readable proof fences and the unchanged raw response.
- Resolve exactly uniform or fully transparent image regions from their actual
  decoded pixels. Record local evidence with zero model requests, reject text
  claims on those regions and retain real vision requests for nonuniform crops.
- Bind overview formula proofs to an explicitly selected retained node rather
  than an unavailable focal field or a neighboring example.

- Bound workbook overview examples with explicit omission counts while keeping
  each retained formula's source evidence intact; preserve static VBA relation
  types and uncertainty in the lazy index and compatibility export.
- Keep sheetless VBA nodes in reproducible acceptance samples; expose explicit
  API retry configuration and sanitized failure-stage evidence.
- Use disposable LibreOffice profiles with no trusted macro locations when
  rendering or recalculating validation workbooks; never execute imported VBA.
- Keep expanded operation and AI settings inside the `serve` sidebar. Preserve
  all-sheet navigation, open input cells before internal names on data-only
  sheets, handle empty sheets and ignore stale selection replies.
  Fit the workbook graph and allow its reader to be hidden for an overview.
- Remove the unintended self-cycle from the broken-reference stress scenario;
  record formula count, grouping, engine version and value provenance so its
  timing cannot be confused with recovery or large-workbook acceptance.

### Documentation

- Archive eleven superseded task mandates and scoped reviews with their original
  bodies, dated scope banners and search exclusion. Keep current policy,
  acceptance requirements and surviving evidence gates in the active guides.
- Document remaining uncertainty in AI prose and vision after specialized
  review; source integrity and successful generation do not certify facts.

## [1.14.0] — 2026-10-08

### Added

- Expose `OpenAICompatProvider` for reusable OpenAI/HTTPX clients, model URL
  templates, explicit proxies, transport options, SDK options and chat request
  parameters. Support caller-owned HTTP or SDK clients and context-managed
  cleanup of owned connections. Declare HTTPX in the optional AI extras and
  require OpenAI 1.55.3 or later for the configured transport API.
- Add sourced package recommendations and a Power Query audit with integration
  costs, coverage limits and benchmark plans.

### Fixed

- Keep Power Query identifiers case-sensitive, exclude comments and text from
  source detection, and bound decompression of the embedded M section.
- Clarify static Power Query extraction, isolated execution limits and the
  scope of AI quotation checks in the documentation.
- Report HTTP status codes without quoting gateway payloads in provider API
  error messages; avoid attributing all vision failures to a text-only model.

## [1.13.1] — 2026-10-07

### Changed

- Require formualizer 0.10.1 and adopt native missing-sheet `#REF!` results,
  error guards and nested-guard values with engine provenance. Keep recovery
  paths covered through injected evaluation failures.
- Detect long targeted formula chains from the bounded dependency trace;
  compressed native evaluation plans no longer provide a reliable depth count.

### Fixed

- Avoid legacy normal-distribution alias registration conflicts with formualizer
  0.11.0 while preserving Excel argument validation and support for 0.10.1.
- Quarantine formulas rejected by native parser complexity limits before workbook
  import, preserving cached values and evaluation of unrelated formulas.

### Added

- Add a weekly and manually triggered compatibility matrix for the declared
  minimum, locked and latest stable formualizer versions, with calculation
  contracts and JUnit artifacts. Run the same matrix on pull requests.
- Document the upgrade audit and a release review plan covering native
  capabilities, Python compatibility adaptations and measured performance.

## [1.13.0] — 2026-10-02

### Added

- Build and save a whole-workbook graph hierarchy in a resource-isolated server
  task, independently of formula evaluation. Each browser view has at most 32
  groups/cells plus the rest of the workbook, with server-provided positions,
  weighted dependencies, internal counts, breadcrumbs and direct cell lookup.
  Retain cross-group links and grouped ranges without accumulating the entire
  graph in browser memory. Support cancellation, task recovery and cache
  invalidation after structural reimport.
- Separate import/graph time budgets (600 seconds by default) from targeted
  recalculation (120 seconds), and resolve exact cell searches through the SQLite
  node index instead of a workbook-wide substring scan.
- Add a persistent **Manual recalculation (lazy)** checkbox. By default, selecting
  a formula still requests its targeted calculation; manual mode only reads saved
  evidence until **Recalculate** is pressed. Neither mode recalculates the whole
  workbook or automatically requests AI documentation.

### Changed

- Refresh the English application screenshots for the server-backed graph and
  manual recalculation controls.

### Fixed

- Preserve the case of graph searches sent to the backend so exact cell references
  use the indexed lookup and exclude cells with longer, matching prefixes.

## [1.12.0] — 2026-10-01

### Added

- Stream resumable, owner-scoped uploads in 8 MiB chunks, defaulting to 256 MiB
  for the workbook and references. Support direct local-path imports in the
  loopback launcher, with immutable source copies and an opt-out flag. Bound
  pending storage, clean up interrupted chunks and restore acknowledged offsets
  after a server restart.
- Index the interactive application's sparse OOXML data on disk with SQLite and
  native ZIP/XML parsing. Avoid whole-workbook openpyxl loading, retain shared
  strings on disk, skip formatting-only cells and resolve requested dependencies
  from the existing index. Keep failed-sheet diagnostics and refuse calculations
  whose inputs are incomplete.
- Stream literal inputs from large dependency ranges into the Rust engine through
  a disk-backed, deduplicated selection. Compute complete supported ranges while
  keeping dependency cards sampled and coverage counts exact.

### Changed

- Serve paginated node searches and bounded graph neighborhoods instead of
  transferring the whole graph. Keep workbook/sheet counts exact and distinguish
  incomplete imports and omitted display data. Preserve the last published index
  when a refresh fails.
- Keep task results on disk and load them on demand, with bounded dependency
  previews and streamed JSON downloads. Stream complete project exports without
  loading all indexed nodes, edges or saved task results into memory.
  Serve captures and thumbnails separately;
  read only the selected image for AI documentation. Screenshot metadata no longer
  loads workbook cells or shared strings through openpyxl.
- Cache source revision hashes while file metadata is unchanged, avoiding a full
  source reread for every requested calculation. Preserve Windows long-path support
  for both SQLite indexes and uploaded project directories.
- Refresh the English application screenshots and capture tooling for paginated
  projects, deferred results and separately served captures.

## [1.11.1] — 2026-09-26

### Changed

- Give the graph a wide, adjustable reader with **Linexcel calculation** first
  and **AI documentation** in its own tab. Keep long documents inside a bounded
  scrolling panel and preserve reading position, keyboard focus and graph view
  when calculation results update. Stack the reader below the graph on narrow
  screens.
- Show saved-file values, targeted calculation results and dependency-cell
  intermediates together. Keep unavailable and volatile results explicit; these
  snapshots are not a trace of executed branches or subexpression evaluations.
  Put deterministic evidence before optional AI documentation in the full card.
- Refresh the English application screenshots to show both graph reader tabs.
- Preserve intermediate text values verbatim when changing the interface
  language; only their surrounding labels are translated.

## [1.11.0] — 2026-09-26

### Added

- Show and generate node AI documentation beside the interactive graph, sharing
  the same result with the detail card. Report input, output and total tokens
  separately, including when accounting is estimated or unavailable.
- Add English and French application interfaces, independently of the AI
  documentation language, and reproducible English application screenshots.
- Add explicit AI documentation tasks for individual nodes, workbook overviews
  and selected captures in the web application, with server-owned provider
  settings, operation budgets, persistent results and source provenance.
- Detect copied formula patterns structurally in the lazy application, preserving
  relative/absolute reference semantics and individual cell results. Expose
  group membership and let existing projects refresh their structure.

- Add a reproducible local corpus probe for the lazy application, sampling
  OOXML workbooks across datasets and file sizes and formula targets across
  sheets/signatures. Preserve selection hashes, isolated task outcomes and
  saved-value comparisons under ignored validation storage.

- Add a first deterministic lazy web application (`linexcel serve`) and a
  mountable WSGI factory with host authentication integration. Import the main
  workbook and references through the interface; build a structural graph
  without recalculation, then evaluate complete supported target dependencies
  in an isolated process. Keep ranges compact and unsupported dependencies
  explicit. Add per-operation budgets/cancellation, persistent task history,
  revision/version-aware caching, forced recalculation, cache comparisons,
  deterministic captures and JSON export. Separate user storage, coordinate
  worker/memory admission and preserve prior results on failure. External
  references currently support simple literal inputs; see README for calculation
  and server deployment limits. AI remains optional and explicitly requested.

- After confirmed isolated-worker memory exhaustion, recover a bounded source
  inventory in up to two fresh workers under the original time/memory budgets.
  Stored-cell quotas are divided across worksheets and reduced fourfold on a
  further memory failure. Recovery never recalculates truncated inputs, builds
  dependency edges or claims completion; missing caches stay unknown and dates
  may remain raw serial numbers. Preserve the initial failure and all attempts.
  Disable with `--memory-retries 0` / `ExecutionPolicy(memory_retries=0)`;
  targeted analysis, cancellation, timeout and unknown crashes do not trigger it.

### Changed

- Present sheet captures as a thumbnail gallery with a selected-image view,
  replace native file controls with accessible styled upload buttons, and
  highlight bounded JSON previews while omitting image payloads from operation
  details. Keep complete results available through explicit downloads.
- Move the graph center to the selected sheet and keep sheet selection consistent
  during cross-sheet navigation; avoid oversized initial zoom for isolated nodes.

- Restore an interactive directed graph in the lazy application with the
  bundled offline Cytoscape library, pan/zoom, framing, sheet navigation,
  selection details and an accessible list alternative. Keep compact-range
  membership distinct from formula dependencies and bound only the display.
- Expose formula dependency results from the same targeted engine operation,
  separately from saved caches and literal inputs. Report unavailable results
  and calculation coverage explicitly; reading dependency values does not
  trigger additional volatile recalculations or claim a branch execution trace.
- Organize the lazy graph around sources, the selected node and its usages,
  with search, back navigation and explicit compact-range membership. Restore
  dedicated deterministic node cards with formula highlighting, source/cache
  provenance, nearby source labels and readable dependency decomposition.
- Separate main-workbook and reference upload areas, support drag and drop,
  show removable file selections and transfer/import progress, and preserve
  valid selections when an upload needs correction.
- Poll active operations individually instead of repeatedly transferring the
  whole graph and result history; idle workspaces use a lightweight connection
  check. Make empty-string results and volatile calculations explicit.

### Fixed

- Reuse the newest matching calculation after server restart, independently of
  filesystem enumeration order. Exclude obsolete implementation results from
  new AI dossiers and preserve value types in both node and workbook evidence.
- Correct typed `SUMPRODUCT` array handling, error propagation through text
  concatenation and mixed-type comparisons inside the calculation graph, so
  dependent formulas use corrected results rather than patched final values.
  Preserve source formulas and distinguish Excel errors from matching text.
- Resolve constant defined names and sheet-local bindings, preserve stored
  empty strings, and keep literal reads independent of the calculation engine.
  Reject excessive formula depth before native parsing in targeted calculations.
- Preserve exact stored date serials and numeric calculation output, including
  Excel's fictitious 29 February 1900, instead of round-tripping through Python
  calendar dates. Keep source date formatting separate from numerical results.
- Distinguish Boolean values from numeric values and compare date values using
  the workbook's date system when checking a targeted recalculation against the
  saved Excel cache. Preserve readable date values in the detail card.

- Preserve external-link advice and reference-folder read warnings when analysis
  stops before the native engine finishes. Interrupted reports label those
  links as declarations which may be obsolete, without claiming active usage.
  Recommend `--refs-dir DIR` in report warnings even when external values are
  cached, without repeating the CLI hint.

## [1.10.1] — 2026-09-24

### Fixed

- Recognize native Rust allocation failures as memory failures instead of generic
  analysis crashes. Preserve the engine operation, interpreted exit code, runtime
  versions and bounded native diagnostics, with Python fault handling and Rust
  backtraces enabled in the isolated worker. Unknown exits remain unexplained;
  an abort or SIGKILL alone is not treated as evidence of memory exhaustion.

### Added

- `linexcel analyze --diagnostics FILE` writes execution evidence without the
  workbook graph. Native stderr can still contain private data and paths.
- `validate_manual.py --no-screenshots` supports deterministic investigations
  without rendering; these runs remain explicitly incomplete acceptance runs.

### Documentation

- Surface worksheet filtering in the HTML report and explain its cross-sheet
  context and display-only scope.
- Add CLI and Python recipes for targeted output analysis, node exploration
  and downstream impact review, with large-workbook limitations.

## [1.10.0] — 2026-09-20

### Added

- Grounded AI documentation safeguards (DEF-101-1..4 and DEF-VISION) in `src/linexcel/aidoc.py`
  and localized prompts across all nine languages (`en`, `fr`, `de`, `es`, `it`, `pt`, `nl`,
  `ja`, `zh`), enforcing verbatim backticks, preserving explicit non-zero formula lower bounds,
  and requiring unopened external workbooks (`[Old.xlsx]`, `[Budget FY26.xlsx]`) to be identified
  as author file cache snapshots rather than disk-read values.
- Empirical performance and scalability benchmark suites for Issue #65:
  - Dense workbook memory reading RSS comparing Calamine and Openpyxl across 1M to 19M cells,
    empirically justifying the `MAX_DENSE_CELLS = 20M` threshold.
  - Broken reference recovery costs across six pathological variants up to 80,200 edges, proving
    sub-second traversal (<0.96s) and bounded memory (<85 MB RSS).
  - Standalone HTML viewer scaling benchmarks on Desktop (1440×900) and Mobile (390×844) from
    500 to 10,000+ nodes, identifying Cytoscape's in-browser Dagre layout complexity as the
    operational threshold beyond 2,500 nodes.
- Comprehensive numerical oracle qualification replaying the 40 diagnostic and 42 extension
  observations with LibreOffice 26.2.4.2 across 1900 and 1904 epochs (Issues #29, #32, #55, #64, #73),
  root-causing SUMPRODUCT string coercion (`Lookups!B8`) and range intersection `NImpl` (`Lookups!B12`).
- Architectural evaluation for Issue #37 formally rejecting `formulas` as a mandatory core dependency
  due to heavy binary dependencies (SciPy/NumPy >150 MB) in favor of lean native pure-Python fallbacks.
- Documentation dossiers distinguish represented group membership from sampled
  values, range dimensions from cell counts, and engine input reads from formula
  results. Bounded directed connections ground workbook calculation-flow prose.
- Bounded checks of formula quotations in AI documentation against the exact
  source dossier. Unsupported quotations receive a visible qualification;
  optional API evidence retains the original response and individual checks.
- Manual validation artifacts retain these quotation checks independently of
  generation success and factual review.
- Isolated analysis with a configurable 120-second default budget, memory
  limits, cancellation and descendant cleanup. Structured execution and coverage
  evidence distinguish completed pipelines from complete or verified workbooks.
- Reproducible native capability probes preserve type-level discrepancies and
  mark potentially affected formulas and represented dependents as unverified.
- Keyboard-navigable search results, explicit search scope, cell/sheet return
  navigation, history, exact copying, selection links and view export. Dense
  neighborhoods expand progressively and coverage categories open their nodes.

### Changed

- Isolated API results no longer expose a live native engine. Use
  `ExecutionPolicy(isolated=False)` explicitly for that legacy behavior, without
  hard resource guarantees. HTML and AI documentation use the retained graph.
- Removed heuristic duration announcements. `estimatedSeconds` now returns
  null; the CLI reports actual phases and configured budgets.
- AI HTTP requests use a separate configurable timeout and no automatic retries.

### Fixed

- Render AI quotation notices as escaped quote blocks instead of exposing their
  Markdown markers, and use singular wording for one exploration step.
- Documentation omissions explicitly concern the supplied dossier; missing step
  values no longer imply that evaluation was never attempted.
- Reject dangerous formula structures before native import/AST conversion while
  retaining source formulas and stored values. Flat functions remain admissible.
- Check targeted cell budgets before evaluation, preserve XML-escaped sheet
  identities and avoid unnecessary error-overlay scans on clean sheets.
- Interrupted analyses retain unknown counts and do not launch optional AI or
  rendering. Group disagreements and range samples retain honest coverage.
- Workbook AI dossiers distinguish actual recalculation from live API engine
  availability and explicitly label formula-scoped name evidence as a filtered
  selection. Prompts distinguish conservative risk warnings from causal evidence.
- Larger graph labels and a vertical initial layout for small mobile graphs
  improve legibility without hiding their nodes or connections.

### Validation

- Completed both generated-workbook runs with Qwen3.8: 75 node cards, three
  overviews and 15 sheet-image descriptions, plus desktop/mobile browser checks.
  Independent review observed corrected group/topology/provenance explanations
  but retained false external-cache and visual claims. Generation and response
  integrity are not factual certification.
- Compared 71 documentation dossiers before and after at the same 6,000-character
  node budget: no additional formula, decomposition, neighbor or sample omissions
  in that corpus. This is a retention measurement, not a runtime speedup.
- Repeated complete local Qwen3.8 documentation and vision generation for the
  quotation-checking changes. Raw responses and source checks remain separate
  from factual review: conceptual formula shorthand can trigger notices, and
  topology, provenance and image-description errors remain documented limits.
- Recorded two separately compiled native prototypes for scoped constants and
  number/text comparisons, plus an isolated performance baseline. The installed
  engine is unchanged; these experiments are not shipped numerical fixes.
- Completed both generated-workbook runs with local Qwen3.8, including all
  expected language runs, node documentation, overviews, sheet captures and
  vision. Desktop/mobile investigation and an independent reviewer checked
  the final artifacts. The acceptance guide records known native discrepancies,
  remaining AI factual errors and the limited scope of performance measurements.

## [1.9.0] — 2026-09-13

### Fixed

- **The Sheets tab constrains warning icons and scopes sheet notices.** Warning
  triangles no longer expand to the viewport width, and comments truncation
  warnings for other sheets are not shown when viewing an unaffected sheet.
  Switching sheets resets the body scroll position to the top.

### Added

- **Analysis resource ceilings can be configured through both public APIs.**
  Validated limits are recorded in metadata and propagated to workbook loading,
  graph construction, recovery and external workbook reads. A targeted closure
  that exceeds its cell budget is rejected rather than silently truncated.
- **AI dossiers retain source name definitions and worksheet scope**, including
  constants absent from reference-only graph nodes. Group values identify their
  representative cell, and literal AGGREGATE selectors have deterministic
  meanings. Oversized or locally scoped evidence is explicitly qualified.
- **Small-screen graph options have a dedicated keyboard-accessible dialog.**
  Views stay visible while filters and layout remain reachable without covering
  nodes with a permanent legend.

- **Graph navigation uses a dedicated responsive toolbar** with a labeled sheet
  selector, grouped zoom controls and a live zoom percentage, and explicit
  framing actions. Search has a visible submit action and describes its scope.

- **Local acceptance runs include both fixtures, screenshots and image analysis
  with Ollama by default.** Each run keeps separate artifacts and a manifest
  with source/input/image hashes and per-language coverage. Partial runs and
  failed stages return a nonzero status. Contributor instructions require
  inspecting dashboard tabs, sampled nodes and AI claims against screenshots.

- **CI and documentation checks cover stacked PRs targeting `codex/**` branches**,
  so dependent improvements are validated before their base PR reaches main.
- **The node panel can frame a node with its direct neighbors.** The action
  remains accessible on mobile, where the panel leaves the graph controls
  visible. Search returns to the graph from the other dashboard tabs.
- **`--target SHEET!A1` limits the analysis to the cells feeding the named
  cell.** Repeatable, and several comma-separated cells fit in one flag; the
  library spelling is `analyze(..., targets=["Sheet1!A1"])`. The engine boots
  without the global `evaluate_all`, the upstream subgraph of the targets is
  traced (`Workbook.trace`) and evaluated (`evaluate_cells`), and its lineage
  is built with relevant defined names, VBA and Power Query context. Dynamic
  references (`INDIRECT`/`OFFSET`) or a truncated trace can cause dependencies
  to be evaluated without appearing in the graph; the report states this
  limitation. Without `--target` the whole workbook is evaluated, as before.
- **A warning now flags workbooks of long dependency chains.** On a targeted
  run it is exact — the engine's evaluation plan (`get_eval_plan`) counts the
  layers of the subgraph before it is evaluated. On a full run the plan reads
  zero once everything is computed, so the measure is taken from the lineage
  itself: the longest precedent→dependent path across formula nodes, and the
  largest self-referencing group (a running-total column is one node on the
  graph but a chain as deep as it is long). Either way it is a risk
  indicator, not a duration estimate.
- **The viewer uses readable card nodes and zoom-aware labels**, offers a
  differences-only filter, and initially uses flow layout for larger graphs.
  The layout choice remains available in the toolbar.
- **Browser regression tests run in CI**, exercising filters, search, dense
  selections, and desktop/mobile controls in light and dark themes.

### Fixed

- **Cache ceilings also apply to error overlays and styled empty columns.**
  Recovery that runs out of depth does not publish an incomplete scratch result.
- **Scratch markers are unique per operation**, avoiding collisions with valid
  formula results that happen to equal a former fixed marker.
- **Optional documentation parsing rejects structurally complex formulas before
  entering the native AST conversion**, and local LET/LAMBDA bindings are not
  mistaken for workbook name references.

- **Visual preview is hidden when its content is already available in Sheets.**
  Standalone image pages and descriptions without sheet context remain reachable.
- **Search feedback is cleared when the query or graph filters change.**
  Searches with no matches also clear the previous selection.
- **Inline code in AI documentation preserves formula operators.** Markdown
  emphasis no longer consumes multiplication signs inside code spans.

- **Empty or truncated AI responses no longer become successful documents.**
  Failed calls retain their reported token usage; oversized formulas are
  explicitly omitted from bounded dossiers rather than passed as partial proof.
- **Legacy `NORMSDIST` and `NORMDIST` formulas evaluate through their native
  modern equivalents**, preserving original formulas, coercion and error values.
- **Local `LET` and `LAMBDA` steps are not evaluated outside their scope.**
  The complete calculation retains its value; unavailable inner steps state
  that local scope prevents independent evaluation.
- **Screenshot descriptions retain their image identity after HTML embedding.**
  Pages without sheet context remain accessible, chartsheets preserve page
  ordering, and images can be inspected at native resolution in the viewer.
- **Narrow documentation tables preserve whole words and scroll horizontally.**
  Group cards show their member count once, keeping the underlying label intact.

- **1904 workbooks use their calendar during engine import.** Formatted date
  inputs, date functions and targeted evaluation no longer inherit a 1,462-day
  shift from the engine's default 1900 calendar.
- **Circular calculations honor workbook iteration settings.** Non-converged
  components and their dependents retain file caches and omit unverifiable
  breakdowns; independent formulas remain calculable. Convergence is qualified
  by the engine's criteria and does not imply a unique fixed point.
- **Self-closing XML cells cannot capture a following cell's formula.** The
  quarantine scan no longer backtracks quadratically over styled empty cells.
- **AI dossiers preserve engine identity, value provenance and uncertainty.** Cached or volatile
  snapshots are not labeled recalculated, disagreements and omitted neighbors
  are explicit, and useful calculation steps are retained before extra neighbor
  examples. Prompts in all nine languages reject unsupported explanations of
  discrepancies and extrapolations across sparse groups. Vision descriptions
  and overviews are labeled for checking against the original evidence.
- **Viewer Markdown handles nested lists and inline formatting in headings.**
  Spreadsheet errors and unevaluated steps no longer use the successful-result
  style. Sheet context displays extraction warnings and unknown dimensions.
- **Excel time caches compare correctly with numeric day fractions.** Midnight
  (`0`) and noon (`0.5`) agree with stored time values without converting plain
  text, booleans, multi-day durations or timezone-bearing values into times.
  The graph retains the numeric reading and carries its ISO time in `valueDate`.
- **Quarantined formulas keep honest value provenance.** A stored result is
  attributed to the file, and a missing result is not treated as zero. When a
  deep formula has no cache, dependent calculations and their breakdowns remain
  uncomputed, including IFERROR/ISERROR and dynamic references. Independent
  formulas still evaluate when their independence can be established.
- **An engine rebuild preserves the deep-formula quarantine** instead of
  restoring formulas that could overflow the evaluator's stack.
- **Targeted formula scans read only traced cells.** Sparse targets no longer
  consume the sheet scan limit on intervening empty rows or columns, and
  unrelated defined names no longer trigger out-of-scope recalculation.
- **Long chains across distinct formula groups are detected.** The previous
  traversal skipped every root; the replacement visits each node and edge once
  and handles cycles without recursion.
- **Targets support quoted sheet names containing commas and escaped quotes.**
  Malformed or empty target entries fail with an actionable error.
- **Boolean and mixed-type disagreements are no longer reported as agreement.**
  Numeric tolerance, equivalent date representations and Excel error values
  retain their comparison semantics; recalculated errors over stored numbers
  are differences.
- **Sheet, type and difference filters compose correctly.** Searching only
  matches visible nodes, so hidden results are not selected or centered.
- **Group comparison keeps the representative cell's verdict separate from
  the worst sampled verdict.** The difference filter includes a group when a
  sampled cell differs without falsely labeling an agreeing representative.
- **Disconnected graphs use a compact grid in flow mode**, avoiding a tall
  single rank of nearly invisible cards when hundreds of nodes have no links.

### Performance

- **Large sheet previews use streaming reads.** Above 20 MiB of worksheet XML,
  report context avoids materializing the entire openpyxl worksheet. Omitted
  comments and layout metadata are explicitly reported; previews still work
  when worksheet dimensions are absent.
- **Batch documentation indexes graph adjacency once**, instead of scanning
  every node and edge again for each requested card.
- **Formula-free XML sheets skip the quarantine scan.** CLI size estimates
  describe worksheet XML rather than incorrectly calling it formula volume.
- **Selecting many search results no longer scans the whole graph per result.**
  Selection updates are coalesced into one animation frame, and the selection
  collection is assembled in one pass.

### Changed

- **formualizer 0.9.3 is the minimum supported engine.** Parallel evaluation is
  configured explicitly and can be disabled through `boot_engine(parallel=False)`.
- **Chartsheets are skipped with a warning** so their presence does not prevent
  worksheet analysis. Over-deep formulas are quarantined before evaluation to
  avoid an evaluator stack overflow.
- **A failed quarantine retry no longer pays a third `from_bytes`.** The
  rebuild existed because a failed `evaluate_all` was believed to leave the
  engine reporting no formula at all; on formualizer 0.9.3 the formula map
  survives the failure, so the engine the run already holds is kept (with the
  quarantined cells re-injected by the sweep) and the rebuild is paid only
  when a probe of one formula cell finds the map really is gone.

## [1.8.1] — 2026-09-10

### Fixed

- **The *Workbook overview* tab is hidden when the report has no overview.**
  A specificity clash left `.lin-tab[hidden]` overridden by the rail's tab
  rule, so the tab stayed visible and clicking it opened a blank page. It is
  now genuinely hidden, with no `!important`.
- **The node detail panel is no longer covered by the graph toolbar on narrow
  screens.** In the mobile layout the floating zoom/fit toolbar sat above the
  detail drawer, hiding the node title and the close button; the panel now
  stacks over it.
- **The dark-mode selection ring is softer.** A 3.5 px near-white outline on a
  dark canvas glared and washed out the node's type colour; the ring is
  thinner (2.5 px).
- **Deselected nodes stay legible.** The dimming applied to unrelated nodes on
  selection was too strong (opacity 0.12); it is now 0.22, so the surrounding
  structure remains visible without competing with the active subgraph.

## [1.8.0] — 2026-09-08

### Added

- **The viewer says plainly when it has no sheet screenshots.** The *Visual
  preview* tab used to disappear entirely when a report was built without
  `--screenshots` (flag not passed, or LibreOffice unavailable). It now shows a
  short explanation and the exact command that produces the screenshots, so the
  feature is discoverable instead of silently absent.
- **`linexcel analyze --rich`** prints the end-of-run summary as a table of
  nodes by kind. Opt-in; it degrades to the plain one-line summary when the
  optional `progress` extra is not installed, and it writes to stderr only, so
  the HTML/JSON report is byte-identical with or without it.
- **English recommendations at the end of a run.** When a multi-sheet report
  has no screenshots, the CLI suggests rerunning with `--screenshots DIR`; when
  a workbook reads another file it was not given, it points to `--refs-dir DIR`.
- **A failed screenshot render is reported, not silent.** If `--screenshots`
  was requested but LibreOffice or `pdftoppm` is missing (or fails), the reason
  and the fix are printed, and the report is still written without screenshots.

### Fixed

- **The screenshots pane is no longer double-rendered when a Cytoscape-less
  report still carries screenshots.** `setupScreenshots` now runs before the
  Cytoscape guard and is idempotent, so every report keeps its visual preview
  (or its stated absence) exactly once.

### Changed

- **The graph toolbar floats above the canvas again.** The sheet picker and
  layout controls are no longer captured by the Cytoscape layer underneath, so
  the sheet dropdown is clickable instead of dragging the graph.

## [1.7.0] — 2026-09-07

### Fixed

- **A dynamic-array formula no longer reads as `#SPILL!`.** The recalculation
  engine does not compute array spill, so a spilled formula (one written to
  spill across a range) came back as `#SPILL!` even when Excel had stored a
  real value for it. `#SPILL!` is now treated as *not recalculated* rather than
  as a result: the value the file actually stores is shown instead, so a cell
  that has a number in Excel no longer appears to have errored.

### Changed

- **The viewer lets you pick a sheet again.** The graph toolbar that floats
  over the canvas sits above it now, so the sheet dropdown is clickable instead
  of the mouse always grabbing the graph underneath.
- **The graph opens organic (fcose) whatever its size.** Previously a large
  graph fell back to the hierarchical *flow* layout, which is often unreadable
  once the file is big; flow stays one click away, organic is the default.
- **The "should take" estimate counts formulas, not just their weight.** A
  workbook's likely runtime now reflects the number of formulas as well as how
  much formula there is, so the printed estimate is closer to reality for
  formula-heavy files.
- **A run that overruns its estimate says so, with a way out.** If analysis
  goes past four times the estimate (and at least a minute), the console prints
  one actionable note naming `--time-budget` and `-v` instead of letting a long
  run pass in silence.

### Performance

- **A failed full recalculation no longer turns minutes into hours.** Blanking
  the formulas that stop the engine used to read them back one cell at a time —
  quadratic, the source of multi-thousand-second runs. The suspect scan now
  streams the sheet's XML instead (linear). A fresh run adds a small
  `perf_probe` helper for measuring where time goes.

## [1.6.0] — 2026-09-07

### Changed

- **The viewer is more resilient and easier to read when there is nothing to
  draw.** A workbook with no formulas now shows a clear, localised message
  ("no formulas were found") instead of a blank canvas, and turns off the graph
  chrome (toolbar, legend, disabled search and filters) so nothing looks broken
  but inactive. The same treatment applies when the graph engine fails to load:
  the detail panel is hidden and the stats line is filled, matching the
  no-formula case instead of leaving an empty column. Esc now clears a
  selection and closes the detail panel from anywhere, and hovering a node on a
  dense graph gives a visual cue to identify it before clicking.

## [1.5.2] — 2026-09-06

### Fixed

- **Large float comparisons now respect relative precision.** Comparing a
  recalculated figure against a file value previously used a rigid absolute
  `1e-9` tolerance. On sums over large ranges (thousands or hundreds of thousands
  of cells) reaching millions or billions, normal IEEE 754 floating-point
  roundoff between formula engines caused identical displayed figures (e.g.
  `4,171,793,037.02`) to be reported as divergent. Numeric comparisons now use
  `math.isclose` with relative and absolute tolerances (`rel_tol=1e-9`,
  `abs_tol=1e-9`), and numerical agreement reports `same`.
- **Sheet relationship resolution handles attribute order and path variations.**
  `_error_cached_values` previously assumed `Id` preceded `Target` in
  `workbook.xml.rels` and failed on workbooks generated by openpyxl or LibreOffice
  where attribute order differed or target paths contained leading slashes.
  Relationships are now extracted with an attribute-order agnostic parser.

## [1.5.1] — 2026-09-06

### Fixed

- **Cached formula errors are now retained when the fast reader omits them.**
  A formula already saved by Excel with an error such as `#DIV/0!` could be
  reported as *Not stored*, even though the workbook contained the cached
  result. The loader now recovers those error values so the report shows the
  value Excel saved.

## [1.5.0] — 2026-09-03

### Changed

- **`analyzer.py` is now a thin orchestrator.** The 1882-line monolith was
  split mechanically into focused modules — `structure`, `engine`, `resolver`,
  `sweep`, `graph` (a `GraphBuilder` that owns all node/edge state) — and
  `analyze_workbook` now sequences the phases and assembles the result.
  `analyzer.py` is down to ~200 lines. Behaviour and output are unchanged:
  the same 586 public tests pass, the public API (`analyze_workbook`,
  `inspect_workbook`, `LineageResult`) is untouched, and the graph snapshot is
  byte-identical before/after. Internals were retargeted in tests and CLI to
  their new modules; no business module imports `analyzer`.
- Internal helper `a1(row, col)` moved into `refs.py` alongside `num_to_col`.

## [1.4.0] — 2026-08-25

### Fixed

- **A comma where the engine writes a dot is no longer a divergence.** A
  workbook saved by a French Excel stores `6,7 €`, linexcel recalculates
  `6.7 €`, and the report used to show a red disagreement on a cell that is
  right — the separator comes from the regional settings of the machine that
  saved the file, and is written nowhere in it. Underneath were two
  contradictory comparisons: the Python one returned "no difference" for
  *every* pair of strings, so a recalculated `oui` over a stored `non` raised
  no warning at all, while the viewer compared rendered text and called any
  difference a disagreement. There is now one rule, with three answers —
  `same`, `format` (the same value written with another locale's separators)
  and `differ` — decided once and carried on the node as `cachedAgreement`.
  German `1.234,5` and Swiss `1'234.5` grouping are read too; grouping is held
  to groups of three digits, so `Salle 1 2` against `Salle 12` stays a
  disagreement. Both readings are still shown side by side; only the verdict
  changes, and the card names the case.
- **A text result that genuinely differs is now reported.** It never was: the
  old comparison ignored every pair of strings. Expect warnings on workbooks
  that were silent before — they were silent wrongly.

### Added

- **A run that will be long says so before it starts.** Past a few seconds,
  the estimate is printed and the two ways out are named:

      16 MB of formulas: this should take about 10 seconds. --dry-run says
      what is in the file without analysing it; -v shows progress.

  It comes from the uncompressed weight of the sheet parts, which the zip
  index already carries, so asking costs about a twentieth of a millisecond
  and every run can afford to. An order of magnitude, not a stopwatch reading:
  it knows nothing about the machine it runs on, and a workbook of mostly
  values finishes faster than it says. Smaller files say nothing. `--dry-run`
  states the estimate too, and `inspect_workbook()` returns it as
  `estimatedSeconds` alongside the new `sheetBytes`.
- `linexcel.analyzer.sheet_bytes()`: the uncompressed size of a workbook's
  sheet parts, read from the zip index without unpacking one.

## [1.3.2] — 2026-08-23

Housekeeping. Nothing an analysis does changes: the reports this version
produces are identical, byte for byte, to the ones 1.3.1 produced, and the
public API is unchanged. Upgrade for the packaging, or skip it.

### Changed

- **The report template and the AI prompts ship as files, not as Python
  strings.** The viewer's 1,700 lines of HTML, CSS and JavaScript now live in
  `assets/viewer.html`, and the 27 system prompts in
  `assets/prompts/<language>/{node,workbook,vision}.md`. Both were unreachable
  by every tool that could check them — no syntax highlighting, no linting, no
  formatter — and a translator had to edit Python to correct a phrasing.
  Adding a language is now three Markdown files and the interface strings; see
  [Languages](https://auspect.github.io/linexcel/guide/languages/).
- **`linexcel.analyzer` is 2,335 lines rather than 2,714**, with two of its
  jobs in modules of their own: `linexcel.loader` reads the values a workbook
  already carries and answers how big it claims to be, and `linexcel.values`
  decides what a value read from anywhere means. Every public name is still
  importable from `linexcel.analyzer`, and is the same object.
- A build installed without its assets now fails at import, naming the cause,
  instead of raising `KeyError` on a language code in the middle of a request.

### For anyone reaching into internals

Private names moved with the code that owns them, and are not re-exported:
`_load_cached_values_calamine`, `_load_cached_values_openpyxl` and
`_detect_epoch_1904` are in `linexcel.loader`; `_jsonable`, `_is_uncomputed`,
`_values_differ`, `_date_text_of` and `_error_kind` are in `linexcel.values`.

## [1.3.1] — 2026-08-22

### Added

- `-v` / `--verbose`: progress while a workbook is analysed, including per-sheet
  progress through the long phases and the same timings even without the
  optional `rich` dependency.
- `--dry-run`: the workbook's declared sheets, sizes, linked workbooks, and the
  ceilings that would apply, then stops before the full analysis.

### Fixed

- A fallback from the fast reader to `openpyxl` no longer happens silently: a
  verbose run now says that it switched reader and names the exception that
  caused it.

## [1.3.0] — 2026-08-18

### Added

- **Power Query is part of the lineage** ([#34](https://github.com/auspect/linexcel/issues/34)).
  A workbook fed by Get & Transform used to show the range the data landed in
  and nothing above it: no query, no M source, no table it read. Each query is
  now a node carrying its M source verbatim, the range it loads into, and the
  sources it names — so `Source!A1:B4` → `BusyProducts` → `Loaded!A1:B3` reads
  end to end. A source that lives in the same workbook (`Excel.CurrentWorkbook`)
  is linked to the table or defined name it reads; a query chaining off another
  is an edge between the two; a source outside the file (`File.Contents`,
  `Web.Contents`, `Sql.Database`, any `*.Database`/`*.Feed` connector) is named
  as a node and said, in the panel and in the warnings, to have been named
  rather than read. Connection-only queries are shown as loading nowhere
  instead of being dropped. Read from the `DataMashup` custom XML part, with
  `xl/connections.xml` and `xl/queryTables/*.xml` for the destination; two new
  stats, `queries` and `queriesLoaded`.
- **An optional multimodal description of each sheet screenshot**
  ([#46](https://github.com/auspect/linexcel/issues/46)).
  `result.describe_screenshots(shots, ...)` — `--screenshots DIR --vision-docs`
  on the command line — sends each rendered sheet to a model that can look at
  it, and the description lands under the image in the Sheets tab, badged *read
  from the screenshot* so it is never confused with a claim about the lineage.
  This is the one thing linexcel documents from a picture rather than from the
  graph, because colour conventions, conditional formatting, charts and the
  shape of a layout never reach a text dossier. It is opt-in, and separate from
  `--ai-docs`, because a picture of a sheet shows every row on it: nothing
  sends an image unless you ask. A text-only endpoint raises rather than having
  the image quietly dropped, and `--vision-model` names the model that looks
  when it differs from the one that writes. Providers may implement
  `generate_with_image` to serve the same call. Note that this is the only card
  in the report with nothing deterministic behind it: a weak vision model
  invents confidently, and the description is placed under its own image so it
  can be read against it.
- **`refs_dir=` / `--refs-dir`: the workbooks this one depends on.** A cell
  reading `'[Budget FY26.xlsx]Annual'!B4` used to be a grey "external
  reference" node with no value, and every formula above it lost its own.
  Three answers are now given, in order: the file **names** the workbook it
  depends on and the path it declares (always, from `xl/externalLinks`); the
  values Excel **cached** across the link are used when it saved them; and,
  given a folder holding the referenced files, the workbook is **read** and the
  reference evaluates to the value it stands for — the reference is stripped of
  its path and resolved against that folder. The node panel lists each linked
  workbook with its path and says which of the three it got, and the same
  folder is searched for `.xlam`/`.xla`/`.xlsm` add-ins so the VBA a workbook
  calls into becomes part of the lineage, each module tagged with its file.

### Changed

- **The value panel always separates what the file carries from what linexcel
  recomputed.** The card used to collapse to a single figure whenever the two
  could not be compared, so "linexcel agrees with Excel" and "Excel never wrote
  a value here" looked identical on screen. Both columns are now always laid
  out, and a column with nothing to show says so — *Not stored*, *Not
  recalculated* — with a sentence naming the reason (a workbook saved without a
  calculation cache carries no value for its formula cells).
- **A stretched formula shows one row per sampled cell** instead of a single
  headline figure followed by a plain list. Each sampled cell keeps its own
  pair of readings, a row whose two readings disagree is marked on the row, and
  the sample is now spread evenly over the group — first cell, last cell and
  three in between, where a pattern that broke actually shows — rather than
  being the first three, near-identical, neighbours.
- **Volatile formulas are reported as not recalculated, on purpose.** `TODAY`,
  `NOW`, `RAND`, `RANDBETWEEN` and `RANDARRAY` answer differently every time
  they are computed, so a recomputed `=TODAY()` could never agree with a file
  saved last week — and linexcel called that a divergence, blaming the workbook
  for the calendar. Such a cell now keeps the value the file stores, says *Not
  recalculated (volatile)* in the recalculation column with a sentence
  explaining why, is not decomposed step by step (every step would carry a
  figure from today's clock), and raises no divergence warning. `OFFSET`,
  `INDIRECT`, `CELL` and `INFO` — volatile to Excel but stable for a given
  workbook — are still computed.
- **Analysis is roughly 2.5× faster on a dense workbook**: 246 s → 94 s on a
  47 MB file of 2.6M formulas, with an identical graph. Two costs went away.
  The step decomposition no longer re-evaluates the *root* step — it is the
  whole formula, so the value the engine already computed for the cell answers
  it; re-running it made a root such as `SUM(Calculs!H2:H200001)` walk 200,000
  formula cells again, 29 s for one node and 114 s over the run. And table
  detection no longer opens the workbook a second time with openpyxl: declared
  tables are read from the `xl/tables/*.xml` parts, static ones from the 30×50
  window the engine already holds, which turns 45 s into nothing measurable.
- **The per-sheet scan ceiling went from 4M cells to 64M**, and the last chunk
  is clipped to what is left rather than dropped whole — a 4,000,000-cell
  budget used to stop at 3,600,000. Sweeping costs about 0.7 µs per cell, so
  the old ceiling bought 1.6 s on the reference workbook and cost that sheet
  its tail; the new one is past any real used range and still bounds the file
  that *declares* more than it holds (one stray cell at XFD1048576 makes the
  used range 17 billion cells). The warning now names the first row left out
  and says its formulas are missing from the lineage. Reads are chunked by
  cells rather than by rows as well: 20,000 rows of a 16,384-column sheet
  meant 327 million strings in one call.

### Fixed

- **A step lost the parentheses of the formula it came from, and reported the
  wrong number.** Each step renders its own expression from the AST and is then
  evaluated by re-parsing that text — but the parser keeps grouping in the
  *shape* of the tree, so `=D2*(1-Rate)` came back as `D2 * 1 - Rate`. The step
  card showed 2470.06 under a cell plainly holding 1976.208. Parentheses are
  now restored from operator precedence, both in what is displayed and in what
  is evaluated.
- **A step could report a value belonging to another cell.** The batch
  evaluation reuses one scratch row across nodes, and `set_formula` does not
  raise on an expression the engine will not take — a structured
  `Table[Column]` it never loaded, a 3D `'A:B'!A1` — it leaves the cell as it
  was. The step then read back whatever the previous node had computed in that
  column. Each scratch cell is now primed with the sentinel first, so a refused
  expression reads as *not evaluated*, which is what it is.
- A root step over an array literal (`=SUM({1,2,3;4,5,6})`) read as `#NAME?`:
  the AST renders an array as the placeholder `{...}`, which evaluates to
  nothing. It now carries the value of its cell.

## [1.2.3] — 2026-08-16

### Added

- Command-line interface: `linexcel analyze workbook.xlsx`, exposed as a
  `[project.scripts]` entry point so `uvx linexcel analyze ...` works without
  installing anything. Deterministic by default; `--ai-docs` opts into AI
  documentation and needs the `ai` extra
  (`uvx --from "linexcel[ai]" linexcel ...`). Also runnable as
  `python -m linexcel`.

### Changed

- The git tag is now the only source of the version, and the `VERSION` file is
  gone. It held `0.0.0` in the repository and was overwritten from the tag
  during a release, so it never showed anything true: every development build,
  and `linexcel --version` with it, reported `0.0.0` while PyPI was at 1.2.2.
  A clean `v*` tag still builds exactly that number; anything else builds
  `1.2.2+dev.8.g7f5caf5`, with a `.dirty` suffix for uncommitted edits. PyPI
  rejects local versions, so a build that is not exactly a tag cannot be
  published by accident.

### Fixed

- `publish` replayed via `workflow_dispatch` from a branch wrote the branch
  name as the version and failed later inside `uv build`. It now stops
  immediately, naming the ref and what to do instead.

## [1.2.2] — 2026-08-13

### Added

- `verbose=` / `--verbose`: a timing breakdown of each phase of the analysis,
  for finding where a large workbook spends its minutes.

## [1.2.1] — 2026-08-13

### Fixed

- A static table whose header cell held a formula, or nothing at all, took that
  cell's rendering as the column name. It falls back to the column letter.

## [1.2.0] — 2026-08-12

### Added

- Cached values are read with `python-calamine`
  ([#41](https://github.com/auspect/linexcel/issues/41)), so the value stored in
  the file is available for every cell without a second openpyxl pass.

## [1.1.1] — 2026-08-12

### Fixed

- Step evaluation called the engine once per cell. The calls are batched, which
  is roughly 1200× faster on a large workbook.

## [1.1.0] — 2026-08-10

### Added

- Excel tables are detected, and the lineage carries the header and the index of
  a cell that sits in one.

### Fixed

- `formualizer>=0.8.0` is now required: earlier versions expanded shared formulas
  incorrectly.

## [1.0.0] — 2026-08-08

First stable release. The AI surface changed in two ways that a caller can
notice, hence the major version: no vendor is built in any more, and the
workbook overview now sees the workbook, not only its formula graph.

### Changed (breaking)

- **AI documentation is vendor-neutral.** No provider is named in the code and
  none is chosen for you. `document()` and `document_workbook()` used to fall
  back to Google Gemini when nothing was passed; they now raise `AiDocError`
  listing the options. Two ways in remain, and they are the whole surface:

  | | |
  | --- | --- |
  | `base_url=` + `model=` | any OpenAI-compatible endpoint — a local Ollama, vLLM or LM Studio runtime, a gateway such as OpenRouter, a vendor's own API |
  | `provider=` | your own callable or `LLMProvider` object |

  Removed with it: the `_GeminiProvider` client, the `google-genai` dependency,
  the `DEFAULT_MODEL` constant, and the `GEMINI_MODEL` / `GOOGLE_API_KEY` /
  `GEMINI_API_KEY` environment variables. A model that a vendor happens to
  privilege is a decision for the caller, not a constant in a lineage library —
  and the previous "opt-in" still left one vendor reachable by a shorter path
  than the others.

  The `linexcel[ai]` extra now installs `openai`, which is the client for
  every OpenAI-compatible endpoint rather than a choice of vendor; `[openai]`
  stays as an alias. Migration: replace `model="gemini-..."` with the
  `base_url=` of an endpoint plus its model id — Gemini's own
  OpenAI-compatible URL works — or wrap the native SDK in a `provider=`
  callable.

- **A model must always be named.** `base_url=` without `model=` used to fall
  back to `gpt-4o-mini`, a name that means nothing to a local runtime. It now
  raises, naming the endpoint it could not pick a model for. `LINEXCEL_AI_MODEL`
  (or `OPENAI_MODEL`) is the environment equivalent, and `LINEXCEL_AI_API_KEY`
  joins `OPENAI_API_KEY` for credentials.

- `document_workbook()` now sends the workbook context — the first rows and
  columns of every sheet, cell comments and their authors, merged ranges, frozen
  panes, hidden columns — alongside the lineage dossier. Cell *contents* therefore
  leave the machine, where previously only formulas and structure did. This is
  the point of the change: an overview written from the graph alone describes a
  dependency structure nobody recognises, while the titles, labels and comments a
  reader actually sees are what make it a description of the file. Every fact is
  still read deterministically from the workbook by `openpyxl`, so the "cite only
  the dossier" guarantee is unchanged, and no image is ever uploaded. Migration:
  pass `include_context=False` to restore the previous payload.

- **`save_screenshots()` returns a mapping keyed by sheet name**, not a flat
  `list[Path]` of print pages. The flat list could not be shown under the sheet
  it belonged to, which is the whole reason to render a workbook at all; the
  report was reduced to a separate tab of unlabelled pages. Migration: pass
  `per_sheet=False` for the previous return value and the previous tab. Note
  that a mapping is still downgraded to that flat list when the renderer does
  not produce exactly one page per sheet — an older LibreOffice ignores the
  single-page option — so a caller that does not pass `per_sheet=False` should
  handle both shapes. `to_html()` and `save_html()` already accept either.

### Added

- `token_budget=` on `document()` and `document_workbook()`: a ceiling on the
  **total** tokens a run may spend, input and output across every request.
  `token_usage` already reported what a run cost afterwards; this decides it
  beforehand. It is deliberately global rather than per node — one card's cost
  is never the question, and a workbook with 900 formula patterns is 900
  requests whose sum is the only figure that reaches an invoice.

  Enforced between requests, the only point at which a cost is known: nodes
  still queued when the tally reaches the ceiling are never sent, the cards
  already written are returned, and a `UserWarning` names how many were skipped.
  Requests already in flight are allowed to finish, so the final tally can
  exceed the ceiling by up to `max_workers` responses: a budget is an order of
  magnitude, not a to-the-token limit. Counted against
  `result.token_usage`, which spans the result's lifetime, so one budget covers
  the overview and the node cards together. A budget already spent raises
  `AiDocError` rather than sending a request that would breach it

- `include_context=` on `document_workbook()` (default `True`), and a
  keyword-only `context=` on `aidoc.build_workbook_dossier()`. Sheets that hold
  no formula — a data-only tab contributes no lineage node — now appear in the
  dossier through the context rather than being invisible to the overview

- `per_sheet=` on `save_screenshots()` (default `True`). LibreOffice is asked to
  put each sheet on a single page, which is what makes a page map onto a sheet
  at all: under the workbook's own print layout a long sheet spans several pages
  and short ones share one, so no page number maps back and the images could
  only ever be shown as an unlabelled flat list. Rendered files are named after
  the sheet they show (`demo-Synthese.png`). Pass `per_sheet=False` for the
  print pages instead. A sheet with nothing on it renders one pixel tall and is
  left out rather than shown as a broken image

- `tests/fixtures/`, holding the two workbooks `openpyxl` cannot author:
  `macros.xlsm` (a real `vbaProject.bin`) and `power_query.xlsx` (a real M
  mashup). The VBA extraction code had been tested only against a stubbed
  `olevba`, which is to say the boundary with it had never run at all; the
  fixture put `vba.py` at 99% coverage and immediately turned up the sheet
  class modules above. `.gitignore` exempts that one directory from the blanket
  Excel-file ignore, so a workbook of your own dropped in the tree stays ignored

- `--check-max-tokens` in `validate_manual.py`, which documents one node under
  several `max_tokens` ceilings and reports which of them actually cut the
  response. An OpenAI-compatible endpoint is free to ignore the parameter, and
  no test suite can answer that for the endpoint you happen to run; the check
  reports rather than asserts, and says so when a ceiling was simply never
  reached — the same prompt sampled twice comes back at very different lengths,
  so a shorter answer under a ceiling is no evidence the ceiling caused it.
  `--max-tokens` also now applies to a whole validation run

- `scripts/capture_viewer.py`, which captures the README images from a real
  report by driving the interface (clicking tabs, searching for a node) instead
  of photographing the landing state repeatedly. It records the hashes of
  `viewer.py` and `i18n.py` in `imgs/manifest.json`, and the new `readme-shots`
  prek hook fails a commit that changes either without recapturing — the README
  can no longer advertise an interface the package does not have. The hook only
  *checks*: capturing needs Playwright (`linexcel[screenshots]`), an ordinary
  commit does not

### Changed — HTML report

- **The Sheets tab shows the sheets.** It listed badges and comments and left
  the rest of the pane blank: the first cells of every sheet were already
  embedded in the document and never drawn, and the rendered image only appeared
  when the caller happened to hand in a per-sheet mapping, which nothing
  produced. Each sheet now shows its own rendered image — in a scrollable frame,
  since a sheet renders onto one page and a long one is a very tall picture —
  above a grid of its first cells, with column letters, row numbers and the
  hidden columns marked. The grid comes from `openpyxl` alone, so the tab has
  content on a machine with no renderer installed at all

- The **value card now states what it is comparing**. Reading values back is a
  headline feature and the report undersold it: one figure and a small
  provenance pill, with the workbook's own stored value mentioned only when it
  happened to differ — so in the ordinary case a reader could not tell whether
  they were looking at Excel's number or linexcel's. When both exist the card
  shows both, labelled `Excel file` and `linexcel recalc`, each with its
  provenance. Agreement is stated rather than implied by silence; a
  disagreement gets an icon, a sentence and a border, never colour alone

- Light is the default theme and dark is opt-in, via a toggle in the top bar.
  Spreadsheet work is done in light, and a report that opened dark because the
  reader's OS was dark was the wrong default for this audience. The toggle sits
  outside the graph-only tool group so it stays reachable on every tab, and
  `localStorage` is wrapped in try/catch — it *throws* inside the sandboxed
  `data:` iframe used for notebooks, and a thrown exception must never break the
  report. Cytoscape paints to a canvas and cannot resolve CSS variables, so the
  graph re-reads its colours and restyles on each flip

- The search box is a proper control: an inline SVG magnifier, a clear button,
  Escape to reset the graph, and the match count on screen in an `aria-live`
  region instead of hidden in a `title` attribute, with a distinct "no matches"
  state

- The detail panel is 440px rather than 340px, and below 560px the two value
  readings stack so the comparison survives the narrow overlay

- The top bar is three groups — identity, tabs, graph tools — instead of one
  undifferentiated row. The graph-only controls (search, sheet filter, layout,
  zoom, fit) now hide on the Overview, Sheets and Visual preview tabs, where
  they did nothing

- Accessibility: real tab semantics (`role="tablist"`, `aria-selected`,
  `aria-controls`, roving tabindex, Arrow/Home/End), a visible focus ring,
  `aria-pressed` on the layout and page buttons, and accessible names on the
  icon-only controls. Clicking a precedent or dependent now moves focus into
  the detail panel — the button that was clicked is destroyed by the re-render,
  so focus used to fall back to `<body>` and the keyboard path ended there

- Contrast fixes, with the CVD-safe palette unchanged: badge ink is computed
  from its fill (white on the amber `#eda100` was about 2:1), links use a token
  of their own, and the muted grey went from 3.3:1 to 4.7:1. The four sheet
  badges dropped their hard-coded hex pairs — one of which was a pink invisible
  in dark mode and a CVD risk against the amber — for the shared palette

- The detail panel overlays the graph below 900px instead of squeezing it, and
  the empty-state panel stands down entirely rather than covering the graph

- Ten interface strings that were hard-coded English are now translated in all
  nine languages: the layout buttons, and the whole sheet detail pane (`rows ×
  cols`, freeze, hidden columns, merged ranges, comments). A French report was
  previously part English

- Report layout moved out of per-element JavaScript `style` assignments into the
  stylesheet; only genuinely data-driven values (a palette colour, the step
  indent) are still set inline

### Fixed

- **Excel error values are shown as Excel spells them.** The engine reports an
  error as a `{"type": "Error", "kind": ...}` dictionary, and nothing turned it
  into text, so the panel showed `{'type': 'Error', 'kind': 'Na'}` — Python
  source, where the reader was looking for `#N/A`. Worse, that string could
  never equal the `#N/A` stored in the file, so the value card announced *every*
  error cell as "the recalculated value differs from the file" while both
  readings said the same thing. `#DIV/0!`, `#N/A`, `#NAME?`, `#NUM!`, `#NULL!`,
  `#REF!`, `#VALUE!`, `#SPILL!` and `#CALC!` now read as themselves, compare
  against the stored value as themselves, and a divergence warning names them in
  the same terms

- **A limit of the engine is no longer reported as a value of the cell.** A
  formula the engine does not implement — the range intersection in
  `=SUM(D2:D10 D5:D20)` — came back as an internal `NImpl` error and was
  presented as what linexcel recalculated, then set against the file's own
  figure as if the workbook were wrong. Nothing was recalculated. Such a cell
  now keeps the value stored in the file and says so, its step decomposition
  reads *not evaluated*, and a warning names the cells it happened to. Reference
  cycles (`Circ`), a cancelled evaluation, and any error kind whose spreadsheet
  meaning we cannot vouch for are treated the same way

- **A VBA project that cannot be read no longer fails silently.** Every failure
  in `extract_vba_modules()` — an unreadable project, a module stream olevba
  chokes on, oletools missing — returned the same empty mapping as a workbook
  holding no macro at all, so a `.xlsm` full of code was reported as having
  none and nothing said otherwise. The reason is now a workbook warning, as is
  the case where the file declares macros but no module could be read. A failure
  part-way through keeps the modules already read rather than discarding them:
  their procedures and call graph are real, and the warning says the rest is
  missing

- **A workbook with one macro module no longer reports five.** Excel writes a
  class module per worksheet and one for `ThisWorkbook` whether or not anybody
  puts code in them, and they are not empty — they hold `Attribute VB_*`
  declarations, so they counted. `vbaModules` now counts modules somebody wrote.
  A sheet module that does hold code — a `Worksheet_Change` handler — has lines
  beyond the attributes and is kept. Found by reading a real `.xlsm` rather than
  a stub

- A date cell previewed as `2026-01-03T00:00:00`, a timestamp nobody typed:
  `openpyxl` reads a date back as a midnight datetime and the whole ISO form was
  kept. It now reads as the day it holds, in the Sheets tab and in the dossier
  the AI overview is written from

- One unresolvable reference no longer costs the whole workbook its computed
  values. `evaluate_all` is all-or-nothing and gives up on the *first* reference
  it cannot resolve, so a single formula pointing at a closed workbook dropped
  every cell in the file back to the slow per-cell recovery. Those few cells are
  now set aside before the pass and the global evaluation completes; only the
  isolated cells lose a recomputed value. On the `stress` fixture that is 6
  cells set aside instead of 561 cells recovered one at a time.

  Guarded formulas are never isolated. `IFERROR(NOSHEET!A1, 456)` has a correct
  value despite an unresolvable reference, and blanking it would not merely cost
  that cell — every range spanning it would quietly return a smaller number.
  A workbook whose only blockers are guarded keeps the previous behaviour

- Defined names declared on a single worksheet are now collected. Only
  workbook-scoped names were read, so a formula using a per-sheet `Total` or
  `Limit` — ordinary in real files — resolved to nothing and showed up as an
  external reference. Workbook scope still wins over sheet scope for the same
  name, so a shadowed name cannot displace the one most formulas mean

- `LET` bindings and `LAMBDA` parameters are no longer graph nodes. The parser
  reports them as references because that is what they look like, so every
  intermediate a modeller named produced an "external reference" node. The
  binding is local to its formula and points at no cell; it stays visible in
  that cell's step decomposition, which is where it belongs

- Value samples never showed their provenance. The report read `sample.source`
  while the graph emits `sample.valueSource`, so the label saying a sampled cell
  came from the file rather than from a recalculation silently never rendered

- A defined name whose target sits on a sheet with an apostrophe never resolved.
  `openpyxl` strips the surrounding quotes from `DefinedName.destinations` but
  leaves the doubled apostrophes of the escaped form, so a sheet called
  `O'Brien` arrived as `O''Brien`; storing that verbatim made the label quote it
  a second time (`'O''''Brien'`) and the name pointed at a sheet nobody has. It
  became an unresolved external reference instead of an edge to the real cell.
  Found by the new `stress` validation workbook

### Changed

- The workbook system prompt now states that titles, labels and comments quoted
  in a sheet preview are citable evidence, while a sheet name alone still is not.
  Without this the model kept answering "not determined by lineage" for a
  workbook whose purpose was written in the cell above its table

- `aidoc.MAX_WORKBOOK_DOSSIER_CHARS` raised from 12,000 to 16,000 to fit the
  presentation context. An oversized workbook now sheds detail in order — long
  previews shrink, then the tail of the pattern and VBA lists, and only as a last
  resort are previews and comments dropped — so a workbook that fitted before
  loses nothing

- `document_nodes()` submits work to its thread pool a few nodes at a time
  rather than all at once, which is what lets a budget stop a run. Concurrency,
  results and partial-failure behaviour are unchanged

- `validate_manual.py` rewritten around a **local** model: it defaults to an
  OpenAI-compatible endpoint at `http://localhost:11434/v1`, checks the model is
  actually served before starting (and lists what is, if not), takes
  `--model` / `--base-url` / `--token-budget` / `--max-nodes` / `--no-ai`, and
  prints the token tally at the end. A full validation run now costs nothing and
  sends nothing off the machine

- A second validation fixture, `--workbook stress`: an English workbook built to
  break the analyser rather than to look plausible. Every Excel error value and
  its `IFERROR` guard, external and 3-D and structured references, `INDIRECT`
  and `OFFSET`, a circular pair, LET bindings, a formula past the dossier
  truncation limit, 30-deep nested `IF`, a sheet named `O'Brien's Café`, hidden
  and very-hidden and empty sheets, numbers stored as text, the 1900 leap-year
  window, and cell text aimed squarely at the report's HTML escaping. Both
  fixtures moved to `validation_workbooks.py`; `--workbook both` runs the pair,
  and `--max-nodes` keeps a local model's turnaround reasonable over the ~60
  calculation nodes the stress workbook produces

- Generated fixtures are round-tripped through LibreOffice so they carry the
  results a real Excel file stores. `openpyxl` writes formulas but never their
  values, so until now no fixture had a stored value at all and the report's
  file-versus-recalculated comparison had nothing to compare. The round-trip
  also yields honest disagreements — LibreOffice does not implement every
  function formualizer does, so the file stores `#NAME?` for `XLOOKUP` where
  linexcel computes the number — which is precisely what that comparison exists
  to surface. `--no-recalc` skips it

- `validate_manual.py --file PATH` runs the whole pipeline against a workbook of
  your own. This is the only way to exercise VBA end to end: `openpyxl` can
  preserve a `vbaProject.bin` but cannot author one, so no generated fixture can
  contain macros. The workbook is read, never rewritten. `linexcel.vba`'s
  parsing and graph integration stay covered by the unit suite, which injects
  modules directly

### Documentation

- A [Lineage coverage](https://auspect.github.io/linexcel/guide/coverage/) page:
  what is in the graph, what is represented but not resolved, and what is not
  there at all. A lineage tool is only useful if you know where it stops, and
  the honest entry is **Power Query**: a workbook whose data arrives through a
  query shows the range it loaded into and nothing about where that data came
  from — not the query, not its M source, not the table it reads. Everything
  needed is in the file (`customXml/item1.xml` carries the M source of every
  query, `xl/connections.xml` names the range each lands in), so this is a gap
  to close rather than a limit of the format; tracked in
  [#34](https://github.com/auspect/linexcel/issues/34) for a release after 1.0.
  `tests/fixtures/power_query.xlsx` pins what the graph produces today, so the
  gap is visible in the suite and not only in a document

- The README is a landing page again — install, usage, features, screenshots,
  and a table of links. It had grown to carry the AI provider matrix, the
  screenshot install commands, the language table and the data-handling rules in
  full, all of which also existed in the guide; two copies of a provider list is
  one copy too many the first time they disagree

- Three guide pages added, two of them extracted from the README so the detail
  lives in exactly one place:
  [Choosing an AI provider](https://auspect.github.io/linexcel/guide/providers/)
  (worked examples for a local runtime, a gateway and a custom callable, with
  the environment-variable table), plus
  [Languages](https://auspect.github.io/linexcel/guide/languages/) and
  [Data handling](https://auspect.github.io/linexcel/guide/data-handling/).
  The AI guide keeps what is specific to the feature — grounding, the workbook
  overview, concurrency, token usage and budgets

## [0.7.0] — 2026-08-02

### Added
- Token accounting: `result.token_usage` tallies every `document()` and
  `document_workbook()` call, exposing `input_tokens`, `output_tokens`,
  `total`, `requests` and a readable `str()`. Recovered from the abandoned
  `feat/agnostic-ai` branch, whose provider abstraction was superseded
- Counts are read from the provider when it reports them — Gemini's
  `usage_metadata` and the OpenAI-compatible `usage` block — so the figure
  matches what is billed. They are approximated only as a fallback, and
  `TokenUsage.estimated` then flags the tally
- `aidoc.estimate_tokens()`, the fallback estimator, counts CJK characters
  individually instead of letting `\w+` swallow a spaceless Japanese or Chinese
  sentence as a single word
- Optional `usage=` accumulator on `aidoc.document_nodes()` and
  `aidoc.document_workbook()`, and a `UsageReportingProvider` protocol that
  custom providers may implement to report real counts. Return types are
  unchanged, so existing callers are unaffected

- Seven more languages for `language=`, covering both the AI prompts and the
  viewer interface: `es`, `de`, `it`, `pt`, `nl`, `ja`, `zh` (with `en` and
  `fr`, nine in total). The set stays a closed allowlist — `language` selects a
  stored system prompt and reaches the generated JavaScript, so free-form input
  would be a prompt-injection and interpolation vector
- `linexcel.i18n`, single source of truth for the language list and the viewer
  interface strings, which used to be hand-maintained inside the JS template.
  The suite asserts `i18n.UI_STRINGS` and the two `aidoc` prompt registries
  cover the same languages and the same keys
- Translation provenance is stated in the README, the AI guide and the
  `linexcel.i18n` docstring: `en` and `fr` are hand-written, the other seven
  were produced with AI assistance and are not natively reviewed

- Multi-provider AI support: Google Gemini (default), OpenAI-compatible endpoints (Ollama, vLLM, LM Studio), and custom callables
- `base_url` and `provider` parameters on `document()` and `document_workbook()`
- Environment variables: `LINEXCEL_AI_BASE_URL`, `LINEXCEL_AI_MODEL`
- Optional dependency: `pip install linexcel[openai]`
- README: multi-provider documentation section
- `linexcel.__version__`, read from the installed distribution metadata
- `max_workers` on `document()` to tune AI request concurrency

### Fixed
- Workbook screenshots now work on Windows and macOS, not only Linux.
  `save_screenshots()` looked for LibreOffice and `pdftoppm` on `PATH` alone,
  which neither the Windows nor the macOS installer extends, so the renderer
  reported itself as missing on machines where it was installed. Both binaries
  are now also looked up in their standard install directory, including
  winget's package store for Poppler
- On Windows the renderer invokes `soffice.com` rather than `soffice.exe`:
  `soffice.exe` detaches and returns immediately, so the conversion was reported
  as finished before the PDF existed and the run failed with "LibreOffice did
  not produce a PDF"
- Screenshot rendering uses a throwaway LibreOffice user profile
  (`-env:UserInstallation`). A LibreOffice already open on the desktop owns the
  default profile, and the headless process would exit successfully having
  converted nothing
- `save_screenshots()` reports which of the two binaries is missing and gives
  the install command for the running platform, instead of naming both and
  assuming Debian
- The screenshot pane hard-coded its heading and its `Page N` buttons in French,
  so every report in the eight other languages was partly French. Both now go
  through `linexcel.i18n`, which gains a `page` string
- The workbook-context example in the documentation iterated
  `result.workbook_context` as if it were keyed by sheet name; per-sheet context
  lives under its `sheets` key
- `linexcel.PackageNotFoundError` was never meant to be public; the
  `importlib.metadata` import is now private
- `provider=` now accepts a plain callable, as the documentation always claimed;
  previously only objects exposing a `generate` method worked
- VBA call edges were never emitted: the procedure lookup was keyed on
  `Module.Name` while the call scanner reports unqualified names. Calls now
  resolve in the calling module first, then across modules, and an ambiguous
  name stays unresolved instead of pointing at an arbitrary module
- VBA call detection is case-insensitive throughout, matching the language:
  procedure lookups are keyed on the lowercased name, so two modules declaring
  `Taux` and `taux` no longer capture each other's calls nor defeat the
  ambiguity guard, and a function's own return assignment (`Taux = 1`) is not
  mistaken for a call
- A dotted name is a VBA call only when the qualifier is a module
  (`Module1.Taux`, now resolved exactly); `.Value` or `.Count` is member access
  and no longer produces an edge to a similarly named procedure
- `document()` no longer discards every successful card when a single node
  fails; failures are reported through a `UserWarning` and `AiDocError` is
  raised only when all nodes fail
- `to_html()` no longer fails on a `LineageResult` built without the workbook
  bytes; the sheet-preview tab is simply omitted
- Viewer template placeholders are substituted in a single pass. Chained
  replacements let `__TITLE__` and `__LANG__` be rewritten *inside* the
  already-injected graph, so a cell, sheet name, or comment containing either
  literal was silently replaced by the title — and a title ending in a
  backslash truncated the embedded JSON, blanking the viewer
- The `cells` interface string was used twice by the viewer but defined in no
  locale, so reports fell through to the raw key ("1 000 cells" in French).
  The unused `sheets_summary_title` key was dropped

### Changed
- **Breaking:** `render_html()`, `to_html()` and `save_html()` reject a
  `language` outside `("en", "fr")` with `ValueError`. It was previously
  interpolated raw into the generated JavaScript, where it could terminate the
  string literal; unknown values used to fall back to English at runtime
- `pytest` now collects the `src/` doctests, which `testpaths` used to exclude
- Generated validation artifacts are no longer tracked in the repository
- AI data-handling notes describe every provider, not just Gemini
- `save_screenshots(timeout=)` defaults to 180 seconds instead of 60. A first
  headless run builds the LibreOffice profile from scratch, which alone can
  exceed the old budget on Windows
- `linexcel.insights` exposes `find_libreoffice()` and `find_pdftoppm()`, so a
  caller can check the renderer is available before analyzing a workbook
- `linexcel.i18n` gains a `page` string, used by the screenshot page switcher

## [0.3.0] - 2026-07-14

### Added
- Localization: `en` (default) and `fr` language support for AI documentation and UI
- Sidebar worksheet overview in HTML report
- Sheet-specific screenshot embedding in HTML report
- Workbook-level AI documentation (`document_workbook()`)
- `SECURITY.md`, `THIRD_PARTY_NOTICES.md`

### Changed
- Refined AI data handling documentation and security notes

## [0.2.2] - 2026-07-10

### Changed
- Improved formula decomposition and step evaluation
- Refined dependency graph edge resolution for named ranges

## [0.1.0] - 2026-07-10

### Added
- Initial release
- Formula extraction via formualizer (Rust engine)
- Stretched pattern grouping via R1C1 canonicalization
- Dependency graph: cells, ranges, defined names, VBA procedures
- Step-by-step composite function evaluation
- Standalone HTML viewer (Cytoscape.js, fully offline)
- Optional AI documentation via Google Gemini
- LibreOffice screenshot rendering
- PyPI trusted publishing
- Cancel an embedded Datasette request when its deadline expires, return a
  scoped timeout error and leave subsequent data browsing usable.
