# Read the lineage report

A user opens the single HTML file written by `linexcel analyze` straight from
disk, sees which cells differ from their saved result, finds a cell, and reads its
source formula, both results, the step-by-step decomposition and what it depends
on, with no server and no network.

## Sub-features

- `report-open` loads from a `file://` URL and shows the workbook name and
  totals.
- `report-table` says which cells differ, or that none was found.
- `report-search` finds a cell by address, label or formula.
- `report-node` shows formula, results, decomposition and precedents of the
  chosen node, and draws it with its neighbours.
- `report-sheets` shows each worksheet with its metadata and a cell preview.
- `report-optional-parts` leaves out the parts that have no content.
- `report-offline` requests nothing outside the file.

## How to get to it (user POV)

- Open the `*_lineage.html` file that `linexcel analyze` wrote, in a browser.
- Open a file written by `result.save_html(...)` from Python.
- Display `result` in a marimo or Jupyter cell (embedded copy of the report).
- Open an investigation exported from the local application: the same look, for
  chosen cells, without the lineage view.

## Driving it with ctl

Preconditions:

- `{evidence}/reports/sales.html` exists, written by the **Analyze** step of
  [Analyze a workbook](./analyze-workbook.md) in this run.

Run one session. The steps below are for
`ctl browser --run <run> --open "{evidence}/reports/sales.html" --name report-desktop --viewport desktop`
followed by these `--step` values in order.

- **Open.** The page loads. Step `expect-text h1 :: fy26_commercial_review.xlsx`.
  The header also reads `50 formulas · 20 nodes · 21 edges`.
- **Table.** Step `expect-text #discrepancies h2 :: No cell was compared`: the
  fixture has no saved results, and the table lists its cells as `No saved value`.
  Then `shot landing`.
- **Search.** Type a cell reference and submit. Steps
  `fill #search :: Summary!C10` and `expect-count #node-list a :: 1`, then
  `press #search :: Enter`.
- **Record.** Assert what the user reads. Steps
  `expect-text #record :: =ROUND(C8-C6*RebateRate-C8*Assumptions!$D$8, 2)`,
  `expect-text #record :: $816,668.10` and
  `expect-text #record :: Precedents (4)`. Then `text node :: #record`
  and `shot node`. The text lists `RebateRate`, `Summary!C8`, `Summary!C6` and
  `Assumptions!D8`, and the decomposition down to `C6 * RebateRate 46897.9`.
- **Graph.** Step `expect-count #graph .flow-card :: 5`: the cell and its four
  precedents.
- **Sheets.** Steps `expect-text #sheets :: 18 rows × 7 columns` and
  `aria sheets :: #sheets`. One disclosure per sheet: Summary, Sales, Catalog,
  Assumptions.
- **Optional parts.** Steps `expect-count #overview :: 0` and
  `expect-count #pages :: 0`. A report made without AI documentation has no
  overview, and one without print pages no visual preview.
- **Offline.** No step. The session exits 1 if the page requests any
  non-loopback address or raises a JavaScript error; `session.json` records
  `"externalRequests": []` and `"pageErrors": []`.

The steps with `$` need single quotes in PowerShell:
`--step 'expect-text #record :: =ROUND(C8-C6*RebateRate-C8*Assumptions!$D$8, 2)'`.

## Gotchas

- A cell inside a copied formula is found by its address: `Sales!J20` lists
  `Sales!J6:J45`. Only its first cell and a sample show their values.
- The record writes results in the number format of the workbook (`$816,668.10`),
  its steps as plain numbers (`816668.1`); the JSON holds the raw value.
- The address of the page holds the node opened (`#node=c%3ASummary%21C10`): the
  Back button of the browser is how a user goes back.
- A notebook embeds the report in a sandboxed frame. That entry point is not
  driven here; say so if your change is about embedding.
