# HTML export

## Selected investigation from the local application

In `linexcel serve`, choose **Add to report** on the cells needed to explain a
finding. The **Report (N)** button of the header counts them; it opens the list
and generates the HTML report. Open a cell in **Lineage** to calculate it before
you export: a cell that was never calculated is listed as such. Each report
contains 1–20 selected nodes and optionally up to 20 saved captures (64 MiB
before embedding). It includes the source formula, saved value, latest available calculation and its date, existing documentation
in the selected language, direct relationships and declared omissions. Export
does not start new calculations or AI requests.

The report opens on a table of discrepancies. Each row gives a cell, its label,
the expected value (saved in the file), the value Linexcel computed, the
difference and a verdict, with numbers displayed in the format of the workbook.
Below the values, one sentence says where the difference starts: at this cell, when
nothing it reads differs, or at a cell further up. Open the sentence to follow what
the cell reads, source by source.

- **Differs from the cache**: the calculation does not give the saved result. The
  saved result is out of date, or Excel calculates the formula differently; the
  report does not say which.
- **Cannot be calculated**, **No saved value**, **Not calculated** and **Volatile
  formula**: there is nothing to compare, and the row says why.
- **Matches the cache**: both results agree. The row still names a stale cell that
  this result depends on.

Besides the chosen cells, the table lists up to 30 other discrepancies already known
for this version of the workbook: cells calculated earlier, and cells that a
calculation read. It says how many it leaves out. Cells that were never calculated
are not checked. A trace shows at most 40 cells over 6 levels and marks where it stops.

Each target has at most 200 nodes of immediate context and at most 200 indexed
range members across its included ranges. Counts distinguish represented
members from the number of positions in a range. The report identifies the
workbook hash, revision and report format version. Documentation associated
with another calculation is labelled accordingly.

The essential report is static HTML: it works offline with JavaScript disabled,
including its embedded captures. No live workspace is required to read it.
Captures are LibreOffice renderings and can differ from Excel's saved cache.
The downloaded file contains workbook evidence; choose recipients accordingly.

This bounded report is separate from the full analyzed-workbook viewer below.

## Standalone HTML (offline)

```python
result.save_html("lineage.html")
```

Fully offline. Cytoscape.js is embedded, so no internet is needed.

## Focus on a worksheet

For a workbook with many sheets, use the sheet selector in the **Graph** tab
to focus on one worksheet at a time:

1. Generate a report with `linexcel analyze workbook.xlsx` and open the HTML file.
2. Select `Summary` in the sheet selector (substitute a sheet from your workbook).
3. Inspect the formulas on that sheet. Directly connected nodes from other
   sheets remain visible and dimmed; unrelated nodes are hidden.
4. Choose all sheets to restore the broader graph, subject to any other filters.

For example, if `Summary!B4` reads `Sales!D10`, the `Sales` node remains as
context when you select `Summary`. This keeps a large graph easier to navigate
without hiding immediate cross-sheet connections. It does not display every
transitive dependency automatically.

The selector changes the report's display after analysis. It does not reduce
workbook loading, change the Excel file, or exclude sheets from analysis.
To restrict analysis to particular outputs and their upstream lineage, use
[`--target` or `targets=`](quickstart.md#trace-specific-output-cells).

## Investigating a result

Search returns a list of matching references, formulas and labels. Choose
whether to search the visible graph or all nodes in the analyzed workbook;
the latter includes nodes hidden by the current filters. It does not search
cells omitted from analysis. Use the arrow keys to choose a result, Enter to
open it and Escape to close the results.

The selected-cell panel keeps the formula, value provenance, decomposition,
connections and AI explanation together. Copy actions preserve the exact
reference or formula. Previous/next selection history and selection links
help return to a finding. "See sheet" opens its presentation context, and the
return action restores the graph selection, filters and camera.

On dense graphs, start with the immediate neighborhood and expand when
needed. Hidden-connection counts and the connection list make the reduced
view explicit. Coverage categories open their corresponding nodes; their
counts describe graph nodes, including grouped formulas, not individual
workbook cells. "Export visible view" saves a PNG of the current graph view.

Graph layout, zoom and filtering controls belong to the Graph tab. On narrow
screens, additional options are in the Options dialog. Formula values and
source evidence remain separate from AI prose, whose factual claims still
require verification.

## With AI documentation

```python
docs = result.document(base_url="http://localhost:11434/v1", model="qwen3.8")
result.save_html("lineage.html", docs=docs)
```

## With screenshots

```python
screenshots = result.save_screenshots("screenshots/")
result.save_html("lineage.html", screenshots=screenshots)
```

One image per sheet, keyed by sheet name, so the **Sheets** tab shows each one
under the sheet it renders. See [screenshots](context.md#screenshots) for the
flat print-page alternative.

## In a notebook

```python
# In marimo or Jupyter, just output the result object
result
```

Renders an isolated iframe with the interactive graph.
