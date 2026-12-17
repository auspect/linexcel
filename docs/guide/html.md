# HTML reports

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

This report holds the cells you chose. The one below holds the whole workbook.

## The whole workbook, in one file

`linexcel analyze` writes one HTML file beside the workbook, and so does Python:

```bash
linexcel analyze workbook.xlsx        # workbook_lineage.html
```

```python
result.save_html("lineage.html")
```

The file is complete: it needs no server and no network, and can be sent as it is.
It has the look and the verdicts of the report of `linexcel serve`, and these parts,
each one left out when there is nothing to say in it:

1. **Discrepancies.** The same table as above, for the formulas of the whole
   workbook: first the cells whose result differs from the saved one, then those that
   cannot be calculated, and those without a saved result. It lists 50 cells and says
   how many it leaves to the lineage. Of a copied formula, five cells at most are
   compared: `linexcel risks workbook.xlsx --kind stale` compares them all.
2. **Lineage.** Every node of the analysis: a list, the graph around one of them and
   its record. See below.
3. **Workbook overview**, when a model wrote one.
4. **Sheets.** Size, hidden state, frozen panes, hidden columns, merged ranges,
   comments, first cells, and the image of the sheet when there is one, with the
   description a model made of it.
5. **External workbooks.** Each one with its path, how many formulas read it, and
   whether it was read or only the values that Excel kept of it.
6. **Analysis coverage.** How many cells have each verdict, what the analysis left
   out, and the SHA-256 of the workbook.

All of it reads without JavaScript but the lineage.

## Follow a result in the lineage

Click a cell of the table, or search by address, label or formula. An address finds
the copied formula that holds the cell: `Sales!J20` opens `Sales!J6:J45`.

- The **graph** shows the chosen node with what it reads on its left and what reads
  it on its right. **Depth** goes further, up to three links. A node with many links
  is drawn in part, and the page says so; its record lists them all.
- The **record** gives the stored formula, and the canonical one when it differs,
  both results side by side, the value of each part of the formula, the cells
  compared of a copied formula, the source of a macro or of a query, and the links
  to follow.
- Your browser goes **back and forward** through the nodes you opened. **Copy
  selection link** gives an address that opens the same file at the same node.
- **Export visible view (PNG)** saves the graph as it is on screen.

## Focus on a worksheet

Choose a sheet in the list above the graph. Its formulas are drawn with the cells of
other sheets that they read or feed, in dashed cards. For example, if `Summary!B4`
reads `Sales!D10`, the `Sales` node stays beside it. Filters by kind and by verdict
combine with it, and the search says how many results they hide.

Without a filter, a large workbook opens on a map of its sheets, with the number of
links between them.

Filters change what is shown, not what was analysed. To analyse only what feeds some
results, use [`--target` or `targets=`](quickstart.md#trace-specific-output-cells).

## With AI documentation

```python
docs = result.document(base_url="http://localhost:11434/v1", model="qwen3.8")
result.save_html("lineage.html", docs=docs)
```

Each text stands in the record of its node, marked as written by a model. Its claims
are not verified: check them against the formula and the values above it.

## With screenshots

```python
screenshots = result.save_screenshots("screenshots/")
result.save_html("lineage.html", screenshots=screenshots)
```

One image per sheet, keyed by sheet name, so that each one stands under the sheet it
renders. **Actual size** shows it without reduction. See
[screenshots](context.md#screenshots) for the flat print-page alternative.

## In a notebook

```python
# In marimo or Jupyter, just output the result object
result
```

Shows the same report in an isolated frame.
