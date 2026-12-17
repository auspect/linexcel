# Quick start

Prefer a shell? The same analysis runs from the
[command line](cli.md), with no install.

## Analyze a workbook

Analysis is isolated and bounded by default. See [execution and compatibility](execution.md)
for its limits and for results that are incomplete.

```python
from linexcel import analyze

result = analyze("workbook.xlsx")

# Interactive graph in marimo / Jupyter
result

# Standalone HTML report
result.save_html("lineage.html")

# Stats
print(result.stats)  # {totalFormulas, totalNodes, ...}
print(result.warnings)  # list[str]

# Find nodes
result.find("Summary")
result.precedents("c:Summary!B4")
result.dependents("c:Summary!B4")
```

## Trace specific output cells

Suppose you only need to explain two totals on `Summary`, in a workbook with
many supporting sheets:

```python
result = analyze("workbook.xlsx", targets=["Summary!B4", "Summary!B8"])
result.save_html("summary_lineage.html")
print(result.warnings)
```

Use actual sheet names and single-cell references from your workbook. Targets
must be sheet-qualified; ranges such as `Summary!B4:B8` are not supported.
The graph then holds only what these cells depend on, across sheets, through
names, tables, array formulas and the places `OFFSET` and `INDIRECT` lead to.
A reference that could not be resolved is drawn under its own name, and
`dependencyCompleteness` in `meta.analysisCoverage` is then `incomplete`. The
whole workbook is still read once, to build its index.

For an already generated report, use the [sheet selector](html.md#focus-on-a-worksheet)
to focus the display on a worksheet, or search all analyzed nodes to locate
a result hidden by the current filters.

## Follow inputs and assess downstream impact

```python
result = analyze("workbook.xlsx")  # whole-workbook analysis for impact review
matches = result.find("Summary")
for node in matches:
    print(node["id"])

if matches:
    node_id = matches[0]["id"]
    print(result.precedents(node_id))  # immediate inputs in the graph
    print(result.dependents(node_id))  # immediate consumers in the graph
```

Use node IDs returned by the graph: repeated formulas may be represented by a
group rather than individual cell nodes. For a downstream impact review,
analyze the whole workbook; an output-targeted graph contains only its traced
upstream lineage and can omit other consumers of the same input.

## Tune what the graph holds

```python
result = analyze("workbook.xlsx", max_nodes=5_000, max_nodes_per_sheet=1_000)
print(result.graph["meta"]["analysisLimits"])
```

| Parameter | Default | What it bounds |
| --- | ---: | --- |
| `max_nodes` | 2,000 | Formulas that get a node of their own in the workbook, each with its copies. The sheets share them, and a small sheet is not starved by a large one. |
| `max_nodes_per_sheet` | 400 | The same, in one sheet. |

The formulas past these limits share one `misc` node in their sheet, which counts
them, and a warning names the limit. Inputs, names and other kinds of nodes are
additional. A copied formula that reads more than 60 separate places of a sheet is
linked to one area around them, marked as approximate. `linexcel trace` and
`linexcel cell` still answer for every cell.

`None` keeps the default, `0` is a real ceiling, and an invalid value fails before
the source file is read. Time and memory have [limits of their own](execution.md).

## Names that linexcel 2.0 removes

They still work, with a `DeprecationWarning` that names what to use instead.

| Deprecated | Use instead | Until then |
| --- | --- | --- |
| `result.engine` | The values of `result.nodes`, or `linexcel calc` for one cell | A live formualizer workbook after `ExecutionPolicy(isolated=False)`, `None` otherwise. What `calc` refuses is `#N/A` in it. |
| `ExecutionPolicy(memory_retries=...)` | `ExecutionPolicy(memory_mb=...)` | When the calculations take too much memory, up to two smaller graphs are tried, with saved values only. |
| `max_cells_per_sheet` | `max_nodes_per_sheet` | Only the formulas among the first cells of each sheet are drawn, row by row. |
| `max_chain_depth` | `ExecutionPolicy(seconds=...)` | Accepted, without effect: sources are followed however far they go. |
| `max_dense_cells` | `ExecutionPolicy(memory_mb=...)` | Accepted, without effect: one reader takes workbooks of any size. |
| `linexcel.analyzer.inspect_workbook(data)` | `linexcel inspect` | What the headers of the file declare. |
| `linexcel.i18n.ui_payload(language)` | `linexcel.i18n.Translator` | The strings of the old report. |
| `linexcel.loader`: `load_cached_values()`, `CachedValues`, `declared_cells()` | The values of `result.nodes`, or `linexcel cell` | The saved values, read with openpyxl. `reporter` and `max_dense_cells` have no effect. |
| `linexcel.external`: `resolve_books()`, `read_workbook_values()`; the members `path`, `values`, `resolved` and `value()` of `ExternalBook` | `analyze(refs_dir=...)` | They work. |
| `linexcel.refs.stretch_ref()` | `linexcel trace` | It works. |
| The modules `linexcel.graph`, `resolver`, `sweep`, `tables`, `recovery`, `progress` and `excel_compat` | `analyze()` and `result.graph`, or `linexcel calc` | They are imported, and their constants keep their values. Their functions and classes raise `NotImplementedError` when called, for the engine they were part of is gone. |
| `--memory-retries` | `--memory-mb` | Accepted, without effect. |
| [Fields of `meta`](execution.md#fields-that-linexcel-20-removes) in the JSON | `error`, `phaseSeconds` and `memoryBudgetMiB` of `meta.execution` | Filled from the fields that replace them. |

Other functions that the analysis used inside, in the modules `analyzer`,
`cell_labels`, `decompose`, `engine`, `execution`, `formula_source`, `limits`,
`macros`, `report_table`, `rewrite`, `structure`, `structured_refs` and `visibility`,
are found until then too. The warning of each says what replaces it.

## JSON export

```python
result.save_json("lineage.json")
# or
json_str = result.to_json(indent=2)
```

## Screenshots (optional, requires LibreOffice and Poppler)

Available on Linux, macOS and Windows. See
[Workbook context & screenshots](context.md#screenshots) for the install
command on your platform.

```python
screenshots = result.save_screenshots("screenshots/")
result.save_html("out.html", screenshots=screenshots)
```
