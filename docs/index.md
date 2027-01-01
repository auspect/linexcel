# linexcel

Data lineage analysis for Excel workbooks.

Extracts every formula, groups stretched patterns (R1C1 canonicalization), builds a dependency graph (cells, ranges, defined names, VBA), decomposes composite functions with step-by-step evaluation, and optionally documents calculations via AI.

## Install

```bash
uv add linexcel
# AI documentation (optional)
uv add linexcel[ai]
```

## Quick start

```python
from linexcel import analyze

result = analyze("workbook.xlsx")
result.save_html("out.html")
print(result.stats)
```

See the [Quick start guide](guide/quickstart.md) for more.

## Or without writing any Python

```bash
uvx linexcel analyze workbook.xlsx        # -> workbook_lineage.html
```

See the [command line reference](guide/cli.md).

## What would you like to investigate?

| Goal | Start here |
| --- | --- |
| Explore one sheet in a large report | Choose it [above the graph](guide/html.md#focus-on-a-worksheet); the cells of other sheets that it reads or feeds remain visible. |
| Explain a particular total | [Target its output cell](guide/quickstart.md#trace-specific-output-cells) and trace its upstream calculations. |
| Find what an input feeds | [Look up nodes and their dependents](guide/quickstart.md#follow-inputs-and-assess-downstream-impact) in a whole-workbook analysis. |
| Resolve linked workbook inputs | Pass `--refs-dir ./linked`; see [lineage coverage](guide/coverage.md#other-workbooks). |
| Share findings with someone who does not have linexcel | Export a [standalone offline HTML report](guide/html.md). |
| Add explanations from your chosen model | Enable [optional AI documentation](guide/ai.md). |
| Browse imported source cells | Open the embedded [Datasette data browser](guide/datasette.md) in `serve`. |
| Read VBA in a workbook or add-in | Use [static VBA reading](guide/macros.md); inspect source and provenance without execution. |

## Guide

- [Quick start](guide/quickstart.md). Analyse a workbook, explore it, and export it.
- [Command line](guide/cli.md). Run the same analysis from a shell, with no install.
- [Lineage coverage](guide/coverage.md). What is in the graph, and what is not.
- [HTML export](guide/html.md). The standalone offline report.
- [Workbook context & screenshots](guide/context.md). What a reader sees, not
  only what the file computes.
- [Source data browser](guide/datasette.md). Read-only worksheet tables and provenance.
- [Static VBA and add-ins](guide/macros.md). Modules and procedures without execution.
- [Choosing an AI provider](guide/providers.md). Local runtime, hosted
  gateway, or your own callable; none is chosen for you.
- [AI documentation](guide/ai.md). Evidence-based cards, quotation checks, token accounting and budgets.
- [Languages](guide/languages.md). Nine locales, for both the prompt and the interface.
- [Data handling](guide/data-handling.md). What leaves the machine, and when.

## For coding agents and LLMs

[Install the linexcel skill](guide/agent-skill.md) or the
[MCP server](guide/mcp.md) to let an agent ask about a workbook.

A machine-readable documentation index is published at
[https://auspect.github.io/linexcel/llms.txt](https://auspect.github.io/linexcel/llms.txt),
linking to a rendered Markdown version (`.../index.md`) of every page in this site.

## Maintenance and evidence

- [Continuous improvement plan](continuous_improvement_plan.md). Priorities,
  issue evidence gates, specialized AI review and Markdown cleanup decisions.
- [Open-source package research](package_research.md). Optional trials,
  including Excelize display formatting.
- [Local acceptance](manual_validation.md). Complete generation and independent
  factual and visual review on the current working tree.
- [Specialized factual AI review](ai_factual_review.md). Typed claim evidence,
  independent source/image review and reproducible before/after comparison.

```{toctree}
:hidden:
:caption: Guide

Quick start <guide/quickstart>
Execution budgets <guide/execution>
Large workbooks in the web application <guide/large-workbooks>
Engine safety <guide/engine-safety>
Calculation investigation <guide/calculation-investigation>
Browsing worksheet data <guide/datasette>
Workbook library search <library>
Search, lineage and questions <guide/library-questions>
Optional Phoenix tracing <phoenix>
Local question model limits <local-question-models>
Agent workflow proposals <guide/agent-workflows>
Acceptance evidence <guide/acceptance>
Command line <guide/cli>
Skill for coding agents <guide/agent-skill>
MCP server <guide/mcp>
Lineage coverage <guide/coverage>
HTML export <guide/html>
Workbook context & screenshots <guide/context>
Choosing an AI provider <guide/providers>
AI documentation <guide/ai>
Static VBA and add-ins <guide/macros>
Languages <guide/languages>
Data handling <guide/data-handling>
Local acceptance <manual_validation>
```

```{toctree}
:hidden:
:caption: Audits

Continuous improvement plan <continuous_improvement_plan>
Factual AI review <ai_factual_review>
Open-source packages <package_research>
Power Query <powerquery_audit>
Formualizer upgrade audit <formualizer_upgrade_plan>
Historical records <history/index>
```

```{toctree}
:hidden:
:caption: API Reference

result <api/result>
analyzer <api/analyzer>
values <api/values>
aidoc <api/aidoc>
i18n <api/i18n>
refs <api/refs>
vba <api/vba>
external <api/external>
powerquery <api/powerquery>
insights <api/insights>
```
