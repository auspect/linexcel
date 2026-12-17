# Limits of an analysis

`linexcel analyze` and `linexcel.analyze()` work in an isolated process, with a
limit on its time and its memory. They are the limits of `linexcel index`, `calc`
and the other questions: one index, one worker and one set of options.

| Limit | Command line | Python | Default |
|---|---|---|---|
| Time | `--seconds` | `ExecutionPolicy(seconds=...)` | 120 seconds; the questions, such as `linexcel cell`, have 50 |
| Memory | `--memory-mb` | `ExecutionPolicy(memory_mb=...)` | A quarter of the machine's memory, at least 1,024 MiB |
| Disk | `--storage-mb` | | What the data directory holds and the free space of its disk, less a reserve |

These are limits, not predictions; macOS memory supervision is sampled as
described below. Reading the source into memory, AI requests, screenshot
rendering and HTML export are outside them. Workbook inputs are never rewritten.

```python
from linexcel import analyze, ExecutionPolicy

result = analyze("book.xlsx", execution=ExecutionPolicy(seconds=600, memory_mb=4096))
print(result.graph["meta"]["execution"])
result.save_html("audit.html")
```

```console
linexcel analyze book.xlsx --seconds 600 --memory-mb 4096 -v
```

Building the index takes up to four fifths of the time, and the report the
rest: first the lineage, then the results, then the breakdown of each formula.
What time leaves out is counted in the report, never passed off as complete.
A command keeps its index for the next ones. A Python call builds its own and
deletes it.

## Results

`meta.execution.status` is `completed`, or says what stopped the analysis:

| Status | What happened |
|---|---|
| `timed_out` | The time ran out: while indexing, and the graph holds the sheets that were read, or while calculating, and some results are missing. |
| `memory_limit` | The worker needed more memory than allowed. The graph is empty, unless the deprecated `memory_retries` asked for one with saved values. |
| `storage_limit` | The data directory would hold more than allowed. |
| `busy` | Another command is replacing the index. |
| `cancelled` | The command was interrupted. |
| `crashed` | The worker ended without a result. The message gives its native error output; a low memory limit alone is not proof of the cause. |

`meta.execution.error` then holds the `message`, the `limit` and its `value`, and
in `retry` the command to run next, which allows more. It is empty when no
command can do better. `linexcel analyze` writes no report when it would be empty; the
Python result has no nodes then, and a `RuntimeWarning` says which limit to raise. A completed analysis returned its graph; it does not mean
that every formula was calculated, nor that its values match Excel.

`ExecutionPolicy(isolated=False)` works in the process of the caller, without
any limit and at the risk of a native crash. Use it where you isolate the work
yourself. linexcel never switches to it by itself.

### Fields that linexcel 2.0 removes

`meta` still has these fields of linexcel 1.23, so that a script that reads them
goes on working. JSON cannot warn: move to the field that replaces each.

| Deprecated, in `meta.execution` | Read instead | Until then |
|---|---|---|
| `failure` | `error` | `kind` and `summary` of what stopped the analysis, or `null` |
| `diagnostic`, `diagnosticTruncated`, `exitCode` | `error.message` | The error output and the exit code of a worker that died; otherwise an empty text, `false`, and `0` or `null` |
| `phase` | `error.phase` | Where it stopped, or the last phase |
| `completedPhases`, `phaseMetrics` | `phaseSeconds` | The same phases and times. Their names are those of the new analysis. |
| `memoryLimitMiB` | `memoryBudgetMiB` | The same number |
| `engineAvailable` | `isolated` | Its opposite |
| `operation` | | Always `null` |
| `attempts`, `recovery` | | Only with the deprecated `ExecutionPolicy(memory_retries=...)`, when it tried a smaller graph |

Elsewhere in `meta`, `analysisLimits.cellsPerSheet` is `null` unless the deprecated
`max_cells_per_sheet` was given, `analysisLimits.denseCells` and `recoveryDepth`
are `null`, for nothing is bounded by them, and `sourceEvidence` and
`engineCapabilities.definedNames` are empty.

One field could not stay: `rawXmlValue`, the XML spelling of a value, is no longer
in the `sourceValueProvenance` of the typed values of a range. The index does not
keep it; `value` and `storageType` are there.

## How the limits are enforced

Windows starts the worker suspended, attaches a Job Object before initialization,
then resumes it. The Job caps aggregate committed memory and kills descendants
on closure. Linux and other supported POSIX systems except macOS install
`RLIMIT_AS` before importing linexcel and clean up the
worker process group: this is a per-process virtual-address limit, **not an
aggregate RSS limit**. The `memoryLimitKind` field records this distinction.

macOS instead samples the combined resident memory of the worker's process
group through native `libproc` calls while supervising the deadline. It stops
the group when an observed sample exceeds the budget, including descendants
such as worksheet renderers. This is a **sampled limit**, not a hard allocation
cap: memory can grow between polls (normally about 50 ms plus sampling overhead),
short-lived allocations can be missed, and shared pages can be counted more
than once. Diagnostics record `memoryLimitKind="process_group_sampled_rss"`
and the observed `memoryPeakMiB`. A monitoring error stops the operation rather
than continuing without supervision. macOS may reject an address-space limit
smaller than the process's existing VM reservations; see
[Apple's resource-limit implementation](https://github.com/apple-oss-distributions/xnu/blob/main/bsd/kern/kern_resource.c).

!!! note "macOS is not tested"
    No continuous-integration job runs on macOS. The macOS limit described above
    is written from the implementation and its mocked tests on Linux; nothing
    checks it on a real macOS machine.

Linux analysis and `serve` worker subprocesses default to `MALLOC_ARENA_MAX=2`.
This bounds glibc's allocation arenas and reduces virtual-address pressure when
the native engine uses many threads or imports another workbook. An explicit
value in the caller's environment is retained, including `0`; the caller's
environment and native thread settings are preserved. Memory and time budgets
still apply. See the [GNU allocator documentation](https://sourceware.org/glibc/manual/latest/html_node/Memory-Allocation-Tunables.html).

## Coverage and semantic evidence

`meta.analysisCoverage` records the requested scope, the number of formulas and,
in `omissions`, what the report leaves out: sheets that were not read, formulas
past `--nodes`, results and breakdowns that time did not allow, references that
lead nowhere. `dependencyCompleteness` is `incomplete` when a reference could not
be resolved or a sheet was not read.

A formula that is not calculated keeps the value saved in the file, and
`notCalculated` says why, as `linexcel calc` does. `meta.coverage` counts **graph
nodes**, not cells: the engine, cache, unavailable and other categories share
them out, and divergences overlap them, with those found in the samples of a
copied formula. Typed values are not counted as recalculated formulas. Names,
code and other nodes without a value are not counted as failed calculations.

The [engine safety notes](engine-safety.md) describe capability probes and their
limits. Potentially affected formulas preserve their observed values but carry
an explicit verification limitation, propagated to represented dependents.
Neither matching a cache nor passing synthetic probes proves Excel equivalence.

## Separate optional work

The built-in AI client allows 300 seconds per HTTP request by default, configured
through `LINEXCEL_AI_TIMEOUT_SECONDS`, with no automatic retries. This transport
timeout is separate from the analysis budget. Token budgets are checked between
requests; already submitted responses can exceed the token budget as documented.
Custom providers remain responsible for their own timeout behavior. Screenshot
rendering retains its separate per-command timeout (default 180 seconds).

Private inputs, prompts, responses and reports belong in ignored local storage.
Acceptance requires a complete `validate_manual.py` run plus independent review
of the exact outputs; successful generation alone is not a factual verdict.
