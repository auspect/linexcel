# Command line

Everything the Python API does deterministically, without writing any Python:

```bash
uvx linexcel analyze workbook.xlsx
```

`uvx` runs it without installing anything. Installed in a project, the same
command is available as `linexcel`, or as `python -m linexcel` when the
console script is not on `PATH`:

```bash
uv add linexcel                 # pip install linexcel
uv run linexcel analyze workbook.xlsx
```

Deterministic by default: nothing contacts a model unless you ask for it.

## Output

Writing `<workbook>_lineage.html` next to the workbook is the default: one offline
file that opens on the cells whose result differs from the saved one, followed by
the lineage, the sheets and the coverage. See [HTML reports](html.md).

| Option | |
|---|---|
| `-o`, `--output PATH` | Where the HTML goes. `-` writes to stdout. |
| `--json PATH` | Also write the graph as JSON. `-` writes to stdout. |
| `--no-html` | Skip the HTML report. Use with `--json`. |
| `--language {en,fr,es,de,it,pt,nl,ja,zh}` | Interface and AI prompt language (default `en`). See [Languages](languages.md). |

Progress, statistics and warnings go to **stderr**, so `-` is safe to pipe:

```bash
linexcel analyze workbook.xlsx --json - --no-html | jq '.meta.stats'
```

The graph comes from the index that [the questions below](#ask-one-question-at-a-time)
read, and its results are those of `linexcel calc`. The index is built at the
first command about a workbook and reused by all the others, until the bytes of
the workbook change.

| Option | |
|---|---|
| `--nodes N` | Most formulas that get a node of their own, each with its copies (default 2,000, and 400 for one sheet). The others are counted in one node of their sheet, and a warning says so. |
| `--target SHEET!A1` | Only what feeds this cell. Repeatable. |
| `--refs-dir DIR` | The workbooks and add-ins this one refers to. |
| `--time-budget SECONDS` | Ceiling on the step-by-step breakdown of the formulas (default 300), within `--seconds`. |
| `--data-dir DIR` | Where the index is kept (default `~/.linexcel`). |

## Before committing to a long run

`--dry-run` reads the sheets, the area each one declares and the linked
workbooks, and stops there. A declared area is not a count of cells, and the
size of a file cannot predict how long it takes: no ETA is displayed.

```bash
linexcel analyze workbook.xlsx --dry-run
linexcel analyze workbook.xlsx --seconds 600 --memory-mb 4096 -v
```

An analysis stops by itself after 120 seconds, where the questions below stop after
50, and within the same memory: a quarter of the machine's, at least 1,024 MiB.
`--seconds`, `--memory-mb` and `--storage-mb` raise these limits. AI,
screenshots and export are not counted in them.

A command that a limit stopped says which one, its value and what to run next:

```text
linexcel: The index had 84 s of it. The time allowed ran out: --seconds is 120 s.
What was read is kept, but a build starts from the beginning: allow it about 240 s,
with a tool that waits as long or in the background.
retry: linexcel analyze workbook.xlsx --json graph.json --seconds 3600
```

It still writes what it has, without starting AI or screenshots, and no report when
it has nothing. It exits with
status 3. `meta.execution.error` of the JSON holds the same message, limit and
command. Status 2 means that the request or the file must change, and 130 that
the command was interrupted. See [execution](execution.md).

## Ask one question at a time

Nine commands answer one question about a workbook with one bounded line of
JSON. They are made for a script or a coding agent: no reply exceeds 16 KiB
unless you ask for more, and a longer answer comes in pages.
A coding agent can learn them from the [linexcel skill](agent-skill.md), or
call them through the [MCP server](mcp.md).

| Command | Answers |
|---|---|
| `linexcel inspect book.xlsx` | What the file declares: size, sheets and the area each claims, linked workbooks, and the limits in force. Builds nothing. |
| `linexcel sheets book.xlsx` | The sheets, with the formulas and inputs found in each. |
| `linexcel cell book.xlsx 'Sheet1!B2' 'Costs!A1:D40'` | The formula and the saved value of cells and ranges. |
| `linexcel trace book.xlsx 'Sheet1!B2'` | The cells, ranges and names it reads, nearest first; with `--direction dependents`, what reads it. |
| `linexcel links book.xlsx` | The other workbooks it refers to, and which sheets read which. |
| `linexcel calc book.xlsx 'Sheet1!B2'` | The result of one cell calculated now, beside the saved one. |
| `linexcel risks book.xlsx` | What deserves a second look: numbers typed inside formulas, breaks in copied formulas, errors, inputs nothing reads, links. |
| `linexcel diff old.xlsx new.xlsx` | What changed between two versions: typed values, formulas, rows and sheets. |
| `linexcel index book.xlsx` | Builds the index now, rather than at the first question. |

```bash
linexcel inspect book.xlsx
linexcel sheets book.xlsx
linexcel cell book.xlsx 'Summary!B4'
linexcel cell book.xlsx 'Data!A1:F500' --fields formula --limit 100
```

All but `calc` read facts saved in the file. No macro runs, no other workbook
is opened but those of `--refs-dir`, and the workbook is never modified. A range gives the cells
the file holds; a cell named by its own address is always answered, with the
saved status `absent` when the file has no value there.

### What deserves a second look

`linexcel risks book.xlsx` lists findings by sheet, row and column, after those
of the defined names. `--kind` keeps some of them: `--kind error,external`.

| Kind | A finding is | It also gives |
|---|---|---|
| `constant` | A number typed inside a formula. Not 0 or 1, nor a number that is alone where a function counts columns, digits or places, as in `ROUND(A1,2)`. | `numbers` |
| `unread` | A typed number, date or boolean that no formula reads, directly, in a range or through a name. A text is not reported: most are labels. A workbook without formulas lists all its numbers. | |
| `inconsistent` | A cell that breaks a formula copied down a column or across a row: up to three cells between two copies of it, which hold another formula or a typed value. A row of totals, or any formula that is itself copied the other way, is part of the table and is left out. | `expected`, the copied formula at that cell |
| `error` | A saved error, or a formula or a name that holds `#REF!`, even when `IFERROR` hides it. | |
| `external` | A formula or a name that reads another workbook. | `workbooks` |
| `dynamic` | A formula that builds a reference with `OFFSET` or `INDIRECT`. | `functions` |
| `volatile` | A formula that calls `NOW`, `TODAY`, `RAND`, `RANDBETWEEN`, `RANDARRAY`, `CELL` or `INFO`. | `functions` |
| `stale` | A saved result that a calculation does not give. Only when named: `--kind stale`. | `calculated` |

A finding is a fact to check, not a mistake. One that a copied formula repeats
is given once, at its first cell, with the number of `cells` and the `last`
one. Unread inputs that follow each other down a column are one range, cut at
every 50,000 rows.

`coverage.scope` names the kinds looked for. When the import stopped early,
`unread` is left out and `coverage` says so, for any formula that was not read
could be the reader. Charts, pivot tables, validation rules and macros can
read a cell too, and are not looked at.

`--kind stale` calculates each formula of the workbook that has a saved result,
in the isolated process of `calc`, and lists each cell where the two differ. It
takes far longer than the others: allow it time, or follow the cursor. Results
that depend on a volatile function are left out, for they never stay the same.
Those that `calc` would refuse, or that depend on more than 20,000 cells, are
counted in `coverage`, and the pages that follow say that some were met.

A search that reaches `--seconds` returns what it found, perhaps nothing, with
a cursor to go on from, and `coverage` says that it is not complete. So does
`diff`.

### What changed between two versions

`linexcel diff old.xlsx new.xlsx` lists the changes in the order of the newer
workbook: defined names, then sheets that came or went, then cells by sheet,
row and column. `change` is `added`, `removed` or `changed`, and each cell
shows its `old` and its `new` side.

| `--kind` | A change is | By default |
|---|---|---|
| `input` | A typed value that changed, came or went. The text `"1"` and the number 1 are two values, an empty text is not a blank, and a number format is not compared. | Yes |
| `formula` | A formula or a defined name that changed, came or went. | Yes |
| `result` | A saved result that changed while its formula did not. One input can change thousands of them: without this kind, a warning says that there are some. | No |

Excel rewrites references when rows move, and linexcel does the same before it
compares: rows inserted in the middle of a sheet are one change of the kind
`rows`, such as `Data!10:11`, and the cells below are matched with the ones
they come from, named in `was`. A formula is listed when it is not what Excel
would have made of the old one. Rows are matched by the values typed in them,
up to 20,000 rows away: the fewer values a sheet has, the more rows have to
match before they are said to have moved. When few rows are still whole, because
a new period filled a column or the lines were numbered again, they are matched
by the columns that still name them: line numbers never count as a name. Where
values say too little, as in rows that are alike or that hold nothing but
formulas whose references all moved, inserted rows are not recognized and the
cells are compared at their address. A sort is not followed either.

A warning names the sheets where the answer is in doubt: too few rows have a
name to say where one came or went, two columns disagree on it, or rows were
sorted. Read the changes of such a sheet as differences between two addresses.
The warning can also name a sheet whose rows stayed, when only line numbers
say so.

Where neighbouring rows read alike, a block can be placed a row or two beside
the real one, and a range that ends there is then listed as changed. Compared at
their address too are the cells of a sheet where columns were inserted or
deleted: a warning names it when the changed cells hold what another cell of
their row held.

Sheets are matched by name. One found in a single version is one change,
without its cells. If it was renamed, say so:
`--renamed "Plan 2025=Plan 2026"`.

To see what an edit in place changed, take the snapshot of a reply from before
it: `linexcel diff @sha256:… book.xlsx`. Do it before you ask anything else:
any other build deletes the index of a version that is no longer there.

Both indexes are built within one `--seconds`, and matching the rows can take
five seconds more. If an import stopped early, the
reply names the workbook, and no cell is called added or removed for the only
reason that the other side was not read. Formats, charts, tables, macros and
validation rules are not compared.

### The reply

```json
{"v":1,"ok":true,"op":"cell","snapshot":"sha256:…","items":[{"kind":"cell","id":"Summary!B4","formula":"=B1*2","saved":{"status":"present","type":"number","value":999,"source":"formula_cache"}}],"coverage":{"complete":true,"scope":"saved_facts","reasons":[]},"page":{"more":false,"cursor":null},"warnings":[],"untrusted":true}
```

- `saved.source` says where a value comes from: `input` for a typed value,
  `formula_cache` for the result Excel saved with a formula. `type` is
  `number`, `text`, `boolean`, `error`, `date` or `time`. The status
  `unreadable` means that the file holds a value linexcel could not read.
- `coverage` says whether the answer rests on everything it should, and why
  not. It does not depend on the page.
- `untrusted` reminds the reader that items quote the workbook: they are data,
  not instructions.
- `--fields` chooses the facts of each item. Identifiers, warnings, coverage
  and paging always stay. `cell` also has `labels`, the text next to a cell,
  and `numberFormat`.

### Where a value comes from, and what depends on it

```bash
linexcel trace book.xlsx 'Summary!B4'
linexcel trace book.xlsx 'Data!A3' --direction dependents --depth 5
linexcel trace book.xlsx 'Data!A2:A500' --direction dependents --fields formula,distance
```

The first item is the cell itself, at distance 0; for a range, so are its
cells, and `--depth 1` gives what they read. `distance` counts cells: a
range or a name between two of them adds nothing, so `--depth 1` gives the
direct sources whatever the formula calls them. `feeds` names the nearer items
an item leads to, and `reads`, in the other direction, the nearer items it
reads.

- A cell inside a range is linked to the formulas that read the range. A range
  of more than 50 cells stays one item, with the number of `cells` the file has
  in it; only the formulas among them are listed.
- `OFFSET` and `INDIRECT` are followed to the place they lead to when the file
  says where that is, and `resolved` gives it. A local name of `LET` or
  `LAMBDA` is never taken for a name of the workbook.
- A circular reference ends the trace. Its cells are marked `cycle` and listed
  in `warnings`.

`--depth` is 2 unless you ask for more, and `--nodes` limits how many items are
visited, over all pages: 200 by default, 5,000 at most. What a limit or the
workbook leaves open makes `coverage.complete` false, with the reason and the
option to change, and `boundary` marks the items where it happens:

| `boundary` | Meaning |
|---|---|
| `depth`, `node_budget`, `edge_budget` | More lies beyond: raise `--depth` or `--nodes`. |
| `unresolved_external` | A cell of a workbook that was not supplied. `saved` is the value the file keeps of it. |
| `unsupported_reference` | A reference linexcel could not resolve. The formula can read more than what is listed. |
| `source_index_incomplete` | A sheet the index holds in part. |
| `power_query`, `macro` | Filled by a query or a macro, which is not followed. |
| `cycle` | Part of a circular reference. It leaves nothing out. |

A formula whose reference could not be resolved may read any cell. When the
workbook has one, the answer about the dependents of a cell is not complete, and
says which formulas to check.

### Links

```bash
linexcel links book.xlsx
linexcel links book.xlsx --from rates.xlsx
linexcel links book.xlsx --from Data --limit 100
```

Without `--from`, there is one item for each workbook the file refers to, then
one for each pair of sheets where the formulas of one read the other. Each has
the number of `formulas` and an `example`. `unresolved` counts those that read
anything there that the files of `--refs-dir` do not give. With `--from`, the formulas
that read that workbook or that sheet are listed, with what each reads there. A
link through a name counts for the sheet behind the name.

### Calculating one cell

```bash
linexcel calc book.xlsx 'Summary!B4'
```

```json
{"kind":"cell","id":"Summary!B4","formula":"=B1*2","saved":{"status":"present","type":"number","value":999,"source":"formula_cache"},"calculated":{"status":"completed","type":"number","value":12},"comparison":"different"}
```

`calc` calculates the cell and everything it depends on, in the isolated worker
of `linexcel serve`, within `--seconds` and `--memory-mb`. It never uses a saved
result in place of a calculation. `comparison` is `equal`, `different`, or
`unknown` when the file has no saved result. `volatile` marks a result that
changes each time, as with `RAND` or `TODAY`.

An Excel error such as `#DIV/0!` is a result like another, with status 0. When
the cell cannot be calculated, because of a function the engine does not have,
a missing sheet or name, a circular reference without iteration, or
more than 20,000 formulas to calculate, the command exits with status 3 and the
code `unsupported`. The message says what is missing, and `known` gives the
formula and the saved value. When only a build that ran out of time is in the
way, the error is the `limit` of that build, and its `retry` reads the rest.

A formula that reads a workbook that was not supplied is calculated from the values
Excel kept of it in the file. `linkCache` then names the workbooks, and
`coverage.complete` is false: those values can be older than the workbook. Supply it
with `--refs-dir` to calculate from its present content. When the file does not keep
every cell the formula reads, the result is refused and the message names the first
one that is missing.

### Pages

A reply holds at most 25 items and 16,384 bytes. `--limit` raises the first to
200 and `--bytes` the second to 1,048,576. When `page.more` is true, repeat the
same command with `--cursor` and the value of `page.cursor`. Items come in
workbook order, then by row and column; those of `trace` come nearest first.

A cursor is valid for one question on one state of the workbook: only `--limit`
and `--bytes` may change between two pages. Once the file changes, the command
refuses it with the code `stale_cursor`.

### Errors

An error is a JSON line too, on stdout:

```json
{"v":1,"ok":false,"op":"cell","snapshot":"sha256:…","error":{"code":"limit","phase":"reply","message":"The next item needs a reply of 2391 bytes, over the --bytes limit of 2000.","limit":"--bytes","value":2000,"unit":"bytes","required":2391,"retry":["linexcel","cell","book.xlsx","Data!C1","--bytes","2391"]}}
```

`retry` is a command to run next. It is never the one that just failed: when no
command would get further, it is `null` and the message says what to change. A
limit names the option that sets it, with the value in force.

| Status | Meaning | Codes |
|---|---|---|
| `0` | A reply, which can be an empty page. An Excel error in a cell is data. | |
| `1` | linexcel failed. | `internal` |
| `2` | The request or the file must change first. | `usage`, `unreadable`, `unknown_sheet`, `unknown_snapshot`, `invalid_cursor`, `stale_cursor` |
| `3` | A limit or another command stopped the work, or the cell cannot be calculated. | `limit`, `busy`, `unsupported` |
| `130` | Interrupted. | `cancelled` |

When standard output cannot take the reply, because the disk is full or the
reader has left, the error goes to standard error. A command that ends with
nothing on either was ended from outside, by another program or by the system:
run it again.

### The index

The first question about a workbook builds an index on disk, in the isolated
worker of `linexcel serve`; the next ones read it. The
file is hashed each time, so a question never gets the answer of an earlier
version. A new index replaces the previous one only once it is complete: after
a failed build, the error gives the previous `snapshot`, which
`linexcel cell @sha256:… 'Summary!B4'` still reads.

| Option | Default | |
|---|---|---|
| `--data-dir DIR` | `~/.linexcel` | Where the indexes are kept, in `cli/`. |
| `--refs-dir DIR` | none | Folder of the workbooks and add-ins this one refers to. It is part of what is indexed: give it to every command. |
| `--seconds N` | 50 | Time allowed to the command, at most 3,600. Building the index takes most of it. |
| `--memory-mb N` | A quarter of the memory in steps of 512 MiB, at least 1,024 | Memory allowed to build an index, or to calculate. |
| `--storage-mb N` | As for `serve` | Most the data directory may hold. |

An index is deleted when its workbook changes or is deleted, at the next build.
`linexcel index book.xlsx --rebuild` builds it again.

Builds and calculations that share a data directory take turns, across
workbooks and processes, from the CLI and from the MCP server. Each command can
wait up to `--seconds` for its turn, which takes nothing from the time of its
own work. A wait that times out returns a limit error with a longer retry when
possible. Reads of existing indexes can continue.

The default time is short because the shell of a coding agent often kills a
command after one or two minutes, and a build that is killed leaves nothing.
When time runs out, `index` exits with status 3 and keeps what it read.
`sheets` then marks the sheets it did not reach `not_imported`, and `cell`,
`trace` and `calc` refuse to answer for them. The error estimates the time the whole workbook
needs, and its `retry` asks for more. A build does not resume where the last one
stopped: run that command in the background, or with a longer timeout. Until it
ends, the other commands answer from what was read.

## Trace only the outputs you need

For a large workbook, start with the result you want to explain:

```bash
linexcel analyze workbook.xlsx --target "Summary!B4" -o summary.html
```

Trace several outputs by repeating the option. Quote references containing
spaces; for sheet names containing commas, keep Excel's inner single quotes:

```bash
linexcel analyze workbook.xlsx --target "Summary!B4" --target "Summary!B8"
linexcel analyze workbook.xlsx --target "'Costs, FY26'!A1" -o costs.html
```

Replace these example references with cells in your workbook. Each target must
be a sheet-qualified single cell, not a range. The analysis follows static
upstream dependencies across sheets without requesting global recalculation.
It does not guarantee selective loading or a fixed reduction in memory use.
Dynamic references and truncated traces can omit dependencies from the graph;
check the report's warnings.

To explore a complete report one worksheet at a time, choose
the sheet [above its graph](html.md#focus-on-a-worksheet). That is a display filter,
not a CLI option for excluding worksheets from analysis.

## Watching it run

`--verbose` draws progress per sheet through the two phases that take the
time, reading the values the file stores and sweeping it for formulas,
then prints what each phase cost. It writes to stderr, so it never mixes into
`-o -` or `--json -`, and it draws bars only when stderr is a terminal: a CI
log gets one plain line per phase instead of thousands of redraws.

Install `linexcel[progress]` for the bars. Without it the same phases and the
same timings are printed unadorned; nothing else changes.

The exit status is `0` on success, `2` on a failure the tool recognises (an
unreadable workbook, a contradictory pair of options), and `130` on Ctrl-C.

## What goes into the graph

| Option | |
|---|---|
| `--refs-dir DIR` | Folder holding the workbooks this one links to, and the add-ins whose VBA it calls. Without it a formula reading another file is calculated from the values Excel kept of that file, if any, and says so. See [Other workbooks](coverage.md#other-workbooks). |
| `--screenshots DIR` | Render each sheet to a PNG and show it in the report. Needs LibreOffice and Poppler; see [Screenshots](context.md#screenshots). |
| `-v`, `--verbose` | Progress while it runs, and per-phase timing, on stderr. |
| `--time-budget SECONDS` | Ceiling on the step-by-step decomposition (default 300). Past it, cells keep their values and lose only their breakdown, and the report says so. |
| `--target SHEET!A1` | Keep only what this cell depends on, through `INDIRECT` and `OFFSET` too when the file says where they lead. Repeatable; comma-separated cells are accepted, with Excel quotes around sheet names containing commas (`'Costs, FY26'!A1`). Only relevant names, VBA and Power Query context remain. |
| `--dry-run` | Say what the file declares: sheets, the area each declares, linked workbooks and the time limit. Stop without analysing it. |

## Lazy application

```bash
uvx linexcel serve --open --port 8765
```

Use `uv run linexcel serve` from a development checkout. `--open` opens the
default browser while retaining a copyable terminal URL. `--port 0` chooses a
free port and prints its actual address. Invalid ports fail before creating
workspace storage; an occupied port suggests selecting another port. Closing
the browser leaves the server running; stop it with Ctrl+C.

Standalone `serve` keeps projects until you delete them. Use
`--retention-days N` only when you want automatic expiry. The private local
profile lives in `--data-dir` (default `~/.linexcel`); keep this directory to
retain your workspace across server restarts. A newly opened browser uses the
single-use link printed by `serve`. To reconnect another browser while the
server is running, use:

```bash
linexcel session-link --data-dir ~/.linexcel
linexcel doctor --data-dir ~/.linexcel --ai --ai-model qwen3.8
```

The session link expires after ten minutes. `doctor` checks installed tools,
storage and configured model discovery without generating documentation.
Model discovery does not establish that image analysis works.

`serve` reads the machine to set its resource limits and prints them at
startup. These options replace a limit:

| Option | Default | |
|---|---|---|
| `--memory-mb N` | Half of the physical memory in whole GiB, at least 2,048 | Memory in MiB that all running operations may request together. One operation cannot request more. |
| `--max-storage-mb N` | Space used, plus free space minus a reserve | Disk space in MiB for all workspaces, their indexes and results. The reserve is 10% of the disk and at most 10 GiB. |
| `--max-upload-mb N` | 256 | Size in MiB of one import, references included. |
| `--import-seconds N` | 3,600 | Default duration in seconds of an import, a graph construction, sheet captures or a report, from 1 to 3,600. The **Long operations** field of the settings starts at that value. |
| `--workers N` | 2 | Operations that run at the same time. |

`doctor` accepts `--max-storage-mb` with the same default. For the cost of a
large import and the message that each limit produces, see
[Open a large workbook in the web application](large-workbooks.md).

The workspace actions provide an archive download and restoration. An archive
contains the workbook, supplied references, retained results and captures;
it excludes browser credentials and indexes. Restoration creates a new project
and rebuilds its index. Prior results remain historical evidence and are not
reused as current calculations. Keep archives private when their sources are
private. Older browser-owned projects can be recovered explicitly from the
local workspace; recovery preserves the original project.

### The disk index

Each project keeps its structural index in `index-v6.sqlite` (index schema 6).
Formulas, names, ranges and any unusual cell keep one record each. A literal
value that can be rebuilt exactly is stored as one value in a row of its
sheet's grid instead of a compressed record with three SQLite indexes on top.
Reading a cell gives back the same node as before, field by field, with
one exception: the provenance of a stored value is now its sheet (workbook
SHA-256, worksheet part, sheet state) plus the value, and the XML spelling of
the number or the shared-string index (`rawXmlValue`) is no longer kept for
grid cells. Formula caches and cells kept as records still have it.

Measured on the public corpus (Windows, quiet machine): the index of the DGT
election table (103 MB of workbook, 18.1 million values, no formula) takes
92 MB and imports in 569 s; the ONS population tables (50 MB, 11.2 million
values) 26 MB in 321 s; the generated fpna model (20 MB, 2.5 million values
and 175,000 formulas) 357 MB in 188 s, of which 230 MB are its formulas.
Schema 4 needed 10,969 MB, 6,717 MB and 2,022 MB. The Sheets view still copies
every cell into a database of its own: 9,830 MB for DGT and 6,027 MB for ONS,
prepared in 585 s and 390 s. When the storage quota is smaller than that copy,
the preparation stops on the quota and the view says so. The launcher takes its
default quota from the free disk space, and `--max-storage-mb` sets another
one. When the preparation completes, the Excel presentation still refuses
sheets this large (its size limit).

After upgrading to schema 6, reimport each existing project once to rebuild
its dependencies with the new `LET` and `LAMBDA` scoping rules. The project
shows a reimport button and keeps the original workbook. Until you reimport,
views that need the index show a notice and library search omits the project.
Starting the server leaves the old index on disk. Reimporting deletes that
index and its graph and data views, then builds the new index from the kept
workbook. Restoring an archive also builds a fresh index.

An import publishes what it does within its budgets. Its own work ends 5 s
before the end of the time budget, counted from the server's start of the
task; those seconds are kept for links, VBA, counts and publication
(measured on the corpus at 0.07 to 0.40 s after the last phase, 1.2 to 2.2 s
with the worker's start and exit, the election table included). That end
grows with the formulas read (about 7 µs a formula: 1.2 s for 150,000
formulas, 3.3 s for 450,000; 1,000,000 formulas overran 5 s and the task
timed out; 7.6 s once the margin let it finish), so the margin is 20 µs a
formula read when that is more than 5 s: 20 s for a million formulas. Reading sheets may use half of the storage left
when the import starts. Reading stops before a sheet, or after every 10,000
cells, as soon as the time left no longer covers the predicted analysis of
the formulas of the sheets already read whole at its fastest: 0.30 ms a
formula, the fastest rate measured, with no margin. Reading thus stops only
when that analysis could not fit even at best; a slower analysis is covered
by the safety net below. With the earlier reserve, 1.25 x 0.65 ms, the
public energy model (233,410 formulas, analyzed at 0.41 to 0.52 ms) stopped
reading with 29 to 40 % of its budget unused and whole sheets not imported.
The formulas of the sheet being read are not counted:
it is read as long as the sheets before it stay covered, and its formulas
are then analyzed as far as time allows, the rest marked "not analyzed"
(below), rather than rolling back a sheet that could be read. A sheet of
values alone may therefore use most of the budget. The sheet the
import stops in is rolled back; it and the following sheets are marked "Sheet
not imported" in Diagnostics, with the reason. A formula reading such a sheet
is refused: its cells are unknown, never blank. A memory stop still ends the
import without an index.

The formula analysis that follows checks the deadline before each formula.
The formulas it does not reach keep the diagnostic "Formula not analyzed":
their saved values, when the file holds them, are still shown, their sources
are unknown, and a calculation
reaching one is refused; formulas analyzed that read only values are
calculated. Their sheets are published as partial for the time budget, with
the number of formulas not analyzed. Every formula and defined name carries
that diagnostic from the moment it is read until it is analyzed, so nothing
is written at the deadline and every view of the node sees it. Data regions
are described only for the sheets whose predicted description (1.25 x
5.5 µs a saved value) ends before the deadline; the others are listed as
"Data regions skipped: budget", with every value and formula complete. This
rate, like the final 5 s, stays cautious: a region description cannot be
stopped once started, and running past the end of the task would publish
nothing. On the public election table it predicted 125 s for 64 s measured
and skipped the regions with 73 s left. In a
partial import, the uses listed for a cell can miss a formula not imported or
not analyzed; the banner, the cell list and the Sheets view say that the import
is partial.

When time cut the import, Diagnostics says what stopped (reading, analysis,
regions) and proposes a reimport with a budget that counts the whole import:
the reading time and the formulas and values found, extrapolated from the
share of worksheet XML read; the analysis of every formula and the regions,
at the rates measured on this import when it analyzed at least 2,000
formulas or described at least 10,000 values, else at the cautious rates
above; links and VBA as measured. The total plus 25 % and the final 5 s,
and never less than what the reimport's own reading check needs to read
every sheet (the time before reading, the whole reading and the reserve of
every formula, plus the final 5 s), is
rounded up to the minute, at least a minute more than the budget used, at
most 3600 s. Above that maximum it says so and the published sheets remain
available. It adds "Uncertain estimate" when less than 20 % of the workbook
was read or a rate that was not measured weighs more than a quarter of the
prediction. Each index records its phase times and counts under
`importTimings`. The default budget of an import, a graph construction,
sheet captures or a report is 3600 s, the longest duration of an
operation; `linexcel serve --import-seconds N` sets another default (1 to
3600), and the **Long operations** field of the settings still lets each
user choose their own. A proposed budget goes in that field when you accept
it.

A block of at least 10,000 saved values without formulas becomes a data
region: one node of kind `data` with its bounds, header names, a type per
column, a fingerprint and a bounded preview. A range node that reads a region
lists it under `dataRegions` with the exact sub-range read, and the
neighbourhood shows the link. Calculation still reads every cell of a range.
The detection rule and its mixed cases are in
`docs/reading_resilience_data_node.md`.

The application imports a structural index, then loads node pages and bounded
neighborhoods as you explore. Selecting a formula cell immediately starts a
fresh targeted calculation of that cell and its dependency closure, including
when the graph first opens. Simultaneous visits to the same active calculation
share its task. Source inputs and static VBA do not request calculation.

The source formula and saved Excel value appear independently of the calculation.
Its result, coverage and dependency steps arrive asynchronously. Those steps
describe engine values after the targeted evaluation; they are not a trace of
executed branches or separate evaluations of each sub-expression. Unknown,
unsupported and failed results remain explicit and do not stop navigation.

The graph retains its camera and existing node positions during selection and
polling. Back restores a bounded navigation snapshot; Fit and Center remain
explicit controls. Neighborhoods contain at most 200 nodes and can span 1–20
levels. A small cache of six neighborhoods is scoped to the workbook revision,
index generation, target and depth; it does not cache away the fresh calculation.
Dense overview labels still need zoom or the reader panel for individual cells.

From a selected cell, add the finding to an investigation and export the
selection as [offline HTML](html.md#selected-investigation-from-the-local-application).
The report freezes the source revision and available evidence at export time.

AI documentation remains a separate explicit request. Browsing and targeted
calculation do not call a model. For saved worksheet data, see
[the embedded data browser](datasette.md).

Enable documentation with an explicitly selected server configuration:

```bash
linexcel serve --ai --ai-base-url https://gateway.example/v1 \
    --ai-model model-id --ai-vision-model vision-model-id \
    --ai-token-budget 100000 --ai-max-tokens 12000
```

`--ai-token-budget` bounds each documentation task. Library questions have a
separate cumulative allowance, `--ai-question-token-budget` (default 64000),
because every tool step resends the question's history.

`LINEXCEL_AI_API_KEY` supplies the credential. For a remote endpoint,
`OPENAI_API_KEY` is also accepted; this generic key is withheld from loopback
endpoints. The server does not load `.env` automatically. Set its environment
before starting it, and keep credentials out of command lines.

Each text document normally uses two requests: drafting and specialized review.
The per-task budget includes both. An empty, truncated or failed review fails
that operation without blocking navigation; a finished operation that exceeds
the server's budget is also reported as failed. Review improves the evidence
checks but does not certify the prose.

The optional `--ai-stream` collects a streamed response before validating it.
`--ai-reasoning-split` and `--ai-thinking disabled|adaptive` explicitly forward
those gateway-specific request fields. Use them only when the selected endpoint
supports them. `--ai-max-tokens` caps each response separately; none of these
options changes the selected endpoint or model.

For llama.cpp templates that support it, use
`--ai-chat-template-thinking disabled` (or `enabled`) to send
`chat_template_kwargs.enable_thinking`. This is separate from `--ai-thinking`:
a server accepting `thinking.type` may still ignore it. Omit the template option
unless the endpoint supports it; both settings contribute to documentation cache
identity. Manual acceptance exposes the same choice as
`--chat-template-thinking disabled`.

For runtimes supporting `reasoning_effort`, `--ai-reasoning-effort none` requests
direct answers explicitly; manual acceptance exposes `--reasoning-effort none`.
The field is omitted by default, contributes to documentation cache identity,
and applies to both text and vision requests. Check support on the selected
runtime before setting it.

## AI documentation

Opt-in, and it needs the `ai` extra, which `uvx` can add on the fly:

```bash
uvx --from "linexcel[ai]" linexcel analyze workbook.xlsx --ai-docs \
    --base-url http://localhost:11434/v1 --model <tag>
```

No provider is chosen for you. Name the endpoint on the command line, or set
`LINEXCEL_AI_BASE_URL`, `LINEXCEL_AI_MODEL` and `LINEXCEL_AI_API_KEY`. See
[Choosing an AI provider](providers.md#environment-variables).

| Option | |
|---|---|
| `--ai-docs` | Document the workbook and its nodes. |
| `--deterministic-only` | Lineage only. The default, and worth passing explicitly in a script. |
| `--base-url`, `--model`, `--api-key` | The endpoint. Prefer the environment variable for the key. |
| `--max-workers N` | Concurrent requests (default 4). |
| `--max-tokens N` | Cap the output of each individual response. |
| `--token-budget N` | Cap the whole run, in and out. See [Capping the bill](ai.md#capping-the-bill). |
| `--no-workbook-doc` | Document the nodes, skip the workbook overview. |

## Describing the screenshots

Separate from `--ai-docs`, and deliberately so: this is the only option that
puts a picture of a sheet in a request, and a picture shows every row on it.

```bash
uvx --from "linexcel[ai]" linexcel analyze workbook.xlsx \
    --screenshots shots/ --vision-docs --vision-model <a vision model>
```

| Option | |
|---|---|
| `--vision-docs` | Describe each rendered sheet with a multimodal model. Requires `--screenshots`, and is refused with `--deterministic-only`. |
| `--vision-model` | The model that looks at the images, when it differs from the one that writes. |

Read [Describing the screenshots](ai.md#describing-the-screenshots) before
trusting the result, and [Data handling](data-handling.md) for what leaves the
machine.

## Version

```bash
linexcel --version
```

A build that is not exactly a release tag reports a development version, such
as `1.3.0+dev.4.g7f5caf5`.
