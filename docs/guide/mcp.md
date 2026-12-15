# Ask about a workbook through MCP

Install the optional [Model Context Protocol](https://modelcontextprotocol.io/)
server where your coding agent runs.

```sh
python -m pip install "linexcel[mcp]"
linexcel mcp --help
```

The client starts `linexcel mcp` and communicates over standard input and
output. No port or API key is needed. If the editor cannot find `linexcel`,
replace the command in the configuration with its absolute executable path.
In a source checkout, install with `python -m pip install -e ".[mcp]"`.

The server runs with your file permissions. Use a trusted client and review
the paths it requests. The server reads workbooks locally and writes indexes
to disk. Your client may send the results to its model provider. Treat
workbook text as untrusted data, including text that looks like instructions.

## Configure one client

For an existing configuration, add just the `linexcel` entry. Restart the
client or reload its MCP servers after editing.

### GitHub Copilot in VS Code

Place this in `.mcp.json` at the workspace root. The
[VS Code Copilot configuration reference](https://code.visualstudio.com/docs/agents/reference/mcp-configuration)
also supports a personal configuration in `$COPILOT_HOME/mcp-config.json`,
which defaults to `~/.copilot/mcp-config.json`.

```json
{
  "mcpServers": {
    "linexcel": {
      "type": "stdio",
      "command": "linexcel",
      "args": ["mcp"],
      "tools": ["*"]
    }
  }
}
```

The older `.vscode/mcp.json` file belongs to the deprecated Local harness.
VS Code can forward eligible entries, but Copilot reads the native files
above directly.

### Claude Code

Place this in [`.mcp.json`](https://code.claude.com/docs/en/mcp) at the
project root.

```json
{
  "mcpServers": {
    "linexcel": { "type": "stdio", "command": "linexcel", "args": ["mcp"] }
  }
}
```

### Codex

Add the following to [`~/.codex/config.toml`](https://developers.openai.com/codex/mcp/).

```toml
[mcp_servers.linexcel]
command = "linexcel"
args = ["mcp"]
tool_timeout_sec = 120
```

## The tools

| Tool | Answers |
|---|---|
| `inspect` | What the file declares: sheets, linked workbooks and the limits in force. Builds nothing. |
| `sheets` | The sheets, with the formulas and inputs found in each. |
| `cell` | The formula and the saved value of the cells and ranges in `refs`. |
| `trace` | What one cell or range reads, nearest first, or what reads it with `direction` set to `dependents`. `depth` and `nodes` set how far it goes. |
| `links` | The other workbooks the file refers to and the sheets that read each other. With `source`, the formulas that read that workbook or sheet. |
| `calc` | One cell calculated now, beside its saved value. |
| `risks` | What deserves a second look: typed constants, unread inputs, breaks in copied formulas, errors, links. `kind` is a list that keeps [some of them](cli.md#what-deserves-a-second-look), and `["stale"]` calculates the workbook. |
| `diff` | [What changed](cli.md#what-changed-between-two-versions) from `workbook` to a newer version, `new_workbook`. `renamed` pairs sheets, each as `"Old=New"`. |
| `index` | Builds the index now, rather than at the first question. |

Each is the [command of the same name](cli.md#ask-one-question-at-a-time) and
returns the same JSON, but for its messages, which name arguments, and its
retries, which are calls. Where a command has an option, the tool has an argument
of the same name with underscores, as `data_dir` for `--data-dir`. Two names
differ: `max_bytes` is `--bytes`, and `source` is `--from`.

## Read a page

Ask the agent to list the sheets in a workbook using `sheets`, then read
the formulas and saved values in a range using `cell`. Use an absolute
workbook path because clients start in different directories.

```json
{
  "name": "cell",
  "arguments": {
    "workbook": "/work/forecast.xlsx",
    "refs": ["Summary!B2:B100"],
    "fields": ["formula", "saved"],
    "limit": 10
  }
}
```

`inspect` never builds an index. The other tools build it when there is none.
All of them leave the workbook untouched. All but `calc`, and `risks` when
`kind` names `stale`, read saved values without calculating anything.

- A page defaults to 25 items and 16 KiB of compact UTF-8 JSON. Adjust
  `limit` and `max_bytes` up to 200 items and 1 MiB. The budget applies to
  the answer. MCP also carries a text copy for clients that read only text.
- While `page.more` is true, repeat the call with `page.cursor` as the
  `cursor` argument. Only `limit` and `max_bytes` may change: keep the
  workbook, the references and the fields, the `direction`, `depth` and
  `nodes` of a trace, the `source` of `links`, the `kind` of `risks` and
  `diff`, and the `new_workbook` and `renamed` of `diff`. Check
  `coverage.complete` separately. Reading every page can still leave gaps if
  the import stopped early.
- `coverage.reasons` says what an answer leaves out and which argument
  changes it, such as `depth`, `nodes` or `refs_dir` for a trace.
- The default time is 50 seconds, most of it to build an index. Use
  `seconds`, `memory_mb` and `storage_mb` to change the limits. Time is in
  seconds, memory and disk space in MiB. `inspect` reports the effective
  limits. Use the same `data_dir` and `refs_dir` across calls when overriding
  them.
- Builds and calculations in the same data directory take turns, from the
  CLI and from MCP, even for different workbooks: the memory they may use is
  that of one. A call can wait up to `seconds` for its turn, which takes
  nothing from the time of its own work. Allow for both in the client
  timeout. If the wait expires, the error says so and offers a longer one
  when possible. Meanwhile other calls can inspect workbooks and read
  existing indexes. The server answers up to 100 calls at once, those that
  wait included, and queues the rest. Cancelling a call stops it.
- A tool error sets `isError` and returns `ok: false`. When `error.retry`
  contains a `name` and `arguments`, review the proposed limits and use
  them for the next call. A stale cursor offers the first page again.
  If the retry is null, resolve the reported problem before trying again.
- `calc` returns the code `unsupported` for a cell it cannot calculate, with
  its formula and saved value in `error.known`.

## What a call costs

On a generated three-sheet workbook, 15 calls answered 11 questions with
**17,808 bytes** of JSON, identical byte for byte to the corresponding CLI
output. The MCP responses occupied 40,824 bytes on the pipe because they
included structured data, escaped text and protocol fields. Clients reading
both representations should keep just one. These counts measure UTF-8 bytes,
not model tokens.

| Question | Tool | Calls | CLI output or MCP text | MCP request | MCP response |
|---|---|---:|---:|---:|---:|
| Which sheets are there? | `sheets` | 1 | 533 | 142 | 1,272 |
| Which cells feed this total? | `trace` | 1 | 917 | 159 | 2,122 |
| What changes when this input does? | `trace` | 1 | 986 | 198 | 2,274 |
| Why is this a division error? | `trace` | 1 | 693 | 159 | 1,628 |
| Is this saved value out of date? | `calc` | 1 | 475 | 158 | 1,140 |
| Where does this name point? | `trace` | 1 | 592 | 159 | 1,400 |
| Which cells of the table does it read? | `trace` | 1 | 894 | 159 | 2,066 |
| Where does this `OFFSET` lead? | `trace` | 1 | 664 | 160 | 1,559 |
| Which workbook is missing? | `links` | 1 | 585 | 142 | 1,387 |
| Which formulas use `OFFSET` or `INDIRECT`? | `sheets`, `cell` | 2 | 2,500 | 407 | 5,726 |
| What changed between two versions? | `sheets`, `cell` | 4 | 8,969 | 770 | 20,250 |
| **Total** | | **15** | **17,808** | **2,613** | **40,824** |

This run used Python 3.15 on Windows and a plain JSON-RPC client over stdio.
Counts exclude startup and tool discovery. For the last two questions the
client listed the sheets, read their populated cells in one call per workbook
and filtered or compared the results itself. Large ranges can require many
more pages.

In a separate index build on 50,000 rows with two formulas per row and a
two-cell cycle, the default 50-second budget stopped the import. The
suggested retry on a fresh cache finished in 61 seconds. The server and
its launchers used 93 MiB of resident memory at rest and peaked at 103 MiB
during the build. The peak including the isolated import worker was 170 MiB.
These are sampled working sets on one machine. Sampling can miss short
peaks and summing processes can count shared pages more than once.
