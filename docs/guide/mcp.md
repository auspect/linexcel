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

The tools share the [CLI's query and index rules](cli.md#ask-one-question-at-a-time).
`inspect` reads declared metadata without building an index. `index` builds
one explicitly. `sheets` and `cell` build it on demand. These operations
leave the source untouched and read saved values without recalculation.

- A page defaults to 25 items and 16 KiB of compact UTF-8 JSON. Adjust
  `limit` and `max_bytes` up to 200 items and 1 MiB. The budget applies to
  the answer. MCP also carries a text copy for clients that read only text.
- While `page.more` is true, repeat the call with `page.cursor` as the
  `cursor` argument. Keep the workbook, references and fields unchanged.
  Check `coverage.complete` separately. Reading every page can still leave
  gaps if the import stopped early.
- The default build budget is 50 seconds. Use `seconds`, `memory_mb` and
  `storage_mb` to set the CLI's build limits. Time is in seconds, memory and
  disk space in MiB. `inspect` reports the effective limits. Use the same
  `data_dir` and `refs_dir` across calls when overriding them.
- CLI and MCP builds in the same data directory take turns, even for
  different workbooks. A call can wait up to `seconds` for its turn and
  then spend up to `seconds` building. Allow for both in the client timeout.
  If the wait expires, the error offers a longer wait when possible.
  Cancelling stops that call's wait or import. Other calls can still inspect
  workbooks and read existing indexes.
- A tool error sets `isError` and returns `ok: false`. When `error.retry`
  contains a `name` and `arguments`, review the proposed limits and use
  them for the next call. A stale cursor offers the first page again.
  If the retry is null, resolve the reported problem before trying again.

## What a call costs

On a generated three-sheet workbook, 13 calls returned **14,389 bytes**
of JSON, identical byte for byte to the corresponding CLI output. The MCP
responses occupied 34,811 bytes on the pipe because they included structured
data, escaped text and protocol fields. Clients reading both representations
should keep just one. These counts measure UTF-8 bytes, not model tokens.

| Question | Calls | CLI output or MCP text | MCP request | MCP response |
|---|---:|---:|---:|---:|
| List the sheets | 1 | 533 | 312 | 1,404 |
| Read a SUM and its three inputs | 2 | 944 | 674 | 2,544 |
| Check a division error and its denominator | 2 | 746 | 671 | 2,102 |
| Read an OFFSET and its target | 2 | 697 | 672 | 1,993 |
| Find OFFSET and INDIRECT formulas | 2 | 2,500 | 739 | 5,990 |
| Compare inputs and formulas across two versions | 4 | 8,969 | 1,438 | 20,778 |
| **Total** | **13** | **14,389** | **4,506** | **34,811** |

This run used Python 3.15 on Windows and the official MCP Python SDK 2.3.0
over stdio. Counts exclude startup and tool discovery. The client followed
simple references in the formulas. For the last two questions it listed
sheets, read their populated cells in one call per workbook and filtered
or compared the results locally. Large ranges can require many more pages.

In a separate index build on 50,000 rows with two formulas per row and a
two-cell cycle, the default 50-second budget stopped the import. The
suggested retry on a fresh cache finished in 61 seconds. The server and
its launchers used 93 MiB of resident memory at rest and peaked at 103 MiB
during the build. The peak including the isolated import worker was 170 MiB.
These are sampled working sets on one machine. Sampling can miss short
peaks and summing processes can count shared pages more than once.
