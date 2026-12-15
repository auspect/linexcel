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

For an [editor-managed server](https://code.visualstudio.com/docs/agents/reference/mcp-configuration),
use `.vscode/mcp.json`.

```json
{
  "servers": {
    "linexcel": { "type": "stdio", "command": "linexcel", "args": ["mcp"] }
  }
}
```

Copilot sessions using the portable workspace configuration can use the
project-root file below.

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
- A tool error sets `isError` and returns `ok: false`. When `error.retry`
  contains a `name` and `arguments`, review the proposed limits and use
  them for the next call. A stale cursor offers the first page again.
  If the retry is null, resolve the reported problem before trying again.
