# graph-excel with Codex

[Tiếng Việt](codex.vi.md)

## Install

```bash
codex mcp add graph-excel -- npx -y graph-excel-mcp
npx -y graph-excel-mcp setup
```

The first command registers the MCP server in `~/.codex/config.toml`. The second copies the `graph-excel` skill into
`~/.agents/skills`, which Codex and Cursor read. It also copies the skill into `~/.claude/skills` and `~/.codex/skills`
when those folders exist. If a different skill with the same name is already there, it skips it; run with `--force` to
replace it.

You can also edit `~/.codex/config.toml` by hand:

```toml
[mcp_servers.graph-excel]
command = "npx"
args = ["-y", "graph-excel-mcp"]
tool_timeout_sec = 120
```

`tool_timeout_sec` matters on large workbooks. Batched writes and row autofit can take longer than the 60-second default.

Codex passes only a few environment variables (such as `HOME` and `PATH`) to MCP servers. The token lives in
`~/.graph-excel` by default, so nothing else is needed. If you keep it elsewhere, set the path for the server:

```toml
env = { GRAPH_EXCEL_HOME = "/path/to/folder" }
```

`npx graph-excel-mcp config` prints all of this, and the snippets for Claude Code, Claude Desktop and Cursor too.

## Sign in

Ask Codex something like "check graph-excel login". It calls `login_status`, which returns a URL and a code. Open
https://login.microsoft.com/device, enter the code and sign in yourself. Codex never signs in for you. You can also run
`npx graph-excel-mcp login` in a terminal.

## Try it

- "Open <SharePoint link> and list the sheets with their used ranges."
- "Find TC-012 in that workbook and show the row."
- "Set column B to 6 characters wide, C:D to 24, wrap column E and autofit rows 2 to 40. Dry run first."
- "Merge each group of column B in B3:B40 and draw thin borders around A2:E40."

Every write starts as a dry run. Codex shows what would change and writes only after you approve. Deleting needs the
`contentHash` from that dry run (or the sheet name), so Codex can only delete what you saw.

## Approvals

The tools declare MCP annotations: `readOnlyHint` on reads and `destructiveHint` on tools that overwrite or delete. How
Codex uses them depends on your approval mode. The dry-run step and the deletion proofs apply in every mode.

## Troubleshooting

| Symptom | Fix |
|---|---|
| `Not signed in` | Call `login_status` (or run `npx graph-excel-mcp login`) and finish the device code sign-in |
| Tool call times out | Raise `tool_timeout_sec` in `config.toml` |
| `codex mcp list` shows the server but Codex never calls it | Restart Codex. MCP servers are loaded when a session starts |
| Signed in, but the server can't find the token | Set `GRAPH_EXCEL_HOME` in the server's `env` (see above) |
| Dropdowns, conditional formatting, freeze panes | Through the Excel add-in: set `GRAPH_EXCEL_BRIDGE=1` (`--env` in `codex mcp add`), see [excel-addin.md](excel-addin.md) |
