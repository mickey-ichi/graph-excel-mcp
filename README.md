<div align="center">

<img alt="" src="https://raw.githubusercontent.com/mickey-ichi/graph-excel-mcp/main/assets/icon.png" width="104">

# graph-excel-mcp

**Read and edit Excel workbooks on SharePoint and OneDrive from AI agents — without overwriting anyone’s edits.**

[![npm](https://img.shields.io/npm/v/graph-excel-mcp)](https://www.npmjs.com/package/graph-excel-mcp)
[![downloads](https://img.shields.io/npm/dm/graph-excel-mcp)](https://www.npmjs.com/package/graph-excel-mcp)
[![CI](https://github.com/mickey-ichi/graph-excel-mcp/actions/workflows/ci.yml/badge.svg)](https://github.com/mickey-ichi/graph-excel-mcp/actions/workflows/ci.yml)
[![provenance](https://img.shields.io/badge/npm-provenance-2f6bff)](https://www.npmjs.com/package/graph-excel-mcp#provenance)
[![license](https://img.shields.io/npm/l/graph-excel-mcp)](LICENSE)

[npm](https://www.npmjs.com/package/graph-excel-mcp) ·
[Claude Desktop extension](https://github.com/mickey-ichi/graph-excel-mcp/releases/latest) ·
[Codex plugin](docs/codex.md) ·
[Excel add-in](docs/excel-addin.md) ·
[Releases](https://github.com/mickey-ichi/graph-excel-mcp/releases)

</div>

MCP server for reading and editing Excel workbooks on SharePoint, OneDrive or Teams through Microsoft Graph, without a browser. It is written in TypeScript, has no runtime dependencies, and runs on Node 18 or later. It works with
Claude Code, Claude Desktop (Chat and Cowork), Codex, Cursor and any other MCP client.

It is built for workbooks that several people edit at once:

- Every write starts as a dry run.
- Before writing, it checks the cells' current content against the version you read, so it won't overwrite someone else's edit.
- After writing, it reads the cells back to confirm the change.

## Install

| Client | Recommended | Includes the skill |
|---|---|---|
| Claude Code | Claude plugin: `claude plugin marketplace add mickey-ichi/graph-excel-mcp`, then `claude plugin install graph-excel@graph-excel` | yes |
| Claude Desktop (Chat, Cowork) | `.mcpb` extension from the [latest release](https://github.com/mickey-ichi/graph-excel-mcp/releases/latest) | — |
| Codex (CLI, app) | Codex plugin: `codex plugin marketplace add mickey-ichi/graph-excel-mcp`, then `codex plugin add graph-excel@graph-excel` | yes |
| Cursor, other MCP hosts | the JSON below | `npx -y graph-excel-mcp setup` |

`npx graph-excel-mcp config` prints the setup for every client. Details per client:

**Claude Code plugin** (server + skill, needs Node 18 or later):

```bash
claude plugin marketplace add mickey-ichi/graph-excel-mcp
claude plugin install graph-excel@graph-excel
```

Update later with `claude plugin marketplace update graph-excel`, then `claude plugin update graph-excel@graph-excel`.
To have the plugin on every computer where you sign in, add the same repo as a marketplace at
[claude.ai/customize/plugins](https://claude.ai/customize/plugins) and turn the plugin on there instead.

**Claude Code / any MCP host (stdio), without the plugin:**

```bash
claude mcp add --scope user graph-excel -- npx -y graph-excel-mcp
```

```json
{ "mcpServers": { "graph-excel": { "command": "npx", "args": ["-y", "graph-excel-mcp"] } } }
```

**Codex plugin** (server + skill):

```bash
codex plugin marketplace add mickey-ichi/graph-excel-mcp
codex plugin add graph-excel@graph-excel
```

Or as a plain MCP server: `codex mcp add graph-excel -- npx -y graph-excel-mcp`, plus `npx -y graph-excel-mcp setup` for
the skill.

See [docs/codex.md](docs/codex.md). `npx graph-excel-mcp config` prints the setup for every client.

**Claude Desktop extension:** download `graph-excel-mcp-<version>.mcpb` from the [latest release](https://github.com/mickey-ichi/graph-excel-mcp/releases/latest) and open it. One install covers both Chat and Cowork in Claude Desktop.

Both plugins are the `plugin/` folder of this repo: the server and a `graph-excel` skill.

## Sign in

Call the `login_status` tool, or run `npx graph-excel-mcp login`, then enter the code it shows at https://login.microsoft.com/device. The refresh token is saved in `~/.graph-excel/token.json` with mode 600. Set `GRAPH_EXCEL_HOME` to keep it somewhere else.

Sign-in uses the Microsoft Graph PowerShell public client with the delegated scope `Files.ReadWrite.All`, so you don't need to register an app. If your tenant blocks user consent, an admin has to approve that client once.

On a machine whose home folder doesn't last, such as a Claude Code cloud session, set `GRAPH_EXCEL_REFRESH_TOKEN` instead: see [docs/cloud.md](docs/cloud.md) ([Tiếng Việt](docs/cloud.vi.md)).

## Command line

Agents that have a shell but no MCP client can call the same tools:

```bash
graph-excel-mcp tools                 # list the tools
graph-excel-mcp tools read_range      # one tool's arguments
graph-excel-mcp call read_range '{"file":"<SharePoint URL>","sheet":"Sheet1","range":"A1:C5"}'
graph-excel-mcp call write_values - < args.json
```

These examples are for bash and zsh. In PowerShell, send the JSON on stdin: `Get-Content -Raw args.json | graph-excel-mcp call write_values -`.

It prints the result as JSON and exits with 1 on an error. A block skipped as `conflict` or read back as `written-mismatch` is a result, not an error, so check each `status`. Writes are dry runs here too, until `"send": true`. The Excel add-in tools need the running MCP server and are refused here.

## Workbook aliases

Instead of pasting the SharePoint URL every time, you can add aliases to `~/.graph-excel/workbooks.json` (see `workbooks.example.json`). The `resolve` tool returns the `driveId` and `itemId` you need for an alias.

## Tools

| Tool | What it does |
|---|---|
| `login_status` | Checks the token, or starts a device code login |
| `resolve` | Returns drive/item ids, last modified, and the sheets with their used ranges |
| `read_range` | Returns values plus a `sha256:` hash per cell, and fills on request |
| `write_values` | Writes blocks of values with a base check (`expected`) and read-back verification |
| `append_update` | Adds or replaces a 「-----update-----」 section under a cell's existing text, keeping the original part byte-identical, and can fill the row with a color |
| `set_fill` | Sets or clears the fill color of one or more ranges in a single batch |
| `find` | Searches cell text across all sheets (or one), substring or regex, and returns addresses with hashes |
| `add_sheet` | Adds an empty sheet (Excel name rules, no duplicates), optionally at a position |
| `rename_sheet` | Renames a sheet |
| `insert_rows` | Inserts empty rows above a row and verifies the shifted row moved intact |
| `append_rows` | Appends rows below the last used row; the target cells must still be empty |
| `set_format` | Bold, italic, font color and size, wrap, horizontal and vertical alignment, and number format for one or more ranges |
| `set_layout` | Column widths (in characters, like Excel), row heights, autofit, hiding rows or columns |
| `merge_cells` | Merges or unmerges ranges, or merges each group of a category column (`groupBy`); refuses a merge that would drop data |
| `set_borders` | Draws or clears borders: outline, inside lines, style, weight and color |
| `insert_columns` | Inserts empty columns and verifies the shifted column moved intact |
| `delete_rows` / `delete_columns` | Deletes rows or columns; needs the `contentHash` from the dry run, so nothing changed in between is lost |
| `clear_range` | Clears contents, formats or both without shifting cells (contents need the dry run's `contentHash`) |
| `set_sheet_visibility` | Hides or shows a sheet |
| `delete_sheet` | Deletes a sheet; needs `confirmName` equal to the sheet name |

Every tool that changes the workbook is a dry run until `send: true`. Deleting needs one more proof on top of that: the
`contentHash` the dry run returned (or the sheet name), so the agent deletes only what the user saw.

## Excel add-in: dropdowns, conditional formats, freeze panes

Graph's workbook API has no endpoint for data validation (dropdowns), conditional formatting, freeze panes, sheet
autofilter, copying a sheet, or reading which cells are merged (checked on v1.0 and beta, 2026-11). The optional
**graph-excel bridge** Excel add-in does them inside the workbook you have open, so co-authors see the change live:

| Tool | What it does |
|---|---|
| `bridge_status` | Whether the bridge is on, which workbooks have the add-in open, pairing code |
| `get_validation` / `set_validation` | Dropdowns (list or `=range`), number, date, time, text length and custom rules; the dry run lists cells that don't fit |
| `list_conditional_formats` / `set_conditional_format` | Cell value, contains text, formula, color scale, data bar, top/bottom, duplicates |
| `set_view` | Freeze panes and sheet autofilter |
| `copy_sheet` | Copies a sheet with its formats, validation and conditional formats |
| `get_merged_areas` | Lists merged areas |

Setup: set `GRAPH_EXCEL_BRIDGE=1` for the server, install the add-in (Microsoft 365 admin center → Integrated apps →
link `https://mickey-ichi.github.io/graph-excel-mcp/manifest.xml`, or Upload My Add-in for yourself), then pair once with
the code the agent shows. Full guide: [docs/excel-addin.md](docs/excel-addin.md) ([Tiếng Việt](docs/excel-addin.vi.md)).
`npx graph-excel-mcp addin-manifest` prints the manifest's path and URL.

## Notes

- Every call runs inside a workbook session. Sessionless calls on large workbooks can time out with a 504 even though the write was applied.
- Line breaks are sent as `\n`, which Excel stores as `\r\n`. If you write `\r\n` directly, the cell ends up with a stray `_x000D_`.

## Development

Development needs Node 22.18 or later, which runs the `.ts` sources directly.

| Command | What it does |
|---|---|
| `npm run mcp` / `npm run login` | Runs the server or the terminal sign-in from `src/` |
| `npm run typecheck` | Runs `tsc` in strict mode with no emit |
| `npm test` | Runs offline tests: range parsing, update composition, and the MCP handshake on `src/` and `dist/` |
| `npm run build` | Compiles `src/` to `dist/`, which is what npm, the `.mcpb` and the plugin run |
| `npm run pack` | Builds, then writes `build/*.mcpb` (gitignored), `plugin/` (Claude and Codex plugin, committed), `.claude-plugin/marketplace.json` (Claude marketplace) and `.agents/plugins/marketplace.json` (Codex marketplace) |

Layout:

| Path | Contents |
|---|---|
| `src/graph.ts` | Auth and the Graph client |
| `src/excel.ts` | Workbook operations |
| `src/mcp.ts` | Tools and the JSON-RPC server |
| `src/setup.ts` | `config` snippets, `setup` (skill install) and `addin-manifest` |
| `src/bridge.ts`, `src/addin.ts` | Local bridge to the Excel add-in and its tools |
| `addin/` | Excel add-in: manifest and task pane, published to GitHub Pages by `addin-pages.yml` |
| `src/cli.ts` | Entry point |

## Release

Bump `version` in `package.json`, run `npm run pack`, commit, then push a matching tag:

```bash
git tag v0.3.1 && git push origin v0.3.1
```

The `Publish` workflow runs the tests, publishes to npm through trusted publishing (no token or OTP; provenance attached) and creates a GitHub release with the `.mcpb` attached.

## Privacy

graph-excel-mcp has no server of its own and collects nothing. It signs in to Microsoft with a device code and keeps
the refresh token only in `~/.graph-excel/token.json` (mode 600) on your computer, unless you supply one yourself in
`GRAPH_EXCEL_REFRESH_TOKEN`. It talks to Microsoft only —
`login.microsoftonline.com` to sign in and `graph.microsoft.com` to read and write the workbooks you point it at.
Cell contents go to your AI agent (Claude, Codex, Cursor…) only when you ask for them, and are then handled under that
provider's terms. The optional Excel add-in talks to the server only over `127.0.0.1` on your computer; its task pane
files are served by GitHub Pages. No telemetry, no third-party services.

## Support

If graph-excel-mcp saves you time, you can support its development through
[GitHub Sponsors](https://github.com/sponsors/mickey-ichi). Bug reports and pull requests are just as welcome.

## License

MIT
