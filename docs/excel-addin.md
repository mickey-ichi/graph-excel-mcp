# Excel add-in (graph-excel bridge)

[Tiếng Việt](excel-addin.vi.md)

Microsoft Graph can't do some things: data validation (dropdowns), conditional formatting, freeze panes, sheet
autofilter, copying a sheet, or reading which cells are merged. Excel itself can, through its JavaScript API.
The **graph-excel bridge** add-in is a small task pane that runs inside the workbook you have open and does
exactly those operations for the graph-excel MCP server on your computer.

```
agent ──MCP──> graph-excel server ──http://127.0.0.1:47815──> task pane in Excel ──Office.js──> workbook
```

Everything else (reading, writing values, formats, layout, merges...) still goes through Graph and doesn't need the
add-in. Edits made through the add-in are normal edits in the open workbook, so co-authoring works: other people see
them live, nobody's file is replaced.

## 1. Turn the bridge on

Add `GRAPH_EXCEL_BRIDGE=1` to the graph-excel server's environment:

```bash
claude mcp add --scope user graph-excel -e GRAPH_EXCEL_BRIDGE=1 -- npx -y graph-excel-mcp
codex mcp add graph-excel --env GRAPH_EXCEL_BRIDGE=1 -- npx -y graph-excel-mcp
```

JSON clients (Claude Desktop, Cursor): `"env": { "GRAPH_EXCEL_BRIDGE": "1" }` in the `graph-excel` entry.

## 2. Install the add-in

Pick one. `npx graph-excel-mcp addin-manifest` prints both the file path and the URL.

**For your whole organization (Microsoft 365 admin, recommended):**

1. [Microsoft 365 admin center](https://admin.cloud.microsoft) → **Settings → Integrated apps → Upload custom apps**.
2. App type **Office Add-in with an XML manifest** → **Provide link to manifest file** →
   `https://mickey-ichi.github.io/graph-excel-mcp/manifest.xml` → **Validate** → **Next**.
3. Assign users (just you, everyone, or groups) → accept the permissions → **Finish deployment**.

The **graph-excel bridge** button shows up on the Home tab for those users, in Excel on the web and desktop. It can
take up to 24 hours to appear. Updates of the task pane reach everyone automatically (it is served from GitHub Pages);
only a new manifest version needs another deployment.

**Just for yourself (no admin needed):**

1. Download [manifest.xml](https://mickey-ichi.github.io/graph-excel-mcp/manifest.xml)
   (it is also in the npm package: `addin/manifest.xml`).
2. Excel on the web: **Home → Add-ins → Advanced… → Upload My Add-in** → pick the file → **Upload**.
   Excel desktop: **Home → Add-ins → My Add-ins → Upload My Add-in** (Windows), or copy the file to
   `~/Library/Containers/com.microsoft.Excel/Data/Documents/wef` (Mac).

The add-in asks for **ReadWriteDocument** (the workbook that is open). Microsoft adds SendReceiveData and
ProfileAccess to every task pane add-in.

## 3. Pair once per computer

1. Open the workbook and click **graph-excel bridge** on the Home tab.
2. Ask the agent to use any add-in tool, or call `bridge_status` with `pair: true`. It answers with a 6-digit code
   (valid 10 minutes).
3. Type the code in the task pane → **Pair**. The pane turns green: **Connected**.

The pane stores a token; the server keeps its side in `~/.graph-excel/bridge.json` (mode 600). You don't pair again
unless you clear the browser's site data.

Keep the pane open while the agent works on that workbook. **Pause** in the pane stops it from running anything.

## Tools

| Tool | What it does |
|---|---|
| `bridge_status` | Whether the bridge is on, which workbooks have the pane open, and a pairing code when needed |
| `get_validation` / `set_validation` | Reads or sets a dropdown (list or `=range`), whole number, decimal, date, time, text length or custom rule, with input prompt and error alert. The dry run lists cells that don't fit the new list (and suggests fixes such as `ok` → `OK`) |
| `list_conditional_formats` / `set_conditional_format` | Lists, adds or deletes conditional formats: cell value, contains text, custom formula, color scale, data bar, top/bottom, duplicates |
| `set_view` | Freeze panes (rows, columns, both, or unfreeze) and sheet autofilter |
| `copy_sheet` | Copies a sheet with its formats, validation and conditional formats |
| `get_merged_areas` | Lists the merged areas in a range |

Same rules as the other tools: every change is a dry run until `send: true`, and the result is read back from Excel
(`applied-verified` or `mismatch`).

## Security

- The server listens on `127.0.0.1` only, and only when `GRAPH_EXCEL_BRIDGE=1`.
- Requests must come from the add-in's origin (`https://mickey-ichi.github.io`) and carry the token from pairing.
- The task pane runs a fixed list of named operations. The server never sends code to run.
- The pane's source is in [`addin/`](../addin) and is what GitHub Pages serves from the `gh-pages` branch.

## Limits and troubleshooting

- One agent session at a time can own the bridge (port 47815). A second one reports the port is in use. Change it with
  `GRAPH_EXCEL_BRIDGE_PORT` and open the pane with `?port=` only if you host the pane yourself.
- **"Waiting for the graph-excel MCP server"** in the pane: the server isn't running with `GRAPH_EXCEL_BRIDGE=1`, or the
  agent session ended. Start a session and call `bridge_status`.
- **"Open … in Excel and click graph-excel bridge"** from a tool: the pane isn't open for that file, or the browser
  tab is in the background long enough for the browser to throttle it. Bring the Excel tab to the front.
- An operation that Excel doesn't finish in 40 s fails with the step it was stuck at instead of hanging the pane.
- Tested on Excel on the web (Chrome). Excel desktop for Windows and Mac should work but is less tested.
- Hosting the pane yourself: serve `addin/` over HTTPS, change the URLs in `manifest.xml`, and add your origin to
  `GRAPH_EXCEL_BRIDGE_ORIGIN` (comma-separated).
