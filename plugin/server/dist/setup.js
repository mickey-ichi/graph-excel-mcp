// `graph-excel-mcp config` and `graph-excel-mcp setup`: client setup snippets and skill install. No network, no secrets.
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
const ROOT = fileURLToPath(new URL("..", import.meta.url));
const SKILL = "graph-excel";
/** Setup snippets for each MCP client. GRAPH_EXCEL_HOME is only shown when the user set it. Exported for tests. */
export function configText(home = process.env.GRAPH_EXCEL_HOME) {
    const env = home ? { GRAPH_EXCEL_HOME: home } : undefined;
    const json = JSON.stringify({ mcpServers: { "graph-excel": { command: "npx", args: ["-y", "graph-excel-mcp"], ...(env ? { env } : {}) } } }, null, 2);
    return [
        "Claude Code:",
        `  claude mcp add --scope user graph-excel${home ? ` -e GRAPH_EXCEL_HOME="${home}"` : ""} -- npx -y graph-excel-mcp`,
        "",
        "Codex:",
        `  codex mcp add graph-excel${home ? ` --env GRAPH_EXCEL_HOME="${home}"` : ""} -- npx -y graph-excel-mcp`,
        "  or in ~/.codex/config.toml:",
        "  [mcp_servers.graph-excel]",
        '  command = "npx"',
        '  args = ["-y", "graph-excel-mcp"]',
        ...(home ? [`  env = { GRAPH_EXCEL_HOME = ${JSON.stringify(home)} }`] : []),
        "  tool_timeout_sec = 120   # batched writes and autofit on large sheets can take longer than the 60 s default",
        "",
        "Claude Desktop (claude_desktop_config.json) and Cursor (~/.cursor/mcp.json), merge into mcpServers:",
        json,
        "",
        "Skill for Codex / Cursor / Claude Code: graph-excel-mcp setup",
        "",
        "Excel add-in (dropdowns, conditional formats, freeze panes, copy sheet): add GRAPH_EXCEL_BRIDGE=1 to the server's env",
        "  (claude mcp add ... -e GRAPH_EXCEL_BRIDGE=1, codex mcp add ... --env GRAPH_EXCEL_BRIDGE=1, or \"env\" in the JSON above),",
        "  then install the add-in: graph-excel-mcp addin-manifest",
    ].join("\n");
}
export const ADDIN_MANIFEST_URL = "https://mickey-ichi.github.io/graph-excel-mcp/manifest.xml";
/** `graph-excel-mcp addin-manifest`: where the Excel add-in manifest is and the two ways to install it. */
export function addinManifestText(root = ROOT) {
    const file = path.join(root, "addin", "manifest.xml");
    return [
        `Manifest file: ${fs.existsSync(file) ? file : "(not in this install)"}`,
        `Manifest URL:  ${ADDIN_MANIFEST_URL}`,
        "",
        "Install for yourself: Excel > Home > Add-ins > Advanced... > Upload My Add-in > pick the manifest file.",
        "Install for your organization (Microsoft 365 admin): admin center > Settings > Integrated apps > Upload custom apps >",
        "  Office Add-in with an XML manifest > Provide link to manifest file > paste the URL above.",
        "",
        "Then set GRAPH_EXCEL_BRIDGE=1 for the graph-excel server, open the workbook, click graph-excel bridge on the Home tab,",
        "and type the pairing code the agent shows (once per computer).",
        "Guide: https://github.com/mickey-ichi/graph-excel-mcp/blob/main/docs/excel-addin.md",
    ].join("\n");
}
const same = (a, b) => {
    try {
        return fs.readFileSync(a, "utf8") === fs.readFileSync(b, "utf8");
    }
    catch {
        return false;
    }
};
/** Copies skills/graph-excel into the agents' skill folders. A copy, not a symlink: npx runs from a temporary cache.
 * Never replaces a different skill of the same name unless force. Returns one line per target. */
export function installSkill({ force = false, userHome = os.homedir(), root = ROOT } = {}) {
    const src = path.join(root, "skills", SKILL);
    if (!fs.existsSync(path.join(src, "SKILL.md")))
        throw new Error(`Skill not found in ${src}`);
    const targets = [
        path.join(userHome, ".agents", "skills"), // Agent Skills standard: Codex, Cursor
        path.join(userHome, ".claude", "skills"), // Claude Code
        path.join(userHome, ".codex", "skills"), // older Codex
    ];
    const out = [];
    targets.forEach((dir, k) => {
        // Always install the canonical copy; the others only when that agent is installed (its home folder exists).
        if (k > 0 && !fs.existsSync(path.dirname(dir)))
            return;
        const dest = path.join(dir, SKILL);
        const file = path.join(dest, "SKILL.md");
        if (fs.existsSync(dest)) {
            if (same(file, path.join(src, "SKILL.md")))
                return void out.push(`= ${dest}`);
            if (!force)
                return void out.push(`! skipped ${dest} (a different skill with this name exists — use --force to replace)`);
            fs.rmSync(dest, { recursive: true, force: true });
        }
        fs.mkdirSync(dir, { recursive: true });
        fs.cpSync(src, dest, { recursive: true });
        out.push(`+ ${dest}`);
    });
    return out;
}
