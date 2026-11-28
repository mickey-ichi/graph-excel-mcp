#!/usr/bin/env node
// Entry point:
//   graph-excel-mcp            serve MCP over stdio
//   graph-excel-mcp login      sign in from a terminal
//   graph-excel-mcp config     print ready-to-paste setup for Claude Code, Codex, Claude Desktop and Cursor
//   graph-excel-mcp setup      copy the graph-excel skill into ~/.agents/skills (Codex, Cursor), ~/.claude/skills, ~/.codex/skills
//   graph-excel-mcp addin-manifest   print where the Excel add-in manifest is (file in the package and its public URL)
import { cliLogin } from "./graph.js";
import { serve } from "./mcp.js";
import { addinManifestText, configText, installSkill } from "./setup.js";
const cmd = process.argv[2];
if (cmd === "login") {
    cliLogin().catch((e) => {
        console.error(e.message);
        process.exit(1);
    });
}
else if (cmd === "config") {
    console.log(configText());
}
else if (cmd === "setup") {
    for (const line of installSkill({ force: process.argv.includes("--force") }))
        console.log(line);
}
else if (cmd === "addin-manifest") {
    console.log(addinManifestText());
}
else {
    serve();
}
