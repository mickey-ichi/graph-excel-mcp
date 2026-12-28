import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";
import { test } from "node:test";

const ROOT = path.join(import.meta.dirname, "..");
const read = (...p: string[]) => JSON.parse(fs.readFileSync(path.join(ROOT, ...p), "utf8"));

test("Claude marketplace lists the plugin under the name in its manifest", () => {
  const market = read(".claude-plugin", "marketplace.json");
  assert.ok(market.name && market.owner.name);
  assert.equal(market.plugins.length, 1);
  const [entry] = market.plugins;
  assert.equal(entry.name, read(entry.source, ".claude-plugin", "plugin.json").name);
});
