// Offline tests: range parsing and update composition (no Graph calls).
import { test } from "node:test";
import assert from "node:assert/strict";
import { composeUpdate, hash, parseRange } from "../src/excel.ts";

test("parseRange accepts one contiguous range only", () => {
  assert.deepEqual(parseRange("h60:j61"), { address: "H60:J61", c1: 8, r1: 60, rows: 2, cols: 3 });
  assert.deepEqual(parseRange("$AF$1"), { address: "AF1", c1: 32, r1: 1, rows: 1, cols: 1 });
  assert.throws(() => parseRange("H60:J60,H63:J63"));
  assert.throws(() => parseRange("J60:H60"));
  assert.throws(() => parseRange(""));
});

test("composeUpdate adds the separator once and keeps the original part", () => {
  const r = composeUpdate("1. a\n2. b\n", "x\ny");
  assert.equal(r.next, "1. a\n2. b\n\n-----update-----\nx\ny");
  assert.ok(r.next.startsWith(r.head));
});

test("composeUpdate replaces or appends after an existing separator", () => {
  const base = "1. a\n\n-----update-----\nold";
  assert.equal(composeUpdate(base, "new").next, "1. a\n\n-----update-----\nnew");
  assert.equal(composeUpdate(base, "more", "append").next, "1. a\n\n-----update-----\nold\nmore");
});

test("composeUpdate always writes \\n (a written \\r\\n would store _x000D_)", () => {
  const r = composeUpdate("1. a\r\n2. b\r\n", "x\r\ny");
  assert.equal(r.next, "1. a\n2. b\n\n-----update-----\nx\ny");
  assert.ok(!r.next.includes("\r"));
});

test("composeUpdate refuses an empty cell", () => {
  assert.throws(() => composeUpdate("", "x"));
  assert.throws(() => composeUpdate(null, "x"));
});

test("hash is a 12-char sha256 prefix of the text", () => {
  assert.equal(hash(""), "e3b0c44298fc");
  assert.equal(hash(null), hash(""));
  assert.equal(hash("a"), "ca978112ca1b");
});

test("checkSheetName follows Excel's rules", async () => {
  const { checkSheetName } = await import("../src/excel.ts");
  assert.equal(checkSheetName("  TC 2026-11 ", ["Sheet1"]), "TC 2026-11");
  assert.throws(() => checkSheetName("", []), /empty/);
  assert.throws(() => checkSheetName("x".repeat(32), []), /31/);
  assert.throws(() => checkSheetName("a/b", []), /contains/);
  assert.throws(() => checkSheetName("'quoted'", []), /contains/);
  assert.throws(() => checkSheetName("History", []), /reserved/);
  assert.throws(() => checkSheetName("sheet1", ["Sheet1"]), /already exists/);
});

test("nextRow is the first row below the used range", async () => {
  const { nextRow } = await import("../src/excel.ts");
  assert.equal(nextRow(null), 1);
  assert.equal(nextRow(parseRange("A1:K120")), 121);
  assert.equal(nextRow(parseRange("C5:D9")), 10);
});

test("findInGrid reports addresses relative to the used range and stops at the limit", async () => {
  const { findInGrid } = await import("../src/excel.ts");
  const grid = [["TC-001", "login"], ["", "TC-002 logout"], [null, 42]];
  const has = (s: string) => s.toLowerCase().includes("tc-00");
  const hits = findInGrid("Tests", parseRange("B3:C5"), grid, has, 10);
  assert.deepEqual(hits.map((h) => h.address), ["B3", "C4"]);
  assert.equal(hits[0].hash, `sha256:${hash("TC-001")}`);
  assert.equal(findInGrid("Tests", parseRange("B3:C5"), grid, has, 1).length, 1);
  assert.deepEqual(findInGrid("Tests", parseRange("B3:C5"), grid, (s) => s === "42", 10).map((h) => h.address), ["C5"]);
});

test("formatPatch validates and splits font / format / numberFormat", async () => {
  const { formatPatch } = await import("../src/excel.ts");
  assert.deepEqual(formatPatch({ bold: true, fontColor: "#c00000", wrapText: true }), {
    font: { bold: true, color: "#C00000" },
    format: { wrapText: true },
    numberFormat: undefined,
  });
  assert.equal(formatPatch({ numberFormat: "@" }).numberFormat, "@");
  assert.throws(() => formatPatch({}), /Nothing to change/);
  assert.throws(() => formatPatch({ fontColor: "red" }), /fontColor/);
  assert.throws(() => formatPatch({ fontSize: 0 }), /fontSize/);
});

test("parseSpan reads whole columns and rows", async () => {
  const { parseSpan } = await import("../src/excel.ts");
  assert.deepEqual(parseSpan("b", "columns"), { kind: "columns", address: "B:B", from: 2, to: 2 });
  assert.deepEqual(parseSpan("$C:$E", "columns"), { kind: "columns", address: "C:E", from: 3, to: 5 });
  assert.deepEqual(parseSpan("1:18", "rows"), { kind: "rows", address: "1:18", from: 1, to: 18 });
  assert.throws(() => parseSpan("E:C", "columns"));
  assert.throws(() => parseSpan("B2", "columns"));
  assert.throws(() => parseSpan("0", "rows"));
});

test("charsToPt matches Excel's default width (8.43 chars = 48pt) and round-trips", async () => {
  const { charsToPt, ptToChars } = await import("../src/excel.ts");
  assert.ok(Math.abs(charsToPt(8.43) - 48) < 0.02);
  assert.equal(charsToPt(6), 35.25);
  assert.equal(ptToChars(charsToPt(24)), 24);
  assert.equal(ptToChars(0), 0);
});

test("layoutPlan validates and converts widths", async () => {
  const { layoutPlan } = await import("../src/excel.ts");
  const p = layoutPlan([{ columns: "B", width: 6 }, { columns: "C:D", autofit: true }], [{ rows: "1:18", autofit: true }, { rows: "1", height: 30 }]);
  assert.equal(p.cols[0].widthPt, 35.25);
  assert.equal(p.cols[1].autofit, true);
  assert.equal(p.rows[1].height, 30);
  assert.throws(() => layoutPlan([], []), /Nothing to change/);
  assert.throws(() => layoutPlan([{ columns: "B", width: 6, widthPt: 40 }]), /not both/);
  assert.throws(() => layoutPlan([{ columns: "B", width: 6, autofit: true }]), /not both/);
  assert.throws(() => layoutPlan([{ columns: "B" }]), /pass width/);
  assert.throws(() => layoutPlan([], [{ rows: "2", height: 500 }]), /0\.\.409/);
});

test("mergeGroups: a value starts a group, equal values and blanks extend it", async () => {
  const { mergeGroups } = await import("../src/excel.ts");
  assert.deepEqual(mergeGroups(["Env", "", "", "Tool", "", "Misc"]), [[0, 2], [3, 4]]);
  assert.deepEqual(mergeGroups(["A", "A", "B", "B", "B"]), [[0, 1], [2, 4]]);
  assert.deepEqual(mergeGroups(["", "", "A", null, "B"]), [[2, 3]]);
  assert.deepEqual(mergeGroups(["A", "B", "C"]), []);
  assert.deepEqual(mergeGroups([]), []);
});

test("mergeLoss lists cells a merge would drop, ignoring equal copies", async () => {
  const { mergeLoss } = await import("../src/excel.ts");
  assert.deepEqual(mergeLoss(parseRange("B3:B5"), [["Env"], [""], ["Env"]]), []);
  assert.deepEqual(mergeLoss(parseRange("B3:B5"), [["Env"], ["DB"], [null]]).map((x) => x.address), ["B4"]);
  assert.deepEqual(mergeLoss(parseRange("A1:C2"), [["a", "", "x"], ["b", "", ""]], true).map((x) => x.address), ["C1"]);
  assert.deepEqual(mergeLoss(parseRange("A1:C2"), [["a", "", ""], ["b", "", ""]]).map((x) => x.address), ["A2"]);
});

test("borderPlan defaults to outline + inside lines and validates", async () => {
  const { borderPlan } = await import("../src/excel.ts");
  const p = borderPlan({});
  assert.deepEqual(p.sides, ["EdgeTop", "EdgeBottom", "EdgeLeft", "EdgeRight", "InsideVertical", "InsideHorizontal"]);
  assert.deepEqual(p.patch, { style: "Continuous", weight: "Thin", color: "#000000" });
  assert.deepEqual(borderPlan({ sides: ["EdgeBottom"], style: "None" }).patch, { style: "None" });
  assert.throws(() => borderPlan({ sides: ["Top"] }), /Unknown sides/);
  assert.throws(() => borderPlan({ weight: "Bold" }), /weight/);
  assert.throws(() => borderPlan({ color: "black" }), /color/);
});

test("formatPatch accepts verticalAlignment", async () => {
  const { formatPatch } = await import("../src/excel.ts");
  assert.deepEqual(formatPatch({ verticalAlignment: "Center" }).format, { verticalAlignment: "Center" });
  assert.throws(() => formatPatch({ verticalAlignment: "Middle" as any }), /verticalAlignment/);
});

test("configText prints Codex setup, env only when GRAPH_EXCEL_HOME is set", async () => {
  const { configText } = await import("../src/setup.ts");
  const plain = configText(undefined);
  assert.match(plain, /codex mcp add graph-excel -- npx -y graph-excel-mcp/);
  assert.match(plain, /\[mcp_servers\.graph-excel\]/);
  assert.doesNotMatch(plain, /GRAPH_EXCEL_HOME/);
  assert.match(configText("/x/ge"), /env = \{ GRAPH_EXCEL_HOME = "\/x\/ge" \}/);
});

test("installSkill copies into ~/.agents/skills and existing agent homes, never over a different skill", async () => {
  const { installSkill } = await import("../src/setup.ts");
  const fs = await import("node:fs");
  const os = await import("node:os");
  const path = await import("node:path");
  const home = fs.mkdtempSync(path.join(os.tmpdir(), "ge-home-"));
  fs.mkdirSync(path.join(home, ".claude"));
  const first = installSkill({ userHome: home });
  assert.deepEqual(first.map((l) => l.slice(0, 1)), ["+", "+"]); // .agents + .claude; no .codex home
  assert.ok(fs.existsSync(path.join(home, ".agents/skills/graph-excel/SKILL.md")));
  assert.deepEqual(installSkill({ userHome: home }).map((l) => l.slice(0, 1)), ["=", "="]);
  fs.writeFileSync(path.join(home, ".claude/skills/graph-excel/SKILL.md"), "someone else's");
  assert.equal(installSkill({ userHome: home })[1].slice(0, 1), "!");
  assert.equal(installSkill({ userHome: home, force: true })[1].slice(0, 1), "+");
  fs.rmSync(home, { recursive: true, force: true });
});

test("addinManifestText points at the packaged manifest and the public URL", async () => {
  const { addinManifestText, ADDIN_MANIFEST_URL } = await import("../src/setup.ts");
  const text = addinManifestText();
  assert.match(text, /addin[\/\\]manifest\.xml/);
  assert.ok(text.includes(ADDIN_MANIFEST_URL));
  assert.match(text, /Integrated apps/);
});
