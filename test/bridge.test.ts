// Offline tests of the add-in bridge (HTTP on 127.0.0.1) and the add-in tool argument checks. No Graph, no Excel.
import { test } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";

process.env.GRAPH_EXCEL_HOME = fs.mkdtempSync(path.join(os.tmpdir(), "ge-bridge-"));
process.env.GRAPH_EXCEL_BRIDGE = "1";
process.env.GRAPH_EXCEL_BRIDGE_PORT = String(40000 + Math.floor(Math.random() * 20000));
const bridge = await import("../src/bridge.ts");
const addin = await import("../src/addin.ts");
const BASE = `http://127.0.0.1:${process.env.GRAPH_EXCEL_BRIDGE_PORT}`;
const ORIGIN = bridge.ADDIN_ORIGIN;

const req = (p: string, init: RequestInit & { token?: string; origin?: string } = {}) =>
  fetch(BASE + p, {
    ...init,
    headers: { "Content-Type": "application/json", Origin: init.origin ?? ORIGIN, ...(init.token ? { Authorization: `Bearer ${init.token}` } : {}) },
  });

test("bridge: origin check, pairing, hello, command round trip", async () => {
  bridge.startBridge();
  await new Promise((r) => setTimeout(r, 100));
  assert.equal((await req("/ping", { origin: "https://evil.example" })).status, 403);
  const pre = await fetch(BASE + "/next", { method: "OPTIONS", headers: { Origin: ORIGIN, "Access-Control-Request-Private-Network": "true" } });
  assert.equal(pre.headers.get("access-control-allow-private-network"), "true");
  assert.equal((await req("/next?client=abcdefgh1")).status, 401);
  assert.equal((await req("/pair", { method: "POST", body: JSON.stringify({ code: "000000x" }) })).status, 401);
  const code = bridge.pairingCode();
  const { token } = await (await req("/pair", { method: "POST", body: JSON.stringify({ code }) })).json();
  assert.ok(token.length > 30);
  assert.equal((await req("/pair", { method: "POST", body: JSON.stringify({ code }) })).status, 401, "a code works once");
  const client = "client-12345";
  const url = "https://x.sharepoint.com/sites/T/Shared%20Documents/Plan%20A.xlsx";
  assert.equal((await req(`/hello?client=${client}`, { method: "POST", token, body: JSON.stringify({ workbook: { name: "Plan A.xlsx", url }, host: "test" }) })).status, 200);
  assert.deepEqual(bridge.status().workbooks.map((w) => w.name), ["Plan A.xlsx"]);

  // The task pane polls; the tool side runs a command and gets the pane's answer.
  const poll = req(`/next?client=${client}&wait=5`, { token });
  const result = bridge.run({ name: "plan a.xlsx" }, "getValidation", { sheet: "S", range: "A1" }, 5000);
  const cmd = await (await poll).json();
  assert.equal(cmd.op, "getValidation");
  await req(`/result?client=${client}`, { method: "POST", token, body: JSON.stringify({ id: cmd.id, ok: true, result: { type: "None" } }) });
  assert.deepEqual(await result, { type: "None" });

  // Errors from the pane come back as errors; unknown workbooks say what to open.
  const poll2 = req(`/next?client=${client}&wait=5`, { token });
  const failing = assert.rejects(bridge.run({ name: "Plan A.xlsx" }, "copySheet", {}, 5000), /Excel add-in: boom/);
  const cmd2 = await (await poll2).json();
  await req(`/result?client=${client}`, { method: "POST", token, body: JSON.stringify({ id: cmd2.id, ok: false, error: "boom" }) });
  await failing;
  await assert.rejects(bridge.run({ name: "Other.xlsx" }, "info", {}, 1000), /Open "Other.xlsx" in Excel/);
});

test("pickClient matches by file name, then by path", () => {
  const a = { id: "a", workbook: { name: "T.xlsx", url: "https://x.sharepoint.com/sites/A/Docs/T.xlsx" } };
  const b = { id: "b", workbook: { name: "T.xlsx", url: "https://x.sharepoint.com/sites/B/Docs/T.xlsx" } };
  assert.equal(bridge.pickClient([a], { name: "t.xlsx" })?.id, "a");
  assert.equal(bridge.pickClient([a, b], { name: "T.xlsx", webUrl: "https://x.sharepoint.com/sites/B/Docs/T.xlsx" })?.id, "b");
  assert.throws(() => bridge.pickClient([a, b], { name: "T.xlsx" }), /Several/);
  assert.equal(bridge.pickClient([a], { name: "U.xlsx" }), null);
});

test("validationRule builds Office.js rules and enforces Excel's list limits", () => {
  assert.deepEqual(addin.validationRule({ list: { values: ["OK", " NG "] } }), { list: { inCellDropDown: true, source: "OK,NG" } });
  assert.deepEqual(addin.validationRule({ list: { source: "=Lists!$A$2:$A$9" } }), { list: { inCellDropDown: true, source: "=Lists!$A$2:$A$9" } });
  assert.deepEqual(addin.validationRule({ wholeNumber: { operator: "Between", formula1: 0, formula2: 100 } }), { wholeNumber: { operator: "Between", formula1: "0", formula2: "100" } });
  assert.throws(() => addin.validationRule({}), /exactly one/);
  assert.throws(() => addin.validationRule({ list: { values: ["a,b"] } }), /commas/);
  assert.throws(() => addin.validationRule({ list: { values: ["x".repeat(300)] } }), /255/);
  assert.throws(() => addin.validationRule({ list: { source: "Lists!A1:A3" } }), /start/);
  assert.throws(() => addin.validationRule({ decimal: { operator: "Between", formula1: 1 } }), /formula2/);
  assert.throws(() => addin.validationRule({ date: { operator: "Before", formula1: "2026-01-01" } }), /operator/);
});

test("listMisfits flags values outside the list and suggests case fixes", () => {
  const cells = [{ address: "H5", value: "OK" }, { address: "H6", value: "ok" }, { address: "H7", value: "" }, { address: "H8", value: "done" }];
  assert.deepEqual(addin.listMisfits(cells, ["OK", "NG"]), [{ address: "H6", value: "ok", suggest: "OK" }, { address: "H8", value: "done" }]);
});

test("cfRule validates each kind", () => {
  assert.ok(addin.cfRule({ kind: "cellValue", rule: { operator: "EqualTo", formula1: '"NG"' }, format: { fill: "#FFC7CE" } }));
  assert.ok(addin.cfRule({ kind: "colorScale", rule: { criteria: { minimum: { type: "LowestValue", color: "#F8696B" }, maximum: { type: "HighestValue", color: "#63BE7B" } } } }));
  assert.throws(() => addin.cfRule({ kind: "rainbow" }), /kind/);
  assert.throws(() => addin.cfRule({ kind: "custom", rule: { formula: "=A1" } }), /format needs/);
  assert.throws(() => addin.cfRule({ kind: "cellValue", rule: { operator: "Is", formula1: 1 }, format: { bold: true } }), /operator/);
  assert.throws(() => addin.cfRule({ kind: "topBottom", rule: { rank: 0 }, format: { bold: true } }), /rank/);
  assert.throws(() => addin.cfRule({ kind: "containsText", rule: { text: "x" }, format: { fill: "red" } }), /colors/);
});

test("tidy drops odata keys and nulls", async () => {
  const { tidy } = await import("../src/addin.ts");
  assert.deepEqual(tidy({ "@odata.type": "x", type: "List", rule: { decimal: null, list: { "@odata.type": "y", source: "A,B" } }, items: [{ a: null, b: 1 }] }), { type: "List", rule: { list: { source: "A,B" } }, items: [{ b: 1 }] });
});
