// graph-excel bridge task pane: polls the graph-excel MCP server on 127.0.0.1 for commands and runs them with Office.js
// in this workbook. Only the named operations in OPS run — the server never sends code.
/* global Office, Excel */
"use strict";

const PORT = Number(new URLSearchParams(location.search).get("port")) || 47815;
const BASE = `http://127.0.0.1:${PORT}`;
const $ = (id) => document.getElementById(id);
const store = {
  get: (k) => { try { return localStorage.getItem(k); } catch { return null; } },
  set: (k, v) => { try { localStorage.setItem(k, v); } catch { /* storage blocked */ } },
  del: (k) => { try { localStorage.removeItem(k); } catch { /* storage blocked */ } },
};
const clientId = store.get("ge.client") || (crypto.randomUUID ? crypto.randomUUID() : String(Math.random()).slice(2) + Date.now()).replace(/[^A-Za-z0-9_-]/g, "");
store.set("ge.client", clientId);
let token = store.get("ge.token");
let paused = false;
let workbook = { name: "", url: "" };
let step = ""; // last step an operation reached, reported when Excel never answers
const OP_TIMEOUT_MS = 40_000;

function setState(text, kind) {
  $("state").textContent = text;
  $("dot").className = `dot ${kind || ""}`;
}
function log(text, isErr) {
  const li = document.createElement("li");
  li.textContent = `${new Date().toLocaleTimeString()}  ${text}`;
  if (isErr) li.className = "err";
  $("log").prepend(li);
  while ($("log").children.length > 30) $("log").lastChild.remove();
}
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

// ---------- operations ----------

const need = (cond, msg) => { if (!cond) throw new Error(msg); };
const sheetOf = (ctx, name) => ctx.workbook.worksheets.getItem(name);
const rangeOf = (ctx, a) => sheetOf(ctx, a.sheet).getRange(a.range);
const supports = (v) => Office.context.requirements.isSetSupported("ExcelApi", v);

async function readValidation(ctx, a) {
  const dv = rangeOf(ctx, a).dataValidation;
  dv.load(["type", "rule", "valid", "ignoreBlanks", "prompt", "errorAlert"]);
  await ctx.sync();
  return { type: dv.type, rule: dv.rule, valid: dv.valid, ignoreBlanks: dv.ignoreBlanks, prompt: dv.prompt, errorAlert: dv.errorAlert };
}

const CF_TYPES = {
  cellValue: "CellValue", containsText: "ContainsText", custom: "Custom", colorScale: "ColorScale",
  dataBar: "DataBar", topBottom: "TopBottom", duplicates: "PresetCriteria",
};

function applyCfFormat(fmt, f) {
  if (!f) return;
  if (f.fill) fmt.fill.color = f.fill;
  if (f.fontColor) fmt.font.color = f.fontColor;
  if (f.bold !== undefined) fmt.font.bold = f.bold;
}

const OPS = {
  async info() {
    return Excel.run(async (ctx) => {
      const ws = ctx.workbook.worksheets;
      ws.load("items/name,items/visibility");
      await ctx.sync();
      return { workbook, sheets: ws.items.map((s) => ({ name: s.name, visibility: s.visibility })), apis: ["1.9", "1.10", "1.13"].filter(supports) };
    });
  },
  async getValidation(a) {
    return Excel.run((ctx) => readValidation(ctx, a));
  },
  async setValidation(a) {
    need(a.rule && typeof a.rule === "object", "rule missing");
    return Excel.run(async (ctx) => {
      const dv = rangeOf(ctx, a).dataValidation;
      dv.clear();
      if (a.ignoreBlanks !== undefined) dv.ignoreBlanks = a.ignoreBlanks;
      dv.rule = a.rule;
      if (a.prompt) dv.prompt = { showPrompt: true, title: a.prompt.title || "", message: a.prompt.message || "" };
      if (a.errorAlert) dv.errorAlert = { showAlert: true, style: a.errorAlert.style || "Stop", title: a.errorAlert.title || "", message: a.errorAlert.message || "" };
      await ctx.sync();
      const now = await readValidation(ctx, a);
      let invalid = null;
      if (supports("1.9")) {
        const bad = rangeOf(ctx, a).dataValidation.getInvalidCellsOrNullObject();
        bad.load("address,cellCount");
        await ctx.sync();
        invalid = bad.isNullObject ? { cellCount: 0 } : { address: bad.address, cellCount: bad.cellCount };
      }
      return { now, invalid };
    });
  },
  async clearValidation(a) {
    return Excel.run(async (ctx) => {
      rangeOf(ctx, a).dataValidation.clear();
      await ctx.sync();
      return readValidation(ctx, a);
    });
  },
  async listConditionalFormats(a) {
    return Excel.run(async (ctx) => {
      const cfs = rangeOf(ctx, a).conditionalFormats;
      cfs.load("items/id,items/type,items/priority,items/stopIfTrue");
      await ctx.sync();
      const ranges = cfs.items.map((cf) => { const r = cf.getRange(); r.load("address"); return r; });
      await ctx.sync();
      return cfs.items.map((cf, i) => ({ id: cf.id, type: cf.type, priority: cf.priority, appliesTo: ranges[i].address }));
    });
  },
  async addConditionalFormat(a) {
    const type = CF_TYPES[a.kind];
    need(type, `unknown kind ${a.kind}`);
    return Excel.run(async (ctx) => {
      const cf = rangeOf(ctx, a).conditionalFormats.add(type);
      const r = a.rule || {};
      switch (a.kind) {
        case "cellValue":
          cf.cellValue.rule = { formula1: r.formula1, ...(r.formula2 !== undefined ? { formula2: r.formula2 } : {}), operator: r.operator };
          applyCfFormat(cf.cellValue.format, a.format);
          break;
        case "containsText":
          cf.textComparison.rule = { operator: r.operator || "Contains", text: r.text };
          applyCfFormat(cf.textComparison.format, a.format);
          break;
        case "custom":
          cf.custom.rule.formula = r.formula;
          applyCfFormat(cf.custom.format, a.format);
          break;
        case "colorScale":
          cf.colorScale.criteria = r.criteria;
          break;
        case "dataBar":
          if (r.color) cf.dataBar.positiveFormat.fillColor = r.color;
          break;
        case "topBottom":
          cf.topBottom.rule = { rank: r.rank, type: r.type || "TopItems" };
          applyCfFormat(cf.topBottom.format, a.format);
          break;
        case "duplicates":
          cf.preset.rule = { criterion: r.unique ? "UniqueValues" : "DuplicateValues" };
          applyCfFormat(cf.preset.format, a.format);
          break;
      }
      step = "conditionalFormats.add sync";
      await ctx.sync();
      step = "read back";
      cf.load("id,type,priority");
      await ctx.sync();
      return { id: cf.id, type: cf.type, priority: cf.priority };
    });
  },
  async deleteConditionalFormats(a) {
    return Excel.run(async (ctx) => {
      const cfs = rangeOf(ctx, a).conditionalFormats;
      if (a.all) cfs.clearAll();
      else for (const id of a.ids || []) cfs.getItem(id).delete();
      await ctx.sync();
      return { deleted: a.all ? "all" : (a.ids || []).length };
    });
  },
  async getView(a) {
    return Excel.run(async (ctx) => {
      const ws = sheetOf(ctx, a.sheet);
      const frozen = ws.freezePanes.getLocationOrNullObject();
      frozen.load("address");
      const af = ws.autoFilter;
      af.load("enabled,isDataFiltered");
      const afRange = af.getRangeOrNullObject();
      afRange.load("address");
      await ctx.sync();
      return { frozen: frozen.isNullObject ? null : frozen.address, autoFilter: af.enabled ? { range: afRange.isNullObject ? null : afRange.address, filtered: af.isDataFiltered } : null };
    });
  },
  async setView(a) {
    return Excel.run(async (ctx) => {
      const ws = sheetOf(ctx, a.sheet);
      if (a.freeze === null) ws.freezePanes.unfreeze();
      else if (a.freeze) {
        ws.freezePanes.unfreeze();
        const { rows = 0, columns = 0 } = a.freeze;
        if (rows && columns) ws.freezePanes.freezeAt(ws.getRangeByIndexes(0, 0, rows, columns));
        else if (rows) ws.freezePanes.freezeRows(rows);
        else if (columns) ws.freezePanes.freezeColumns(columns);
      }
      if (a.autoFilter === null) ws.autoFilter.remove();
      else if (a.autoFilter) ws.autoFilter.apply(ws.getRange(a.autoFilter));
      await ctx.sync();
      return OPS.getView(a);
    });
  },
  async copySheet(a) {
    need(a.newName, "newName missing");
    return Excel.run(async (ctx) => {
      const src = sheetOf(ctx, a.sheet);
      const copy = src.copy("After", src);
      copy.name = a.newName;
      copy.load("name,position");
      await ctx.sync();
      return { name: copy.name, position: copy.position };
    });
  },
  async getMergedAreas(a) {
    need(supports("1.13"), "This Excel doesn't support reading merged areas (ExcelApi 1.13)");
    return Excel.run(async (ctx) => {
      const areas = rangeOf(ctx, a).getMergedAreasOrNullObject();
      areas.load("address,areaCount");
      await ctx.sync();
      return areas.isNullObject ? { areas: [] } : { areas: String(areas.address).split(",").map((s) => s.replace(/^.*!/, "")) };
    });
  },
};

// ---------- transport ----------

async function call(path, init = {}) {
  const headers = { "Content-Type": "application/json", ...(token ? { Authorization: `Bearer ${token}` } : {}) };
  return fetch(`${BASE}${path}${path.includes("?") ? "&" : "?"}client=${encodeURIComponent(clientId)}`, { ...init, headers });
}

async function hello() {
  const r = await call("/hello", { method: "POST", body: JSON.stringify({ workbook, host: `${Office.context.diagnostics.platform} ${Office.context.diagnostics.version}` }) });
  if (r.status === 401) throw Object.assign(new Error("not paired"), { unpaired: true });
  if (!r.ok) throw new Error(`hello ${r.status}`);
}

async function runCommand(cmd) {
  const fn = OPS[cmd.op];
  let body;
  try {
    if (!fn) throw new Error(`unknown operation ${cmd.op}`);
    if (paused) throw new Error("paused by the user in the task pane");
    step = "start";
    let timer;
    const result = await Promise.race([
      fn(cmd.args || {}),
      new Promise((_, rej) => { timer = setTimeout(() => rej(new Error(`Excel did not finish ${cmd.op} within ${OP_TIMEOUT_MS / 1000}s (stuck at: ${step})`)), OP_TIMEOUT_MS); }),
    ]).finally(() => clearTimeout(timer));
    body = { id: cmd.id, ok: true, result };
    log(`${cmd.op} ${cmd.args && cmd.args.range ? `${cmd.args.sheet}!${cmd.args.range}` : (cmd.args && cmd.args.sheet) || ""} ✓`);
  } catch (e) {
    const msg = (e && (e.debugInfo && e.debugInfo.message)) || (e && e.message) || String(e);
    body = { id: cmd.id, ok: false, error: msg };
    log(`${cmd.op}: ${msg}`, true);
  }
  await call("/result", { method: "POST", body: JSON.stringify(body) });
}

async function loop() {
  for (;;) {
    try {
      if (!token) {
        $("pairBox").style.display = "block";
        setState("Not paired yet", "bad");
        await sleep(1500);
        continue;
      }
      await hello();
      $("pairBox").style.display = "none";
      setState(paused ? "Connected — paused" : "Connected", "ok");
      for (;;) {
        const r = await call("/next?wait=25");
        if (r.status === 204) continue;
        if (r.status === 401) throw Object.assign(new Error("not paired"), { unpaired: true });
        if (r.status === 409) break; // server restarted: say hello again
        if (!r.ok) throw new Error(`next ${r.status}`);
        await runCommand(await r.json());
      }
    } catch (e) {
      if (e && e.unpaired) {
        token = null;
        store.del("ge.token");
        continue;
      }
      setState("Waiting for the graph-excel MCP server on this computer (GRAPH_EXCEL_BRIDGE=1)…", "bad");
      await sleep(3000);
    }
  }
}

async function pair() {
  const code = $("code").value.trim();
  if (!/^\d{6}$/.test(code)) return log("The pairing code has 6 digits", true);
  try {
    const r = await fetch(`${BASE}/pair`, { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ code }) });
    const j = await r.json().catch(() => ({}));
    if (!r.ok) return log(`Pairing failed: ${j.error || r.status}`, true);
    token = j.token;
    store.set("ge.token", token);
    $("code").value = "";
    log("Paired with the graph-excel MCP server");
  } catch {
    log("Can't reach the graph-excel MCP server on this computer", true);
  }
}

Office.onReady(() => {
  const url = Office.context.document.url || "";
  workbook = { name: decodeURIComponent(url.split(/[?#]/)[0].split("/").pop() || "Book"), url };
  $("wb").textContent = workbook.name;
  $("pairBtn").onclick = pair;
  $("code").onkeydown = (e) => { if (e.key === "Enter") pair(); };
  $("pauseBtn").onclick = () => {
    paused = !paused;
    $("pauseBtn").textContent = paused ? "Resume" : "Pause";
    setState(paused ? "Connected — paused" : "Connected", "ok");
  };
  loop();
});
