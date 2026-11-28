// Operations that need the Excel add-in (task pane) because Microsoft Graph has no API for them: data validation,
// conditional formats, freeze panes / autofilter, copy sheet, merged areas. Same rules as the Graph tools: dry run until
// send=true, read back after writing.
import * as bridge from "./bridge.ts";
import { workbookIdentity, readCells, parseRange } from "./excel.ts";

const DRY_NOTE = "Nothing written. Call again with send=true after the user approved.";

async function target(file: string) {
  const id = await workbookIdentity(file);
  return { name: id.name, webUrl: id.webUrl };
}

export async function bridgeStatus({ pair = false }: { pair?: boolean } = {}) {
  bridge.startBridge();
  const s = bridge.status();
  if (!s.enabled) return { ...s, note: "Off. Set GRAPH_EXCEL_BRIDGE=1 in the graph-excel server's env and restart the agent (docs/excel-addin.md)." };
  const showCode = pair || !s.paired;
  return {
    ...s,
    ...(showCode ? { pairingCode: bridge.pairingCode(), pairingNote: "Tell the user to type this code in the graph-excel bridge task pane (valid 10 minutes)." } : {}),
    howToConnect: "Open the workbook in Excel (web or desktop) and click Home > graph-excel bridge.",
  };
}

// ---------- data validation ----------

const NUM_OPS = ["Between", "NotBetween", "EqualTo", "NotEqualTo", "GreaterThan", "LessThan", "GreaterThanOrEqualTo", "LessThanOrEqualTo"];
type Bound = { operator: string; formula1: string | number; formula2?: string | number };
export interface ValidationArgs {
  list?: { values?: string[]; source?: string };
  wholeNumber?: Bound;
  decimal?: Bound;
  date?: Bound;
  time?: Bound;
  textLength?: Bound;
  custom?: { formula: string };
}

/** Office.js data-validation rule from the tool arguments; exactly one kind. Exported for tests. */
export function validationRule(a: ValidationArgs): Record<string, unknown> {
  const kinds = (["list", "wholeNumber", "decimal", "date", "time", "textLength", "custom"] as const).filter((k) => a[k] !== undefined);
  if (kinds.length !== 1) throw new Error("Pass exactly one of list, wholeNumber, decimal, date, time, textLength, custom");
  const k = kinds[0];
  if (k === "list") {
    const { values, source } = a.list!;
    if (Boolean(values?.length) === Boolean(source)) throw new Error("list needs either values (an array) or source (e.g. =Lists!$A$2:$A$20)");
    if (source) {
      if (!String(source).startsWith("=")) throw new Error('list.source must be a range or name starting with "=", e.g. =Lists!$A$2:$A$20');
      return { list: { inCellDropDown: true, source } };
    }
    const vals = values!.map((v) => String(v).trim());
    if (vals.some((v) => !v)) throw new Error("list.values must not contain empty items");
    if (vals.some((v) => v.includes(","))) throw new Error("list.values can't contain commas (Excel splits on them) — put the list in cells and use source");
    const joined = vals.join(",");
    if (joined.length > 255) throw new Error(`list.values is ${joined.length} characters together; Excel allows 255 — put the list in cells and use source`);
    return { list: { inCellDropDown: true, source: joined } };
  }
  if (k === "custom") {
    if (!String(a.custom!.formula ?? "").startsWith("=")) throw new Error('custom.formula must start with "="');
    return { custom: { formula: a.custom!.formula } };
  }
  const b = a[k] as Bound;
  if (!NUM_OPS.includes(b.operator)) throw new Error(`${k}.operator must be one of ${NUM_OPS.join(", ")}`);
  if (b.formula1 === undefined || b.formula1 === "") throw new Error(`${k}.formula1 is required`);
  const two = b.operator === "Between" || b.operator === "NotBetween";
  if (two && (b.formula2 === undefined || b.formula2 === "")) throw new Error(`${k}.formula2 is required for ${b.operator}`);
  return { [k]: { operator: b.operator, formula1: String(b.formula1), ...(two ? { formula2: String(b.formula2) } : {}) } };
}

/** Cells whose current value isn't one of the list values (blank cells are fine). Exported for tests. */
export function listMisfits(cells: Array<{ address: string; value: unknown }>, values: string[]) {
  const exact = new Set(values);
  const lower = new Map(values.map((v) => [v.toLowerCase(), v]));
  return cells
    .filter((c) => c.value !== null && c.value !== "" && !exact.has(String(c.value)))
    .map((c) => ({ address: c.address, value: String(c.value).slice(0, 60), ...(lower.has(String(c.value).toLowerCase()) ? { suggest: lower.get(String(c.value).toLowerCase()) } : {}) }));
}

/** Drops Office.js noise ("@odata.type" keys, null fields) from results. Exported for tests. */
export function tidy(v: any): any {
  if (Array.isArray(v)) return v.map(tidy);
  if (!v || typeof v !== "object") return v;
  const out: Record<string, unknown> = {};
  for (const [k, x] of Object.entries(v)) if (!k.startsWith("@odata.") && x !== null && x !== undefined) out[k] = tidy(x);
  return out;
}

export async function getValidation({ file, sheet, range }: { file: string; sheet: string; range: string }) {
  const rg = parseRange(range);
  return { sheet, range: rg.address, ...tidy(await bridge.run(await target(file), "getValidation", { sheet, range: rg.address })) };
}

export async function setValidation(a: ValidationArgs & {
  file: string;
  sheet: string;
  range: string;
  prompt?: { title?: string; message?: string };
  errorAlert?: { style?: "Stop" | "Warning" | "Information"; title?: string; message?: string };
  ignoreBlanks?: boolean;
  clear?: boolean;
  replace?: boolean;
  send?: boolean;
}) {
  const rg = parseRange(a.range);
  if (rg.rows * rg.cols > 1_000_000) throw new Error("range is larger than 1,000,000 cells");
  if (a.errorAlert?.style && !["Stop", "Warning", "Information"].includes(a.errorAlert.style)) throw new Error("errorAlert.style must be Stop, Warning or Information");
  const rule = a.clear ? null : validationRule(a);
  const t = await target(a.file);
  const args = { sheet: a.sheet, range: rg.address };
  const now = tidy(await bridge.run(t, "getValidation", args));
  const hasRule = now.type && now.type !== "None";
  const plan: Record<string, unknown> = { sheet: a.sheet, range: rg.address, now: hasRule ? { type: now.type, rule: now.rule } : "none", to: a.clear ? "none (clear)" : rule };
  if (!a.clear && hasRule && !a.replace)
    return { dryRun: !a.send, written: false, ...plan, note: "The range already has a validation rule (or several). Pass replace=true to overwrite it." };
  const values = (rule?.list as any)?.source && !String((rule!.list as any).source).startsWith("=") ? String((rule!.list as any).source).split(",") : null;
  if (values && rg.rows * rg.cols <= 20_000) {
    const misfits = listMisfits(await readCells(a.file, a.sheet, rg.address), values);
    plan.cellsNotInList = { count: misfits.length, examples: misfits.slice(0, 10) };
  }
  if (!a.send) return { dryRun: true, ...plan, note: DRY_NOTE };
  if (a.clear) {
    const after = await bridge.run(t, "clearValidation", args);
    return { dryRun: false, ...plan, status: after.type === "None" ? "cleared-verified" : "mismatch", now: tidy(after) };
  }
  const res = await bridge.run(t, "setValidation", { ...args, rule, prompt: a.prompt, errorAlert: a.errorAlert, ignoreBlanks: a.ignoreBlanks });
  const kind = Object.keys(rule!)[0].toLowerCase();
  const ok = String(res.now?.type ?? "").toLowerCase() === kind;
  return { dryRun: false, ...plan, status: ok ? "applied-verified" : "mismatch", now: tidy(res.now), ...(res.invalid ? { invalidCells: res.invalid } : {}) };
}

// ---------- conditional formats ----------

const CF_KINDS = ["cellValue", "containsText", "custom", "colorScale", "dataBar", "topBottom", "duplicates"];
const HEX = /^#[0-9A-Fa-f]{6}$/;

/** Validates one conditional-format rule from the tool arguments. Exported for tests. */
export function cfRule(a: { kind: string; rule?: any; format?: { fill?: string; fontColor?: string; bold?: boolean } }) {
  if (!CF_KINDS.includes(a.kind)) throw new Error(`kind must be one of ${CF_KINDS.join(", ")}`);
  const r = a.rule ?? {};
  for (const c of [a.format?.fill, a.format?.fontColor]) if (c !== undefined && !HEX.test(c)) throw new Error('colors must be like "#FFC7CE"');
  const needsFormat = !["colorScale", "dataBar"].includes(a.kind);
  if (needsFormat && !a.format?.fill && !a.format?.fontColor && a.format?.bold === undefined) throw new Error("format needs fill, fontColor or bold");
  switch (a.kind) {
    case "cellValue":
      if (!NUM_OPS.includes(r.operator)) throw new Error(`rule.operator must be one of ${NUM_OPS.join(", ")}`);
      if (r.formula1 === undefined) throw new Error('rule.formula1 is required (a number, or text in quotes like "\\"NG\\"")');
      break;
    case "containsText":
      if (!r.text) throw new Error("rule.text is required");
      if (r.operator && !["Contains", "NotContains", "BeginsWith", "EndsWith"].includes(r.operator)) throw new Error("rule.operator must be Contains, NotContains, BeginsWith or EndsWith");
      break;
    case "custom":
      if (!String(r.formula ?? "").startsWith("=")) throw new Error('rule.formula must start with "="');
      break;
    case "colorScale": {
      const pts = ["minimum", "midpoint", "maximum"].filter((p) => r.criteria?.[p]);
      if (!r.criteria?.minimum || !r.criteria?.maximum) throw new Error("rule.criteria needs minimum and maximum ({type, color, formula?})");
      for (const p of pts) if (!HEX.test(r.criteria[p].color ?? "")) throw new Error(`rule.criteria.${p}.color must be like "#63BE7B"`);
      break;
    }
    case "dataBar":
      if (r.color !== undefined && !HEX.test(r.color)) throw new Error('rule.color must be like "#638EC6"');
      break;
    case "topBottom":
      if (!(Number.isInteger(r.rank) && r.rank > 0)) throw new Error("rule.rank must be a positive integer");
      if (r.type && !["TopItems", "TopPercent", "BottomItems", "BottomPercent"].includes(r.type)) throw new Error("rule.type must be TopItems, TopPercent, BottomItems or BottomPercent");
      break;
  }
  return { kind: a.kind, rule: r, format: a.format };
}

export async function listConditionalFormats({ file, sheet, range }: { file: string; sheet: string; range: string }) {
  const rg = parseRange(range);
  return { sheet, range: rg.address, formats: await bridge.run(await target(file), "listConditionalFormats", { sheet, range: rg.address }) };
}

export async function setConditionalFormat(a: { file: string; sheet: string; range: string; add?: any[]; deleteIds?: string[]; clearAll?: boolean; send?: boolean }) {
  const rg = parseRange(a.range);
  const adds = (a.add ?? []).map(cfRule);
  if (!adds.length && !a.deleteIds?.length && !a.clearAll) throw new Error("Pass add (rules), deleteIds or clearAll");
  const t = await target(a.file);
  const args = { sheet: a.sheet, range: rg.address };
  const before = await bridge.run(t, "listConditionalFormats", args);
  const unknown = (a.deleteIds ?? []).filter((id) => !before.some((f: any) => f.id === id));
  if (unknown.length) throw new Error(`No conditional format with id ${unknown.join(", ")} on ${rg.address} — call list_conditional_formats`);
  const plan = { sheet: a.sheet, range: rg.address, now: before, delete: a.clearAll ? "all on this range" : a.deleteIds ?? [], add: adds };
  if (!a.send) return { dryRun: true, ...plan, note: DRY_NOTE };
  if (a.clearAll || a.deleteIds?.length) await bridge.run(t, "deleteConditionalFormats", { ...args, all: Boolean(a.clearAll), ids: a.deleteIds });
  const added = [];
  for (const r of adds) added.push(await bridge.run(t, "addConditionalFormat", { ...args, ...r }));
  const after = await bridge.run(t, "listConditionalFormats", args);
  const ok = added.every((x: any) => after.some((f: any) => f.id === x.id)) && (a.deleteIds ?? []).every((id) => !after.some((f: any) => f.id === id));
  return { dryRun: false, sheet: a.sheet, range: rg.address, status: ok ? "applied-verified" : "mismatch", added, now: after };
}

// ---------- view, copy sheet, merged areas ----------

export async function setView(a: { file: string; sheet: string; freeze?: { rows?: number; columns?: number } | null; autoFilter?: string | null; send?: boolean }) {
  if (a.freeze === undefined && a.autoFilter === undefined) throw new Error("Pass freeze ({rows, columns} or null to unfreeze) and/or autoFilter (a range, or null to remove)");
  if (a.freeze) {
    const { rows = 0, columns = 0 } = a.freeze;
    if (![rows, columns].every((n) => Number.isInteger(n) && n >= 0 && n <= 1000) || rows + columns === 0) throw new Error("freeze.rows / freeze.columns must be 0..1000 and not both 0");
  }
  const af = typeof a.autoFilter === "string" ? parseRange(a.autoFilter).address : a.autoFilter;
  const t = await target(a.file);
  const now = await bridge.run(t, "getView", { sheet: a.sheet });
  const plan = { sheet: a.sheet, now, to: { ...(a.freeze !== undefined ? { freeze: a.freeze } : {}), ...(a.autoFilter !== undefined ? { autoFilter: af } : {}) } };
  if (!a.send) return { dryRun: true, ...plan, note: DRY_NOTE };
  const after = await bridge.run(t, "setView", { sheet: a.sheet, freeze: a.freeze, autoFilter: af });
  const ok = (a.freeze === undefined || (a.freeze === null ? after.frozen === null : after.frozen !== null)) && (a.autoFilter === undefined || (a.autoFilter === null ? after.autoFilter === null : after.autoFilter !== null));
  return { dryRun: false, ...plan, status: ok ? "applied-verified" : "mismatch", now: after };
}

export async function copySheet(a: { file: string; sheet: string; newName: string; send?: boolean }) {
  const t = await target(a.file);
  const info = await bridge.run(t, "info", {});
  const names: string[] = info.sheets.map((s: any) => s.name);
  if (!names.includes(a.sheet)) throw new Error(`No sheet named "${a.sheet}" — sheets: ${names.join(", ")}`);
  const { checkSheetName } = await import("./excel.ts");
  const n = checkSheetName(a.newName, names);
  if (!a.send) return { dryRun: true, from: a.sheet, to: n, note: `${DRY_NOTE} The copy keeps values, formulas, formats, validation, conditional formats and charts.` };
  const r = await bridge.run(t, "copySheet", { sheet: a.sheet, newName: n });
  return { dryRun: false, from: a.sheet, to: r.name, position: r.position, status: r.name === n ? "copied-verified" : "mismatch" };
}

export async function getMergedAreas({ file, sheet, range }: { file: string; sheet: string; range: string }) {
  const rg = parseRange(range);
  return { sheet, range: rg.address, ...(await bridge.run(await target(file), "getMergedAreas", { sheet, range: rg.address })) };
}
