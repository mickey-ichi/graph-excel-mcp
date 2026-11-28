// Excel-on-SharePoint operations with the guards shared test/spec workbooks need:
// workbook sessions (sessionless calls on big files time out), base checks before writing,
// read-back hash verification after writing, dry runs until send=true.
import crypto from "node:crypto";
import fs from "node:fs";
import path from "node:path";
import { HOME, graph, GraphError, resolveUrl, wb, type DriveItem, type GraphOptions } from "./graph.ts";

export const SEP = "-----update-----";
const BATCH_MAX = 20;
const SESSION_IDLE_MS = 4 * 60 * 1000; // Graph drops idle persistent sessions after ~5 min
// Workbook aliases: $GRAPH_EXCEL_HOME/workbooks.json (see workbooks.example.json).
const ALIAS_FILES = [path.join(HOME, "workbooks.json")];

/** A cell value as Graph returns it. */
export type Cell = string | number | boolean | null;
type Grid = Cell[][];

export interface Range {
  address: string;
  c1: number;
  r1: number;
  rows: number;
  cols: number;
}

// ---------- helpers ----------

export const hash = (v: unknown) => crypto.createHash("sha256").update(String(v ?? "")).digest("hex").slice(0, 12);
const normEol = (s: unknown) => String(s ?? "").replace(/\r\n/g, "\n");
const preview = (v: unknown, n = 80) => {
  const s = String(v ?? "").replace(/\r?\n/g, "⏎");
  return s.length > n ? `${s.slice(0, n)}… (${s.length} chars)` : s;
};

const colNum = (letters: string) => [...letters].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);
const colName = (n: number) => {
  let s = "";
  for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
};
const ADDR = /^([A-Z]{1,3})([1-9][0-9]{0,6})(?::([A-Z]{1,3})([1-9][0-9]{0,6}))?$/;

export function parseRange(address: unknown): Range {
  const a = String(address ?? "").trim().toUpperCase().replace(/\$/g, "");
  const m = a.match(ADDR);
  if (!m) throw new Error(`Invalid range "${address}" (use one contiguous range like H60 or H60:J60)`);
  const c1 = colNum(m[1]), r1 = Number(m[2]);
  const c2 = m[3] ? colNum(m[3]) : c1, r2 = m[4] ? Number(m[4]) : r1;
  if (c2 < c1 || r2 < r1) throw new Error(`Invalid range "${address}" (top-left first)`);
  return { address: a, c1, r1, rows: r2 - r1 + 1, cols: c2 - c1 + 1 };
}
const cellAddr = (rg: Range, i: number, j: number) => `${colName(rg.c1 + j)}${rg.r1 + i}`;

function to2d<T>(values: T | T[] | T[][], rg: Range, name: string): T[][] {
  let grid: T[][];
  if (!Array.isArray(values)) grid = [[values]];
  else if (!Array.isArray(values[0])) grid = rg.rows === 1 ? [values as T[]] : (values as T[]).map((v) => [v]);
  else grid = values as T[][];
  if (grid.length !== rg.rows || grid.some((r) => !Array.isArray(r) || r.length !== rg.cols))
    throw new Error(`${name} for ${rg.address} must be ${rg.rows}×${rg.cols}`);
  return grid;
}

/** Base check for one cell: exact text, "sha256:<prefix>" from read_range, or null/undefined = don't check. */
export type Expected = string | null | undefined;

function matches(current: Cell, expected: Expected): boolean {
  if (expected === null || expected === undefined) return true;
  const e = String(expected);
  if (e.startsWith("sha256:")) {
    const want = e.slice(7);
    return want.length >= 8 && (hash(current).startsWith(want) || hash(normEol(current)).startsWith(want));
  }
  return String(current ?? "") === e || normEol(current) === normEol(e);
}

// ---------- workbook + session ----------

interface Alias {
  name?: string;
  driveId: string;
  itemId: string;
}

interface BatchRequest {
  method: string;
  url: string;
  body?: unknown;
}

interface BatchResponse {
  id?: string;
  status: number;
  body: any;
}

interface Workbook {
  it: DriveItem;
  base: string;
  sheetUrl(sheet: string): string;
  rangeUrl(sheet: string, address: string): string;
  call(method: string, url: string, body?: unknown, opts?: GraphOptions): Promise<any>;
  batch(requests: BatchRequest[]): Promise<BatchResponse[]>;
  ok(r: BatchResponse, what: string): any;
}

const items = new Map<string, DriveItem>(); // file ref -> driveItem
const sessions = new Map<string, { id: string; last: number }>(); // workbook path -> session

function aliases(): Record<string, Alias> {
  const all: Record<string, Alias> = {};
  for (const f of ALIAS_FILES) {
    try {
      Object.assign(all, JSON.parse(fs.readFileSync(f, "utf8")));
    } catch {
      // no alias file
    }
  }
  return all;
}

async function item(file: unknown): Promise<DriveItem> {
  const ref = String(file ?? "").trim();
  if (!ref) throw new Error("Missing file (SharePoint URL, alias from ~/.graph-excel/workbooks.json, or driveId:itemId)");
  const cached = items.get(ref);
  if (cached) return cached;
  let it: DriveItem;
  const alias = aliases()[ref];
  if (alias) it = { id: alias.itemId, name: alias.name, parentReference: { driveId: alias.driveId } };
  else if (/^https:\/\//.test(ref)) it = await resolveUrl(ref);
  else if (/^b![^:]+:[A-Z0-9]+$/.test(ref)) {
    const [driveId, id] = ref.split(":");
    it = { id, parentReference: { driveId } };
  } else throw new Error(`Unknown workbook "${ref}" — pass the SharePoint URL or an alias: ${Object.keys(aliases()).join(", ") || "(none)"}`);
  items.set(ref, it);
  return it;
}

async function session(base: string, { fresh = false } = {}): Promise<string> {
  const s = sessions.get(base);
  if (!fresh && s && Date.now() - s.last < SESSION_IDLE_MS) {
    s.last = Date.now();
    return s.id;
  }
  const { id } = await graph("POST", `${base}/createSession`, { persistChanges: true }, { retries: 2 });
  sessions.set(base, { id, last: Date.now() });
  return id;
}

const sessionLost = (e: unknown) => e instanceof GraphError && /session/i.test(e.message) && [400, 404, 410].includes(e.status);

// Workbook context: call(method, relUrl, body) and batch(requests) inside a session, re-opened once if it expired.
async function open(file: unknown): Promise<Workbook> {
  const it = await item(file);
  const base = wb(it);
  const withSession = async <T>(fn: (sid: string) => Promise<T>): Promise<T> => {
    try {
      return await fn(await session(base));
    } catch (e) {
      if (!sessionLost(e)) throw e;
      return fn(await session(base, { fresh: true }));
    }
  };
  const sheetUrl = (sheet: string) => {
    if (!sheet) throw new Error("Missing sheet name");
    return `${base}/worksheets('${encodeURIComponent(String(sheet).replace(/'/g, "''"))}')`;
  };
  const rangeUrl = (sheet: string, address: string) => `${sheetUrl(sheet)}/range(address='${address}')`;
  const call = (method: string, url: string, body?: unknown, opts: GraphOptions = {}) =>
    withSession((sid) => graph(method, url, body, { ...opts, session: sid }));

  // requests -> responses in the same order. Retryable read failures are retried one by one; writes are never
  // blindly retried here (callers verify by reading back).
  async function batch(requests: BatchRequest[]): Promise<BatchResponse[]> {
    const out: BatchResponse[] = [];
    for (let i = 0; i < requests.length; i += BATCH_MAX) {
      const chunk = requests.slice(i, i + BATCH_MAX);
      const res = await withSession((sid) =>
        graph(
          "POST",
          "/$batch",
          {
            requests: chunk.map((r, k) => ({
              id: String(k + 1),
              method: r.method,
              url: r.url,
              headers: { "Content-Type": "application/json", "workbook-session-id": sid },
              ...(r.body === undefined ? {} : { body: r.body }),
            })),
          },
          { retries: 1 },
        ),
      );
      const byId = new Map<string, BatchResponse>(res.responses.map((r: BatchResponse) => [r.id, r]));
      for (let k = 0; k < chunk.length; k++) {
        let r = byId.get(String(k + 1)) ?? { status: 500, body: { error: { message: "missing batch response" } } };
        if (r.status >= 400 && chunk[k].method === "GET" && [429, 502, 503, 504].includes(r.status)) {
          try {
            r = { status: 200, body: await call("GET", chunk[k].url) };
          } catch (e) {
            r = { status: e instanceof GraphError ? e.status : 500, body: { error: { message: (e as Error).message } } };
          }
        }
        out.push(r);
      }
    }
    return out;
  }
  const ok = (r: BatchResponse, what: string) => {
    if (r.status >= 400) throw new Error(`${what}: ${r.status} ${JSON.stringify(r.body?.error ?? r.body).slice(0, 300)}`);
    return r.body;
  };
  return { it, base, sheetUrl, rangeUrl, call, batch, ok };
}

async function readValues(wbx: Workbook, sheet: string, ranges: Range[]): Promise<Grid[]> {
  const res = await wbx.batch(ranges.map((rg) => ({ method: "GET", url: `${wbx.rangeUrl(sheet, rg.address)}?$select=address,values` })));
  return res.map((r, i) => wbx.ok(r, `read ${ranges[i].address}`).values);
}

async function readFills(wbx: Workbook, sheet: string, addresses: string[]): Promise<(string | null)[]> {
  const res = await wbx.batch(addresses.map((a) => ({ method: "GET", url: `${wbx.rangeUrl(sheet, a)}/format/fill` })));
  return res.map((r, i) => wbx.ok(r, `read fill ${addresses[i]}`).color || null);
}

// ---------- operations ----------

export async function resolve({ file }: { file: string }) {
  const wbx = await open(file);
  const full = await graph("GET", `/drives/${wbx.it.parentReference.driveId}/items/${wbx.it.id}?$select=name,webUrl,lastModifiedDateTime,lastModifiedBy`);
  const ws: { value: Array<{ name: string; position: number; visibility: string }> } = await wbx.call(
    "GET",
    `${wbx.base}/worksheets?$select=name,position,visibility`,
  );
  const used = await wbx.batch(ws.value.map((w) => ({ method: "GET", url: `${wbx.sheetUrl(w.name)}/usedRange(valuesOnly=true)?$select=address` })));
  return {
    name: full.name,
    driveId: wbx.it.parentReference.driveId,
    itemId: wbx.it.id,
    webUrl: full.webUrl,
    lastModified: `${full.lastModifiedDateTime} by ${full.lastModifiedBy?.user?.displayName ?? "?"}`,
    sheets: ws.value.map((w, i) => ({
      position: w.position,
      name: w.name,
      ...(w.visibility !== "Visible" ? { visibility: w.visibility } : {}),
      usedRange: used[i].status < 400 ? String(used[i].body.address).replace(/^.*!/, "") : null,
    })),
  };
}

interface ReadCell {
  address: string;
  hash: string;
  value?: Cell;
  length?: number;
  fill?: string | null;
}

export async function readRange({ file, sheet, range, fills = false, hashOnly = false }: { file: string; sheet: string; range: string; fills?: boolean; hashOnly?: boolean }) {
  const rg = parseRange(range);
  const wbx = await open(file);
  const [values] = await readValues(wbx, sheet, [rg]);
  const cells: ReadCell[] = [];
  values.forEach((row, i) =>
    row.forEach((v, j) =>
      cells.push({ address: cellAddr(rg, i, j), hash: `sha256:${hash(v)}`, ...(hashOnly ? { length: String(v).length } : { value: v }) }),
    ),
  );
  if (fills) {
    if (cells.length > 400) throw new Error("fills=true is limited to 400 cells per call");
    const colors = await readFills(wbx, sheet, cells.map((c) => c.address));
    cells.forEach((c, k) => (c.fill = colors[k]));
  }
  return { sheet, range: rg.address, cells };
}

export interface WriteBlock {
  range: string;
  values: Cell | Cell[] | Cell[][];
  expected?: Expected | Expected[] | Expected[][];
}

interface BlockReport {
  range: string;
  status: "conflict" | "will-write" | "unchanged" | "written-verified" | "written-mismatch";
  conflicts: Array<{ address: string; current: string; currentHash: string }>;
  changes: Array<{ address: string; from: string; to: string }>;
  mismatches?: Array<{ address: string; wanted: string; got: string }>;
  note?: string;
  error?: string;
  hashes?: string[];
}

// Each block is one contiguous range. A block whose current content does not match `expected` is skipped as a
// conflict (never partially written).
export async function writeValues({ file, sheet, writes, send = false }: { file: string; sheet: string; writes: WriteBlock[]; send?: boolean }) {
  if (!Array.isArray(writes) || !writes.length) throw new Error("writes must be a non-empty array");
  const plan = writes.map((w) => {
    const rg = parseRange(w.range);
    const values = to2d<Cell>(w.values, rg, "values").map((row) => row.map((v) => (typeof v === "string" ? normEol(v) : v)));
    return { rg, values, expected: w.expected === undefined ? null : to2d<Expected>(w.expected, rg, "expected") };
  });
  const wbx = await open(file);
  const current = await readValues(wbx, sheet, plan.map((p) => p.rg));

  const report: BlockReport[] = plan.map((p, k) => {
    const conflicts: BlockReport["conflicts"] = [];
    const changes: BlockReport["changes"] = [];
    p.values.forEach((row, i) =>
      row.forEach((v, j) => {
        const cur = current[k][i][j];
        const addr = cellAddr(p.rg, i, j);
        if (p.expected && !matches(cur, p.expected[i][j])) conflicts.push({ address: addr, current: preview(cur), currentHash: `sha256:${hash(cur)}` });
        if (String(cur ?? "") !== String(v ?? "")) changes.push({ address: addr, from: preview(cur), to: preview(v) });
      }),
    );
    return { range: p.rg.address, status: conflicts.length ? "conflict" : changes.length ? "will-write" : "unchanged", conflicts, changes };
  });
  if (!send) return { dryRun: true, sheet, blocks: report, note: "Nothing written. Call again with send=true after the user approved." };

  const todo = plan.map((p, k) => ({ p, r: report[k] })).filter(({ r }) => r.status === "will-write");
  const res = await wbx.batch(todo.map(({ p }) => ({ method: "PATCH", url: wbx.rangeUrl(sheet, p.rg.address), body: { values: p.values } })));
  // Read back everything (a 504 may still have applied the write), retry once what didn't land.
  let after = await readValues(wbx, sheet, todo.map(({ p }) => p.rg));
  const landed = (k: number) => todo[k].p.values.every((row, i) => row.every((v, j) => normEol(after[k][i][j]) === normEol(v)));
  const retry = todo.map((_, k) => k).filter((k) => !landed(k) && res[k].status >= 500);
  if (retry.length) {
    await wbx.batch(retry.map((k) => ({ method: "PATCH", url: wbx.rangeUrl(sheet, todo[k].p.rg.address), body: { values: todo[k].p.values } })));
    after = await readValues(wbx, sheet, todo.map(({ p }) => p.rg));
  }
  todo.forEach(({ p, r }, k) => {
    const bad: NonNullable<BlockReport["mismatches"]> = [];
    p.values.forEach((row, i) =>
      row.forEach((v, j) => {
        const got = after[k][i][j];
        if (String(got) === String(v) || normEol(got) === normEol(v)) return;
        bad.push({ address: cellAddr(p.rg, i, j), wanted: preview(v), got: preview(got) });
      }),
    );
    r.status = bad.length ? "written-mismatch" : "written-verified";
    if (bad.length) r.mismatches = bad;
    if (res[k].status >= 400 && !bad.length) r.note = `request returned ${res[k].status} but the read-back matches`;
    if (res[k].status >= 400 && bad.length) r.error = JSON.stringify(res[k].body?.error ?? res[k].body).slice(0, 300);
    r.hashes = after[k].flat().map((v) => `sha256:${hash(v)}`);
  });
  return { dryRun: false, sheet, blocks: report };
}

export function composeUpdate(cur: Cell, text: string, mode: "replace" | "append" = "replace"): { head: string; next: string } {
  const s = String(cur ?? "");
  if (!s.trim()) throw new Error("cell is empty — there is no original part to keep; use write_values");
  if (s.includes("\r\n")) return composeUpdate(normEol(s), text, mode);
  // Graph returns line breaks as \n and Excel stores a written \n as \r\n; a written \r\n would be stored
  // with a stray _x000D_, so always compose with \n.
  const eol = "\n";
  const body = normEol(text).replace(/\s+$/, "");
  const idx = s.indexOf(SEP);
  if (idx < 0) {
    const head = s.replace(/\s+$/, "") + eol + eol + SEP;
    return { head, next: head + eol + body };
  }
  const head = s.slice(0, idx + SEP.length);
  if (mode === "append") {
    const old = s.slice(head.length).replace(/^\s+/, "").replace(/\s+$/, "");
    return { head, next: head + eol + (old ? old + eol : "") + body };
  }
  return { head, next: head + eol + body };
}

export interface AppendUpdateArgs {
  file: string;
  sheet: string;
  row: number;
  /** Column letter -> text of the update part, e.g. { H: "...", J: "..." }. */
  update: Record<string, string>;
  expected?: Record<string, string>;
  mode?: "replace" | "append";
  fill?: string | null;
  fillRange?: string;
  send?: boolean;
}

type PlannedCell =
  | { address: string; status: "conflict"; current: string; currentHash: string }
  | { address: string; status: "will-write" | "unchanged"; head: string; next: string; cur: Cell };

export async function appendUpdate({ file, sheet, row, update, expected = {}, mode = "replace", fill = "#FFFF00", fillRange, send = false }: AppendUpdateArgs) {
  const r = Number(row);
  if (!Number.isInteger(r) || r < 1) throw new Error("row must be a positive integer");
  const keys = Object.keys(update ?? {});
  const cols = keys.map((c) => c.toUpperCase());
  if (!cols.length || cols.some((c) => !/^[A-Z]{1,3}$/.test(c))) throw new Error('update must map column letters to text, e.g. {"H": "..."}');
  if (!["replace", "append"].includes(mode)) throw new Error('mode must be "replace" or "append"');
  const wbx = await open(file);
  const current = (await readValues(wbx, sheet, cols.map((c) => parseRange(`${c}${r}`)))).map((v) => v[0][0]);
  const exp = Object.fromEntries(Object.entries(expected ?? {}).map(([k, v]) => [k.toUpperCase(), v]));

  const cells: PlannedCell[] = cols.map((c, k) => {
    const cur = current[k];
    const address = `${c}${r}`;
    if (exp[c] !== undefined && !matches(cur, exp[c])) return { address, status: "conflict", current: preview(cur), currentHash: `sha256:${hash(cur)}` };
    const { head, next } = composeUpdate(cur, update[keys[k]], mode);
    return { address, status: next === String(cur) ? "unchanged" : "will-write", head, next, cur };
  });
  const fr = parseRange(fillRange || `${colName(Math.min(...cols.map(colNum)))}${r}:${colName(Math.max(...cols.map(colNum)))}${r}`);
  const shown = () =>
    cells.map((c) =>
      c.status === "conflict"
        ? c
        : { address: c.address, status: c.status, from: preview(c.cur, 60), updatePart: preview(c.next.slice(c.next.indexOf(SEP)), 300) },
    );
  if (!send) {
    const [fillNow] = fill ? await readFills(wbx, sheet, [fr.address]) : [null];
    return {
      dryRun: true,
      sheet,
      row: r,
      cells: shown(),
      fill: fill ? { range: fr.address, from: fillNow, to: fill } : null,
      note: "Nothing written. Call again with send=true after the user approved.",
    };
  }
  if (cells.some((c) => c.status === "conflict"))
    return { dryRun: false, written: false, sheet, row: r, cells: shown(), note: "Conflict: someone changed a cell since the base was read — nothing written." };

  const planned = cells as Exclude<PlannedCell, { status: "conflict" }>[];
  const todo = planned.filter((c) => c.status === "will-write");
  const result = todo.length
    ? await writeValues({ file, sheet, send: true, writes: todo.map((c) => ({ range: c.address, values: c.next, expected: c.cur === null ? null : String(c.cur) })) })
    : { blocks: [] as BlockReport[] };
  const after = (await readValues(wbx, sheet, planned.map((c) => parseRange(c.address)))).map((v) => v[0][0]);
  const out = planned.map((c, k) => {
    const block = result.blocks.find((b) => b.range === c.address);
    return {
      address: c.address,
      status: block ? block.status : c.status,
      originalKept: normEol(after[k]).startsWith(normEol(c.head)),
      hash: `sha256:${hash(after[k])}`,
      ...(block?.conflicts.length ? { conflicts: block.conflicts } : {}),
      ...(block?.mismatches ? { mismatches: block.mismatches } : {}),
    };
  });
  let fillResult = null;
  if (fill && out.every((c) => c.originalKept && c.status !== "conflict")) {
    fillResult = (await setFill({ file, sheet, ranges: [fr.address], color: fill, send: true })).ranges[0];
  }
  return { dryRun: false, sheet, row: r, cells: out, fill: fillResult };
}

interface FillRow {
  range: string;
  from: string;
  to: string;
  now?: string;
  status?: "verified" | "mismatch";
}

/** color: "#FFFF00" etc., or null to clear the fill. */
export async function setFill({ file, sheet, ranges, color = null, send = false }: { file: string; sheet: string; ranges: string[]; color?: string | null; send?: boolean }) {
  if (!Array.isArray(ranges) || !ranges.length) throw new Error("ranges must be a non-empty array of contiguous ranges");
  const rgs = ranges.map(parseRange);
  if (color !== null && !/^#[0-9A-Fa-f]{6}$/.test(String(color))) throw new Error('color must be like "#FFFF00", or null to clear');
  const want = color === null ? null : String(color).toUpperCase();
  const wbx = await open(file);
  const before = await readFills(wbx, sheet, rgs.map((r) => r.address));
  const rows: FillRow[] = rgs.map((r, k) => ({ range: r.address, from: before[k] ?? "(none or mixed)", to: want ?? "(cleared)" }));
  if (!send) return { dryRun: true, sheet, ranges: rows, note: "Nothing written. Call again with send=true after the user approved." };
  await wbx.batch(
    rgs.map((r) =>
      want === null
        ? { method: "POST", url: `${wbx.rangeUrl(sheet, r.address)}/format/fill/clear`, body: {} }
        : { method: "PATCH", url: `${wbx.rangeUrl(sheet, r.address)}/format/fill`, body: { color: want } },
    ),
  );
  const after = await readFills(wbx, sheet, rgs.map((r) => r.address));
  rows.forEach((row, k) => {
    const got = after[k] ? after[k].toUpperCase() : null;
    row.now = got ?? "(none)";
    row.status = got === want ? "verified" : "mismatch";
  });
  return { dryRun: false, sheet, ranges: rows };
}

// ---------- sheets ----------

const DRY_NOTE = "Nothing written. Call again with send=true after the user approved.";

async function sheetNames(wbx: Workbook): Promise<string[]> {
  const ws: { value: Array<{ name: string }> } = await wbx.call("GET", `${wbx.base}/worksheets?$select=name`);
  return ws.value.map((w) => w.name);
}

/** Excel's sheet-name rules; returns the trimmed name or throws. Exported for tests. */
export function checkSheetName(name: unknown, existing: string[]): string {
  const n = String(name ?? "").trim();
  if (!n) throw new Error("Sheet name is empty");
  if (n.length > 31) throw new Error(`Sheet name "${n}" is longer than 31 characters`);
  if (/[\[\]:*?/\\]/.test(n) || /^'|'$/.test(n)) throw new Error(`Sheet name "${n}" contains [ ] : * ? / \\ or starts/ends with '`);
  if (n.toLowerCase() === "history") throw new Error('"History" is reserved by Excel');
  const clash = existing.find((e) => e.toLowerCase() === n.toLowerCase());
  if (clash) throw new Error(`A sheet named "${clash}" already exists`);
  return n;
}

export async function addSheet({ file, name, position, send = false }: { file: string; name: string; position?: number; send?: boolean }) {
  const wbx = await open(file);
  const before = await sheetNames(wbx);
  const n = checkSheetName(name, before);
  if (position !== undefined && (!Number.isInteger(position) || position < 0 || position > before.length))
    throw new Error(`position must be 0..${before.length} (0 = first)`);
  const plan = { name: n, position: position ?? before.length, sheetsBefore: before };
  if (!send) return { dryRun: true, ...plan, note: DRY_NOTE };
  await wbx.call("POST", `${wbx.base}/worksheets/add`, { name: n });
  if (position !== undefined) await wbx.call("PATCH", wbx.sheetUrl(n), { position });
  const after = await sheetNames(wbx);
  return { dryRun: false, name: n, status: after.includes(n) ? "created-verified" : "missing-after-create", sheets: after };
}

export async function renameSheet({ file, sheet, newName, send = false }: { file: string; sheet: string; newName: string; send?: boolean }) {
  const wbx = await open(file);
  const before = await sheetNames(wbx);
  if (!before.includes(sheet)) throw new Error(`No sheet named "${sheet}" — sheets: ${before.join(", ")}`);
  const n = checkSheetName(newName, before.filter((s) => s !== sheet));
  if (!send) return { dryRun: true, from: sheet, to: n, note: DRY_NOTE };
  await wbx.call("PATCH", wbx.sheetUrl(sheet), { name: n });
  const after = await sheetNames(wbx);
  return { dryRun: false, from: sheet, to: n, status: after.includes(n) && !after.includes(sheet) ? "renamed-verified" : "mismatch", sheets: after };
}

// ---------- rows ----------

/** Used range of a sheet (values only) as a Range, or null when the sheet is empty. */
async function usedRange(wbx: Workbook, sheet: string): Promise<Range | null> {
  const u = await wbx.call("GET", `${wbx.sheetUrl(sheet)}/usedRange(valuesOnly=true)?$select=address,values`);
  const addr = String(u.address).replace(/^.*!/, "");
  const rg = parseRange(addr);
  const empty = rg.rows === 1 && rg.cols === 1 && (u.values?.[0]?.[0] ?? "") === "";
  return empty ? null : rg;
}

/** Row r across the used columns (at least column A). */
const rowRange = (r: number, used: Range | null) => parseRange(`A${r}:${colName(used ? used.c1 + used.cols - 1 : 1)}${r}`);
const rowHash = (row: Cell[]) => `sha256:${hash(JSON.stringify(row.map((v) => normEol(v))))}`;

export async function insertRows({ file, sheet, row, count = 1, send = false }: { file: string; sheet: string; row: number; count?: number; send?: boolean }) {
  const r = Number(row), n = Number(count);
  if (!Number.isInteger(r) || r < 1) throw new Error("row must be a positive integer (the new rows go above it)");
  if (!Number.isInteger(n) || n < 1 || n > 1000) throw new Error("count must be 1..1000");
  const wbx = await open(file);
  const used = await usedRange(wbx, sheet);
  const [cur] = await readValues(wbx, sheet, [rowRange(r, used)]);
  const plan = { sheet, insertAt: r, count: n, shiftsDown: { row: r, preview: preview(cur[0].join(" | "), 120), to: r + n } };
  if (!send) return { dryRun: true, ...plan, note: DRY_NOTE };
  await wbx.call("POST", `${wbx.sheetUrl(sheet)}/range(address='${r}:${r + n - 1}')/insert`, { shift: "Down" });
  // Verify: the old row r now sits at r+n, and the inserted rows are empty.
  const [moved, blank] = await readValues(wbx, sheet, [rowRange(r + n, used), parseRange(`A${r}:${colName(used ? used.c1 + used.cols - 1 : 1)}${r + n - 1}`)]);
  const ok = rowHash(moved[0]) === rowHash(cur[0]) && blank.every((row) => row.every((v) => v === "" || v === null));
  return { dryRun: false, ...plan, status: ok ? "inserted-verified" : "mismatch" };
}

/** First empty row below the used range (1 for an empty sheet). Exported for tests. */
export const nextRow = (used: Range | null) => (used ? used.r1 + used.rows : 1);

export async function appendRows({ file, sheet, values, column = "A", send = false }: { file: string; sheet: string; values: Cell[][]; column?: string; send?: boolean }) {
  if (!Array.isArray(values) || !values.length || !values.every(Array.isArray)) throw new Error("values must be a non-empty 2D array (one array per row)");
  const width = Math.max(...values.map((v) => v.length));
  const grid = values.map((v) => [...v, ...Array(width - v.length).fill("")]);
  const c = String(column).toUpperCase();
  if (!/^[A-Z]{1,3}$/.test(c)) throw new Error('column must be a column letter like "A"');
  const wbx = await open(file);
  const start = nextRow(await usedRange(wbx, sheet));
  const range = `${c}${start}:${colName(colNum(c) + width - 1)}${start + grid.length - 1}`;
  // Base check: every target cell must still be empty when written.
  const res = await writeValues({ file, sheet, send, writes: [{ range, values: grid, expected: grid.map((row) => row.map(() => "")) }] });
  return { ...res, appendedAt: range };
}

// ---------- format ----------

export interface FormatArgs {
  file: string;
  sheet: string;
  ranges: string[];
  bold?: boolean;
  italic?: boolean;
  fontColor?: string;
  fontSize?: number;
  wrapText?: boolean;
  horizontalAlignment?: "General" | "Left" | "Center" | "Right" | "Justify";
  verticalAlignment?: "Top" | "Center" | "Bottom" | "Justify" | "Distributed";
  numberFormat?: string;
  send?: boolean;
}

/** Font/format patches from the arguments; throws on invalid values. Exported for tests. */
export function formatPatch(a: Omit<FormatArgs, "file" | "sheet" | "ranges" | "send">) {
  const font: Record<string, unknown> = {};
  const format: Record<string, unknown> = {};
  if (a.bold !== undefined) font.bold = Boolean(a.bold);
  if (a.italic !== undefined) font.italic = Boolean(a.italic);
  if (a.fontColor !== undefined) {
    if (!/^#[0-9A-Fa-f]{6}$/.test(String(a.fontColor))) throw new Error('fontColor must be like "#C00000"');
    font.color = String(a.fontColor).toUpperCase();
  }
  if (a.fontSize !== undefined) {
    if (!(Number(a.fontSize) >= 1 && Number(a.fontSize) <= 409)) throw new Error("fontSize must be 1..409");
    font.size = Number(a.fontSize);
  }
  if (a.wrapText !== undefined) format.wrapText = Boolean(a.wrapText);
  if (a.horizontalAlignment !== undefined) {
    if (!["General", "Left", "Center", "Right", "Justify"].includes(a.horizontalAlignment)) throw new Error("horizontalAlignment must be General, Left, Center, Right or Justify");
    format.horizontalAlignment = a.horizontalAlignment;
  }
  if (a.verticalAlignment !== undefined) {
    if (!["Top", "Center", "Bottom", "Justify", "Distributed"].includes(a.verticalAlignment)) throw new Error("verticalAlignment must be Top, Center, Bottom, Justify or Distributed");
    format.verticalAlignment = a.verticalAlignment;
  }
  const numberFormat = a.numberFormat === undefined ? undefined : String(a.numberFormat);
  if (!Object.keys(font).length && !Object.keys(format).length && numberFormat === undefined)
    throw new Error("Nothing to change: pass bold, italic, fontColor, fontSize, wrapText, horizontalAlignment, verticalAlignment or numberFormat");
  return { font, format, numberFormat };
}

export async function setFormat({ file, sheet, ranges, send = false, ...opts }: FormatArgs) {
  if (!Array.isArray(ranges) || !ranges.length) throw new Error("ranges must be a non-empty array of contiguous ranges");
  const rgs = ranges.map(parseRange);
  const { font, format, numberFormat } = formatPatch(opts);
  const wbx = await open(file);
  const readFonts = async () =>
    (await wbx.batch(rgs.map((r) => ({ method: "GET", url: `${wbx.rangeUrl(sheet, r.address)}/format/font` })))).map((r, i) => wbx.ok(r, `read font ${rgs[i].address}`));
  const pick = (f: any) => Object.fromEntries(Object.keys(font).map((k) => [k, typeof f[k] === "string" ? f[k].toUpperCase() : f[k]]));
  const before = Object.keys(font).length ? await readFonts() : [];
  const change = { font, ...(Object.keys(format).length ? { format } : {}), ...(numberFormat !== undefined ? { numberFormat } : {}) };
  if (!send) return { dryRun: true, sheet, ranges: rgs.map((r, k) => ({ range: r.address, fontNow: before[k] ? pick(before[k]) : undefined })), change, note: DRY_NOTE };
  const reqs: BatchRequest[] = [];
  for (const r of rgs) {
    if (Object.keys(font).length) reqs.push({ method: "PATCH", url: `${wbx.rangeUrl(sheet, r.address)}/format/font`, body: font });
    if (Object.keys(format).length) reqs.push({ method: "PATCH", url: `${wbx.rangeUrl(sheet, r.address)}/format`, body: format });
    if (numberFormat !== undefined)
      reqs.push({ method: "PATCH", url: wbx.rangeUrl(sheet, r.address), body: { numberFormat: Array.from({ length: r.rows }, () => Array(r.cols).fill(numberFormat)) } });
  }
  const res = await wbx.batch(reqs);
  const errors = res.filter((r) => r.status >= 400).map((r) => JSON.stringify(r.body?.error ?? r.body).slice(0, 200));
  // Read everything back: font, format (wrap/alignment) and the number format of every cell.
  const after = Object.keys(font).length ? await readFonts() : [];
  const fmtAfter = Object.keys(format).length
    ? (await wbx.batch(rgs.map((r) => ({ method: "GET", url: `${wbx.rangeUrl(sheet, r.address)}/format` })))).map((r, i) => wbx.ok(r, `read format ${rgs[i].address}`))
    : [];
  const nfAfter: Grid[] =
    numberFormat !== undefined
      ? (await wbx.batch(rgs.map((r) => ({ method: "GET", url: `${wbx.rangeUrl(sheet, r.address)}?$select=numberFormat` })))).map((r, i) => wbx.ok(r, `read numberFormat ${rgs[i].address}`).numberFormat)
      : [];
  const want = pick(font);
  return {
    dryRun: false,
    sheet,
    ranges: rgs.map((r, k) => {
      const fontOk = !after[k] || JSON.stringify(pick(after[k])) === JSON.stringify(want);
      const formatOk = !fmtAfter[k] || Object.entries(format).every(([key, v]) => fmtAfter[k][key] === v);
      const nfOk = !nfAfter[k] || nfAfter[k].every((row) => row.every((v) => v === numberFormat));
      return {
        range: r.address,
        status: errors.length ? "error" : fontOk && formatOk && nfOk ? "applied-verified" : "mismatch",
        ...(after[k] ? { fontNow: pick(after[k]) } : {}),
        ...(fmtAfter[k] ? { formatNow: Object.fromEntries(Object.keys(format).map((key) => [key, fmtAfter[k][key]])) } : {}),
        ...(nfAfter[k] && !nfOk ? { numberFormatNow: nfAfter[k] } : {}),
      };
    }),
    ...(errors.length ? { errors } : {}),
  };
}

// ---------- search ----------

export interface Hit {
  sheet: string;
  address: string;
  value: string;
  hash: string;
}

/** Cells in `grid` (top-left at `origin`) whose text matches. Exported for tests. */
export function findInGrid(sheet: string, origin: Range, grid: Grid, test: (s: string) => boolean, limit: number): Hit[] {
  const hits: Hit[] = [];
  for (let i = 0; i < grid.length && hits.length < limit; i++)
    for (let j = 0; j < grid[i].length && hits.length < limit; j++) {
      const v = grid[i][j];
      if (v === null || v === "") continue;
      if (test(normEol(v))) hits.push({ sheet, address: cellAddr(origin, i, j), value: preview(v, 160), hash: `sha256:${hash(v)}` });
    }
  return hits;
}

export async function find({ file, text, sheet, regex = false, matchCase = false, limit = 50 }: { file: string; text: string; sheet?: string; regex?: boolean; matchCase?: boolean; limit?: number }) {
  const q = String(text ?? "");
  if (!q) throw new Error("text is empty");
  const max = Math.min(Math.max(1, Number(limit) || 50), 500);
  let test: (s: string) => boolean;
  if (regex) {
    const re = new RegExp(q, matchCase ? "" : "i");
    test = (s) => re.test(s);
  } else {
    const needle = matchCase ? q : q.toLowerCase();
    test = (s) => (matchCase ? s : s.toLowerCase()).includes(needle);
  }
  const wbx = await open(file);
  const names = sheet ? [sheet] : await sheetNames(wbx);
  const res = await wbx.batch(names.map((s) => ({ method: "GET", url: `${wbx.sheetUrl(s)}/usedRange(valuesOnly=true)?$select=address,values` })));
  const hits: Hit[] = [];
  const skipped: string[] = [];
  res.forEach((r, k) => {
    if (r.status >= 400) return void skipped.push(names[k]);
    const origin = parseRange(String(r.body.address).replace(/^.*!/, ""));
    hits.push(...findInGrid(names[k], origin, r.body.values, test, max - hits.length));
  });
  return { text: q, hits, truncated: hits.length >= max, ...(skipped.length ? { unreadableSheets: skipped } : {}) };
}

// ---------- layout (0.6) ----------

/** Whole columns ("B", "C:E") or whole rows ("5", "1:18"). Exported for tests. */
export interface Span {
  kind: "columns" | "rows";
  address: string;
  from: number;
  to: number;
}

export function parseSpan(s: unknown, kind: "columns" | "rows"): Span {
  const a = String(s ?? "").trim().toUpperCase().replace(/\$/g, "");
  const re = kind === "columns" ? /^([A-Z]{1,3})(?::([A-Z]{1,3}))?$/ : /^([1-9][0-9]{0,6})(?::([1-9][0-9]{0,6}))?$/;
  const m = a.match(re);
  if (!m) throw new Error(kind === "columns" ? `Invalid columns "${s}" (use "B" or "C:E")` : `Invalid rows "${s}" (use "5" or "1:18")`);
  const n = (x: string) => (kind === "columns" ? colNum(x) : Number(x));
  const from = n(m[1]), to = m[2] ? n(m[2]) : from;
  if (to < from) throw new Error(`Invalid ${kind} "${s}" (first ${kind === "columns" ? "column" : "row"} first)`);
  const name = (x: number) => (kind === "columns" ? colName(x) : String(x));
  return { kind, address: `${name(from)}:${name(to)}`, from, to };
}

// Excel column width in characters (as shown in Excel's Column Width dialog, Calibri 11) <-> points (what Graph uses).
export const charsToPt = (chars: number) => Math.round((chars * 7 + 5) * 0.75 * 100) / 100;
export const ptToChars = (pt: number) => Math.max(0, Math.round(((pt / 0.75 - 5) / 7) * 100) / 100);

export interface ColumnLayout {
  columns: string;
  width?: number;
  widthPt?: number;
  autofit?: boolean;
  hidden?: boolean;
}
export interface RowLayout {
  rows: string;
  height?: number;
  autofit?: boolean;
  hidden?: boolean;
}

/** Validates the layout arguments and returns the planned changes per span. Exported for tests. */
export function layoutPlan(columns: ColumnLayout[] = [], rows: RowLayout[] = []) {
  if (!columns.length && !rows.length) throw new Error("Nothing to change: pass columns and/or rows");
  const cols = columns.map((c) => {
    const span = parseSpan(c.columns, "columns");
    if (c.width !== undefined && c.widthPt !== undefined) throw new Error(`${span.address}: pass width (characters) or widthPt, not both`);
    if (c.width !== undefined && !(Number(c.width) >= 0 && Number(c.width) <= 255)) throw new Error(`${span.address}: width must be 0..255 characters`);
    if (c.widthPt !== undefined && !(Number(c.widthPt) >= 0 && Number(c.widthPt) <= 1800)) throw new Error(`${span.address}: widthPt must be 0..1800`);
    const pt = c.width !== undefined ? charsToPt(Number(c.width)) : c.widthPt !== undefined ? Number(c.widthPt) : undefined;
    if (pt !== undefined && c.autofit) throw new Error(`${span.address}: pass a width or autofit, not both`);
    if (pt === undefined && !c.autofit && c.hidden === undefined) throw new Error(`${span.address}: pass width, widthPt, autofit or hidden`);
    return { span, widthPt: pt, autofit: Boolean(c.autofit), hidden: c.hidden === undefined ? undefined : Boolean(c.hidden) };
  });
  const rws = rows.map((r) => {
    const span = parseSpan(r.rows, "rows");
    if (r.height !== undefined && !(Number(r.height) >= 0 && Number(r.height) <= 409)) throw new Error(`${span.address}: height must be 0..409 points`);
    if (r.height !== undefined && r.autofit) throw new Error(`${span.address}: pass height or autofit, not both`);
    if (r.height === undefined && !r.autofit && r.hidden === undefined) throw new Error(`${span.address}: pass height, autofit or hidden`);
    return { span, height: r.height === undefined ? undefined : Number(r.height), autofit: Boolean(r.autofit), hidden: r.hidden === undefined ? undefined : Boolean(r.hidden) };
  });
  return { cols, rows: rws };
}

export async function setLayout({ file, sheet, columns, rows, send = false }: { file: string; sheet: string; columns?: ColumnLayout[]; rows?: RowLayout[]; send?: boolean }) {
  const plan = layoutPlan(columns ?? [], rows ?? []);
  const wbx = await open(file);
  const spans = [...plan.cols.map((c) => c.span), ...plan.rows.map((r) => r.span)];
  const read = async () => {
    const res = await wbx.batch(
      spans.flatMap((s) => [
        { method: "GET", url: `${wbx.rangeUrl(sheet, s.address)}/format?$select=columnWidth,rowHeight` },
        { method: "GET", url: `${wbx.rangeUrl(sheet, s.address)}?$select=columnHidden,rowHidden` },
      ]),
    );
    return spans.map((s, k) => {
      const f = wbx.ok(res[2 * k], `read format ${s.address}`), h = wbx.ok(res[2 * k + 1], `read ${s.address}`);
      return s.kind === "columns"
        ? { widthPt: f.columnWidth ?? null, width: f.columnWidth == null ? null : ptToChars(f.columnWidth), hidden: h.columnHidden ?? null }
        : { height: f.rowHeight ?? null, hidden: h.rowHidden ?? null };
    });
  };
  const before = await read();
  const describe = (now: any[]) => [
    ...plan.cols.map((c, k) => ({
      columns: c.span.address,
      now: now[k],
      to: { ...(c.widthPt !== undefined ? { widthPt: c.widthPt, width: ptToChars(c.widthPt) } : {}), ...(c.autofit ? { autofit: true } : {}), ...(c.hidden !== undefined ? { hidden: c.hidden } : {}) },
    })),
    ...plan.rows.map((r, k) => ({
      rows: r.span.address,
      now: now[plan.cols.length + k],
      to: { ...(r.height !== undefined ? { height: r.height } : {}), ...(r.autofit ? { autofit: true } : {}), ...(r.hidden !== undefined ? { hidden: r.hidden } : {}) },
    })),
  ];
  if (!send) return { dryRun: true, sheet, changes: describe(before), note: DRY_NOTE };
  // Order matters: widths and visibility first, then fixed heights, then autofit (row autofit depends on column widths).
  const fmt = (s: Span, body: unknown): BatchRequest => ({ method: "PATCH", url: `${wbx.rangeUrl(sheet, s.address)}/format`, body });
  const steps: BatchRequest[][] = [
    [
      ...plan.cols.flatMap((c) => [
        ...(c.widthPt !== undefined ? [fmt(c.span, { columnWidth: c.widthPt })] : []),
        ...(c.hidden !== undefined ? [fmt(c.span, { columnHidden: c.hidden })] : []),
      ]),
      ...plan.rows.flatMap((r) => [
        ...(r.height !== undefined ? [fmt(r.span, { rowHeight: r.height })] : []),
        ...(r.hidden !== undefined ? [fmt(r.span, { rowHidden: r.hidden })] : []),
      ]),
    ],
    plan.cols.filter((c) => c.autofit).map((c) => ({ method: "POST", url: `${wbx.rangeUrl(sheet, c.span.address)}/format/autofitColumns`, body: {} })),
    plan.rows.filter((r) => r.autofit).map((r) => ({ method: "POST", url: `${wbx.rangeUrl(sheet, r.span.address)}/format/autofitRows`, body: {} })),
  ];
  const errors: string[] = [];
  for (const step of steps.filter((s) => s.length)) {
    const res = await wbx.batch(step);
    res.forEach((r, k) => r.status >= 400 && errors.push(`${step[k].url.replace(/^.*range/, "range")}: ${r.status} ${JSON.stringify(r.body?.error?.message ?? r.body).slice(0, 160)}`));
  }
  const after = await read();
  const changes = describe(after).map((c: any, k) => {
    const want = c.to, got = after[k];
    const close = (a: number | null, b: number) => a !== null && Math.abs(a - b) < 0.5;
    const ok =
      (want.widthPt === undefined || close(got.widthPt, want.widthPt)) &&
      (want.height === undefined || close(got.height, want.height)) &&
      (want.hidden === undefined || got.hidden === want.hidden);
    return { ...c, status: ok ? "applied-verified" : "mismatch" };
  });
  return { dryRun: false, sheet, changes, ...(errors.length ? { errors } : {}) };
}

// ---------- merge ----------

/** Groups for merging a single column/row of cells: a value starts a group; equal values and blanks below extend it.
 * Returns [startIndex, endIndex] pairs (inclusive) of groups longer than one cell. Exported for tests. */
export function mergeGroups(values: Cell[]): Array<[number, number]> {
  const out: Array<[number, number]> = [];
  let start = -1, cur: string | null = null;
  const close = (end: number) => start >= 0 && end > start && out.push([start, end]);
  values.forEach((v, i) => {
    const s = normEol(v).trim();
    if (s === "" || s === cur) return;
    close(i - 1);
    start = i;
    cur = s;
  });
  close(values.length - 1);
  return out;
}

/** Cells (other than the one Excel keeps) whose content a merge would drop. Equal copies of the kept value are fine.
 * across=true merges each row on its own (keeps column 1 of each row). Exported for tests. */
export function mergeLoss(rg: Range, grid: Grid, across = false): Array<{ address: string; value: string }> {
  const lost: Array<{ address: string; value: string }> = [];
  grid.forEach((row, i) =>
    row.forEach((v, j) => {
      if (i === 0 && j === 0) return;
      if (across && j === 0) return;
      const kept = across ? row[0] : grid[0][0];
      const s = normEol(v).trim();
      if (s !== "" && s !== normEol(kept).trim()) lost.push({ address: cellAddr(rg, i, j), value: preview(v, 60) });
    }),
  );
  return lost;
}

export async function mergeCells({
  file,
  sheet,
  ranges,
  groupBy,
  across = false,
  unmerge = false,
  send = false,
}: {
  file: string;
  sheet: string;
  ranges?: string[];
  groupBy?: string;
  across?: boolean;
  unmerge?: boolean;
  send?: boolean;
}) {
  if (Boolean(ranges?.length) === Boolean(groupBy)) throw new Error("Pass either ranges or groupBy (one column or row range, e.g. B3:B18)");
  if (unmerge && groupBy) throw new Error("unmerge takes ranges, not groupBy");
  const wbx = await open(file);
  let rgs: Range[];
  let groups: Array<{ range: string; value: string }> | undefined;
  if (groupBy) {
    const g = parseRange(groupBy);
    if (g.rows > 1 && g.cols > 1) throw new Error("groupBy must be a single column (B3:B18) or a single row (C2:H2)");
    const [vals] = await readValues(wbx, sheet, [g]);
    const line = g.cols === 1 ? vals.map((r) => r[0]) : vals[0];
    const at = (k: number) => (g.cols === 1 ? cellAddr(g, k, 0) : cellAddr(g, 0, k));
    groups = mergeGroups(line).map(([a, b]) => ({ range: `${at(a)}:${at(b)}`, value: preview(line[a], 60) }));
    rgs = groups.map((x) => parseRange(x.range));
    if (!rgs.length) return { dryRun: !send, sheet, groups: [], note: "No group spans more than one cell — nothing to merge." };
  } else rgs = ranges!.map(parseRange);
  const current = await readValues(wbx, sheet, rgs);
  const plan = rgs.map((r, k) => ({ range: r.address, ...(unmerge ? {} : { keeps: preview(current[k][0][0], 60), wouldLose: mergeLoss(r, current[k], across) }) }));
  const blocked = plan.filter((p) => p.wouldLose?.length);
  if (blocked.length)
    return {
      dryRun: !send,
      written: false,
      sheet,
      ranges: plan,
      note: "Refused: merging keeps only the top-left value, so these ranges would lose data. Move or clear those cells first, or merge smaller ranges.",
    };
  const action = unmerge ? "unmerge" : across ? "merge across (row by row)" : "merge";
  if (!send) return { dryRun: true, sheet, action, ...(groups ? { groups } : {}), ranges: plan, note: DRY_NOTE };
  const res = await wbx.batch(rgs.map((r) => ({ method: "POST", url: `${wbx.rangeUrl(sheet, r.address)}/${unmerge ? "unmerge" : "merge"}`, body: unmerge ? {} : { across } })));
  // Graph can't read merged areas back; check what it can: the kept value is intact.
  const after = unmerge ? [] : await readValues(wbx, sheet, rgs);
  return {
    dryRun: false,
    sheet,
    action,
    ranges: rgs.map((r, k) => ({
      range: r.address,
      status:
        res[k].status >= 400
          ? `error ${res[k].status} ${JSON.stringify(res[k].body?.error?.message ?? "").slice(0, 160)}`
          : unmerge
            ? "unmerged"
            : normEol(after[k][0][0]) === normEol(current[k][0][0])
              ? "merged (value kept)"
              : "mismatch",
    })),
    note: "Graph cannot read merged areas back, so the merge itself is confirmed by the request status, and the kept value by a read-back.",
  };
}

// ---------- borders ----------

export const BORDER_SIDES = ["EdgeTop", "EdgeBottom", "EdgeLeft", "EdgeRight", "InsideVertical", "InsideHorizontal", "DiagonalDown", "DiagonalUp"] as const;
const BORDER_STYLES = ["Continuous", "Dash", "DashDot", "DashDotDot", "Dot", "Double", "SlantDashDot", "None"];
const BORDER_WEIGHTS = ["Hairline", "Thin", "Medium", "Thick"];

/** Validated border patch + sides. Exported for tests. */
export function borderPlan({ sides, style = "Continuous", weight = "Thin", color = "#000000" }: { sides?: string[]; style?: string; weight?: string; color?: string }) {
  const s = sides?.length ? sides : BORDER_SIDES.slice(0, 6);
  const bad = s.filter((x) => !(BORDER_SIDES as readonly string[]).includes(x));
  if (bad.length) throw new Error(`Unknown sides: ${bad.join(", ")} (use ${BORDER_SIDES.join(", ")})`);
  if (!BORDER_STYLES.includes(style)) throw new Error(`style must be one of ${BORDER_STYLES.join(", ")}`);
  if (!BORDER_WEIGHTS.includes(weight)) throw new Error(`weight must be one of ${BORDER_WEIGHTS.join(", ")}`);
  if (!/^#[0-9A-Fa-f]{6}$/.test(String(color))) throw new Error('color must be like "#000000"');
  const patch = style === "None" ? { style } : { style, weight, color: color.toUpperCase() };
  return { sides: [...new Set(s)], patch };
}

export async function setBorders({ file, sheet, ranges, sides, style, weight, color, send = false }: { file: string; sheet: string; ranges: string[]; sides?: string[]; style?: string; weight?: string; color?: string; send?: boolean }) {
  if (!Array.isArray(ranges) || !ranges.length) throw new Error("ranges must be a non-empty array of contiguous ranges");
  const rgs = ranges.map(parseRange);
  const plan = borderPlan({ sides, style, weight, color });
  const wbx = await open(file);
  const read = async () =>
    (await wbx.batch(rgs.map((r) => ({ method: "GET", url: `${wbx.rangeUrl(sheet, r.address)}/format/borders` })))).map((res, k) => {
      const all = wbx.ok(res, `read borders ${rgs[k].address}`).value as Array<{ sideIndex: string; style: string; weight: string; color: string }>;
      return Object.fromEntries(all.filter((b) => plan.sides.includes(b.sideIndex)).map((b) => [b.sideIndex, b.style === "None" ? "None" : `${b.style} ${b.weight} ${b.color}`]));
    });
  const before = await read();
  const want = plan.patch.style === "None" ? "None" : `${plan.patch.style} ${(plan.patch as any).weight} ${(plan.patch as any).color}`;
  if (!send) return { dryRun: true, sheet, ranges: rgs.map((r, k) => ({ range: r.address, now: before[k] })), to: Object.fromEntries(plan.sides.map((s) => [s, want])), note: DRY_NOTE };
  const res = await wbx.batch(rgs.flatMap((r) => plan.sides.map((s) => ({ method: "PATCH", url: `${wbx.rangeUrl(sheet, r.address)}/format/borders/${s}`, body: plan.patch }))));
  const errors = res.filter((r) => r.status >= 400).map((r) => JSON.stringify(r.body?.error?.message ?? r.body).slice(0, 160));
  const after = await read();
  return {
    dryRun: false,
    sheet,
    ranges: rgs.map((r, k) => {
      // Inside borders of a single row/column don't exist; Excel reports them unchanged.
      const relevant = plan.sides.filter((s) => !(s === "InsideHorizontal" && r.rows === 1) && !(s === "InsideVertical" && r.cols === 1));
      const ok = relevant.every((s) => String(after[k][s]).toUpperCase() === want.toUpperCase());
      return { range: r.address, status: errors.length ? "error" : ok ? "applied-verified" : "mismatch", now: after[k] };
    }),
    ...(errors.length ? { errors } : {}),
  };
}

// ---------- delete / clear / insert columns ----------

/** Content fingerprint of a block, used as the `expected` guard for destructive operations. */
const gridHash = (g: Grid) => `sha256:${hash(JSON.stringify(g.map((r) => r.map((v) => normEol(v)))))}`;

/** Rows or columns intersected with the used range, so a dry run shows only what holds data. */
function spanBlock(span: Span, used: Range | null): Range | null {
  if (!used) return null;
  const ur2 = used.r1 + used.rows - 1, uc2 = used.c1 + used.cols - 1;
  const [r1, r2, c1, c2] = span.kind === "rows" ? [Math.max(span.from, used.r1), Math.min(span.to, ur2), used.c1, uc2] : [used.r1, ur2, Math.max(span.from, used.c1), Math.min(span.to, uc2)];
  if (r1 > r2 || c1 > c2) return null;
  return parseRange(`${colName(c1)}${r1}:${colName(c2)}${r2}`);
}

const nonEmpty = (g: Grid) => g.flat().filter((v) => v !== null && v !== "").length;

export async function deleteSpan({ file, sheet, span: raw, kind, expected, send = false }: { file: string; sheet: string; span: string; kind: "rows" | "columns"; expected?: string; send?: boolean }) {
  const span = parseSpan(raw, kind);
  const wbx = await open(file);
  const used = await usedRange(wbx, sheet);
  const block = spanBlock(span, used);
  const [grid] = block ? await readValues(wbx, sheet, [block]) : [[] as Grid];
  const contentHash = gridHash(grid);
  const sample = grid.slice(0, 5).map((r) => preview(r.join(" | "), 120));
  const info = { sheet, delete: `${kind} ${span.address}`, count: span.to - span.from + 1, nonEmptyCells: nonEmpty(grid), sample, contentHash };
  if (!send) return { dryRun: true, ...info, note: `${DRY_NOTE} Pass expected: "${contentHash}" with send=true so a change made in between is caught.` };
  if (expected !== contentHash) return { dryRun: false, written: false, ...info, note: "Conflict: pass `expected` equal to the dry run's contentHash. The content differs (or expected is missing) — nothing deleted." };
  // Verify: whatever sat right after the span now sits at its first row/column.
  const nextSpan = parseSpan(kind === "rows" ? `${span.to + 1}` : colName(span.to + 1), kind);
  const nextBlock = spanBlock(nextSpan, used);
  const [nextBefore] = nextBlock ? await readValues(wbx, sheet, [nextBlock]) : [null];
  await wbx.call("POST", `${wbx.rangeUrl(sheet, span.address)}/delete`, { shift: kind === "rows" ? "Up" : "Left" });
  let status = "deleted";
  if (nextBlock && nextBefore) {
    const movedBlock =
      kind === "rows"
        ? parseRange(`${colName(nextBlock.c1)}${span.from}:${colName(nextBlock.c1 + nextBlock.cols - 1)}${span.from}`)
        : parseRange(`${colName(span.from)}${nextBlock.r1}:${colName(span.from)}${nextBlock.r1 + nextBlock.rows - 1}`);
    const [now] = await readValues(wbx, sheet, [movedBlock]);
    status = gridHash(now) === gridHash(nextBefore) ? "deleted-verified" : "mismatch";
  }
  return { dryRun: false, ...info, status };
}

export async function insertColumns({ file, sheet, column, count = 1, send = false }: { file: string; sheet: string; column: string; count?: number; send?: boolean }) {
  const c = parseSpan(column, "columns").from;
  const n = Number(count);
  if (!Number.isInteger(n) || n < 1 || n > 1000) throw new Error("count must be 1..1000");
  const wbx = await open(file);
  const used = await usedRange(wbx, sheet);
  const block = spanBlock(parseSpan(colName(c), "columns"), used);
  const [cur] = block ? await readValues(wbx, sheet, [block]) : [null];
  const plan = { sheet, insertAt: colName(c), count: n, shiftsRight: { column: colName(c), nonEmptyCells: cur ? nonEmpty(cur) : 0, to: colName(c + n) } };
  if (!send) return { dryRun: true, ...plan, note: DRY_NOTE };
  await wbx.call("POST", `${wbx.rangeUrl(sheet, `${colName(c)}:${colName(c + n - 1)}`)}/insert`, { shift: "Right" });
  let ok = true;
  if (block && cur) {
    const [moved, blank] = await readValues(wbx, sheet, [
      parseRange(`${colName(c + n)}${block.r1}:${colName(c + n)}${block.r1 + block.rows - 1}`),
      parseRange(`${colName(c)}${block.r1}:${colName(c + n - 1)}${block.r1 + block.rows - 1}`),
    ]);
    ok = gridHash(moved) === gridHash(cur) && nonEmpty(blank) === 0;
  }
  return { dryRun: false, ...plan, status: ok ? "inserted-verified" : "mismatch" };
}

export async function clearRange({ file, sheet, ranges, applyTo = "Contents", expected, send = false }: { file: string; sheet: string; ranges: string[]; applyTo?: string; expected?: string[]; send?: boolean }) {
  if (!Array.isArray(ranges) || !ranges.length) throw new Error("ranges must be a non-empty array of contiguous ranges");
  if (!["Contents", "Formats", "All"].includes(applyTo)) throw new Error("applyTo must be Contents, Formats or All");
  const rgs = ranges.map(parseRange);
  const wbx = await open(file);
  const grids = await readValues(wbx, sheet, rgs);
  const blocks = rgs.map((r, k) => ({ range: r.address, nonEmptyCells: nonEmpty(grids[k]), sample: grids[k].slice(0, 3).map((row) => preview(row.join(" | "), 100)), contentHash: gridHash(grids[k]) }));
  const guarded = applyTo !== "Formats";
  if (!send) return { dryRun: true, sheet, applyTo, blocks, note: guarded ? `${DRY_NOTE} Pass expected (the contentHash of each block, same order) with send=true.` : DRY_NOTE };
  if (guarded && blocks.some((b, k) => b.nonEmptyCells && expected?.[k] !== b.contentHash))
    return { dryRun: false, written: false, sheet, applyTo, blocks, note: "Conflict: `expected` must list each block's contentHash from the dry run. Something differs — nothing cleared." };
  const res = await wbx.batch(rgs.map((r) => ({ method: "POST", url: `${wbx.rangeUrl(sheet, r.address)}/clear`, body: { applyTo } })));
  const after = guarded ? await readValues(wbx, sheet, rgs) : [];
  return {
    dryRun: false,
    sheet,
    applyTo,
    blocks: blocks.map((b, k) => ({
      range: b.range,
      status: res[k].status >= 400 ? `error ${res[k].status}` : guarded ? (nonEmpty(after[k]) === 0 ? "cleared-verified" : "mismatch") : "cleared",
    })),
  };
}

// ---------- sheet visibility / delete ----------

export async function setSheetVisibility({ file, sheet, visible, send = false }: { file: string; sheet: string; visible: boolean; send?: boolean }) {
  const wbx = await open(file);
  const ws: { value: Array<{ name: string; visibility: string }> } = await wbx.call("GET", `${wbx.base}/worksheets?$select=name,visibility`);
  const s = ws.value.find((w) => w.name === sheet);
  if (!s) throw new Error(`No sheet named "${sheet}" — sheets: ${ws.value.map((w) => w.name).join(", ")}`);
  const to = visible ? "Visible" : "Hidden";
  if (!visible && ws.value.filter((w) => w.visibility === "Visible" && w.name !== sheet).length === 0) throw new Error("Excel needs at least one visible sheet");
  if (!send) return { dryRun: true, sheet, from: s.visibility, to, note: DRY_NOTE };
  const r = await wbx.call("PATCH", wbx.sheetUrl(sheet), { visibility: to });
  return { dryRun: false, sheet, from: s.visibility, to, status: r?.visibility === to ? "applied-verified" : "mismatch" };
}

export async function deleteSheet({ file, sheet, confirmName, send = false }: { file: string; sheet: string; confirmName?: string; send?: boolean }) {
  const wbx = await open(file);
  const before = await sheetNames(wbx);
  if (!before.includes(sheet)) throw new Error(`No sheet named "${sheet}" — sheets: ${before.join(", ")}`);
  if (before.length === 1) throw new Error("A workbook needs at least one sheet");
  const used = await usedRange(wbx, sheet);
  const [grid] = used ? await readValues(wbx, sheet, [used]) : [[] as Grid];
  const info = { sheet, usedRange: used?.address ?? null, nonEmptyCells: nonEmpty(grid), sample: grid.slice(0, 3).map((r) => preview(r.join(" | "), 100)) };
  if (!send) return { dryRun: true, ...info, note: `${DRY_NOTE} Deleting needs confirmName equal to the sheet name. Formulas that refer to it will show #REF!.` };
  if (confirmName !== sheet) return { dryRun: false, written: false, ...info, note: `confirmName must be exactly "${sheet}" — nothing deleted.` };
  await wbx.call("DELETE", wbx.sheetUrl(sheet));
  const after = await sheetNames(wbx);
  return { dryRun: false, ...info, status: after.includes(sheet) ? "still-present" : "deleted-verified", sheets: after };
}

// ---------- helpers for the add-in tools ----------

/** Name and web URL of a workbook (used to find the add-in task pane that has it open). */
export async function workbookIdentity(file: string): Promise<{ name: string; webUrl: string }> {
  const it = await item(file);
  const full = await graph("GET", `/drives/${it.parentReference.driveId}/items/${it.id}?$select=name,webUrl`);
  return { name: full.name, webUrl: full.webUrl };
}

/** Values of one range as a flat list of {address, value}. */
export async function readCells(file: string, sheet: string, range: string): Promise<Array<{ address: string; value: Cell }>> {
  const rg = parseRange(range);
  const wbx = await open(file);
  const [grid] = await readValues(wbx, sheet, [rg]);
  return grid.flatMap((row, i) => row.map((value, j) => ({ address: cellAddr(rg, i, j), value })));
}
