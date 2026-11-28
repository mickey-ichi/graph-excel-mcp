// Local bridge to the graph-excel Excel add-in (task pane). The task pane runs Office.js inside the workbook the user has
// open, so it can do what Microsoft Graph can't (data validation, conditional formats, freeze panes, copy sheet...).
// Transport: HTTP on 127.0.0.1 only; the task pane long-polls GET /next for commands and POSTs results to /result.
// Security: requests must come from the add-in's origin and carry a token obtained by typing a one-time pairing code
// into the task pane. The task pane only runs a fixed list of named operations — never code sent by the agent.
import crypto from "node:crypto";
import fs from "node:fs";
import http from "node:http";
import path from "node:path";
import { HOME } from "./graph.ts";

export const ADDIN_ORIGIN = "https://mickey-ichi.github.io";
export const DEFAULT_PORT = 47815;
const POLL_MAX_S = 25;
const CLIENT_STALE_MS = 60_000; // a task pane that hasn't polled for this long counts as closed
const CODE_TTL_MS = 10 * 60_000;
const STATE_FILE = path.join(HOME, "bridge.json");

export interface WorkbookInfo {
  name: string;
  url: string;
}
interface Client {
  id: string;
  workbook: WorkbookInfo;
  host: string;
  lastSeen: number;
  waiting?: (cmd: Command | null) => void;
}
interface Command {
  id: string;
  op: string;
  args: unknown;
}
interface Pending {
  clientId: string;
  resolve: (v: unknown) => void;
  reject: (e: Error) => void;
  timer: NodeJS.Timeout;
}

const enabled = () => /^(1|true|yes|on)$/i.test(process.env.GRAPH_EXCEL_BRIDGE ?? "");
const origins = () => [ADDIN_ORIGIN, ...(process.env.GRAPH_EXCEL_BRIDGE_ORIGIN ?? "").split(",").map((s) => s.trim()).filter(Boolean)];

const clients = new Map<string, Client>();
const queues = new Map<string, Command[]>();
const pending = new Map<string, Pending>();
let server: http.Server | null = null;
let listenError: string | null = null;
let pairing: { code: string; expires: number } | null = null;

function tokens(): string[] {
  try {
    return JSON.parse(fs.readFileSync(STATE_FILE, "utf8")).tokens ?? [];
  } catch {
    return [];
  }
}
function addToken(t: string) {
  fs.mkdirSync(HOME, { recursive: true, mode: 0o700 });
  fs.writeFileSync(STATE_FILE, JSON.stringify({ tokens: [...tokens(), t].slice(-10) }, null, 2), { mode: 0o600 });
}
const sameSecret = (a: string, b: string) => a.length === b.length && crypto.timingSafeEqual(Buffer.from(a), Buffer.from(b));

/** Current pairing code, created on demand (6 digits, 10 minutes). */
export function pairingCode(): string {
  if (!pairing || pairing.expires < Date.now()) pairing = { code: String(crypto.randomInt(0, 1_000_000)).padStart(6, "0"), expires: Date.now() + CODE_TTL_MS };
  return pairing.code;
}

const live = () => [...clients.values()].filter((c) => Date.now() - c.lastSeen < CLIENT_STALE_MS || c.waiting);

export function status() {
  return {
    enabled: enabled(),
    listening: Boolean(server?.listening),
    ...(listenError ? { error: listenError } : {}),
    port: port(),
    paired: tokens().length > 0,
    workbooks: live().map((c) => ({ name: c.workbook.name, url: c.workbook.url, host: c.host, secondsSinceSeen: Math.round((Date.now() - c.lastSeen) / 1000) })),
  };
}

const port = () => Number(process.env.GRAPH_EXCEL_BRIDGE_PORT) || DEFAULT_PORT;

function send(res: http.ServerResponse, code: number, body?: unknown, origin?: string) {
  const headers: Record<string, string> = { "Content-Type": "application/json", "Cache-Control": "no-store" };
  if (origin) Object.assign(headers, { "Access-Control-Allow-Origin": origin, Vary: "Origin" });
  res.writeHead(code, headers);
  res.end(body === undefined ? "" : JSON.stringify(body));
}

async function readBody(req: http.IncomingMessage): Promise<any> {
  let raw = "";
  for await (const chunk of req) {
    raw += chunk;
    if (raw.length > 5_000_000) throw new Error("body too large");
  }
  return raw ? JSON.parse(raw) : {};
}

async function handle(req: http.IncomingMessage, res: http.ServerResponse) {
  const origin = String(req.headers.origin ?? "");
  if (!origins().includes(origin)) return send(res, 403, { error: "origin not allowed" });
  if (req.method === "OPTIONS") {
    res.writeHead(204, {
      "Access-Control-Allow-Origin": origin,
      "Access-Control-Allow-Methods": "GET, POST, OPTIONS",
      "Access-Control-Allow-Headers": "Content-Type, Authorization",
      "Access-Control-Allow-Private-Network": "true", // Chrome Private Network Access preflight
      "Access-Control-Max-Age": "600",
      Vary: "Origin",
    });
    return res.end();
  }
  const url = new URL(req.url ?? "/", "http://127.0.0.1");
  if (url.pathname === "/ping") return send(res, 200, { ok: true, app: "graph-excel-bridge", paired: tokens().length > 0 }, origin);
  if (url.pathname === "/pair" && req.method === "POST") {
    const { code } = await readBody(req);
    if (!pairing || pairing.expires < Date.now() || !sameSecret(String(code ?? ""), pairing.code)) return send(res, 401, { error: "wrong or expired code" }, origin);
    pairing = null;
    const token = crypto.randomBytes(32).toString("base64url");
    addToken(token);
    return send(res, 200, { token }, origin);
  }
  const auth = String(req.headers.authorization ?? "").replace(/^Bearer /, "");
  if (!auth || !tokens().some((t) => sameSecret(t, auth))) return send(res, 401, { error: "not paired" }, origin);
  const clientId = String(url.searchParams.get("client") ?? "");
  if (!/^[A-Za-z0-9_-]{8,64}$/.test(clientId)) return send(res, 400, { error: "client id missing" }, origin);

  if (url.pathname === "/hello" && req.method === "POST") {
    const { workbook, host } = await readBody(req);
    clients.set(clientId, { id: clientId, workbook: { name: String(workbook?.name ?? ""), url: String(workbook?.url ?? "") }, host: String(host ?? ""), lastSeen: Date.now() });
    return send(res, 200, { ok: true }, origin);
  }
  const client = clients.get(clientId);
  if (!client) return send(res, 409, { error: "say hello first" }, origin);
  client.lastSeen = Date.now();

  if (url.pathname === "/next" && req.method === "GET") {
    const q = queues.get(clientId);
    if (q?.length) return send(res, 200, q.shift(), origin);
    const wait = Math.min(Number(url.searchParams.get("wait")) || POLL_MAX_S, POLL_MAX_S) * 1000;
    client.waiting?.(null);
    const timer = setTimeout(() => done(null), wait);
    const done = (cmd: Command | null) => {
      clearTimeout(timer);
      if (client.waiting === done) client.waiting = undefined;
      client.lastSeen = Date.now();
      send(res, cmd ? 200 : 204, cmd ?? undefined, origin);
    };
    client.waiting = done;
    req.on("close", () => {
      if (client.waiting === done) {
        clearTimeout(timer);
        client.waiting = undefined;
      }
    });
    return;
  }
  if (url.pathname === "/result" && req.method === "POST") {
    const { id, ok, result, error } = await readBody(req);
    const p = pending.get(String(id));
    if (!p || p.clientId !== clientId) return send(res, 404, { error: "unknown command" }, origin);
    pending.delete(String(id));
    clearTimeout(p.timer);
    if (ok) p.resolve(result);
    else p.reject(new Error(`Excel add-in: ${String(error ?? "failed")}`));
    return send(res, 200, { ok: true }, origin);
  }
  return send(res, 404, { error: "not found" }, origin);
}

/** Starts the bridge if GRAPH_EXCEL_BRIDGE is on. Never throws: a busy port is reported by status(). */
export function startBridge(): void {
  if (!enabled() || server) return;
  server = http.createServer((req, res) => {
    handle(req, res).catch((e) => {
      if (!res.headersSent) send(res, 400, { error: (e as Error).message }, origins().includes(String(req.headers.origin)) ? String(req.headers.origin) : undefined);
    });
  });
  server.on("error", (e: NodeJS.ErrnoException) => {
    listenError = e.code === "EADDRINUSE" ? `port ${port()} is in use (another graph-excel bridge is running — only one agent session can use the add-in at a time)` : e.message;
    server = null;
  });
  server.listen(port(), "127.0.0.1");
  server.unref();
}

const decode = (s: string) => {
  try {
    return decodeURIComponent(s);
  } catch {
    return s;
  }
};
const fileName = (s: string) => decode(s.split(/[?#]/)[0]).split("/").pop()!.toLowerCase();

/** Picks the connected task pane showing this workbook (matched by file name, then by URL path). Exported for tests. */
export function pickClient(list: Array<{ id: string; workbook: WorkbookInfo }>, want: { name: string; webUrl?: string }) {
  const byName = list.filter((c) => fileName(c.workbook.url || c.workbook.name) === want.name.toLowerCase() || c.workbook.name.toLowerCase() === want.name.toLowerCase());
  if (byName.length <= 1) return byName[0] ?? null;
  const path = want.webUrl ? decode(new URL(want.webUrl).pathname).toLowerCase() : "";
  const byPath = byName.filter((c) => path && decode(c.workbook.url).toLowerCase().includes(path));
  if (byPath.length === 1) return byPath[0];
  throw new Error(`Several open workbooks are named ${want.name} — close the extra ones`);
}

/** Runs one named operation in the task pane that has `workbook` open. */
export async function run(want: { name: string; webUrl?: string }, op: string, args: unknown, timeoutMs = 60_000): Promise<any> {
  if (!enabled()) throw new Error("The Excel add-in bridge is off. Set GRAPH_EXCEL_BRIDGE=1 for the graph-excel server (see docs/excel-addin.md).");
  startBridge();
  if (listenError) throw new Error(`Excel add-in bridge: ${listenError}`);
  const client = pickClient(live(), want);
  if (!client) {
    const open = live().map((c) => c.workbook.name);
    throw new Error(
      `Open "${want.name}" in Excel and click graph-excel bridge on the Home tab.` +
        (tokens().length ? "" : ` First time: type pairing code ${pairingCode()} in the task pane.`) +
        (open.length ? ` Connected now: ${open.join(", ")}.` : ""),
    );
  }
  const cmd: Command = { id: crypto.randomUUID(), op, args };
  return new Promise((resolve, reject) => {
    const timer = setTimeout(() => {
      pending.delete(cmd.id);
      reject(new Error(`The add-in in "${client.workbook.name}" did not answer within ${timeoutMs / 1000}s (task pane closed or paused?)`));
    }, timeoutMs);
    pending.set(cmd.id, { clientId: client.id, resolve, reject, timer });
    const live = clients.get(client.id);
    if (live?.waiting) live.waiting(cmd);
    else queues.set(client.id, [...(queues.get(client.id) ?? []), cmd]);
  });
}
