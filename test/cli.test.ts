// `tools` and `call`, and the sign-in from GRAPH_EXCEL_REFRESH_TOKEN. Microsoft is replaced by a fetch stub: no network.
import { test } from "node:test";
import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { TOOLS } from "../src/mcp.ts";

const ROOT = path.join(import.meta.dirname, "..");
const TOKEN = "env-token";

// Accepts the refresh tokens in GOOD, answers DOWN ones with a 503, and logs each one it is asked about. Graph calls that
// change something are logged to `writes`; reads answer with the bearer token.
const STUB = `data:text/javascript,${encodeURIComponent(`
import fs from "node:fs";
globalThis.fetch = async (url, init) => {
  if (!String(url).includes("/token") && init.method === "PATCH") fs.appendFileSync(process.env.GRAPH_EXCEL_HOME + "/writes", url + "\\n");
  if (!String(url).includes("/token")) return new Response(JSON.stringify({ id: "i", name: init.headers.Authorization, parentReference: { driveId: "d" }, value: [] }));
  const asked = init.body.get("refresh_token");
  fs.appendFileSync(process.env.GRAPH_EXCEL_HOME + "/asked", asked + "\\n");
  if (asked === process.env.DOWN) return new Response("busy", { status: 503 });
  return process.env.GOOD.split(",").includes(asked)
    ? new Response(JSON.stringify({ access_token: "access-" + asked, refresh_token: asked + "-next", expires_in: 3600 }))
    : new Response(JSON.stringify({ error: "invalid_grant", error_description: "AADSTS53003: blocked by Conditional Access.\\r\\nTrace ID: x" }), { status: 400 });
};`)}`;

function run(args: string[], { env = {}, stored, input, noStub }: { env?: Record<string, string>; stored?: object; input?: string; noStub?: boolean } = {}) {
  const home = fs.mkdtempSync(path.join(os.tmpdir(), "graph-excel-test-"));
  if (stored) fs.writeFileSync(path.join(home, "token.json"), JSON.stringify(stored));
  const base = { ...process.env };
  delete base.GRAPH_EXCEL_REFRESH_TOKEN;
  const r = spawnSync(process.execPath, [...(noStub ? [] : ["--import", STUB]), path.join(ROOT, "src/cli.ts"), ...args], {
    encoding: "utf8", input, env: { ...base, GRAPH_EXCEL_HOME: home, GOOD: TOKEN, ...env },
  });
  const read = (f: string) => (fs.existsSync(path.join(home, f)) ? fs.readFileSync(path.join(home, f), "utf8") : "");
  const out = { ...r, asked: read("asked").trim().split("\n").filter(Boolean), saved: read("token.json"), writes: read("writes") };
  fs.rmSync(home, { recursive: true, force: true });
  return out;
}

test("call signs in with GRAPH_EXCEL_REFRESH_TOKEN and saves the renewed token", () => {
  const r = run(["call", "login_status"], { env: { GRAPH_EXCEL_REFRESH_TOKEN: ` ${TOKEN}\n` } });
  assert.equal(r.status, 0, r.stderr);
  assert.equal(JSON.parse(r.stdout).signedIn, true);
  assert.deepEqual(r.asked, [TOKEN]);
  assert.equal(JSON.parse(r.saved).refresh_token, `${TOKEN}-next`);
  assert.ok(!(r.stdout + r.stderr).includes(TOKEN), "the token must not be printed");
});

test("a valid stored token wins over the environment's", () => {
  const stored = { access_token: "a", refresh_token: "stored", expires_at: Date.now() + 60_000 };
  const r = run(["call", "login_status"], { stored, env: { GRAPH_EXCEL_REFRESH_TOKEN: TOKEN } });
  assert.equal(JSON.parse(r.stdout).signedIn, true);
  assert.deepEqual(r.asked, []);
});

test("falls back to the environment's token when the stored one is refused", () => {
  const stored = { account: "old@example.com", access_token: "a", refresh_token: "stale", expires_at: 0 };
  const r = run(["call", "login_status"], { stored, env: { GRAPH_EXCEL_REFRESH_TOKEN: TOKEN } });
  assert.deepEqual(r.asked, ["stale", TOKEN]);
  const out = JSON.parse(r.stdout);
  assert.equal(out.signedIn, true);
  assert.equal(out.account, undefined, "the refused token's account must not be reported");
});

test("not signed in: call login_status says how to sign in, other tools exit 1", () => {
  const status = run(["call", "login_status"]);
  assert.equal(status.status, 0, status.stderr);
  assert.equal(JSON.parse(status.stdout).signedIn, false);
  const read = run(["call", "resolve", '{"file":"https://example.sharepoint.com/x.xlsx"}'], { env: { GRAPH_EXCEL_REFRESH_TOKEN: "bad-token" } });
  assert.equal(read.status, 1);
  assert.match(read.stderr, /Not signed in.*GRAPH_EXCEL_REFRESH_TOKEN.*AADSTS53003/);
  assert.ok(!read.stderr.includes("bad-token"), "the token must not be printed");
});

test("call reads the arguments from stdin", () => {
  const r = run(["call", "resolve", "-"], { input: '{"file":"https://example.sharepoint.com/x.xlsx"}', env: { GRAPH_EXCEL_REFRESH_TOKEN: TOKEN } });
  assert.equal(r.status, 0, r.stderr);
  assert.match(r.stdout, new RegExp(`Bearer access-${TOKEN}`));
});

test("call refuses bad arguments before any request", () => {
  for (const [args, message] of [
    [["call"], /Usage/],
    [["call", "nope"], /Unknown tool: nope/],
    [["call", "resolve"], /arguments\.file is missing/],
    [["call", "resolve", "{"], /not valid JSON/],
    [["call", "resolve", "[]"], /must be a JSON object/],
    [["call", "resolve", '{"file":"d:i","flie":1}'], /arguments\.flie is not a known argument/],
    [["tools", "nope"], /Unknown tool: nope/],
  ] as [string[], RegExp][]) {
    const r = run(args, { env: { GRAPH_EXCEL_REFRESH_TOKEN: TOKEN } });
    assert.equal(r.status, 1, args.join(" "));
    assert.match(r.stderr, message);
    assert.deepEqual(r.asked, []);
  }
});

test("an outage keeps the stored sign-in and never tries the environment's token", () => {
  const stored = { account: "alice@example.com", access_token: "a", refresh_token: "alice", expires_at: 0 };
  const r = run(["call", "login_status"], { stored, env: { GRAPH_EXCEL_REFRESH_TOKEN: TOKEN, DOWN: "alice" } });
  assert.equal(r.status, 1);
  assert.match(r.stderr, /temporarily unavailable \(HTTP 503\)/);
  assert.deepEqual(r.asked, ["alice"]);
  assert.deepEqual(JSON.parse(r.saved), stored);
});

test("call never writes on a string `send` or a misspelled base check", () => {
  const env = { GRAPH_EXCEL_REFRESH_TOKEN: TOKEN };
  const block = { range: "A1", values: "new" };
  for (const [args, message] of [
    [{ writes: [block], send: "false" }, /arguments\.send must be boolean, got string/],
    [{ writes: [{ ...block, expectd: "other" }], send: true }, /arguments\.writes\[0\]\.expectd is not a known argument/],
  ] as [object, RegExp][]) {
    const r = run(["call", "write_values", JSON.stringify({ file: "https://example.sharepoint.com/x.xlsx", sheet: "S", ...args })], { env });
    assert.equal(r.status, 1);
    assert.match(r.stderr, message);
    assert.deepEqual([r.asked, r.writes], [[], ""]);
  }
});

test("the MCP server refuses a string `send` too", () => {
  const msg = { jsonrpc: "2.0", id: 1, method: "tools/call", params: { name: "rename_sheet", arguments: { file: "https://example.sharepoint.com/x.xlsx", sheet: "S", newName: "T", send: "false" } } };
  const p = run([], { input: JSON.stringify(msg) + "\n", env: { GRAPH_EXCEL_REFRESH_TOKEN: TOKEN } });
  // The server exits when stdin closes; the refusal is synchronous, so the reply is already out.
  assert.match(p.stdout, /send must be true or false/);
  assert.deepEqual([p.asked, p.writes], [[], ""]);
});

test("call refuses the add-in tools and accepts a BOM on stdin", () => {
  assert.match(run(["call", "bridge_status"], { env: { GRAPH_EXCEL_BRIDGE: "1" } }).stderr, /needs the Excel add-in/);
  assert.equal(run(["call", "login_status", "-"], { input: "\uFEFF{}" }).status, 0);
});

test("every tool schema uses only keywords schemaProblems checks", () => {
  const walk = (s: any): void => {
    for (const k of Object.keys(s)) assert.ok(["type", "description", "properties", "required", "additionalProperties", "items", "enum", "minimum", "maximum"].includes(k), k);
    for (const p of Object.values(s.properties ?? {})) walk(p);
    if (s.items) walk(s.items);
    if (typeof s.additionalProperties === "object") walk(s.additionalProperties);
  };
  for (const t of TOOLS) walk(t.inputSchema);
});

test("a network failure names its cause", () => {
  const down = `data:text/javascript,${encodeURIComponent('globalThis.fetch = async () => { throw new TypeError("fetch failed", { cause: { code: "ENOTFOUND" } }); };')}`;
  const r = run(["call", "login_status"], { env: { GRAPH_EXCEL_REFRESH_TOKEN: TOKEN, NODE_OPTIONS: `--import=${down}` }, noStub: true });
  assert.equal(r.status, 1);
  assert.match(r.stderr, /fetch failed \(ENOTFOUND\)/);
});

test("tools lists every tool and shows one schema", () => {
  assert.match(run(["tools"]).stdout, /^read_range$/m);
  assert.match(run(["tools", "read_range"]).stdout, /"required": \[/);
});
