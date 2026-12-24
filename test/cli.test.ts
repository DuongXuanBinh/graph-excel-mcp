// `tools` and `call`, and the sign-in from GRAPH_EXCEL_REFRESH_TOKEN. Microsoft is replaced by a fetch stub: no network.
import { test } from "node:test";
import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";

const ROOT = path.join(import.meta.dirname, "..");
const TOKEN = "env-token";

// Accepts the refresh tokens in GOOD, logs each one it is asked about, and answers every Graph call with the bearer token.
const STUB = `data:text/javascript,${encodeURIComponent(`
import fs from "node:fs";
globalThis.fetch = async (url, init) => {
  if (!String(url).includes("/token")) return new Response(JSON.stringify({ id: "i", name: init.headers.Authorization, parentReference: { driveId: "d" }, value: [] }));
  const asked = init.body.get("refresh_token");
  fs.appendFileSync(process.env.GRAPH_EXCEL_HOME + "/asked", asked + "\\n");
  return process.env.GOOD.split(",").includes(asked)
    ? new Response(JSON.stringify({ access_token: "access-" + asked, refresh_token: asked + "-next", expires_in: 3600 }))
    : new Response(JSON.stringify({ error: "invalid_grant" }), { status: 400 });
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
  const out = { ...r, asked: read("asked").trim().split("\n").filter(Boolean), saved: read("token.json") };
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
  const read = run(["call", "resolve", '{"file":"https://example.sharepoint.com/x.xlsx"}'], { env: { GRAPH_EXCEL_REFRESH_TOKEN: "refused" } });
  assert.equal(read.status, 1);
  assert.match(read.stderr, /Not signed in/);
  assert.ok(!read.stderr.includes("refused"), "the token must not be printed");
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
    [["call", "resolve"], /missing argument file/],
    [["call", "resolve", "{"], /not valid JSON/],
    [["call", "resolve", "[]"], /must be a JSON object/],
    [["call", "resolve", '{"file":"d:i","flie":1}'], /unknown argument flie/],
    [["tools", "nope"], /Unknown tool: nope/],
  ] as [string[], RegExp][]) {
    const r = run(args, { env: { GRAPH_EXCEL_REFRESH_TOKEN: TOKEN } });
    assert.equal(r.status, 1, args.join(" "));
    assert.match(r.stderr, message);
    assert.deepEqual(r.asked, []);
  }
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
