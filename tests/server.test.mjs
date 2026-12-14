// The project dashboard routes, against the real server: signed in only, the portfolio, one
// project, and saving a site's project register path on its own (no full sync).
import { test, after } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { spawn } from "node:child_process";

const APP = path.resolve(path.dirname(new URL(import.meta.url).pathname), "..");
const DATA = fs.mkdtempSync(path.join(os.tmpdir(), "bjfc-srv-"));
const PORT = 41000 + Math.floor(Math.random() * 2000);
const B = `http://localhost:${PORT}`;
const srv = spawn(process.execPath, ["server.js"], {
  cwd: APP,
  env: { ...process.env, DATA_DIR: DATA, PORT: String(PORT), HOST: "127.0.0.1", DEMO_DATA: "on", ENV_FILE: path.join(DATA, "none.env"), ANTHROPIC_API_KEY: "", ENTRA_TENANT_ID: "", ENTRA_CLIENT_ID: "", ENTRA_CLIENT_SECRET: "", SHAREPOINT_SCAN: "off" },
  stdio: ["ignore", "pipe", "pipe"],
});
let log = "";
srv.stdout.on("data", (d) => (log += d));
srv.stderr.on("data", (d) => (log += d));
after(() => srv.kill());

const ready = (async () => {
  for (let i = 0; i < 100 && !/running →/.test(log); i++) await new Promise((r) => setTimeout(r, 100));
  const [, email, password] = log.match(/created login (\S+) \/ (\S+)/) || [];
  assert.ok(email, `server didn't start:\n${log}`);
  const res = await fetch(`${B}/api/login`, { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ email, password }) });
  return res.headers.get("set-cookie").split(";")[0];
})();
const call = async (url, opts = {}) => {
  const cookie = await ready;
  const res = await fetch(B + url, { ...opts, headers: { "Content-Type": "application/json", cookie, ...(opts.headers || {}) }, body: opts.body && JSON.stringify(opts.body) });
  return { status: res.status, body: await res.json().catch(() => null) };
};

test("the portfolio needs a sign-in", async () => {
  await ready;
  assert.equal((await fetch(`${B}/api/portfolio`)).status, 401);
  assert.equal((await fetch(`${B}/api/portfolio/DOT80`)).status, 401);
});

test("with no register connected: projects from the folders, nothing active, no problems", async () => {
  const { status, body } = await call("/api/portfolio");
  assert.equal(status, 200);
  assert.deepEqual([body.configured, body.registerPaths, body.problems, body.kpis.active], [false, [], [], 0]);
  assert.equal((await call("/api/portfolio/NOPE")).status, 404);
  const r = await call("/api/portfolio/refresh", { method: "POST" });
  assert.deepEqual([r.status, r.body.refreshErrors], [200, []]);
});

test("saving only a site's project register path stores it without starting a full sync", async () => {
  const add = await call("/api/sharepoint", { method: "POST", body: { siteUrl: "https://contoso.sharepoint.com/sites/Demo", demo: true } });
  assert.equal(add.status, 200);
  const id = add.body.id;
  for (let i = 0; i < 50 && (await call("/api/sharepoint")).body.some((s) => s.syncing); i++) await new Promise((r) => setTimeout(r, 100));
  const r = await call(`/api/sharepoint/${id}`, { method: "PATCH", body: { projectRegister: " BJFC Admin/Project Register.xlsx " } });
  assert.equal(r.status, 200);
  const site = r.body.find((s) => s.id === id);
  assert.deepEqual([site.projectRegister, site.syncing], ["BJFC Admin/Project Register.xlsx", false]);
  const p = await call("/api/portfolio");
  assert.deepEqual(p.body.registerPaths, [], "a demo site's register isn't read");
});
