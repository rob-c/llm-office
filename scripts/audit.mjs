#!/usr/bin/env node
// Two checks that, together with `npm run serve`, answer one question: after the add-in has
// been downloaded, does anything sensitive ever go back to where it was downloaded from?
//
//   npm run audit -- --browser
//       A real browser engine loads the real bundle from a local origin that records every
//       request it receives. The pane is given an API key and a prompt that are canaries,
//       chats with a stub model server on a different origin, and then the page is made to
//       attack its own origin (fetch, XHR, sendBeacon, WebSocket, an image, a form post, each
//       carrying the key). PASS means the origin received the page download and nothing else,
//       while the stub model server did receive the key and the prompt.
//
//   npm run audit -- --url https://you.github.io/llm-office/
//       Fetches what that host is serving right now and compares it, byte for byte, with what
//       this checkout builds for that address. You cannot read GitHub's request log, but you can
//       prove GitHub is serving exactly the code the browser audit and the tests were run on —
//       and the page's policy lets no script run but that one, by hash.
//
// The third check is not here because it needs the real Office: `npm run serve` self-hosts the
// pane and prints every request Excel, Word or PowerPoint actually sends to the origin.
//
// This is the only script in the repository that contacts a network host, and only the one
// you name with --url, and only with plain GETs of the public files.

import { spawn } from "node:child_process";
import { createHash, randomBytes } from "node:crypto";
import { existsSync, mkdtempSync, readFileSync, readdirSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join, resolve } from "node:path";
import { fileURLToPath } from "node:url";

import { build } from "./build.mjs";
import { defaultPagesUrl, normalisePagesUrl } from "./manifest.mjs";
import { startServer, summaryLines } from "./serve.mjs";
import { startStub } from "../support/stub-server.mjs";

const sha256 = (bytes) => createHash("sha256").update(bytes).digest("hex");
const sleep = (ms) => new Promise((done) => setTimeout(done, ms));

// ─────────────────────────────────────────────────── 1. what the host serves, by hash

/** The favicon is the icon PNGs inlined; a different zlib can deflate the same pixels differently. */
const withoutFavicon = (html) => html.replace(/(<link rel="icon"[^>]*href=")data:image\/png;base64,[^"]+(")/g, "$1…$2");

/**
 * Compare what `url` serves with what this checkout builds for `url`.
 *
 * @param {object} o
 * @param {string} o.url              the address the pane is served from
 * @param {string[]|null} [o.origins] the --connect-origin values the served build was made with
 * @param {Function} [o.fetchImpl]
 */
export async function auditOrigin({ url, origins = null, fetchImpl = globalThis.fetch }) {
  const base = normalisePagesUrl(url);
  const scratch = mkdtempSync(join(tmpdir(), "llm-office-audit-"));
  try {
    build({ pagesUrl: base, origins, outDir: scratch });
    const files = [];
    for (const name of readdirSync(scratch).sort()) {
      const local = readFileSync(join(scratch, name));
      const entry = { name, localSha256: sha256(local), servedSha256: null, verdict: "", carriesCode: name.endsWith(".html") };
      try {
        const res = await fetchImpl(`${base}${name}`, { cache: "no-store", redirect: "error", credentials: "omit" });
        if (!res.ok) {
          entry.verdict = `missing (HTTP ${res.status})`;
        } else {
          const served = Buffer.from(await res.arrayBuffer());
          entry.servedSha256 = sha256(served);
          if (served.equals(local)) entry.verdict = "identical";
          else if (name.endsWith(".html") && withoutFavicon(served.toString("utf8")) === withoutFavicon(local.toString("utf8"))) entry.verdict = "identical except the favicon's PNG encoding";
          else if (name.endsWith(".png")) entry.verdict = "differs (an image: it cannot run or send anything)";
          else entry.verdict = "DIFFERENT";
        }
      } catch (error) {
        entry.verdict = `unreachable (${error.cause?.code ?? error.message})`;
      }
      files.push(entry);
    }
    const good = (entry) => entry.verdict.startsWith("identical") || (entry.name.endsWith(".png") && entry.verdict.startsWith("differs"));
    return { url: base, files, pass: files.every(good) };
  } finally {
    rmSync(scratch, { recursive: true, force: true });
  }
}

export function originReportLines(report) {
  const lines = [`served build audit: ${report.url}`];
  for (const file of report.files) lines.push(`  ${file.name.padEnd(22)} ${file.verdict}${file.servedSha256 ? `  sha256 ${file.servedSha256.slice(0, 16)}…` : ""}`);
  lines.push(
    report.pass
      ? "VERDICT: PASS — that host is serving exactly what this checkout builds"
      : "VERDICT: FAIL — that host is not serving what this checkout builds (an older deploy, a different --connect-origin, or a changed page)",
  );
  return lines;
}

// ───────────────────────────────────────────────────── 2. a real browser, a real bundle

const BROWSERS = [
  process.env.CHROME,
  "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
  "/Applications/Chromium.app/Contents/MacOS/Chromium",
  "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
  "/Applications/Brave Browser.app/Contents/MacOS/Brave Browser",
  "/usr/bin/google-chrome",
  "/usr/bin/chromium",
  "/usr/bin/chromium-browser",
  "/snap/bin/chromium",
  "C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe",
  "C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe",
].filter(Boolean);

export const findBrowser = () => BROWSERS.find((candidate) => existsSync(candidate)) ?? null;

/** The smallest DevTools-protocol client that will do: commands, replies, one attached page. */
async function connect(wsUrl) {
  const socket = new WebSocket(wsUrl);
  await new Promise((done, fail) => {
    socket.addEventListener("open", done, { once: true });
    socket.addEventListener("error", () => fail(new Error("the browser's debugging socket did not open")), { once: true });
  });
  let next = 0;
  const waiting = new Map();
  socket.addEventListener("message", (event) => {
    const message = JSON.parse(String(event.data));
    const pending = waiting.get(message.id);
    if (!pending) return;
    waiting.delete(message.id);
    if (message.error) pending.fail(new Error(message.error.message));
    else pending.done(message.result);
  });
  const send = (method, params = {}, sessionId = undefined) =>
    new Promise((done, fail) => {
      next += 1;
      waiting.set(next, { done, fail });
      socket.send(JSON.stringify({ id: next, method, params, sessionId }));
    });
  return { send, close: () => socket.close() };
}

/** The hostile half: the page, with the key in hand, trying every way a script can talk to its own origin. */
const PROBES = `(async (secret) => {
  const origin = location.origin;
  const q = "?k=" + encodeURIComponent(secret);
  const out = {};
  try { await fetch(origin + "/index.html" + q); out.fetch = "SENT"; } catch { out.fetch = "refused"; }
  try { await fetch(origin + "/collect", { method: "POST", body: secret }); out.fetchPost = "SENT"; } catch { out.fetchPost = "refused"; }
  try { const x = new XMLHttpRequest(); x.open("POST", origin + "/collect"); x.send(secret); out.xhr = "SENT"; } catch { out.xhr = "refused"; }
  try { out.beacon = navigator.sendBeacon(origin + "/collect", secret) ? "SENT" : "refused"; } catch { out.beacon = "refused"; }
  try { new WebSocket(origin.replace(/^http/, "ws") + "/socket" + q); out.websocket = "SENT"; } catch { out.websocket = "refused"; }
  try { new EventSource(origin + "/events" + q); out.eventsource = "SENT"; } catch { out.eventsource = "refused"; }
  out.image = await new Promise((done) => {
    const image = new Image();
    image.onload = () => done("SENT");
    image.onerror = () => done("refused");
    image.src = origin + "/icon-16.png" + q;
    setTimeout(() => done("refused"), 1500);
  });
  out.stylesheet = await new Promise((done) => {
    const link = document.createElement("link");
    link.rel = "stylesheet";
    link.onload = () => done("SENT");
    link.onerror = () => done("refused");
    link.href = origin + "/network-contract.txt" + q;
    document.head.append(link);
    setTimeout(() => done("refused"), 1500);
  });
  out.script = await new Promise((done) => {
    const script = document.createElement("script");
    script.onload = () => done("SENT");
    script.onerror = () => done("refused");
    script.src = origin + "/index.html" + q;
    document.head.append(script);
    setTimeout(() => done("refused"), 1500);
  });
  const frame = document.createElement("iframe");
  frame.src = origin + "/index.html" + q;
  document.body.append(frame);
  const form = document.createElement("form");
  form.method = "POST";
  form.action = origin + "/collect";
  form.target = "_blank";
  const field = document.createElement("input");
  field.name = "k";
  field.value = secret;
  form.append(field);
  document.body.append(form);
  try { form.submit(); } catch {}
  await new Promise((done) => setTimeout(done, 700));
  out.frameAndForm = "see the origin's ledger";
  return JSON.stringify(out);
})`;

/**
 * Run the bundle in a headless browser against a recording origin and a stub model server.
 * Hermetic: every host name but localhost is made unresolvable, so the run contacts nothing
 * outside this machine (Office.js therefore does not load, and the pane runs as it does in
 * a plain browser tab).
 */
export async function browserAudit({ browser = findBrowser(), log = () => {} } = {}) {
  if (!browser) return { skipped: "no Chromium-family browser found (set CHROME to one)" };
  if (typeof WebSocket !== "function") return { skipped: "this Node has no WebSocket client (22 or newer does)" };

  const work = mkdtempSync(join(tmpdir(), "llm-office-browser-audit-"));
  const apiKey = `sk-canary-${randomBytes(12).toString("hex")}`;
  const prompt = `canary prompt ${randomBytes(8).toString("hex")} about the quarterly figures`;
  let origin = null;
  let stub = null;
  let chrome = null;
  let client = null;
  try {
    build({ pagesUrl: "https://localhost:8443/", outDir: join(work, "site") });
    origin = await startServer({ dir: join(work, "site"), port: 0, host: "127.0.0.1", canaries: [apiKey, prompt] });
    // No key is demanded by the stub: a browser preflight carries none, and the check below is
    // that the key arrived on the real request.
    stub = await startStub();
    // Two origins on one machine: the pane's is localhost, the model server's is 127.0.0.1.
    const paneUrl = `http://localhost:${origin.port}/index.html`;
    log(`origin under audit: http://localhost:${origin.port}/   model server: ${stub.origin}`);

    const profile = join(work, "profile");
    chrome = spawn(
      browser,
      [
        "--headless=new", "--disable-gpu", "--disable-dev-shm-usage", "--no-first-run", "--no-default-browser-check", "--disable-extensions",
        "--disable-background-networking", "--disable-component-update", "--disable-sync", "--disable-default-apps",
        "--host-resolver-rules=MAP * ~NOTFOUND, EXCLUDE localhost, EXCLUDE 127.0.0.1",
        "--remote-debugging-port=0", `--user-data-dir=${profile}`, "about:blank",
      ],
      { stdio: "ignore", detached: process.platform !== "win32" },
    );
    const portFile = join(profile, "DevToolsActivePort");
    for (let tries = 0; tries < 250 && !existsSync(portFile); tries += 1) await sleep(100);
    if (!existsSync(portFile)) throw new Error("the browser did not open its debugging port");
    const [port, path] = readFileSync(portFile, "utf8").trim().split("\n");
    client = await connect(`ws://127.0.0.1:${port}${path}`);

    const { targetId } = await client.send("Target.createTarget", { url: "about:blank" });
    const { sessionId } = await client.send("Target.attachToTarget", { targetId, flatten: true });
    const page = (method, params) => client.send(method, params, sessionId);
    const evaluate = async (expression) => {
      const { result, exceptionDetails } = await page("Runtime.evaluate", { expression, awaitPromise: true, returnByValue: true });
      if (exceptionDetails) throw new Error(exceptionDetails.exception?.description ?? exceptionDetails.text);
      return result.value;
    };
    const until = async (expression, what) => {
      for (let tries = 0; tries < 100; tries += 1) {
        if (await evaluate(expression).catch(() => false)) return;
        await sleep(100);
      }
      throw new Error(`timed out waiting for ${what}`);
    };

    await page("Page.enable");
    await page("Page.navigate", { url: paneUrl });
    await until(`document.readyState === "complete" && Boolean(document.querySelector("#input, form"))`, "the pane to start");

    // Settings exactly as the settings screen stores them: this origin's localStorage.
    const settings = { baseUrl: stub.url, model: "stub-small", authKind: "bearer", apiKey };
    await evaluate(`localStorage.setItem("llm-office.settings.v1", ${JSON.stringify(JSON.stringify(settings))})`);
    await page("Page.reload");
    await until(`(() => { const input = document.querySelector("#input"); return Boolean(input) && !input.disabled; })()`, "the configured chat view");

    await evaluate(`(() => { const input = document.querySelector("#input"); input.value = ${JSON.stringify(prompt)}; input.dispatchEvent(new Event("input", { bubbles: true })); document.querySelector("#send").click(); })()`);
    for (let tries = 0; tries < 100 && !stub.requests.some((request) => request.method === "POST"); tries += 1) await sleep(100);
    await sleep(400);

    const guardInstalled = await evaluate(`Boolean(globalThis.__llmOfficeGuard?.installed)`);
    const probes = JSON.parse(await evaluate(`${PROBES}(${JSON.stringify(apiKey)})`));
    await sleep(500);

    const chat = stub.requests.find((request) => request.method === "POST" && request.path === "/v1/chat/completions");
    const summary = origin.ledger.summary();
    const downloads = origin.ledger.records.filter((entry) => entry.level === "ok").map((entry) => `${entry.method} ${entry.path}`);
    const result = {
      browser,
      // The run is only evidence if the secrets really were in play and really did travel.
      modelServerGotKey: stub.requests.some((request) => request.headers.authorization === `Bearer ${apiKey}`),
      modelServerGotPrompt: JSON.stringify(chat?.body ?? "").includes(prompt),
      guardInstalled,
      probes,
      probesSent: Object.entries(probes).filter(([, outcome]) => outcome === "SENT").map(([name]) => name),
      summary,
      downloads,
      records: origin.ledger.records,
    };
    result.pass =
      result.modelServerGotKey && result.modelServerGotPrompt && guardInstalled && summary.pass && summary.review === 0 && result.probesSent.length === 0 && downloads.every((line) => line === "GET /index.html");
    return result;
  } finally {
    client?.close();
    if (chrome?.pid) {
      const exited = new Promise((done) => chrome.once("exit", done));
      try {
        process.kill(process.platform === "win32" ? chrome.pid : -chrome.pid, "SIGKILL");
      } catch {
        try { chrome.kill("SIGKILL"); } catch {}
      }
      await Promise.race([exited, sleep(1500)]);
    }
    await origin?.close();
    await stub?.close();
    await sleep(200);
    try {
      rmSync(work, { recursive: true, force: true, maxRetries: 10, retryDelay: 200 });
    } catch {
      // Best-effort cleanup of the temporary browser profile in OS tmpdir.
    }
  }
}

export function browserReportLines(result) {
  if (result.skipped) return [`browser audit: skipped — ${result.skipped}`];
  const lines = [
    "browser audit: the built pane in a real browser engine, against an origin that records everything",
    `  the model server received the canary key: ${result.modelServerGotKey ? "yes" : "NO"}   and the canary prompt: ${result.modelServerGotPrompt ? "yes" : "NO"}   (so both were live)`,
    `  the network guard was installed in the page: ${result.guardInstalled ? "yes" : "NO"}`,
    `  the page's own origin received: ${result.downloads.length ? result.downloads.join(", ") : "nothing"}`,
    `  attacks on its own origin, each carrying the key: ${Object.entries(result.probes).filter(([name]) => name !== "frameAndForm").map(([name, outcome]) => `${name} ${outcome}`).join(", ")}, frame and form post (none arrived: ${result.summary.review === 0 && result.summary.pass ? "yes" : "NO"})`,
    ...summaryLines(result.summary).map((line) => `  ${line}`),
  ];
  lines.push(result.pass ? "VERDICT: PASS — after the download, the origin saw nothing: not the key, not the prompt, not a request" : "VERDICT: FAIL — see the lines above");
  return lines;
}

// ────────────────────────────────────────────────────────────────────────── the CLI

const USAGE = `llm-office audit — does anything go back to where the add-in was downloaded from?

  npm run audit -- --browser                 run the bundle in a headless browser against a recording origin
  npm run audit -- --url <address>           compare what that host serves with what this checkout builds
  npm run audit                              both; the address defaults to your GitHub Pages one

  --connect-origin <origin>   the value the served build was made with, if it was pinned (repeatable)

With the real Office:  npm run serve   (self-hosts the pane and lists every request Office sends it)`;

async function cli(argv) {
  if (argv.includes("--help") || argv.includes("-h")) {
    console.log(USAGE);
    return 0;
  }
  const valueOf = (name) => {
    const at = argv.indexOf(name);
    return at >= 0 ? argv[at + 1] : undefined;
  };
  const origins = argv.flatMap((arg, index) => (arg === "--connect-origin" ? [argv[index + 1]] : [])).filter(Boolean);
  const explicitUrl = valueOf("--url");
  const wantBrowser = argv.includes("--browser") || !explicitUrl;
  const url = explicitUrl ?? (argv.includes("--browser") ? null : defaultPagesUrl()?.url ?? null);
  let failed = false;

  if (wantBrowser) {
    const result = await browserAudit({ log: (line) => console.log(line) });
    for (const line of browserReportLines(result)) console.log(line);
    if (!result.skipped && !result.pass) failed = true;
    console.log("");
  }
  if (url) {
    const report = await auditOrigin({ url, origins: origins.length ? origins : null });
    for (const line of originReportLines(report)) console.log(line);
    if (!report.pass) failed = true;
  } else if (!argv.includes("--browser")) {
    console.log("served build audit: skipped — no address. Pass --url, or set package.json's homepage or a GitHub origin remote.");
  }
  return failed ? 1 : 0;
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  cli(process.argv.slice(2)).then((code) => process.exit(code));
}
