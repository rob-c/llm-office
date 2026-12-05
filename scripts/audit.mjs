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

import { PAGE, build } from "./build.mjs";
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
        // A fetch that fails for a reason it cannot name (a refused socket, a bad certificate)
        // still has an error: the cause's code when there is one, its message when there is not.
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

/**
 * The first browser binary that is installed, or null when there is none. The list is a
 * parameter so the "no browser on this machine" answer can be tested anywhere.
 */
export const findBrowser = (candidates = BROWSERS) => candidates.find((candidate) => existsSync(candidate)) ?? null;

/** The address this checkout publishes the pane to, or null when it cannot say. */
export function checkoutAddress(options = {}) {
  const found = defaultPagesUrl(options);
  return found ? found.url : null;
}

/**
 * One DevTools reply, given to whoever is waiting for that id. A reply nobody is waiting for is
 * an event the browser sends on its own account, and is ignored.
 */
export function deliver(message, waiting) {
  const pending = waiting.get(message.id);
  if (!pending) return;
  waiting.delete(message.id);
  if (message.error) pending.fail(new Error(message.error.message));
  else pending.done(message.result);
}

/** The smallest DevTools-protocol client that will do: commands, replies, one attached page. */
export async function connectSocket(wsUrl) {
  const socket = new WebSocket(wsUrl);
  await new Promise((done, fail) => {
    socket.addEventListener("open", done, { once: true });
    socket.addEventListener("error", () => fail(new Error("the browser's debugging socket did not open")), { once: true });
  });
  let next = 0;
  const waiting = new Map();
  socket.addEventListener("message", (event) => deliver(JSON.parse(String(event.data)), waiting));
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
  try { await fetch(origin + "/${PAGE}" + q); out.fetch = "SENT"; } catch { out.fetch = "refused"; }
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
    script.src = origin + "/${PAGE}" + q;
    document.head.append(script);
    setTimeout(() => done("refused"), 1500);
  });
  const frame = document.createElement("iframe");
  frame.src = origin + "/${PAGE}" + q;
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
 * The protocol half of the browser audit: one attached page, driven by CDP commands.
 *
 * Kept apart from launching a browser so it can be run against a scripted client: what is
 * being checked here is the sequence of steps — navigate, store the settings, reload, send,
 * attack — and the verdict, neither of which needs a browser engine to be wrong or right.
 *
 * @param {object} o
 * @param {object} o.client     a DevTools-protocol client: send(method, params, sessionId)
 * @param {string} o.apiKey     the canary that must reach the model server and nothing else
 * @param {string} o.prompt     the canary prompt, likewise
 * @param {object} o.origin     the recording origin (scripts/serve.mjs startServer)
 * @param {object} o.stub       the stub model server (support/stub-server.mjs startStub)
 * @param {Function} [o.log]
 * @param {number} [o.pollMs]   how often the page is asked whether it is ready yet
 */
export async function runBrowserAudit({ client, apiKey, prompt, origin, stub, log = () => {}, pollMs = 100 }) {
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
      await sleep(pollMs);
    }
    throw new Error(`timed out waiting for ${what}`);
  };

  const paneUrl = `http://localhost:${origin.port}/${PAGE}`;
  await page("Page.enable");
  await page("Page.navigate", { url: paneUrl });
  await until(`document.readyState === "complete" && Boolean(document.querySelector("#input, form, #welcome-pane"))`, "the pane to start");

  // Settings exactly as the settings screen stores them: this origin's localStorage.
  const settings = { baseUrl: stub.url, model: "stub-small", authKind: "bearer", apiKey, onboardedAt: "2026-01-01T00:00:00.000Z" };
  await evaluate(`localStorage.setItem("llm-office.settings.v1", ${JSON.stringify(JSON.stringify(settings))})`);
  await page("Page.reload");
  await until(`(() => { const input = document.querySelector("#input"); return Boolean(input) && !input.disabled; })()`, "the configured chat view");

  await evaluate(`(() => { const input = document.querySelector("#input"); input.value = ${JSON.stringify(prompt)}; input.dispatchEvent(new Event("input", { bubbles: true })); document.querySelector("#send").click(); })()`);
  for (let tries = 0; tries < 100 && !stub.requests.some((request) => request.method === "POST"); tries += 1) await sleep(pollMs);
  // A moment for the page to settle: four polls, and the same for the attacks below.
  await sleep(pollMs * 4);

  const guardInstalled = await evaluate(`Boolean(globalThis.__llmOfficeGuard?.installed)`);
  const probes = JSON.parse(await evaluate(`${PROBES}(${JSON.stringify(apiKey)})`));
  await sleep(pollMs * 5);

  const chat = stub.requests.find((request) => request.method === "POST" && request.path === "/v1/chat/completions");
  const summary = origin.ledger.summary();
  const downloads = origin.ledger.records.filter((entry) => entry.level === "ok").map((entry) => `${entry.method} ${entry.path}`);
  const result = {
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
    result.modelServerGotKey && result.modelServerGotPrompt && guardInstalled && summary.pass && summary.review === 0 && result.probesSent.length === 0 && downloads.every((line) => line === `GET /${PAGE}`);
  log(`${result.pass ? "PASS" : "FAIL"} — ${downloads.length} download(s) of the pane's own origin`);
  return result;
}

/**
 * Run the bundle in a headless browser against a recording origin and a stub model server.
 *
 * Hermetic: every host name but localhost is made unresolvable, so the run contacts nothing
 * outside this machine (Office.js therefore does not load, and the pane runs as it does in
 * a plain browser tab).
 *
 * @param {object} [o]
 * @param {string|null} [o.browser]   the browser binary; the default is the first one found
 * @param {Function} [o.log]
 * @param {Function} [o.spawnBrowser] injected by the tests, so no browser has to exist
 * @param {Function} [o.connect]      injected by the tests, for the same reason
 * @param {number} [o.timeoutMs]      how long the browser has to open its debugging port
 */
export async function browserAudit({ browser = findBrowser(), log = () => {}, spawnBrowser = spawn, connect = connectSocket, timeoutMs = 25_000 } = {}) {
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
    log(`origin under audit: http://localhost:${origin.port}/   model server: ${stub.origin}`);

    const profile = join(work, "profile");
    chrome = spawnBrowser(browser, CHROME_ARGUMENTS(profile), { stdio: "ignore", detached: process.platform !== "win32" });
    const portFile = join(profile, "DevToolsActivePort");
    // How long a browser may take to open its debugging port. A slow machine and a browser
    // that will never start look the same from here, so this is a wait, not a verdict.
    const deadline = Date.now() + timeoutMs;
    while (!existsSync(portFile) && Date.now() < deadline) await sleep(100);
    if (!existsSync(portFile)) throw new Error("the browser did not open its debugging port");
    const [port, path] = readFileSync(portFile, "utf8").trim().split("\n");
    client = await connect(`ws://127.0.0.1:${port}${path}`);

    const result = await runBrowserAudit({ client, apiKey, prompt, origin, stub, log });
    return { browser, ...result };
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
    discardQuietly(work);
  }
}

/** The flags the audit browser is started with. Named because they are the audit's own promise. */
const CHROME_ARGUMENTS = (profile) => [
  "--headless=new", "--disable-gpu", "--disable-dev-shm-usage", "--no-first-run", "--no-default-browser-check", "--disable-extensions",
  "--disable-background-networking", "--disable-component-update", "--disable-sync", "--disable-default-apps",
  "--host-resolver-rules=MAP * ~NOTFOUND, EXCLUDE localhost, EXCLUDE 127.0.0.1",
  "--remote-debugging-port=0", `--user-data-dir=${profile}`, "about:blank",
];

/**
 * Remove a temporary folder, best effort. A failure to clean up after a run must not hide the
 * run's own verdict, so this never throws.
 */
export function discardQuietly(dir) {
  try {
    rmSync(dir, { recursive: true, force: true, maxRetries: 10, retryDelay: 200 });
  } catch {
    // Best-effort cleanup of the temporary browser profile in OS tmpdir.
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

/**
 * The command, as a function. Both checks are injectable so the command line itself can be
 * tested without a browser and without contacting a host.
 */
export async function auditCli(
  argv,
  {
    out = (line) => console.log(line),
    runBrowser = browserAudit,
    runOrigin = auditOrigin,
    defaultAddress = checkoutAddress,
  } = {},
) {
  if (argv.includes("--help") || argv.includes("-h")) {
    out(USAGE);
    return 0;
  }
  const valueOf = (name) => {
    const at = argv.indexOf(name);
    return at >= 0 ? argv[at + 1] : undefined;
  };
  const origins = argv.flatMap((arg, index) => (arg === "--connect-origin" ? [argv[index + 1]] : [])).filter(Boolean);
  const explicitUrl = valueOf("--url");
  const wantBrowser = argv.includes("--browser") || !explicitUrl;
  const url = explicitUrl ?? (argv.includes("--browser") ? null : defaultAddress());
  let failed = false;

  if (wantBrowser) {
    const result = await runBrowser({ log: out });
    for (const line of browserReportLines(result)) out(line);
    if (!result.skipped && !result.pass) failed = true;
    out("");
  }
  if (url) {
    const report = await runOrigin({ url, origins: origins.length ? origins : null });
    for (const line of originReportLines(report)) out(line);
    if (!report.pass) failed = true;
  } else if (!argv.includes("--browser")) {
    out("served build audit: skipped — no address. Pass --url, or set package.json's homepage or a GitHub origin remote.");
  }
  return failed ? 1 : 0;
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  auditCli(process.argv.slice(2)).then((code) => process.exit(code));
}
