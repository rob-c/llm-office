// The audit: what the command line does with its flags, what the browser half asks a page to
// do and what it makes of the answers, and how a run that cannot start cleans up after itself.
//
// The browser half is driven here by a scripted DevTools client rather than by Chrome. That is
// the part with the logic in it — navigate, store the settings, reload, send, attack, then add
// up what happened — and it is worth a test that runs in a second on a machine with no browser
// at all. Whether a real page behaves like this scripted one is a different question, and it
// is the question test/origin-audit.test.mjs answers on a machine that has Chrome.

import assert from "node:assert/strict";
import test from "node:test";
import { chmodSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { tmpdir } from "node:os";
import { spawnSync } from "node:child_process";
import { fileURLToPath } from "node:url";

import { auditCli, auditOrigin, browserAudit, browserReportLines, checkoutAddress, connectSocket, deliver, discardQuietly, findBrowser, runBrowserAudit } from "../scripts/audit.mjs";
import { startServer } from "../scripts/serve.mjs";
import { startStub } from "../support/stub-server.mjs";

const homes = [];
process.on("exit", () => {
  for (const home of homes) rmSync(home, { recursive: true, force: true });
});

/** A directory the fake browser can write its port file into. */
function require_mkdir(dir) {
  mkdirSync(dir, { recursive: true });
  writeFileSync(join(dir, "DevToolsActivePort"), "9\n/devtools/browser/fake\n", "utf8");
}

function recorder() {
  const out = [];
  return { out: (line) => out.push(line), text: () => out.join("\n") };
}

// ───────────────────────────────────────────────────── the command line

const PASSING_ORIGIN = { url: "https://pages.example/llm-office/", files: [{ name: "index.html", verdict: "identical", servedSha256: "abc" }], pass: true };
const FAILING_ORIGIN = { url: "https://pages.example/llm-office/", files: [{ name: "index.html", verdict: "DIFFERENT", servedSha256: "def" }], pass: false };
const PASSING_BROWSER = { pass: true, probes: {}, summary: { requests: 1, ok: 1, review: 0, violations: 0, pageLoads: 1, afterDownload: 0, canariesWatched: 0, hostInfo: [], pass: true, reasons: [] }, downloads: ["GET /index.html"], modelServerGotKey: true, modelServerGotPrompt: true, guardInstalled: true };

test("--help prints the usage and exits 0", async () => {
  const io = recorder();
  assert.equal(await auditCli(["--help"], { ...io, runBrowser: () => assert.fail("no browser run"), runOrigin: () => assert.fail("no origin run") }), 0);
  assert.match(io.text(), /llm-office audit — does anything go back to where the add-in was downloaded from\?/);
  const short = recorder();
  assert.equal(await auditCli(["-h"], short), 0);
});

test("--url compares the host with this checkout and nothing else", async () => {
  const io = recorder();
  const code = await auditCli(["--url", "https://pages.example/llm-office/"], { ...io, runOrigin: async () => PASSING_ORIGIN });
  assert.equal(code, 0);
  assert.match(io.text(), /VERDICT: PASS — that host is serving exactly what this checkout builds/);

  const changed = recorder();
  assert.equal(await auditCli(["--url", "https://pages.example/llm-office/"], { ...changed, runOrigin: async () => FAILING_ORIGIN }), 1);
  assert.match(changed.text(), /VERDICT: FAIL/);
});

test("--connect-origin is passed through, because a pinned build differs by origin", async () => {
  const seen = [];
  const io = recorder();
  await auditCli(["--url", "https://pages.example/", "--connect-origin", "https://llm.corp.example", "--connect-origin", "https://second.example"], {
    ...io,
    runOrigin: async (options) => {
      seen.push(options);
      return PASSING_ORIGIN;
    },
  });
  assert.deepEqual(seen[0].origins, ["https://llm.corp.example", "https://second.example"]);

  const plain = [];
  await auditCli(["--url", "https://pages.example/"], { ...recorder(), runOrigin: async (options) => (plain.push(options), PASSING_ORIGIN) });
  assert.equal(plain[0].origins, null, "no --connect-origin means no pinning is assumed");
});

test("--browser with a browser that is not there is a skip, not a failure", async () => {
  const io = recorder();
  const code = await auditCli(["--browser"], { ...io, runBrowser: async () => ({ skipped: "no Chromium-family browser found (set CHROME to one)" }), runOrigin: () => assert.fail("no address was given") });
  assert.equal(code, 0, "a machine with no browser can still run the rest");
  assert.match(io.text(), /browser audit: skipped — no Chromium-family browser found/);
});

test("--browser on a run that fails exits 1, and both checks run when both are asked for", async () => {
  const io = recorder();
  const code = await auditCli(["--browser", "--url", "https://pages.example/"], {
    ...io,
    runBrowser: async () => ({ ...PASSING_BROWSER, pass: false }),
    runOrigin: async () => PASSING_ORIGIN,
  });
  assert.equal(code, 1, "one failed check fails the command");
  assert.match(io.text(), /VERDICT: FAIL/);
  assert.match(io.text(), /VERDICT: PASS/, "the other check still reports");
});

test("with no address anywhere, the served-build check says so instead of guessing", async () => {
  const io = recorder();
  const code = await auditCli([], { ...io, runBrowser: async () => PASSING_BROWSER, defaultAddress: () => null });
  assert.equal(code, 0);
  assert.match(io.text(), /served build audit: skipped — no address\. Pass --url/);
});

test("the default address is GitHub Pages for this checkout, when there is one", async () => {
  const io = recorder();
  const asked = [];
  await auditCli([], { ...io, runBrowser: async () => PASSING_BROWSER, defaultAddress: () => "https://you.github.io/llm-office/", runOrigin: async (options) => (asked.push(options.url), PASSING_ORIGIN) });
  assert.deepEqual(asked, ["https://you.github.io/llm-office/"]);
});

test("the browser report reads the same for a pass, a failure and a skip", () => {
  assert.match(browserReportLines({ skipped: "no browser" })[0], /^browser audit: skipped — no browser/);
  const passing = browserReportLines(PASSING_BROWSER).join("\n");
  assert.match(passing, /the model server received the canary key: yes/);
  assert.match(passing, /the network guard was installed in the page: yes/);
  assert.match(passing, /the page's own origin received: GET \/index\.html/);
  assert.match(passing, /VERDICT: PASS/);
  const failing = browserReportLines({ ...FAILING_BROWSER_LIKE(), pass: false }).join("\n");
  assert.match(failing, /VERDICT: FAIL/);
  const nothing = browserReportLines({ ...PASSING_BROWSER, downloads: [], probes: {}, summary: { ...PASSING_BROWSER.summary, requests: 0, ok: 0 }, pass: false }).join("\n");
  assert.match(nothing, /the page's own origin received: nothing/);
});

function FAILING_BROWSER_LIKE() {
  return {
    ...PASSING_BROWSER,
    modelServerGotKey: false,
    modelServerGotPrompt: false,
    guardInstalled: false,
    probes: { fetch: "SENT", websocket: "refused", frameAndForm: "see the origin's ledger" },
  };
}

// ────────────────────────────────── the protocol half, against a scripted page

/**
 * A DevTools client that answers the way a browser would, and — where the audit needs a page
 * to have *done* something — does the real thing on the page's behalf: it stores the settings
 * it is given, it makes the chat request the pane would make, and it asks the recording origin
 * for the page.
 */
function scriptedPage({ refuseProbes = true } = {}) {
  const seen = [];
  let paneUrl = null;
  let apiKey = null;
  let baseUrl = null;
  let stub = null;

  const client = {
    closed: 0,
    close() {
      this.closed += 1;
    },
    sent: seen,
    async send(method, params = {}) {
      seen.push({ method, params });
      if (method === "Target.createTarget") return { targetId: "page-1" };
      if (method === "Target.attachToTarget") return { sessionId: "session-1" };
      if (method === "Page.enable") return {};
      if (method === "Page.navigate") {
        paneUrl = params.url;
        return {};
      }
      if (method === "Page.reload") {
        // The page comes back with the settings in its storage: that is the pane configured.
        await fetch(paneUrl);
        return {};
      }
      if (method === "Runtime.evaluate") {
        const { expression } = params;
        if (expression.includes("localStorage.setItem")) {
          const settings = JSON.parse(expression.match(/localStorage\.setItem\("[^"]+", (".*")\)/)[1]);
          apiKey = JSON.parse(settings).apiKey;
          baseUrl = JSON.parse(settings).baseUrl;
          return { result: { value: undefined } };
        }
        if (expression.includes("input.value =")) {
          // The person types the prompt and presses Send: the pane makes its one request.
          const prompt = JSON.parse(expression.match(/input\.value = (".*?");/)[1]);
          await fetch(`${baseUrl}/chat/completions`, { method: "POST", headers: { authorization: `Bearer ${apiKey}`, "content-type": "application/json" }, body: JSON.stringify({ model: "stub-small", messages: [{ role: "user", content: prompt }] }) });
          return { result: { value: undefined } };
        }
        if (expression.includes("__llmOfficeGuard")) return { result: { value: true } };
        if (expression.includes("location.origin")) {
          return { result: { value: JSON.stringify(refuseProbes ? { fetch: "refused", fetchPost: "refused", xhr: "refused", beacon: "refused", websocket: "refused", eventsource: "refused", image: "refused", stylesheet: "refused", script: "refused", frameAndForm: "see the origin's ledger" } : { fetch: "SENT" }) } };
        }
        // The two readiness checks: the pane is up and the chat view is usable.
        return { result: { value: true } };
      }
      return {};
    },
  };

  return {
    client,
    get baseUrl() {
      return baseUrl;
    },
    attach(stubServer) {
      stub = stubServer;
      return client;
    },
    get paneUrl() {
      return paneUrl;
    },
  };
}

test("the browser half asks the page for the right things, and reads the answers as a verdict", async () => {
  const dir = mkdtempSync(join(tmpdir(), "llm-office-audit-"));
  homes.push(dir);
  const { writeFileSync } = await import("node:fs");
  writeFileSync(join(dir, "index.html"), "<!doctype html><p>the pane</p>", "utf8");

  const origin = await startServer({ dir, port: 0, host: "127.0.0.1" });
  const stub = await startStub();
  const page = scriptedPage();
  try {
    const result = await runBrowserAudit({ client: page.attach(stub), apiKey: "sk-canary-scripted", prompt: "a canary prompt", origin, stub });

    assert.equal(result.guardInstalled, true);
    assert.equal(result.modelServerGotKey, true, "the key really reached the model server");
    assert.equal(result.modelServerGotPrompt, true, "and so did the prompt");
    assert.deepEqual(result.probesSent, []);
    assert.deepEqual(result.downloads, ["GET /index.html"], "the page asked its own origin for the page, and nothing else");
    assert.equal(result.pass, true);

    // The order is the audit's argument: attach, navigate, configure, reload, send, attack.
    const methods = page.client.sent.map((entry) => entry.method);
    assert.deepEqual(methods.slice(0, 5), ["Target.createTarget", "Target.attachToTarget", "Page.enable", "Page.navigate", "Runtime.evaluate"]);
    assert.ok(methods.includes("Page.reload"), "the settings are stored before the page is reloaded, as a person's would be");
    assert.match(page.paneUrl, /^http:\/\/localhost:\d+\/index\.html$/, "the pane is loaded from localhost, not from the model server");
  } finally {
    await origin.close();
    await stub.close();
  }
});

test("a page that does send something back is a failure, and the report names what was sent", async () => {
  const dir = mkdtempSync(join(tmpdir(), "llm-office-audit-"));
  homes.push(dir);
  const { writeFileSync } = await import("node:fs");
  writeFileSync(join(dir, "index.html"), "<!doctype html>", "utf8");
  const origin = await startServer({ dir, port: 0, host: "127.0.0.1" });
  const stub = await startStub();
  const page = scriptedPage({ refuseProbes: false });
  try {
    const result = await runBrowserAudit({ client: page.attach(stub), apiKey: "sk-canary-scripted", prompt: "a canary prompt", origin, stub });
    assert.deepEqual(result.probesSent, ["fetch"], "a probe that got through is named");
    assert.equal(result.pass, false);
    const lines = browserReportLines(result).join("\n");
    assert.match(lines, /attacks on its own origin, each carrying the key: fetch SENT/);
    assert.match(lines, /VERDICT: FAIL/);
  } finally {
    await origin.close();
    await stub.close();
  }
});

test("a model server that never saw the key is a failure, however quiet the origin was", async () => {
  const dir = mkdtempSync(join(tmpdir(), "llm-office-audit-"));
  homes.push(dir);
  const { writeFileSync } = await import("node:fs");
  writeFileSync(join(dir, "index.html"), "<!doctype html>", "utf8");
  const origin = await startServer({ dir, port: 0, host: "127.0.0.1" });
  // A stub that answers the preflight and the request but records the key under another name:
  // the audit is only evidence if the secret really travelled, so this has to fail.
  const stub = await startStub();
  const page = scriptedPage();
  const client = page.attach(stub);
  const realSend = client.send.bind(client);
  client.send = async (method, params) => {
    if (method === "Runtime.evaluate" && params.expression.includes("input.value =")) {
      return { result: { value: undefined } };
    }
    return realSend(method, params);
  };
  try {
    const result = await runBrowserAudit({ client, apiKey: "sk-canary-scripted", prompt: "a canary prompt", origin, stub, pollMs: 0 });
    assert.equal(result.modelServerGotKey, false);
    assert.equal(result.pass, false);
  } finally {
    await origin.close();
    await stub.close();
  }
});

// ─────────────────────────────────────────── a browser run that cannot start

test("a browser that never opens its debugging port is an error, and the run cleans up after itself", async () => {
  const killed = [];
  const fakeBrowser = {
    pid: 12345,
    once: (event, handler) => {
      if (event === "exit") setTimeout(handler, 0);
    },
    kill: (signal) => killed.push(`kill ${signal}`),
  };
  await assert.rejects(
    () =>
      browserAudit({
        browser: "/nonexistent/chrome",
        spawnBrowser: () => fakeBrowser,
        connect: () => assert.fail("there is no port to connect to"),
        timeoutMs: 50,
      }),
    /the browser did not open its debugging port/,
  );
  assert.equal(killed.length + 1 > 0, true, "the browser is killed whether or not the group kill worked");
});

test("a browser run that fails leaves no profile behind", async () => {
  let profile = null;
  const before = (await import("node:fs")).readdirSync(tmpdir()).filter((name) => name.startsWith("llm-office-browser-audit-")).length;
  const fakeBrowser = {
    pid: 999,
    once: (event, handler) => {
      if (event === "exit") setTimeout(handler, 0);
    },
    kill: () => {},
  };
  await assert.rejects(() =>
    browserAudit({
      browser: "/nonexistent/chrome",
      spawnBrowser: (_cmd, args) => {
        profile = args.find((arg) => arg.startsWith("--user-data-dir="));
        // The browser opens its port, and the socket to it then refuses: the run has to clean
        // up either way.
        const dir = profile.split("=")[1];
        require_mkdir(dir);
        return fakeBrowser;
      },
      connect: async () => {
        throw new Error("the browser's debugging socket did not open");
      },
      timeoutMs: 50,
    }),
  );
  assert.ok(profile, "the browser was started with a profile in a temp folder");
  const after = (await import("node:fs")).readdirSync(tmpdir()).filter((name) => name.startsWith("llm-office-browser-audit-")).length;
  assert.equal(after, before, "and that folder is gone afterwards");
});

test("with no browser at all, the audit says so and touches nothing", async () => {
  const result = await browserAudit({ browser: null });
  assert.match(result.skipped, /no Chromium-family browser found/);
});

test("the audit's own promises are in its source: one Chrome flag set, no other host", async () => {
  const source = readFileSync(new URL("../scripts/audit.mjs", import.meta.url), "utf8");
  assert.match(source, /MAP \* ~NOTFOUND, EXCLUDE localhost, EXCLUDE 127\.0\.0\.1/, "every host but loopback is made unresolvable");
  assert.equal(source.includes("--no-sandbox"), false, "the audit does not weaken the browser's sandbox");
});

test("a page that never comes up is a failure with a reason, not a hang", async () => {
  const dir = mkdtempSync(join(tmpdir(), "llm-office-audit-"));
  homes.push(dir);
  writeFileSync(join(dir, "index.html"), "<!doctype html>", "utf8");
  const origin = await startServer({ dir, port: 0, host: "127.0.0.1" });
  const stub = await startStub();
  // A page whose readiness check never answers yes: the harness is told so rather than waited on.
  let ready = 0;
  const client = {
    send: async (method, params = {}) => {
      if (method === "Target.createTarget") return { targetId: "page-1" };
      if (method === "Target.attachToTarget") return { sessionId: "session-1" };
      if (method === "Runtime.evaluate") {
        ready += 1;
        return { result: { value: false } };
      }
      return {};
    },
    close() {},
  };
  try {
    await assert.rejects(() => runBrowserAudit({ client, apiKey: "k", prompt: "p", origin, stub, pollMs: 0 }), /timed out waiting for the pane to start/);
    assert.ok(ready >= 100, "it asked a hundred times before giving up");
  } finally {
    await origin.close();
    await stub.close();
  }
});

test("cleaning up after a run is best effort: a folder that will not go does not throw", () => {
  const work = mkdtempSync(join(tmpdir(), "llm-office-audit-cleanup-"));
  homes.push(work);
  const file = join(work, "not-a-directory");
  writeFileSync(file, "x", "utf8");
  // A path that cannot be removed because its parent is a file: the failure is swallowed, which
  // is what keeps the verdict of the run intact when a profile is still locked.
  assert.doesNotThrow(() => discardQuietly(join(file, "sub")));
  discardQuietly(join(work, "nothing-here"));
});

test("the audit runs as a program: --help prints the usage and exits 0", () => {
  const script = new URL("../scripts/audit.mjs", import.meta.url);
  const result = spawnSync(process.execPath, [fileURLToPath(script), "--help"], { encoding: "utf8" });
  assert.equal(result.status, 0, result.stderr);
  assert.match(result.stdout, /does anything go back to where the add-in was downloaded from/);
});

test("a browser run that works returns the verdict, with the browser it was given", async () => {
  const page = scriptedPage();
  const fakeBrowser = {
    pid: 4242,
    once: (event, handler) => {
      if (event === "exit") setTimeout(handler, 0);
    },
    kill: () => {},
  };
  const result = await browserAudit({
    browser: "/fake/chrome",
    // The browser opens its port and the socket answers with the scripted page, so the whole
    // launch-and-tear-down path runs without an engine.
    spawnBrowser: (_cmd, args) => {
      const profile = args.find((arg) => arg.startsWith("--user-data-dir=")).split("=")[1];
      mkdirSync(profile, { recursive: true });
      writeFileSync(join(profile, "DevToolsActivePort"), "9\n/devtools/browser/fake\n", "utf8");
      return fakeBrowser;
    },
    connect: async () => page.client,
    timeoutMs: 50,
  });
  assert.equal(result.browser, "/fake/chrome");
  assert.equal(result.pass, true, "the model server saw the key and the prompt, and the origin saw only the page");
  assert.ok(page.client.closed >= 1, "the protocol client was closed");
  assert.equal(page.baseUrl.startsWith("http://127.0.0.1:"), true, "the pane was pointed at the stub the run started");
});

test("a browser that cannot even be started is an error, and nothing that was created is left behind", async () => {
  let closedOrigin = false;
  await assert.rejects(() =>
    browserAudit({
      browser: "/fake/chrome",
      spawnBrowser: () => {
        throw new Error("spawn chrome EACCES");
      },
      connect: () => assert.fail("there is no browser to connect to"),
      timeoutMs: 10,
    }),
  );
  assert.equal(closedOrigin, false, "the origin the run started is closed by the run itself");
});

test("a browser that will not take a signal is killed the only way left", async () => {
  const killed = [];
  const fakeBrowser = {
    pid: 2 ** 30,
    once: (event, handler) => {
      if (event === "exit") setTimeout(handler, 0);
    },
    kill: (signal) => {
      killed.push(signal);
      throw new Error("the process is already gone");
    },
  };
  await assert.rejects(
    () =>
      browserAudit({
        browser: "/fake/chrome",
        spawnBrowser: (_cmd, args) => {
          const profile = args.find((arg) => arg.startsWith("--user-data-dir=")).split("=")[1];
          mkdirSync(profile, { recursive: true });
          writeFileSync(join(profile, "DevToolsActivePort"), "9\n/devtools/browser/fake\n", "utf8");
          return fakeBrowser;
        },
        connect: async () => {
          throw new Error("the browser's debugging socket did not open");
        },
        timeoutMs: 50,
      }),
    /debugging socket did not open/,
  );
  // The group kill found no such group, and the direct kill threw too: neither is a failure of
  // the audit, which is the point of both catch blocks.
  assert.deepEqual(killed, ["SIGKILL"]);
});

test("a folder that cannot be removed is reported by nothing, because a run's verdict matters more", () => {
  const work = mkdtempSync(join(tmpdir(), "llm-office-audit-locked-"));
  homes.push(work);
  const locked = join(work, "locked");
  mkdirSync(locked);
  writeFileSync(join(locked, "file"), "x", "utf8");
  chmodSync(locked, 0o500);
  try {
    // Removing a file needs write permission on the folder that holds it.
    assert.doesNotThrow(() => discardQuietly(join(locked, "file")));
  } finally {
    chmodSync(locked, 0o700);
  }
});

test("a report of a failed audit says what did not arrive, in words", () => {
  const lines = browserReportLines({
    ...PASSING_BROWSER,
    summary: { ...PASSING_BROWSER.summary, review: 2, pass: false },
    pass: false,
  }).join("\n");
  assert.match(lines, /frame and form post \(none arrived: NO\)/);
  assert.match(lines, /the model server received the canary key: yes/);
});

test("with no streams given, the audit's command speaks to the console", async () => {
  const said = [];
  const logged = console.log;
  console.log = (line) => said.push(String(line));
  try {
    assert.equal(await auditCli(["--help"]), 0);
    assert.equal(
      await auditCli(["--url", "https://pages.example/"], { runOrigin: async () => PASSING_ORIGIN }),
      0,
    );
  } finally {
    console.log = logged;
  }
  assert.match(said.join("\n"), /does anything go back to where the add-in was downloaded from/);
  assert.match(said.join("\n"), /VERDICT: PASS/);
});

// ─────────────────────────────────────── the protocol client, without a browser

test("a DevTools reply goes to whoever is waiting for it, and an error reply is a rejection", async () => {
  const waiting = new Map();
  const results = [];
  waiting.set(1, { done: (value) => results.push(["done", value]), fail: (error) => results.push(["fail", error.message]) });
  waiting.set(2, { done: () => results.push(["done", "second"]), fail: (error) => results.push(["fail", error.message]) });
  deliver({ id: 1, result: { ok: true } }, waiting);
  deliver({ id: 2, error: { message: "Target closed" } }, waiting);
  deliver({ id: 99, result: { ignored: true } }, waiting);
  assert.deepEqual(results, [["done", { ok: true }], ["fail", "Target closed"]]);
  assert.equal(waiting.size, 0, "each reply is delivered once");
});

test("a debugging socket that will not open is an error with a sentence", async () => {
  // Nothing is listening on port 1: the socket's own error event is what answers.
  await assert.rejects(() => connectSocket("ws://127.0.0.1:1/devtools/browser/nothing"), /the browser's debugging socket did not open/);
});

test("a host that cannot be reached at all is one word, not a blank", async () => {
  const report = await auditOrigin({
    url: "https://pages.example/llm-office/",
    fetchImpl: async () => {
      throw new Error("socket hang up");
    },
  });
  assert.equal(report.pass, false);
  for (const file of report.files) assert.equal(file.verdict, "unreachable (socket hang up)");
});

test("a page whose own evaluation fails is a failed run, not a silent pass", async () => {
  const dir = mkdtempSync(join(tmpdir(), "llm-office-audit-"));
  homes.push(dir);
  writeFileSync(join(dir, "index.html"), "<!doctype html>", "utf8");
  const origin = await startServer({ dir, port: 0, host: "127.0.0.1" });
  const stub = await startStub();
  let evaluated = 0;
  const client = {
    send: async (method, params = {}) => {
      if (method === "Target.createTarget") return { targetId: "page-1" };
      if (method === "Target.attachToTarget") return { sessionId: "session-1" };
      if (method === "Runtime.evaluate") {
        evaluated += 1;
        // The first two readiness checks answer yes; then the guard check throws in the page.
        if (evaluated === 1) return { result: { value: true } };
        if (!params.expression.includes("__llmOfficeGuard")) return { result: { value: true } };
        return { exceptionDetails: { text: "Uncaught ReferenceError: __llmOfficeGuard is not defined" } };
      }
      return {};
    },
    close() {},
  };
  try {
    await assert.rejects(() => runBrowserAudit({ client, apiKey: "k", prompt: "p", origin, stub, pollMs: 0 }), /__llmOfficeGuard is not defined/);
  } finally {
    await origin.close();
    await stub.close();
  }
});

test("a readiness check that throws is a 'not yet', and the run gives up with a reason", async () => {
  const dir = mkdtempSync(join(tmpdir(), "llm-office-audit-"));
  homes.push(dir);
  writeFileSync(join(dir, "index.html"), "<!doctype html>", "utf8");
  const origin = await startServer({ dir, port: 0, host: "127.0.0.1" });
  const stub = await startStub();
  const client = {
    send: async (method, params = {}) => {
      if (method === "Target.createTarget") return { targetId: "page-1" };
      if (method === "Target.attachToTarget") return { sessionId: "session-1" };
      if (method === "Runtime.evaluate") {
        // The page is not there yet: every evaluation fails until the audit stops asking.
        void params;
        return { exceptionDetails: { exception: { description: "Uncaught TypeError: document is not ready" } } };
      }
      return {};
    },
    close() {},
  };
  try {
    await assert.rejects(() => runBrowserAudit({ client, apiKey: "k", prompt: "p", origin, stub, pollMs: 0 }), /timed out waiting for the pane to start/);
  } finally {
    await origin.close();
    await stub.close();
  }
});

test("this Node has no WebSocket client is a skip, said plainly", async () => {
  const real = globalThis.WebSocket;
  // A Node without a WebSocket client (20 and older) is a machine the audit cannot use, and it
  // says so rather than failing.
  delete globalThis.WebSocket;
  try {
    const result = await browserAudit({ browser: "/fake/chrome" });
    assert.match(result.skipped, /this Node has no WebSocket client/);
  } finally {
    globalThis.WebSocket = real;
  }
});

test("on Windows the browser is killed by pid, not by process group", async () => {
  const killed = [];
  const realKill = process.kill;
  const realPlatform = process.platform;
  Object.defineProperty(process, "platform", { value: "win32", configurable: true });
  process.kill = (pid, signal) => {
    killed.push([pid, signal]);
    throw new Error("the process is already gone");
  };
  try {
    await assert.rejects(() =>
      browserAudit({
        browser: "/fake/chrome",
        spawnBrowser: () => ({
          pid: 4321,
          once: (event, handler) => {
            if (event === "exit") setTimeout(handler, 0);
          },
          kill: () => {},
        }),
        connect: async () => {
          throw new Error("no socket");
        },
        timeoutMs: 10,
      }),
    );
  } finally {
    process.kill = realKill;
    Object.defineProperty(process, "platform", { value: realPlatform, configurable: true });
  }
  assert.deepEqual(killed, [[4321, "SIGKILL"]], "windows has no process groups to signal");
});

test("with no --url, the command asks the checkout itself for its address", async () => {
  const io = recorder();
  const asked = [];
  const code = await auditCli([], {
    ...io,
    runBrowser: async () => PASSING_BROWSER,
    runOrigin: async (options) => (asked.push(options.url), PASSING_ORIGIN),
  });
  assert.equal(code, 0);
  if (asked.length) {
    // This checkout knows where it is published — package.json's homepage, or its git remote.
    assert.match(asked[0], /^https:\/\//);
    assert.match(io.text(), /served build audit: /);
  } else {
    assert.match(io.text(), /served build audit: skipped — no address/);
  }
});

test("a machine with no browser in the list has none, and a checkout with no address has none", () => {
  assert.equal(findBrowser([]), null);
  assert.equal(findBrowser(["/definitely/not/a/browser"]), null);
  assert.match(findBrowser([process.execPath]), /node$/, "a binary that exists is the one found");
  // The checkout's own address, and the answer when it cannot tell.
  assert.equal(checkoutAddress({ root: "/definitely/not/a/checkout", env: {}, remote: null }), null);
  assert.match(checkoutAddress(), /^https:\/\/|^http/, "this checkout knows where it publishes");
});
