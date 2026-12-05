// "After the add-in has been downloaded, nothing sensitive goes back to where it came from" —
// checked four ways: the ledger that judges a request, the self-hosting server that keeps it,
// the comparison of a served build with a local one, and a real browser running the real
// bundle against a recording origin. Plus the two ways of choosing where the pane comes from.

import assert from "node:assert/strict";
import test from "node:test";
import { mkdtempSync, readFileSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";

import { auditOrigin, browserAudit, browserReportLines, findBrowser, originReportLines } from "../scripts/audit.mjs";
import { build } from "../scripts/build.mjs";
import { SELF_HOSTED_URL, defaultPagesUrl, pagesUrlFromRemote } from "../scripts/manifest.mjs";
import { canaryForms, classifyRequest, parseCanaries, startServer, summaryLines, trustInstructions } from "../scripts/serve.mjs";
import { main, parseArgs, resolveSource } from "../scripts/sideload.mjs";
import { createNetworkGuard } from "../src/core/guard.js";

const scratch = mkdtempSync(join(tmpdir(), "llm-office-origin-"));
process.on("exit", () => rmSync(scratch, { recursive: true, force: true }));
const SITE_URL = "https://pane.example/llm/";
const site = build({ pagesUrl: SITE_URL, outDir: join(scratch, "site") });
const FILES = ["index.html", "taskpane.html", "manifest.xml", "manifest-outlook.xml", "network-contract.txt", "icon-16.png", "icon-32.png", "icon-64.png", "icon-80.png", "icon-128.png"];
const KEY = "sk-live-7f3a9c2e41";
const context = { files: FILES, canaries: [KEY, "the merger closes on Friday"] };

// ───────────────────────────────────────────────────────────────────── the ledger

test("a plain download is ok, and Office's own query key is expected", () => {
  for (const url of ["/", "/index.html", "/icon-32.png", "/manifest.xml", "/index.html?_host_Info=Excel$Mac$16.01$en-US$$$$0"]) {
    const verdict = classifyRequest({ method: "GET", url, headers: { "user-agent": "x", accept: "*/*" } }, context);
    assert.equal(verdict.level, "ok", `${url}: ${[...verdict.violations, ...verdict.review].join("; ")}`);
  }
  assert.equal(classifyRequest({ method: "HEAD", url: "/index.html", headers: {} }, context).level, "ok");
  assert.equal(classifyRequest({ method: "GET", url: "/index.html?_host_Info=Word$Win32$16.01$en-GB", headers: {} }, context).hostInfo, "Word$Win32$16.01$en-GB");
});

test("an unknown path or query key is shown for review, not waved through", () => {
  const path = classifyRequest({ method: "GET", url: "/favicon.ico", headers: {} }, context);
  assert.equal(path.level, "review");
  const query = classifyRequest({ method: "GET", url: "/index.html?session=abc123", headers: {} }, context);
  assert.equal(query.level, "review");
  assert.ok(query.review[0].includes("session=abc123"), "the value is shown, so a person can judge it");
});

test("anything that could carry data back is a violation", () => {
  const cases = [
    [{ method: "POST", url: "/collect", headers: {}, body: "x=1" }, "method POST"],
    [{ method: "OPTIONS", url: "/index.html", headers: {} }, "method OPTIONS"],
    [{ method: "GET", url: "/index.html", headers: {}, body: "hello" }, "request body"],
    [{ method: "GET", url: "/index.html", headers: { cookie: "a=b" } }, "Cookie"],
    [{ method: "GET", url: "/index.html", headers: { authorization: "Bearer x" } }, "Authorization"],
    [{ method: "GET", url: `/index.html?k=${KEY}`, headers: {} }, "canary #1 in the URL"],
    [{ method: "GET", url: `/index.html?k=${encodeURIComponent("the merger closes on Friday")}`, headers: {} }, "canary #2 in the URL"],
    [{ method: "GET", url: "/index.html", headers: { "x-anything": Buffer.from(KEY).toString("base64") } }, "canary #1 in the x-anything header"],
    [{ method: "GET", url: "/index.html", headers: { referer: `https://pane.example/?q=${KEY}` } }, "canary #1 in the referer header"],
    [{ method: "PUT", url: "/x", headers: {}, body: Buffer.from(`{"key":"${KEY}"}`) }, "canary #1 in the body"],
  ];
  for (const [request, expected] of cases) {
    const verdict = classifyRequest(request, context);
    assert.equal(verdict.level, "violation", `${request.method} ${request.url}`);
    assert.ok(verdict.violations.some((why) => why.includes(expected)), `${expected} — got ${verdict.violations.join("; ")}`);
    assert.ok(!JSON.stringify(verdict.violations).includes(KEY), "a canary is named by number, never repeated");
  }
});

test("canaries: every spelling is watched, and short lines are not secrets", () => {
  assert.deepEqual(parseCanaries("\n  sk-abc123  \n\nab\nthe merger closes\n"), ["sk-abc123", "the merger closes"]);
  const forms = canaryForms("a b/c+d");
  assert.ok(forms.includes("a b/c+d") && forms.includes("a%20b%2Fc%2Bd") && forms.includes(Buffer.from("a b/c+d").toString("base64")));
});

// ─────────────────────────────────────────────────────────────── the self-hosting server

test("the self-hosting server serves the build, sets no cookie, and records what reaches it", async () => {
  const running = await startServer({ dir: site.outDir, port: 0, canaries: [KEY] });
  const base = `http://127.0.0.1:${running.port}`;
  try {
    const page = await fetch(`${base}/taskpane.html?_host_Info=Excel$Mac$16.01$en-US`);
    assert.equal(page.status, 200);
    assert.equal(Buffer.from(await page.arrayBuffer()).toString("utf8"), readFileSync(site.page, "utf8"), "the bytes of the build, untouched");
    assert.equal(page.headers.get("set-cookie"), null, "the origin never sets a cookie, so none can come back");
    assert.equal(page.headers.get("cache-control"), "no-store");
    const rootRes = await fetch(`${base}/`);
    assert.equal(rootRes.status, 200, "/ is index.html");
    assert.equal(await rootRes.text(), readFileSync(site.landing, "utf8"), "/ serves the built landing page");
    assert.equal((await fetch(`${base}/icon-32.png`)).headers.get("content-type"), "image/png");
    assert.equal((await fetch(`${base}/../package.json`)).status, 404, "nothing outside the build is served");
    assert.equal((await fetch(`${base}/nope`)).status, 404);

    let summary = running.ledger.summary();
    assert.equal(summary.violations, 0);
    assert.equal(summary.pass, true);
    assert.deepEqual(summary.hostInfo, ["Excel$Mac$16.01$en-US"]);

    // Now the thing that must never happen, so the ledger is known to see it.
    const leak = await fetch(`${base}/collect`, { method: "POST", body: JSON.stringify({ key: KEY }) });
    assert.equal(leak.status, 405);
    await fetch(`${base}/index.html`, { headers: { authorization: `Bearer ${KEY}` } });
    summary = running.ledger.summary();
    assert.equal(summary.violations, 2);
    assert.equal(summary.pass, false);
    assert.ok(summary.afterDownload >= 2, "both arrived after the page had been downloaded");
    const lines = summaryLines(summary).join("\n");
    assert.ok(lines.includes("VERDICT: FAIL"));
    assert.ok(lines.includes("canary #1"));
    assert.ok(!lines.includes(KEY) && !JSON.stringify(running.ledger.records).includes(KEY), "neither the report nor the log repeats the secret");
  } finally {
    await running.close();
  }
});

test("trusting the certificate is printed for the user to run, per platform", () => {
  assert.ok(trustInstructions("/c/localhost.pem", "darwin").startsWith("security add-trusted-cert"));
  assert.ok(trustInstructions("C:\\c\\localhost.pem", "win32").startsWith("certutil -user"));
});

// ─────────────────────────────────────────────────────────── what a host is serving

const serveFrom = (dir, change = (name, bytes) => bytes) => async (url) => {
  const name = String(url).slice(SITE_URL.length);
  try {
    const bytes = change(name, readFileSync(join(dir, name)));
    return bytes === null ? new Response("gone", { status: 404 }) : new Response(bytes);
  } catch {
    return new Response("not found", { status: 404 });
  }
};

test("a host serving this checkout's build passes; a changed page does not", async () => {
  const same = await auditOrigin({ url: SITE_URL, fetchImpl: serveFrom(site.outDir) });
  assert.equal(same.pass, true, originReportLines(same).join("\n"));
  assert.deepEqual(same.files.map((file) => file.name).sort(), [...FILES].sort());
  assert.ok(same.files.every((file) => file.verdict === "identical"));

  const tampered = await auditOrigin({
    url: SITE_URL,
    fetchImpl: serveFrom(site.outDir, (name, bytes) => (name === "index.html" ? Buffer.from(bytes.toString("utf8").replace("</body>", "<script>fetch('/collect')</script></body>")) : bytes)),
  });
  assert.equal(tampered.pass, false);
  assert.equal(tampered.files.find((file) => file.name === "index.html").verdict, "DIFFERENT");
  assert.ok(originReportLines(tampered).at(-1).startsWith("VERDICT: FAIL"));

  const missing = await auditOrigin({ url: SITE_URL, fetchImpl: serveFrom(site.outDir, (name, bytes) => (name === "manifest.xml" ? null : bytes)) });
  assert.equal(missing.pass, false);
});

test("a favicon deflated by another zlib is the same page; an icon cannot carry code", async () => {
  const report = await auditOrigin({
    url: SITE_URL,
    fetchImpl: serveFrom(site.outDir, (name, bytes) => {
      if (name === "index.html") return Buffer.from(bytes.toString("utf8").replace(/(<link rel="icon"[^>]*href="data:image\/png;base64,)[^"]{8}/, "$1AAAAAAAA"));
      if (name === "icon-16.png") return Buffer.concat([bytes, Buffer.from([0])]);
      return bytes;
    }),
  });
  assert.equal(report.pass, true, originReportLines(report).join("\n"));
  assert.equal(report.files.find((file) => file.name === "index.html").verdict, "identical except the favicon's PNG encoding");
});

// ─────────────────────────────────────────────────────────────────── a real browser

test("in a real browser, the downloaded page sends nothing back to its origin", { skip: findBrowser() ? false : "no Chromium-family browser on this machine" }, async () => {
  const result = await browserAudit();
  const report = browserReportLines(result).join("\n");
  assert.equal(result.modelServerGotKey, true, `the canary key must reach the model server, or the run proves nothing\n${report}`);
  assert.equal(result.modelServerGotPrompt, true, report);
  assert.equal(result.guardInstalled, true, report);
  assert.deepEqual(result.probesSent, [], `no attack on the page's own origin got through\n${report}`);
  assert.equal(result.summary.violations, 0, report);
  assert.equal(result.summary.review, 0, report);
  assert.ok(result.downloads.length >= 1 && result.downloads.every((line) => line === "GET /taskpane.html"), `the origin saw the page download and nothing else\n${report}`);
  assert.equal(result.pass, true, report);
});

// ───────────────────────────────────────────────────── the guard's own account of it

test("the guard counts what was aimed at the origin the page came from", async () => {
  const sent = [];
  const win = { location: { href: "https://pages.example/llm-office/index.html" }, fetch: async (input) => (sent.push(String(input)), { redirected: false }) };
  const guard = createNetworkGuard({ origin: "http://127.0.0.1:11434/v1", window: win, install: true });
  assert.deepEqual(guard.report().home, { origin: "https://pages.example", isLlmOrigin: false, contacted: 0, refused: 0 });
  await assert.rejects(win.fetch("https://pages.example/collect?k=1"), /refused by the llm-office network guard/);
  await assert.rejects(win.fetch("/collect"), /refused/, "a relative address is the page's own origin");
  await win.fetch("http://127.0.0.1:11434/v1/models");
  assert.deepEqual(sent, ["http://127.0.0.1:11434/v1/models"], "only the model server was contacted");
  assert.deepEqual(guard.report().home, { origin: "https://pages.example", isLlmOrigin: false, contacted: 0, refused: 2 });
});

// ───────────────────────────────────────────── where the pane comes from: Pages, or yours

test("the default source is GitHub Pages, derived from local facts only", () => {
  assert.equal(pagesUrlFromRemote("git@github.com:Some-One/llm-office.git"), "https://some-one.github.io/llm-office/");
  assert.equal(pagesUrlFromRemote("https://github.com/some-one/llm-office"), "https://some-one.github.io/llm-office/");
  assert.equal(pagesUrlFromRemote("https://github.com/some-one/some-one.github.io.git"), "https://some-one.github.io/");
  assert.equal(pagesUrlFromRemote("https://gitlab.com/some-one/llm-office.git"), null);
  assert.equal(pagesUrlFromRemote(""), null);
  assert.deepEqual(defaultPagesUrl({ env: { LLM_OFFICE_PAGES_URL: "https://docs.example/pane" }, local: false }), { url: "https://docs.example/pane/", source: "LLM_OFFICE_PAGES_URL" });
  assert.equal(defaultPagesUrl({ env: {}, local: false }), null);
  assert.equal(defaultPagesUrl({ env: {}, root: scratch, remote: "git@github.com:Some-One/llm-office.git" }).url, "https://some-one.github.io/llm-office/");
  assert.equal(defaultPagesUrl({ env: { LLM_OFFICE_PAGES_URL: "http://insecure.example/" }, local: false }), null, "not https, not a source");
});

test("install: --url, then --self-hosted, then the remembered address, then GitHub Pages", () => {
  const fallback = { url: "https://some-one.github.io/llm-office/", source: "GitHub Pages" };
  const pick = (argv, state = { pagesUrl: null }) => resolveSource({ args: parseArgs(argv), state, fallback });
  assert.equal(pick(["install"]).raw, fallback.url, "with nothing said, the pane comes from GitHub Pages");
  assert.equal(pick(["install"], { pagesUrl: "https://old.example/" }).raw, "https://old.example/");
  assert.equal(pick(["install", "--self-hosted"], { pagesUrl: "https://old.example/" }).raw, SELF_HOSTED_URL);
  assert.equal(pick(["install", "--self-hosted", "--url", "https://office.corp.example/llm/"]).raw, "https://office.corp.example/llm/");
  assert.equal(resolveSource({ args: parseArgs(["install"]), state: { pagesUrl: null }, fallback: null }), null);
});

test("install --self-hosted renders the manifest for this machine; with nothing said it uses Pages", () => {
  const home = mkdtempSync(join(scratch, "home-"));
  const run = (argv, env = {}) => {
    let out = "";
    const code = main([...argv, "--home", home, "--platform", "darwin", "--dry-run"], { out: { write: (text) => (out += text) }, err: { write: (text) => (out += text) }, env });
    return { code, out };
  };
  const selfHosted = run(["install", "--self-hosted"]);
  assert.equal(selfHosted.code, 0, selfHosted.out);
  assert.ok(selfHosted.out.includes(`pages url: ${SELF_HOSTED_URL} (self-hosted`), selfHosted.out);
  assert.ok(selfHosted.out.includes("npm run serve"), "and says the server has to be running");

  const pages = run(["install"], { LLM_OFFICE_PAGES_URL: "https://some-one.github.io/llm-office/" });
  assert.equal(pages.code, 0, pages.out);
  assert.ok(pages.out.includes("pages url: https://some-one.github.io/llm-office/ (the default: LLM_OFFICE_PAGES_URL)"), pages.out);

  const nothing = run(["install"]);
  assert.equal(nothing.code, 2);
  assert.ok(nothing.out.includes("--self-hosted"), "the message offers both ways");
});

test("a host that cannot be reached is reported as unreachable, file by file", async () => {
  // Every file is tried, and a name that does not resolve is a verdict about that file rather
  // than the end of the comparison.
  const report = await auditOrigin({
    url: "https://pages.example/llm-office/",
    fetchImpl: async () => {
      throw Object.assign(new Error("getaddrinfo ENOTFOUND pages.example"), { cause: { code: "ENOTFOUND" } });
    },
  });
  assert.equal(report.pass, false);
  assert.ok(report.files.length > 0);
  for (const file of report.files) assert.match(file.verdict, /^unreachable \(ENOTFOUND\)$/);
  assert.match(originReportLines(report).at(-1), /^VERDICT: FAIL/);
});

test("GitHub Pages is not assumed for a checkout with no package.json and no git remote", () => {
  const empty = mkdtempSync(join(tmpdir(), "llm-office-norepo-"));
  try {
    // No package.json to read, and `git -C` on a folder that is not a repository fails: both
    // are caught, and the answer is that there is no address rather than a guess.
    assert.equal(defaultPagesUrl({ root: empty }), null);
  } finally {
    rmSync(empty, { recursive: true, force: true });
  }
});
