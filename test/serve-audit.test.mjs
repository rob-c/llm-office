// Self-hosting: the audit and the server that answers "what does Office send back to the place
// it downloaded the add-in from?"
//
// This is an instrument, so its own verdict has to be trustworthy. Three parts: what counts as a
// violation (and what only deserves a look), the ledger that keeps every request, and the server
// that serves one directory of built files and never a byte more. The server tests start a real
// HTTP listener on loopback, because "it only serves those files" is a claim about bytes on a
// wire, not about an object.

import assert from "node:assert/strict";
import test from "node:test";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  OFFICE_QUERY_KEYS,
  canaryForms,
  classifyRequest,
  createLedger,
  parseCanaries,
  startServer,
  summaryLines,
  trustInstructions,
} from "../scripts/serve.mjs";

const FILES = ["index.html", "manifest.xml", "network-contract.txt", "icon-32.png"];

/** One request, judged. */
const judge = (request, context = {}) => classifyRequest(request, { files: FILES, ...context });
const get = (url, over = {}) => judge({ method: "GET", url, headers: { "user-agent": "Office/16" }, body: "", ...over });

// ─────────────────────────────────────────────────────── what a canary looks like on the wire

test("a canary is watched raw, URL-encoded, base64 and base64url", () => {
  const forms = canaryForms("sk-live-1234/abc");
  assert.ok(forms.includes("sk-live-1234/abc"));
  assert.ok(forms.includes(encodeURIComponent("sk-live-1234/abc")));
  assert.ok(forms.includes(Buffer.from("sk-live-1234/abc").toString("base64")));
  assert.ok(forms.includes(Buffer.from("sk-live-1234/abc").toString("base64url")));
});

test("a canary too short to be a secret is not watched raw, because it would match everything", () => {
  const forms = canaryForms("ab");
  assert.equal(forms.includes("ab"), false);
  // Its encodings are long enough to be specific, so those are still checked.
  assert.equal(forms.includes(Buffer.from("ab").toString("base64")), true);
});

test("a canary file is read line by line, without blanks or whitespace", () => {
  assert.deepEqual(parseCanaries("  one-secret \n\ntwo-secret\r\n"), ["one-secret", "two-secret"]);
});

test("a one-character line in a canary file is dropped, not treated as a secret", () => {
  assert.deepEqual(parseCanaries("a\nlong-enough\n"), ["long-enough"]);
});

test("no canary file at all is no canaries", () => {
  assert.deepEqual(parseCanaries(null), []);
  assert.deepEqual(parseCanaries(""), []);
});

// ─────────────────────────────────────────────────────── a plain download is ok

test("a GET of a served file is ok", () => {
  const verdict = get("/index.html");
  assert.equal(verdict.level, "ok");
  assert.deepEqual(verdict.violations, []);
  assert.deepEqual(verdict.review, []);
});

test("the root is the pane itself", () => {
  const verdict = get("/");
  assert.equal(verdict.file, "index.html");
  assert.equal(verdict.path, "/");
});

test("a HEAD of a served file is ok too: it is still a download", () => {
  assert.equal(judge({ method: "HEAD", url: "/icon-32.png", headers: {} }).level, "ok");
});

test("the verdict records which file was asked for, and what Office said about itself", () => {
  const verdict = get("/index.html?_host_Info=Excel$Win32$16.0$en-GB");
  assert.equal(verdict.file, "index.html");
  assert.equal(verdict.hostInfo, "Excel$Win32$16.0$en-GB");
  assert.equal(verdict.level, "ok", "the one query key Office adds is expected");
});

test("Office's own query key is the only one expected", () => {
  assert.deepEqual(OFFICE_QUERY_KEYS, ["_host_Info"]);
});

// ─────────────────────────────────────────────────────── worth a look, not a violation

test("an unknown path is a review item, named in full", () => {
  const verdict = get("/robots.txt");
  assert.equal(verdict.level, "review");
  assert.deepEqual(verdict.violations, []);
  assert.match(verdict.review[0], /^\/robots\.txt is not one of the served files$/);
});

test("an unknown query key is a review item, with its value shown", () => {
  const verdict = get("/index.html?_host_Info=x&track=abc");
  assert.equal(verdict.level, "review");
  assert.match(verdict.review[0], /query track=abc/);
});

test("a traversal attempt is a review item rather than a served file", () => {
  const verdict = get("/../package.json");
  assert.equal(verdict.file, null);
  assert.equal(verdict.level, "review");
});

// ─────────────────────────────────────────────────────── what a violation is

test("anything but GET and HEAD is a violation", () => {
  for (const method of ["POST", "PUT", "DELETE", "PATCH", "OPTIONS"]) {
    const verdict = judge({ method, url: "/index.html", headers: {} });
    assert.equal(verdict.level, "violation", method);
    assert.match(verdict.violations[0], new RegExp(`method ${method}`));
  }
});

test("a request body is a violation, and its size is stated", () => {
  const verdict = judge({ method: "POST", url: "/index.html", headers: {}, body: "secret=1" });
  assert.ok(verdict.violations.some((why) => /a request body of \d+ bytes/.test(why)));
});

test("a content-length with no body read yet is still a violation", () => {
  const verdict = judge({ method: "GET", url: "/index.html", headers: { "content-length": "42" } });
  assert.ok(verdict.violations.some((why) => /42 bytes/.test(why)));
});

test("a Cookie header is a violation: nothing here sets one", () => {
  const verdict = judge({ method: "GET", url: "/index.html", headers: { cookie: "session=abc" } });
  assert.deepEqual(verdict.violations, ["a Cookie header"]);
});

test("an Authorization header is a violation", () => {
  assert.deepEqual(judge({ method: "GET", url: "/index.html", headers: { authorization: "Bearer x" } }).violations, [
    "an Authorization header",
  ]);
});

test("a proxy credential is a violation too", () => {
  assert.deepEqual(judge({ method: "GET", url: "/index.html", headers: { "proxy-authorization": "Basic x" } }).violations, [
    "a Proxy-Authorization header",
  ]);
});

test("several violations are all listed, because the report names each one", () => {
  const verdict = judge({ method: "POST", url: "/index.html", headers: { cookie: "a" }, body: "x" });
  assert.equal(verdict.violations.length, 3);
  assert.equal(verdict.level, "violation");
});

// ─────────────────────────────────────────────────────── canaries in a request

test("a canary in the URL is a violation that says where it was", () => {
  const verdict = judge({ method: "GET", url: "/index.html?q=sk-live-1234", headers: {} }, { canaries: ["sk-live-1234"] });
  assert.equal(verdict.level, "violation");
  assert.match(verdict.violations[0], /^canary #1 in the URL$/);
});

test("a canary URL-encoded in the URL is found as well", () => {
  const verdict = judge({ method: "GET", url: "/index.html?q=sk%2Flive%2F1234", headers: {} }, { canaries: ["sk/live/1234"] });
  assert.match(verdict.violations[0], /canary #1/);
});

test("a canary in a header value is a violation naming the header", () => {
  const verdict = judge({ method: "GET", url: "/index.html", headers: { "x-tenant": "sk-live-1234" } }, { canaries: ["sk-live-1234"] });
  assert.match(verdict.violations[0], /in the x-tenant header/);
});

test("a canary in a body is a violation", () => {
  const verdict = judge({ method: "PUT", url: "/index.html", headers: {}, body: "sk-live-1234" }, { canaries: ["sk-live-1234"] });
  assert.ok(verdict.violations.some((why) => /canary #1 in the body/.test(why)));
});

test("the canary's own text is never repeated in the violation", () => {
  const verdict = judge({ method: "GET", url: "/index.html?q=sk-live-1234", headers: {} }, { canaries: ["sk-live-1234"] });
  assert.equal(JSON.stringify(verdict.violations).includes("sk-live-1234"), false);
});

test("a second canary is numbered as the second", () => {
  const verdict = judge({ method: "GET", url: "/index.html?q=two-secret", headers: {} }, { canaries: ["one-secret", "two-secret"] });
  assert.match(verdict.violations[0], /canary #2/);
});

// ─────────────────────────────────────────────────────── the ledger

test("the ledger numbers every request and keeps it", () => {
  const ledger = createLedger({ files: FILES });
  ledger.record({ method: "GET", url: "/index.html", headers: {} });
  ledger.record({ method: "POST", url: "/index.html", headers: {} });
  assert.deepEqual(ledger.records.map((r) => r.n), [1, 2]);
  assert.equal(ledger.records[1].level, "violation");
});

test("the ledger writes header names but never header values", () => {
  const ledger = createLedger({ files: FILES });
  const entry = ledger.record({ method: "GET", url: "/index.html", headers: { "user-agent": "Office/16", cookie: "session=abc" } });
  assert.deepEqual(entry.headerNames, ["cookie", "user-agent"]);
  assert.equal(JSON.stringify(entry.headerNames).includes("session=abc"), false);
  assert.equal(entry.userAgent, "Office/16");
});

test("each record is stamped with a time, for the timeline", () => {
  const entry = createLedger({ files: FILES }).record({ method: "GET", url: "/index.html", headers: {} });
  assert.match(entry.at, /^\d{4}-\d{2}-\d{2}T/);
});

test("a caller can watch the ledger as it fills", () => {
  const seen = [];
  const ledger = createLedger({ files: FILES, onRecord: (entry) => seen.push(entry.level) });
  ledger.record({ method: "GET", url: "/index.html", headers: {} });
  ledger.record({ method: "GET", url: "/nope", headers: {} });
  assert.deepEqual(seen, ["ok", "review"]);
});

// ─────────────────────────────────────────────────────── the summary

const summarise = (...requests) => {
  const ledger = createLedger({ files: FILES, canaries: ["sk-live-1234"] });
  for (const request of requests) ledger.record(request);
  return ledger.summary();
};

test("an empty audit passes, and says nothing was requested", () => {
  const summary = summarise();
  assert.equal(summary.requests, 0);
  assert.equal(summary.pass, true);
  assert.match(summaryLines(summary).at(-1), /nothing was requested/);
});

test("a page load followed by plain downloads is a pass", () => {
  const summary = summarise(
    { method: "GET", url: "/index.html", headers: {} },
    { method: "GET", url: "/icon-32.png", headers: {} },
  );
  assert.equal(summary.pass, true);
  assert.equal(summary.pageLoads, 1);
  assert.equal(summary.afterDownload, 0);
  assert.match(summaryLines(summary).at(-1), /^VERDICT: PASS/);
});

test("something that is not a download, after the page loaded, fails the audit", () => {
  const summary = summarise(
    { method: "GET", url: "/index.html", headers: {} },
    { method: "POST", url: "/collect", headers: {}, body: "x" },
  );
  assert.equal(summary.pass, false);
  assert.equal(summary.afterDownload, 1);
  assert.match(summaryLines(summary).at(-1), /^VERDICT: FAIL/);
});

test("the summary counts each level, and names the origin's own files", () => {
  const summary = summarise(
    { method: "GET", url: "/index.html", headers: {} },
    { method: "GET", url: "/unknown", headers: {} },
    { method: "POST", url: "/index.html", headers: {} },
  );
  assert.deepEqual([summary.requests, summary.ok, summary.review, summary.violations], [3, 1, 1, 1]);
});

test("every violation becomes a reason line with its number, method, path and why", () => {
  const summary = summarise({ method: "POST", url: "/collect", headers: { cookie: "a" } });
  assert.ok(summary.reasons.some((reason) => /^#1 POST \/collect: method POST/.test(reason)));
  assert.ok(summary.reasons.some((reason) => /a Cookie header/.test(reason)));
});

test("the hosts Office reported are collected once each", () => {
  const summary = summarise(
    { method: "GET", url: "/index.html?_host_Info=Excel$Win32", headers: {} },
    { method: "GET", url: "/index.html?_host_Info=Excel$Win32", headers: {} },
    { method: "GET", url: "/index.html?_host_Info=Word$Mac", headers: {} },
  );
  assert.deepEqual(summary.hostInfo, ["Excel$Win32", "Word$Mac"]);
});

test("the summary says how many canaries were watched, so a pass can be a proof", () => {
  assert.equal(summarise().canariesWatched, 1);
  assert.match(summaryLines(summarise())[2], /canaries watched: 1/);
  const none = createLedger({ files: FILES });
  none.record({ method: "GET", url: "/index.html", headers: {} });
  assert.match(summaryLines(none.summary())[2], /name some with --canary-file/);
});

test("the summary lines read as a person's report, not a JSON dump", () => {
  const lines = summaryLines(summarise({ method: "GET", url: "/index.html", headers: {} }));
  assert.match(lines[0], /^origin audit: 1 request received — 1 plain download, 0 to review, 0 violations$/);
  assert.match(lines[1], /page loads: 1/);
});

// ─────────────────────────────────────────────────────── the server, on a real socket

/** A directory of built-looking files: two servable, one that is not a type the server knows. */
function builtDir() {
  const dir = mkdtempSync(join(tmpdir(), "llm-office-serve-test-"));
  writeFileSync(join(dir, "index.html"), "<!doctype html><title>pane</title>");
  writeFileSync(join(dir, "manifest.xml"), "<OfficeApp/>");
  writeFileSync(join(dir, "network-contract.txt"), "the contract\n");
  writeFileSync(join(dir, "icon-32.png"), Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]));
  writeFileSync(join(dir, "app.css"), "body{}");
  return dir;
}

const dir = builtDir();
process.on("exit", () => rmSync(dir, { recursive: true, force: true }));

/** Start a server for the test directory on an arbitrary port, and hand back a fetch bound to it. */
async function withServer(options, body) {
  const running = await startServer({ dir, port: 0, host: "127.0.0.1", ...options });
  const base = `http://127.0.0.1:${running.port}`;
  try {
    return await body({ ...running, base, get: (path, init) => fetch(`${base}${path}`, init) });
  } finally {
    await running.close();
  }
}

test("the server serves the built files and nothing else", async () => {
  await withServer({}, async ({ files, get }) => {
    assert.deepEqual(files.sort(), ["icon-32.png", "index.html", "manifest.xml", "network-contract.txt"]);
    const res = await get("/index.html");
    assert.equal(res.status, 200);
    assert.match(await res.text(), /pane/);
  });
});

test("a stylesheet is not a file the server knows how to send, so it is not listed or served", async () => {
  await withServer({}, async ({ get }) => {
    const res = await get("/app.css");
    assert.equal(res.status, 404);
    assert.equal(await res.text(), "not found\n");
  });
});

test("each type is sent with the content type a browser needs", async () => {
  await withServer({}, async ({ get }) => {
    assert.equal((await get("/index.html")).headers.get("content-type"), "text/html; charset=utf-8");
    assert.equal((await get("/manifest.xml")).headers.get("content-type"), "application/xml; charset=utf-8");
    assert.equal((await get("/network-contract.txt")).headers.get("content-type"), "text/plain; charset=utf-8");
    assert.equal((await get("/icon-32.png")).headers.get("content-type"), "image/png");
  });
});

test("every answer is uncached, un-sniffed and carries no referrer", async () => {
  await withServer({}, async ({ get }) => {
    const res = await get("/index.html");
    assert.equal(res.headers.get("cache-control"), "no-store");
    assert.equal(res.headers.get("x-content-type-options"), "nosniff");
    assert.equal(res.headers.get("referrer-policy"), "no-referrer");
  });
});

test("a HEAD reports the length without sending the body", async () => {
  await withServer({}, async ({ get }) => {
    const res = await get("/index.html", { method: "HEAD" });
    assert.equal(res.status, 200);
    assert.equal(res.headers.get("content-length"), String("<!doctype html><title>pane</title>".length));
    assert.equal(await res.text(), "");
  });
});

test("a path that escapes the directory is not found, never served", async () => {
  await withServer({}, async ({ get }) => {
    const res = await get("/../package.json");
    assert.equal(res.status, 404);
  });
});

test("anything but GET or HEAD is refused with the methods that are allowed", async () => {
  await withServer({}, async ({ get }) => {
    const res = await get("/index.html", { method: "POST", body: "x" });
    assert.equal(res.status, 405);
    assert.equal(res.headers.get("allow"), "GET, HEAD");
  });
});

test("the server writes down every request it answered, with Office's identification", async () => {
  await withServer({}, async ({ get, ledger }) => {
    await get("/index.html?_host_Info=Excel$Win32$16.0$en-GB");
    await get("/icon-32.png");
    assert.equal(ledger.records.length, 2);
    assert.equal(ledger.records[0].hostInfo, "Excel$Win32$16.0$en-GB");
    assert.equal(ledger.records[1].file, "icon-32.png");
  });
});

test("a canary sent to the origin is recorded as a violation, and the audit fails", async () => {
  await withServer({ canaries: ["sk-live-1234"] }, async ({ get, ledger }) => {
    await get("/index.html");
    await get("/index.html?leak=sk-live-1234");
    const summary = ledger.summary();
    assert.equal(summary.violations, 1);
    assert.equal(summary.pass, false);
    assert.match(summary.reasons.join("\n"), /canary #1 in the URL/);
  });
});

test("a POST with a body is a violation even when the file exists", async () => {
  await withServer({}, async ({ get, ledger }) => {
    await get("/index.html", { method: "POST", body: "data=1" });
    assert.equal(ledger.records[0].level, "violation");
  });
});

test("the bound port is reported, so a caller can print the address it is on", async () => {
  await withServer({}, async ({ port, base }) => {
    assert.ok(port > 0);
    assert.match(base, /^http:\/\/127\.0\.0\.1:\d+$/);
  });
});

test("the audit's own server answers the same question a browser would", async () => {
  await withServer({}, async ({ get }) => {
    const res = await get("/network-contract.txt");
    assert.equal(await res.text(), "the contract\n");
  });
});

// ─────────────────────────────────────────────────────── trusting the certificate

test("macOS is told to add the certificate to the login keychain", () => {
  assert.match(trustInstructions("/tmp/cert.pem", "darwin"), /^security add-trusted-cert .*\/tmp\/cert\.pem/);
});

test("Windows is told to import it into the current user's root store", () => {
  assert.match(trustInstructions("C:\\cert.pem", "win32"), /certutil|Import-Certificate/);
});

test("another platform is told to add it to the system and browser stores, without a guessed command", () => {
  assert.match(trustInstructions("/tmp/cert.pem", "linux"), /add \/tmp\/cert\.pem to your browser's and system's trusted certificates/);
});

test("an unknown platform is never guessed at with a command that changes a keychain", () => {
  const advice = trustInstructions("/tmp/cert.pem", "aix");
  assert.equal(typeof advice, "string");
  assert.equal(/add-trusted-cert|certutil/.test(advice), false);
});
