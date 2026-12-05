// The self-hosting server and the origin audit that comes with it.
//
// Two halves. The first judges requests: what is a plain download, what is worth a look, and
// what could carry something back to the place the add-in was downloaded from — including a
// canary, the string that must never arrive. The second is the server itself, on 127.0.0.1
// and a port the kernel picks, and the command that starts it.
//
// Nothing here touches the network beyond a loopback socket, and no test writes to the real
// home directory: --home points at a temp folder for both the certificate and the site.

import assert from "node:assert/strict";
import test from "node:test";
import { mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { tmpdir } from "node:os";

import {
  OFFICE_QUERY_KEYS,
  canaryForms,
  classifyRequest,
  createLedger,
  ensureCertificate,
  parseCanaries,
  parseServeArgs,
  serveCli,
  startServer,
  summaryLines,
  trustInstructions,
} from "../scripts/serve.mjs";

const homes = [];
process.on("exit", () => {
  for (const home of homes) rmSync(home, { recursive: true, force: true });
});

function scratchSite(files = ["index.html", "icon-16.png", "manifest.xml", "network-contract.txt"]) {
  const dir = mkdtempSync(join(tmpdir(), "llm-office-serve-"));
  homes.push(dir);
  for (const file of files) writeFileSync(join(dir, file), `contents of ${file}`, "utf8");
  return dir;
}

const FILES = ["index.html", "icon-16.png", "manifest.xml", "network-contract.txt"];

const SECRET = "sk-canary-not-a-real-key";

// ───────────────────────────────────────────────────── judging a request

test("a plain download of a served file is exactly that: ok", () => {
  const verdict = classifyRequest({ method: "GET", url: "/index.html?_host_Info=Excel$Mac$16.70$en-GB", headers: { "user-agent": "Excel/16.70" } }, { files: FILES });
  assert.equal(verdict.level, "ok");
  assert.equal(verdict.file, "index.html");
  assert.equal(verdict.method, "GET");
  assert.equal(verdict.path, "/index.html");
  assert.deepEqual(verdict.queryKeys, OFFICE_QUERY_KEYS);
  assert.equal(verdict.hostInfo, "Excel$Mac$16.70$en-GB", "Office identifies itself in the query, and that is the only key it uses");
  assert.deepEqual(verdict.violations, []);
  assert.deepEqual(verdict.review, []);
});

test("the root of the site is index.html, and a HEAD is a download too", () => {
  assert.equal(classifyRequest({ method: "HEAD", url: "/" }, { files: FILES }).file, "index.html");
  assert.equal(classifyRequest({ method: "head", url: "/" }, { files: FILES }).level, "ok", "the method is case-insensitive");
});

test("a request that could carry something back is a violation, and says which part", () => {
  const cases = [
    [{ method: "POST", url: "/index.html" }, /method POST: only GET and HEAD fetch a static file/],
    [{ method: "GET", url: "/index.html", body: "hello" }, /a request body of 5 bytes/],
    [{ method: "GET", url: "/index.html", headers: { "content-length": "12" } }, /a request body of 12 bytes/],
    [{ method: "GET", url: "/", headers: { cookie: "id=1" } }, /a Cookie header/],
    [{ method: "GET", url: "/", headers: { authorization: "Bearer x" } }, /an Authorization header/],
    [{ method: "GET", url: "/", headers: { "proxy-authorization": "Basic x" } }, /a Proxy-Authorization header/],
  ];
  for (const [request, expected] of cases) {
    const verdict = classifyRequest(request, { files: FILES });
    assert.equal(verdict.level, "violation", JSON.stringify(request));
    assert.match(verdict.violations.join("\n"), expected);
  }
  // A Buffer body is counted as bytes, not as characters.
  assert.equal(classifyRequest({ method: "GET", url: "/", body: Buffer.from("abc") }, { files: FILES }).bodyBytes, 3);
  assert.match(classifyRequest({ method: "GET", url: "/", body: Buffer.from("abc") }, { files: FILES }).violations.join(""), /3 bytes/);
});

test("a request with parts missing is judged rather than thrown on", () => {
  const bare = classifyRequest({});
  assert.equal(bare.method, "");
  assert.match(bare.violations.join(""), /method : only GET and HEAD/);
  assert.equal(bare.path, "/", "a request line that says nothing is the root");
  const noBody = classifyRequest({ method: "GET", url: "/index.html", body: null });
  assert.equal(noBody.bodyBytes, 0);
  assert.deepEqual(noBody.violations, [], "a null body is no body");
  // A header that arrives twice is an array, and one with no value at all is empty.
  const headers = classifyRequest({ method: "GET", url: "/", headers: { "x-many": ["a", "b"], "x-none": undefined } }, { files: FILES, canaries: [SECRET] });
  assert.equal(headers.level, "ok");
  const withCanary = classifyRequest({ method: "GET", url: "/", headers: { "x-many": ["a", SECRET] } }, { files: FILES, canaries: [SECRET] });
  assert.match(withCanary.violations.join(""), /canary #1 in the x-many header/);
});

test("a canary is looked for in the URL, every header and the body — raw, encoded and base64", () => {
  for (const form of canaryForms(SECRET)) {
    const verdict = classifyRequest({ method: "GET", url: `/?_host_Info=${form}` }, { files: FILES, canaries: [SECRET] });
    assert.equal(verdict.level, "violation");
    assert.match(verdict.violations.join(""), /canary #1 in the URL/);
  }
  const inHeader = classifyRequest({ method: "GET", url: "/", headers: { "x-key": SECRET } }, { files: FILES, canaries: [SECRET] });
  assert.match(inHeader.violations.join(""), /canary #1 in the x-key header/);
  const inBody = classifyRequest({ method: "POST", url: "/", body: SECRET }, { files: FILES, canaries: [SECRET] });
  assert.match(inBody.violations.join(""), /canary #1 in the body/);
  // Second canary, numbered: a run with several names the line to match on.
  const numbered = classifyRequest({ method: "GET", url: `/?a=${canaryForms("another secret")[0]}` }, { files: FILES, canaries: [SECRET, "another secret"] });
  assert.match(numbered.violations.join(""), /canary #2 in the URL/);
  // A URL that is percent-encoded is also decoded once, and looked at again.
  const encoded = classifyRequest({ method: "GET", url: "/?x=%73k-canary-not-a-real-key" }, { files: FILES, canaries: [SECRET] });
  assert.equal(encoded.level, "violation");
});

test("a canary shorter than four characters is not a secret anyone can search for", () => {
  // "abc" is three characters, so it is dropped — but its base64 form is four, and that one
  // stays: an encoded secret is still a secret.
  assert.deepEqual(canaryForms("abc"), ["YWJj"]);
  assert.ok(canaryForms("abcd").includes("abcd"));
  assert.ok(!canaryForms("abc").includes("abc"), "the raw form of a two-or-three letter word is dropped");
  assert.deepEqual(parseCanaries("one1\n\n  two2  \r\nno\n"), ["one1", "two2"], "blank and three-letter lines are dropped");
  assert.deepEqual(parseCanaries(""), []);
  assert.deepEqual(parseCanaries(null), []);
});

test("an unknown path or query key is worth a look, not a violation", () => {
  const verdict = classifyRequest({ method: "GET", url: "/collect?k=v" }, { files: FILES });
  assert.equal(verdict.level, "review");
  assert.equal(verdict.file, null);
  assert.match(verdict.review.join("\n"), /query k=v/);
  assert.match(verdict.review.join("\n"), /\/collect is not one of the served files/);
  assert.deepEqual(verdict.queryKeys, ["k"]);
});

test("a request line that is not a URL is a violation, not a crash", () => {
  // `new URL` refuses a path with no scheme only when the base is unusable; a raw request
  // line with a NUL is enough to make it throw.
  const verdict = classifyRequest({ method: "GET", url: "http://[" }, { files: FILES });
  assert.equal(verdict.level, "violation");
  assert.match(verdict.violations.join(""), /the request line is not a URL/);
  assert.equal(verdict.path, "/");
});

// ───────────────────────────────────────────────────── the ledger and its verdict

test("the ledger counts what arrived, and separates a page load from what came after it", () => {
  const seen = [];
  const ledger = createLedger({ files: FILES, canaries: [SECRET], onRecord: (entry) => seen.push(entry.n) });
  ledger.record({ method: "GET", url: "/index.html", headers: { "user-agent": "Excel" } });
  ledger.record({ method: "GET", url: "/icon-16.png", headers: {} });
  ledger.record({ method: "GET", url: "/collect?k=v", headers: {} });
  assert.deepEqual(seen, [1, 2, 3], "every record is handed to the caller as it is made");
  const summary = ledger.summary();
  assert.equal(summary.requests, 3);
  assert.equal(summary.ok, 2);
  assert.equal(summary.review, 1);
  assert.equal(summary.violations, 0);
  assert.equal(summary.pageLoads, 1);
  assert.equal(summary.afterDownload, 1, "one thing arrived after the page and was not a plain download");
  assert.equal(summary.canariesWatched, 1);
  assert.equal(summary.pass, true);
  assert.deepEqual(summary.reasons, []);
});

test("a violation makes the verdict fail, and names itself", () => {
  const ledger = createLedger({ files: FILES, canaries: [SECRET] });
  ledger.record({ method: "GET", url: "/index.html" });
  ledger.record({ method: "POST", url: "/collect", body: SECRET });
  const summary = ledger.summary();
  assert.equal(summary.pass, false);
  assert.equal(summary.violations, 1);
  assert.match(summary.reasons[0], /^#2 POST \/collect: method POST/);
  assert.match(summary.reasons.join("\n"), /canary #1 in the body/);
  const lines = summaryLines(summary);
  assert.match(lines[0], /2 requests received — 1 plain download, 0 to review, 1 violation/);
  assert.match(lines[2], /canaries watched: 1/);
  assert.match(lines.at(-1), /^VERDICT: FAIL/);
});

test("the summary reads as a sentence for one request, and for none", () => {
  const empty = createLedger({ files: FILES });
  assert.match(summaryLines(empty.summary())[0], /0 requests received — 0 plain downloads, 0 to review, 0 violations/);
  assert.match(summaryLines(empty.summary()).at(-1), /VERDICT: nothing was requested — open the pane in Office first/);
  assert.match(summaryLines(empty.summary())[2], /name some with --canary-file/, "an audit with no canaries says it proves nothing about yours");

  const one = createLedger({ files: FILES });
  one.record({ method: "GET", url: "/index.html", headers: { "user-agent": "Word" } });
  const lines = summaryLines(one.summary());
  assert.match(lines[0], /1 request received — 1 plain download, 0 to review, 0 violations/);
  assert.match(lines.at(-1), /^VERDICT: PASS/);
  assert.ok(!lines.join("\n").includes("Office identified itself"), "a request with no _host_Info says nothing about the host");
});

test("Office's own identification is reported back, because it travels with the download", () => {
  const ledger = createLedger({ files: FILES });
  ledger.record({ method: "GET", url: "/index.html?_host_Info=Word$Web$1.0$en-US" });
  const lines = summaryLines(ledger.summary());
  assert.deepEqual(ledger.summary().hostInfo, ["Word$Web$1.0$en-US"]);
  assert.match(lines.join("\n"), /Office identified itself in the page's address as: Word\$Web\$1\.0\$en-US/);
});

// ───────────────────────────────────────────────────────── the server itself

test("the server serves the built files, records everything, and answers GET and HEAD only", async () => {
  const dir = scratchSite();
  const running = await startServer({ dir, port: 0, host: "127.0.0.1", canaries: [SECRET] });
  try {
    assert.deepEqual(running.files.sort(), [...FILES].sort(), "only the file types a browser needs");
    const base = `http://127.0.0.1:${running.port}`;

    const page = await fetch(`${base}/index.html?_host_Info=Excel$Mac$1$en-GB`);
    assert.equal(page.status, 200);
    assert.equal(await page.text(), "contents of index.html");
    assert.equal(page.headers.get("cache-control"), "no-store");
    assert.equal(page.headers.get("x-content-type-options"), "nosniff");
    assert.equal(page.headers.get("referrer-policy"), "no-referrer");
    assert.equal(page.headers.get("content-type"), "text/html; charset=utf-8");
    assert.equal(page.headers.get("set-cookie"), null, "the origin never sets a cookie");

    const root = await fetch(`${base}/`);
    assert.equal(await root.text(), "contents of index.html", "the root is the page");

    const head = await fetch(`${base}/manifest.xml`, { method: "HEAD" });
    assert.equal(head.status, 200);
    assert.equal(head.headers.get("content-type"), "application/xml; charset=utf-8");
    assert.equal(await head.text(), "", "a HEAD has the headers and no body");

    const missing = await fetch(`${base}/collect`);
    assert.equal(missing.status, 404);
    assert.equal((await missing.text()).trim(), "not found");

    const posted = await fetch(`${base}/index.html`, { method: "POST", body: "secret" });
    assert.equal(posted.status, 405);
    assert.equal(posted.headers.get("allow"), "GET, HEAD");

    const summary = running.ledger.summary();
    assert.equal(summary.requests, 5);
    assert.equal(summary.violations, 1, "the POST is the one violation");
    assert.match(running.ledger.records[0].headerNames.join(","), /host|user-agent/, "header names are kept, values only where they are innocent");
  } finally {
    await running.close();
  }
});

test("the server can be stopped, and a connection that fails does not take the process with it", async () => {
  const dir = scratchSite();
  // A port that is already in use is refused as a rejected promise, not as an unhandled error.
  const first = await startServer({ dir, port: 0, host: "127.0.0.1" });
  await assert.rejects(() => startServer({ dir, port: first.port, host: "127.0.0.1" }), /EADDRINUSE/);
  await first.close();
  // A request that arrives with no body and is destroyed is recorded, not crashed on.
  const running = await startServer({ dir, port: 0, host: "127.0.0.1", onRecord: () => {} });
  const base = `http://127.0.0.1:${running.port}`;
  const aborted = fetch(`${base}/index.html`, { signal: AbortSignal.timeout(1) });
  await aborted.catch(() => {});
  assert.equal((await fetch(`${base}/index.html`)).status, 200, "the server is still answering");
  await running.close();
});

// ──────────────────────────────────────────────────── the certificate and its trust

test("a self-signed certificate is made once, and kept for the next run", async () => {
  const home = mkdtempSync(join(tmpdir(), "llm-office-home-"));
  homes.push(home);
  const first = ensureCertificate(home);
  assert.equal(first.created, true);
  assert.ok(readFileSync(first.cert, "utf8").includes("BEGIN CERTIFICATE"));
  assert.ok(readFileSync(first.key, "utf8").includes("BEGIN PRIVATE KEY"));
  const again = ensureCertificate(home);
  assert.equal(again.created, false, "the second run reuses the pair rather than making another");
  assert.equal(again.cert, first.cert);
  // The key is only for this user.
  assert.equal((readFileSync(first.key, "utf8").length > 0) && (await import("node:fs")).statSync(first.key).mode & 0o077, 0, "the key is not group- or world-readable");
});

test("how to trust the certificate is printed for each platform, and never run", () => {
  assert.match(trustInstructions("/certs/localhost.pem", "darwin"), /^security add-trusted-cert /);
  assert.match(trustInstructions("/certs/localhost.pem", "win32"), /^certutil -user -addstore Root /);
  assert.match(trustInstructions("/certs/localhost.pem", "linux"), /^add \/certs\/localhost\.pem to your browser's/);
});

// ──────────────────────────────────────────────────────── the command line

test("the arguments are read the way the usage says, and a mistake is a problem", () => {
  const plain = parseServeArgs([]);
  assert.equal(plain.port, 8443);
  assert.equal(plain.host, "127.0.0.1");
  assert.equal(plain.http, false);
  assert.deepEqual(plain.problems, []);

  const flags = parseServeArgs([
    "--port", "9443",
    "--host=0.0.0.0",
    "--public-url", "https://office.example.internal/llm/",
    "--cert", "c.pem",
    "--key", "k.pem",
    "--canary-file", "secrets.txt",
    "--log", "requests.jsonl",
    "--home", "/tmp/home",
    "--http",
  ]);
  assert.equal(flags.port, 9443);
  assert.equal(flags.host, "0.0.0.0");
  assert.equal(flags.publicUrl, "https://office.example.internal/llm/");
  assert.equal(flags.cert, "c.pem");
  assert.equal(flags.key, "k.pem");
  assert.equal(flags.canaryFile, "secrets.txt");
  assert.equal(flags.log, "requests.jsonl");
  assert.equal(flags.home, "/tmp/home");
  assert.equal(flags.http, true);
  assert.deepEqual(flags.problems, []);

  assert.equal(parseServeArgs(["--help"]).help, true);
  assert.equal(parseServeArgs(["-h"]).help, true);
  assert.equal(parseServeArgs(["help"]).help, true);

  assert.match(parseServeArgs(["--port", "lots"]).problems.join(" "), /--port must be a port number/);
  assert.match(parseServeArgs(["--port", "70000"]).problems.join(" "), /--port must be a port number/);
  assert.match(parseServeArgs(["--cert", "c.pem"]).problems.join(" "), /--cert and --key go together/);
  assert.match(parseServeArgs(["--canary", SECRET]).problems.join(" "), /--canary would put the secret in the process list/);
  assert.match(parseServeArgs(["--frobnicate"]).problems.join(" "), /unknown option --frobnicate/);
  assert.match(parseServeArgs(["--port"]).problems.join(" "), /--port needs a value/);
  assert.match(parseServeArgs(["--port", "0"]).problems.join(" "), /"--port must be a port number"|^$/, "port 0 asks the kernel for one");
  assert.deepEqual(parseServeArgs(["--port", "0"]).problems, []);
});

/** Everything a run would print, collected. */
function recorder() {
  const out = [];
  const err = [];
  return {
    out: (line) => out.push(line),
    err: (line) => err.push(line),
    text: () => out.join("\n"),
    errors: () => err.join("\n"),
  };
}

test("--help prints the usage and stops; a broken command line prints it to stderr and exits 2", async () => {
  const help = recorder();
  assert.equal(await serveCli(["--help"], help), 0);
  assert.match(help.text(), /llm-office self-hosting/);

  const bad = recorder();
  assert.equal(await serveCli(["--canary", SECRET], bad), 2);
  assert.match(bad.errors(), /--canary would put the secret in the process list/);
  assert.match(bad.errors(), /npm run serve \[-- options\]/, "the usage follows the complaint");

  const badUrl = recorder();
  assert.equal(await serveCli(["--http", "--port", "0", "--public-url", "http://office.example/"], badUrl), 2);
  assert.match(badUrl.errors(), /must be https/);

  const noCert = recorder();
  assert.equal(await serveCli(["--cert", "/nowhere/c.pem", "--key", "/nowhere/k.pem", "--port", "0"], noCert), 1);
  assert.match(noCert.errors(), /no certificate:/);
  assert.match(noCert.errors(), /--cert and --key, or install openssl/);
});

test("a run that is stopped prints its verdict and exits on it", async () => {
  const home = mkdtempSync(join(tmpdir(), "llm-office-home-"));
  homes.push(home);
  const site = join(home, ".llm-office", "site");
  mkdirSync(site, { recursive: true });
  const io = recorder();
  const run = serveCli(["--http", "--port", "0", "--host", "127.0.0.1", "--home", home, "--log", join(home, "requests.jsonl")], io);

  // The line the server prints when it is listening carries the port it actually got.
  const bound = await new Promise((done) => {
    const poll = setInterval(() => {
      const match = io.text().match(/\(127\.0\.0\.1:(\d+)\)/);
      if (match) {
        clearInterval(poll);
        done(Number(match[1]));
      }
    }, 10);
  });
  assert.match(io.text(), /serving /, "it says where it is serving from");
  assert.match(io.text(), /canaries 0 watched/);

  // One clean download, one unknown path with a query (worth a look), then a POST carrying a
  // body: the last is the violation.
  await fetch(`http://127.0.0.1:${bound}/index.html`);
  await fetch(`http://127.0.0.1:${bound}/collect?k=v`);
  await fetch(`http://127.0.0.1:${bound}/collect`, { method: "POST", body: "data" });
  process.emit("SIGINT");

  assert.equal(await run, 1, "a run with a violation exits 1");
  assert.match(io.text(), /VIOLATION/);
  assert.match(io.text(), /VERDICT: FAIL/);
  const logged = readFileSync(join(home, "requests.jsonl"), "utf8").trim().split("\n").map((line) => JSON.parse(line));
  assert.equal(logged.length, 3, "every request is in the log file, as JSON lines");
  assert.equal(logged[0].headerNames.includes("host"), true);
  assert.equal(logged[1].level, "review");
  assert.equal(logged[2].level, "violation");
  assert.match(io.text(), /review    GET \/collect\?k\b/, "the printer marks a request worth a look, by key name only");
  assert.match(io.text(), /VIOLATION POST \/collect body=4B/);
});

test("a run with nothing but downloads passes, and says so when it stops", async () => {
  const home = mkdtempSync(join(tmpdir(), "llm-office-home-"));
  homes.push(home);
  const io = recorder();
  const canaries = join(home, "canaries.txt");
  writeFileSync(canaries, `${SECRET}\nsecond canary string\n`, "utf8");
  const run = serveCli(["--http", "--port", "0", "--host", "127.0.0.1", "--home", home, "--canary-file", canaries], io);
  const bound = await new Promise((done) => {
    const poll = setInterval(() => {
      const match = io.text().match(/\(127\.0\.0\.1:(\d+)\)/);
      if (match) {
        clearInterval(poll);
        done(Number(match[1]));
      }
    }, 10);
  });
  assert.match(io.text(), /canaries 2 watched/);
  await fetch(`http://127.0.0.1:${bound}/index.html`);
  process.emit("SIGTERM");
  assert.equal(await run, 0, "nothing but a download reached it, so the verdict passes");
  assert.match(io.text(), /VERDICT: PASS/);
});

test("a client that hangs up mid-request does not take the audit with it", async () => {
  const { connect } = await import("node:net");
  const dir = scratchSite();
  const running = await startServer({ dir, port: 0, host: "127.0.0.1" });
  try {
    await new Promise((done) => {
      const socket = connect(running.port, "127.0.0.1", () => {
        socket.write("POST /collect HTTP/1.1\r\nHost: x\r\nContent-Length: 100\r\n\r\nhalf a bo");
        setTimeout(() => {
          socket.destroy();
          done();
        }, 20);
      });
      socket.on("error", () => done());
    });
    // The server is still up, and the aborted request is in the ledger.
    assert.equal((await fetch(`http://127.0.0.1:${running.port}/index.html`)).status, 200);
    assert.ok(running.ledger.records.length >= 1);
  } finally {
    await running.close();
  }
});

test("the canaries can also come from the environment, which is not the process list", async () => {
  const home = mkdtempSync(join(tmpdir(), "llm-office-home-"));
  homes.push(home);
  const io = recorder();
  const run = serveCli(["--http", "--port", "0", "--host", "127.0.0.1", "--home", home], { ...io, env: { LLM_OFFICE_CANARY: `\n${SECRET}\n` } });
  await new Promise((done) => {
    const poll = setInterval(() => {
      if (/canaries/.test(io.text())) {
        clearInterval(poll);
        done();
      }
    }, 10);
  });
  assert.match(io.text(), /canaries 1 watched/);
  process.emit("SIGINT");
  await run;
});

test("a https run makes its certificate, says how to trust it, and passes when nothing is asked of it", async () => {
  const home = mkdtempSync(join(tmpdir(), "llm-office-home-"));
  homes.push(home);
  const io = recorder();
  const run = serveCli(["--port", "0", "--host", "127.0.0.1", "--home", home], io);
  await new Promise((done) => {
    const poll = setInterval(() => {
      if (/Every request this origin receives/.test(io.text())) {
        clearInterval(poll);
        done();
      }
    }, 10);
  });
  assert.match(io.text(), /made a self-signed certificate for localhost: /);
  assert.match(io.text(), /Office only loads a pane from a certificate this machine trusts\. Once, in your own terminal:/);
  assert.match(io.text(), /security add-trusted-cert|add .* to your browser's/, "the trust step is printed, never run");
  assert.match(io.text(), /then     npm run sideload -- install --self-hosted/, "and how to point Office at it");
  process.emit("SIGINT");
  assert.equal(await run, 0, "an audit that received nothing is a pass with a note, not a failure");
  assert.match(io.text(), /VERDICT: nothing was requested/);
});

test("a certificate that cannot be read, or will not load, is a message rather than a stack trace", async () => {
  const home = mkdtempSync(join(tmpdir(), "llm-office-home-"));
  homes.push(home);
  const missing = join(home, "not-there.pem");
  const gone = recorder();
  assert.equal(await serveCli(["--port", "0", "--cert", missing, "--key", missing, "--home", home], gone), 1);
  assert.match(gone.errors(), /no certificate: ENOENT/);

  // A file that is not a PEM at all gets as far as the server, and is refused there.
  const bogus = join(home, "bogus.pem");
  writeFileSync(bogus, "not a certificate", "utf8");
  const io = recorder();
  assert.equal(await serveCli(["--port", "0", "--cert", bogus, "--key", bogus, "--home", home], io), 1);
  assert.match(io.errors(), /could not listen on 127\.0\.0\.1:0: .*PEM routines/);
});

test("a half-finished escape in the request line is recorded, not thrown on", () => {
  // `%zz` is not an escape, and decodeURIComponent would throw on it. The audit has to keep
  // counting instead: a request line is attacker-controlled, and this process is the evidence.
  const verdict = classifyRequest({ method: "GET", url: "/%zz" }, { files: FILES, canaries: [SECRET] });
  assert.equal(verdict.level, "review");
  assert.equal(verdict.path, "/%zz");
  assert.match(verdict.review.join(""), /is not one of the served files/);
  // A plus in the path is read as a space, as the audit has always read it: a request line is
  // recorded the way it arrived, on the safe side of what it might mean.
  assert.equal(classifyRequest({ method: "GET", url: "/a+b" }, { files: FILES }).path, "/a b");
});

test("the script runs as a program: a shebang, --help, and an exit code", async () => {
  const { spawnSync } = await import("node:child_process");
  const { ROOT } = await import("../scripts/manifest.mjs");
  const script = join(ROOT, "scripts", "serve.mjs");
  assert.match(readFileSync(script, "utf8"), /^#!\/usr\/bin\/env node\n/);
  const help = spawnSync(process.execPath, [script, "--help"], { encoding: "utf8" });
  assert.equal(help.status, 0);
  assert.match(help.stdout, /--public-url <url>/);
  const bad = spawnSync(process.execPath, [script, "--frobnicate"], { encoding: "utf8" });
  assert.equal(bad.status, 2);
  assert.match(bad.stderr, /unknown option --frobnicate/);
});

test("on the default port, the sideload hint needs no address", async () => {
  const home = mkdtempSync(join(tmpdir(), "llm-office-home-"));
  homes.push(home);
  const io = recorder();
  // Port 8443 is the address `npm run serve` is documented on, so the hint is the plain one.
  const run = serveCli(["--port", "8443", "--host", "127.0.0.1", "--home", home], io);
  await new Promise((done) => {
    const poll = setInterval(() => {
      if (/Every request this origin receives|could not listen/.test(io.text() + io.errors())) {
        clearInterval(poll);
        done();
      }
    }, 10);
  });
  if (/could not listen/.test(io.errors())) {
    // Something else on this machine owns 8443: the run says so, which is the other branch.
    assert.equal(await run, 1);
    assert.match(io.errors(), /could not listen on 127\.0\.0\.1:8443/);
    return;
  }
  assert.match(io.text(), /then     npm run sideload -- install --self-hosted\n/, "no --url is needed at the default address");
  process.emit("SIGINT");
  await run;
});
