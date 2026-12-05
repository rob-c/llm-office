#!/usr/bin/env node
// Self-hosting, and the origin audit that comes with it.
//
//   npm run serve                         # https://localhost:8443/, the pane served from this laptop
//   npm run serve -- --port 9443 --cert cert.pem --key key.pem
//   npm run serve -- --public-url https://office.example.internal/llm/ --host 0.0.0.0
//   npm run serve -- --canary-file secrets.txt --log requests.jsonl
//
// By default the pane is fetched from GitHub Pages. This is the other option: the same static
// files, built here and served from an address you control. No dependency, no upload, nothing
// stored but a certificate in ~/.llm-office/certs.
//
// It is also the instrument that answers "what does Office send back to the place it downloaded
// the add-in from?", because the place is now this process and it writes down every request:
// method, path, query keys, header names, body size. A request is
//
//   ok         a GET or HEAD of one of the built files, with no body, cookie or credential
//   review     harmless in form but unexpected: an unknown path or query key. Shown in full.
//   VIOLATION  anything that could carry data back: another method, a body, a Cookie or
//              Authorization header, or a canary — a secret you named — anywhere in the request
//
// Canaries are the strings that must never arrive here: your API key, a sentence you will type
// into the chat. Give them in a file (--canary-file, one per line) or in LLM_OFFICE_CANARY, not on
// the command line where the process list would show them. They are matched raw, URL-encoded
// and base64-encoded, and they are never printed or logged — only their line number is.
//
// Ctrl-C prints the verdict and exits 1 if there was a violation.

import { execFileSync } from "node:child_process";
import { createServer as createHttpServer } from "node:http";
import { createServer as createHttpsServer } from "node:https";
import { appendFileSync, chmodSync, existsSync, mkdirSync, readFileSync, readdirSync } from "node:fs";
import { homedir } from "node:os";
import { extname, join, resolve } from "node:path";
import { fileURLToPath } from "node:url";

import { build } from "./build.mjs";
import { SELF_HOSTED_PORT, normalisePagesUrl } from "./manifest.mjs";

/** The one query key Office itself appends to a task pane's address: host, platform, version, locale. */
export const OFFICE_QUERY_KEYS = ["_host_Info"];

const TYPES = {
  ".html": "text/html; charset=utf-8",
  ".png": "image/png",
  ".xml": "application/xml; charset=utf-8",
  ".txt": "text/plain; charset=utf-8",
};

const BODY_SCAN_LIMIT = 1024 * 1024;

// ─────────────────────────────────────────────────────────────────────── the audit

/** Every spelling of a canary that could cross a wire: raw, URL-encoded, base64. */
export function canaryForms(canary) {
  const forms = new Set([canary, encodeURIComponent(canary), Buffer.from(canary, "utf8").toString("base64")]);
  forms.add(Buffer.from(canary, "utf8").toString("base64url"));
  return [...forms].filter((form) => form.length >= 4);
}

/** Lines of a canary file or environment variable: blank lines and one-character lines are not secrets. */
export function parseCanaries(text) {
  return String(text ?? "")
    .split(/\r?\n/)
    .map((line) => line.trim())
    .filter((line) => line.length >= 4);
}

/**
 * Judge one request to the origin the pane was downloaded from.
 *
 * @param {object} request
 * @param {string} request.method
 * @param {string} request.url       path and query, as received
 * @param {object} request.headers   lower-cased names
 * @param {Buffer|string} [request.body]
 * @param {object} [context]
 * @param {string[]} [context.files]     the file names being served
 * @param {string[]} [context.canaries]  strings that must never arrive
 */
export function classifyRequest({ method, url, headers = {}, body = "" }, { files = [], canaries = [] } = {}) {
  const violations = [];
  const review = [];
  const verb = String(method ?? "").toUpperCase();
  const bodyText = Buffer.isBuffer(body) ? body.toString("latin1") : String(body ?? "");
  const bodyBytes = Buffer.isBuffer(body) ? body.length : Buffer.byteLength(bodyText);

  let parsed;
  try {
    parsed = new URL(String(url ?? ""), "https://origin.invalid");
  } catch {
    parsed = new URL("https://origin.invalid/");
    violations.push("the request line is not a URL");
  }
  // safeDecode, not decodeURIComponent: a request line can carry a half-finished escape
  // (`/%zz`), and an audit server must record that rather than stop on it.
  const path = safeDecode(parsed.pathname.replace(/\+/g, " "));
  const name = path === "/" ? "index.html" : path.replace(/^\/+/, "");
  const queryKeys = [...new Set(parsed.searchParams.keys())];

  if (verb !== "GET" && verb !== "HEAD") violations.push(`method ${verb}: only GET and HEAD fetch a static file`);
  if (bodyBytes > 0 || Number(headers["content-length"] ?? 0) > 0) violations.push(`a request body of ${bodyBytes || headers["content-length"]} bytes`);
  if (headers.cookie !== undefined) violations.push("a Cookie header");
  if (headers.authorization !== undefined) violations.push("an Authorization header");
  if (headers["proxy-authorization"] !== undefined) violations.push("a Proxy-Authorization header");

  // The canaries: anywhere in the request line, any header value, or the body.
  const haystacks = [
    ["the URL", `${url}\n${safeDecode(String(url ?? ""))}`],
    ...Object.entries(headers).map(([header, value]) => [`the ${header} header`, Array.isArray(value) ? value.join("\n") : String(value ?? "")]),
    ["the body", bodyText],
  ];
  canaries.forEach((canary, index) => {
    const forms = canaryForms(canary);
    for (const [where, text] of haystacks) {
      if (forms.some((form) => text.includes(form))) violations.push(`canary #${index + 1} in ${where}`);
    }
  });

  const unknownKeys = queryKeys.filter((key) => !OFFICE_QUERY_KEYS.includes(key));
  if (unknownKeys.length) review.push(`query ${unknownKeys.map((key) => `${key}=${parsed.searchParams.get(key)}`).join("&")}`);
  if (!files.includes(name)) review.push(`${path} is not one of the served files`);

  return {
    level: violations.length ? "violation" : review.length ? "review" : "ok",
    violations,
    review,
    method: verb,
    path,
    file: files.includes(name) ? name : null,
    queryKeys,
    hostInfo: parsed.searchParams.get("_host_Info"),
    bodyBytes,
  };
}

function safeDecode(text) {
  try {
    return decodeURIComponent(text);
  } catch {
    return text;
  }
}

/** The ledger: every request the origin received, and what it amounts to. */
export function createLedger({ files = [], canaries = [], onRecord = null } = {}) {
  const records = [];
  return {
    records,
    record(request) {
      const verdict = classifyRequest(request, { files, canaries });
      const entry = {
        n: records.length + 1,
        at: new Date().toISOString(),
        ...verdict,
        // Names only: a header's value may be the very thing that should not be written down.
        headerNames: Object.keys(request.headers ?? {}).sort(),
        userAgent: String(request.headers?.["user-agent"] ?? ""),
      };
      records.push(entry);
      onRecord?.(entry);
      return entry;
    },
    summary() {
      const of = (level) => records.filter((entry) => entry.level === level);
      const violations = of("violation");
      const isPaneFile = (entry) => entry.file === "index.html" || entry.file === "taskpane.html";
      const firstPage = records.findIndex(isPaneFile);
      const afterDownload = firstPage < 0 ? [] : records.slice(firstPage + 1);
      return {
        requests: records.length,
        ok: of("ok").length,
        review: of("review").length,
        violations: violations.length,
        canariesWatched: canaries.length,
        pageLoads: records.filter(isPaneFile).length,
        // "After downloading it": everything that arrived once the page had been fetched and
        // was not itself another plain download of a served file.
        afterDownload: afterDownload.filter((entry) => entry.level !== "ok").length,
        hostInfo: [...new Set(records.map((entry) => entry.hostInfo).filter(Boolean))],
        pass: violations.length === 0,
        reasons: violations.flatMap((entry) => entry.violations.map((why) => `#${entry.n} ${entry.method} ${entry.path}: ${why}`)),
      };
    },
  };
}

/** The summary as the lines a person reads at the end of an audit. */
export function summaryLines(summary) {
  const lines = [
    `origin audit: ${summary.requests} request${summary.requests === 1 ? "" : "s"} received — ${summary.ok} plain download${summary.ok === 1 ? "" : "s"}, ${summary.review} to review, ${summary.violations} violation${summary.violations === 1 ? "" : "s"}`,
    `  page loads: ${summary.pageLoads}; non-download requests after the first page load: ${summary.afterDownload}`,
    `  canaries watched: ${summary.canariesWatched}${summary.canariesWatched ? "" : "  (name some with --canary-file to make this a proof about your own secrets)"}`,
  ];
  for (const info of summary.hostInfo) lines.push(`  Office identified itself in the page's address as: ${info}  (host, platform, version, locale — sent with the download itself)`);
  for (const reason of summary.reasons) lines.push(`  VIOLATION ${reason}`);
  lines.push(
    summary.requests === 0
      ? "VERDICT: nothing was requested — open the pane in Office first"
      : summary.pass
        ? "VERDICT: PASS — nothing but static file downloads reached this origin"
        : "VERDICT: FAIL — something other than a static file download reached this origin",
  );
  return lines;
}

// ─────────────────────────────────────────────────────────────────────── the server

/**
 * Serve one directory of built files and keep the ledger.
 *
 * @param {object} o
 * @param {string} o.dir                 the built bundle
 * @param {number} [o.port]
 * @param {string} [o.host]
 * @param {{cert: Buffer|string, key: Buffer|string}|null} [o.tls]  https when given, http otherwise
 * @param {string[]} [o.canaries]
 * @param {Function} [o.onRecord]
 */
export async function startServer({ dir, port = SELF_HOSTED_PORT, host = "127.0.0.1", tls = null, canaries = [], onRecord = null }) {
  const files = readdirSync(dir).filter((file) => TYPES[extname(file)]);
  const ledger = createLedger({ files, canaries, onRecord });

  const handler = (req, res) => {
    const chunks = [];
    let size = 0;
    req.on("data", (chunk) => {
      size += chunk.length;
      if (size <= BODY_SCAN_LIMIT) chunks.push(chunk);
    });
    req.on("error", () => res.destroy());
    req.on("end", () => {
      const entry = ledger.record({ method: req.method, url: req.url, headers: req.headers, body: Buffer.concat(chunks) });
      // Never a cookie, never a cache: every pane open is a fresh, anonymous download.
      res.setHeader("cache-control", "no-store");
      res.setHeader("x-content-type-options", "nosniff");
      res.setHeader("referrer-policy", "no-referrer");
      if (entry.method !== "GET" && entry.method !== "HEAD") {
        res.statusCode = 405;
        res.setHeader("allow", "GET, HEAD");
        res.end();
        return;
      }
      if (!entry.file) {
        res.statusCode = 404;
        res.setHeader("content-type", "text/plain; charset=utf-8");
        res.end("not found\n");
        return;
      }
      const bytes = readFileSync(join(dir, entry.file));
      res.setHeader("content-type", TYPES[extname(entry.file)]);
      res.setHeader("content-length", bytes.length);
      res.end(entry.method === "HEAD" ? undefined : bytes);
    });
  };

  const server = tls ? createHttpsServer({ cert: tls.cert, key: tls.key }, handler) : createHttpServer(handler);
  await new Promise((resolvePromise, reject) => {
    server.once("error", reject);
    server.listen(port, host, resolvePromise);
  });
  const bound = server.address().port;
  return {
    server,
    port: bound,
    files,
    ledger,
    close: () =>
      new Promise((resolvePromise) => {
        server.closeAllConnections?.();
        server.close(resolvePromise);
      }),
  };
}

// ─────────────────────────────────────────────────────────────────── the certificate

/** A self-signed certificate for localhost, made once with openssl and kept in ~/.llm-office/certs. */
export function ensureCertificate(home = homedir()) {
  const dir = join(home, ".llm-office", "certs");
  const cert = join(dir, "localhost.pem");
  const key = join(dir, "localhost.key");
  if (existsSync(cert) && existsSync(key)) return { cert, key, created: false };
  mkdirSync(dir, { recursive: true });
  execFileSync(
    "openssl",
    [
      "req", "-x509", "-newkey", "rsa:2048", "-nodes", "-sha256", "-days", "825",
      "-keyout", key, "-out", cert,
      "-subj", "/CN=localhost",
      "-addext", "subjectAltName=DNS:localhost,IP:127.0.0.1",
      "-addext", "keyUsage=digitalSignature,keyEncipherment",
      "-addext", "extendedKeyUsage=serverAuth",
    ],
    { stdio: ["ignore", "ignore", "pipe"] },
  );
  chmodSync(key, 0o600);
  return { cert, key, created: true };
}

/** How to make this machine trust that certificate. Printed, never run: it changes the keychain. */
export function trustInstructions(cert, platform = process.platform) {
  if (platform === "darwin") return `security add-trusted-cert -r trustRoot -k ~/Library/Keychains/login.keychain-db "${cert}"`;
  if (platform === "win32") return `certutil -user -addstore Root "${cert}"`;
  return `add ${cert} to your browser's and system's trusted certificates`;
}

// ────────────────────────────────────────────────────────────────────────── the CLI

const USAGE = `llm-office self-hosting — the pane served from this machine, with an origin audit.

  npm run serve [-- options]

  --port <n>          default ${SELF_HOSTED_PORT}
  --host <address>    default 127.0.0.1 (this laptop only); 0.0.0.0 to serve a network
  --public-url <url>  the https address Office will use, when it is not https://localhost:<port>/
  --cert, --key       a certificate and key to use instead of the generated localhost pair
  --http              plain http, for looking at the pane in a browser; Office will not load it
  --canary-file <f>   strings that must never reach this origin, one per line (or LLM_OFFICE_CANARY)
  --log <file>        append every request to a JSON-lines file (no header values, no canaries)
  --home <dir>        where .llm-office lives (default: your home directory)

Then, in another terminal:  npm run sideload -- install --self-hosted`;

/** The command line, as arguments. Exported so the tests can assert on it without a process. */
export function parseServeArgs(argv) {
  const args = { port: SELF_HOSTED_PORT, host: "127.0.0.1", publicUrl: null, cert: null, key: null, http: false, canaryFile: null, log: null, home: null, help: false, problems: [] };
  for (let index = 0; index < argv.length; index += 1) {
    const raw = String(argv[index]);
    const split = raw.startsWith("--") ? raw.indexOf("=") : -1;
    const name = split > 0 ? raw.slice(0, split) : raw;
    const value = () => {
      if (split > 0) return raw.slice(split + 1);
      index += 1;
      if (index >= argv.length) args.problems.push(`${name} needs a value`);
      return String(argv[index] ?? "");
    };
    if (name === "--port") args.port = Number(value());
    else if (name === "--host") args.host = value();
    else if (name === "--public-url") args.publicUrl = value();
    else if (name === "--cert") args.cert = value();
    else if (name === "--key") args.key = value();
    else if (name === "--http") args.http = true;
    else if (name === "--canary-file") args.canaryFile = value();
    else if (name === "--log") args.log = value();
    else if (name === "--home") args.home = value();
    else if (name === "--help" || name === "-h" || name === "help") args.help = true;
    else if (name === "--canary") args.problems.push("--canary would put the secret in the process list: use --canary-file or LLM_OFFICE_CANARY");
    else args.problems.push(`unknown option ${raw}`);
  }
  if (!Number.isInteger(args.port) || args.port < 0 || args.port > 65535) args.problems.push("--port must be a port number");
  if (Boolean(args.cert) !== Boolean(args.key)) args.problems.push("--cert and --key go together");
  return args;
}

/**
 * The command, as a function: parse, build, serve, and print the verdict when it is stopped.
 * `out` and `err` are injectable so a test can read what a person would see.
 */
export async function serveCli(argv, { out = (line) => console.log(line), err = (line) => console.error(line), env = process.env } = {}) {
  const args = parseServeArgs(argv);
  if (args.help) {
    out(USAGE);
    return 0;
  }
  if (args.problems.length) {
    for (const problem of args.problems) err(problem);
    err("");
    err(USAGE);
    return 2;
  }
  const home = args.home ? resolve(args.home) : homedir();

  let publicUrl;
  try {
    publicUrl = normalisePagesUrl(args.publicUrl ?? `https://localhost:${args.port}/`);
  } catch (error) {
    err(error.message);
    return 2;
  }

  let tls = null;
  let certPath = null;
  if (!args.http) {
    try {
      const pair = args.cert ? { cert: resolve(args.cert), key: resolve(args.key), created: false } : ensureCertificate(home);
      certPath = pair.cert;
      tls = { cert: readFileSync(pair.cert), key: readFileSync(pair.key) };
      if (pair.created) out(`made a self-signed certificate for localhost: ${pair.cert}`);
    } catch (error) {
      err(`no certificate: ${String(error.stderr ?? error.message).trim()}`);
      err("Pass --cert and --key, or install openssl so one can be made for localhost.");
      return 1;
    }
  }

  const canaries = [...parseCanaries(env.LLM_OFFICE_CANARY), ...(args.canaryFile ? parseCanaries(readFileSync(resolve(args.canaryFile), "utf8")) : [])];

  // Built here, for this address, into a folder outside the repository: dist/ stays the Pages build.
  const site = join(home, ".llm-office", "site");
  build({ pagesUrl: publicUrl, outDir: site });

  const print = (entry) => {
    const mark = entry.level === "ok" ? "ok       " : entry.level === "review" ? "review   " : "VIOLATION";
    const query = entry.queryKeys.length ? `?${entry.queryKeys.join("&")}` : "";
    out(`${entry.at.slice(11, 19)} ${mark} ${entry.method} ${entry.path}${query}${entry.bodyBytes ? ` body=${entry.bodyBytes}B` : ""}`);
    for (const why of [...entry.violations, ...entry.review]) out(`           └ ${why}`);
    if (args.log) appendFileSync(resolve(args.log), `${JSON.stringify(entry)}\n`, "utf8");
  };

  let running;
  try {
    running = await startServer({ dir: site, port: args.port, host: args.host, tls, canaries, onRecord: print });
  } catch (error) {
    err(`could not listen on ${args.host}:${args.port}: ${error.message}`);
    return 1;
  }

  out(`serving ${site}`);
  out(`  at       ${args.http ? publicUrl.replace(/^https:/, "http:") : publicUrl}  (${args.host}:${running.port})`);
  out(`  files    ${running.files.join(", ")}`);
  out(`  canaries ${canaries.length} watched`);
  if (tls && !args.cert) {
    out("  Office only loads a pane from a certificate this machine trusts. Once, in your own terminal:");
    out(`    ${trustInstructions(certPath)}`);
  }
  if (!args.http) out(`  then     npm run sideload -- install --self-hosted${args.publicUrl || args.port !== SELF_HOSTED_PORT ? ` --url ${publicUrl}` : ""}`);
  out("Every request this origin receives is listed below. Ctrl-C prints the verdict.");
  out("");

  return new Promise((resolvePromise) => {
    const finish = async () => {
      const summary = running.ledger.summary();
      out("");
      for (const line of summaryLines(summary)) out(line);
      await running.close();
      resolvePromise(summary.pass ? 0 : 1);
    };
    process.once("SIGINT", finish);
    process.once("SIGTERM", finish);
  });
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  serveCli(process.argv.slice(2)).then((code) => process.exit(code));
}
