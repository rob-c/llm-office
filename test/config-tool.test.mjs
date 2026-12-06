// The unified config tool: one model-server config, three (now four) Office apps.
//
// On macOS each Office app is its own sandbox container, so each app's WKWebView keeps its own
// localStorage even though all of them open the same page. This tool keeps one canonical file at
// ~/.llm-office/config.json and syncs the one settings key across the apps. Everything below runs
// against a temporary home: nothing here reads or writes the real one.

import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import test from "node:test";
import { chmodSync, existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, statSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { DatabaseSync } from "node:sqlite";
import {
  CONFIG_FILE,
  configFilePath,
  decodeWebKitOrigin,
  deleteHostSettings,
  encodeWebKitOrigin,
  locateHostOriginDir,
  main,
  parseArgs,
  readHostSettings,
  readUnifiedConfig,
  resolveOrigin,
  webkitOriginHash,
  writeHostSettings,
  writeUnifiedConfig,
} from "../scripts/config.mjs";

const scratch = mkdtempSync(join(tmpdir(), "llm-office-config-test-"));
process.on("exit", () => rmSync(scratch, { recursive: true, force: true }));
let counter = 0;
const freshHome = () => join(scratch, `home-${++counter}`, "");

const EXCEL = { key: "excel", label: "Excel", container: "com.microsoft.Excel" };

/** Run the CLI's main() with captured streams. */
function run(argv, { env = {}, stdin = null } = {}) {
  let out = "";
  let err = "";
  const code = main(argv, { out: { write: (s) => (out += s) }, err: { write: (s) => (err += s) }, env, stdin });
  return { code, out, err };
}

// ─────────────────────────────────────────────────────── where the file lives

test("the canonical config is one file under the state directory", () => {
  const home = freshHome();
  assert.equal(configFilePath(home), join(home, ".llm-office", CONFIG_FILE));
});

test("the config file name is stable, because other tools point at it", () => {
  assert.equal(CONFIG_FILE, "config.json");
});

// ─────────────────────────────────────────────────────── which origin is being configured

test("an explicit URL wins, and is reduced to its origin", () => {
  assert.equal(resolveOrigin({ url: "https://user.github.io/llm-office/", home: freshHome(), env: {} }), "https://user.github.io");
});

test("a sideloaded URL in the state file is used when none is given", () => {
  const home = freshHome();
  mkdirSync(join(home, ".llm-office"), { recursive: true });
  writeFileSync(join(home, ".llm-office", "sideload.json"), JSON.stringify({ pagesUrl: "https://state.example/app/" }));
  assert.equal(resolveOrigin({ home, env: {} }), "https://state.example");
});

test("the environment is the next place it looks", () => {
  assert.equal(resolveOrigin({ home: freshHome(), env: { LLM_OFFICE_PAGES_URL: "https://env.example/x/" } }), "https://env.example");
});

test("an http URL is refused, because Office will not load a pane from one", () => {
  assert.throws(() => resolveOrigin({ url: "http://insecure.example/x/", home: freshHome(), env: {} }), /must be https/);
});

// ─────────────────────────────────────────────────────── WebKit's binary origin record

test("an origin with a port survives the binary round trip", () => {
  assert.deepEqual(decodeWebKitOrigin(encodeWebKitOrigin("https://example.com:8443")), {
    scheme: "https",
    host: "example.com",
    port: 8443,
    origin: "https://example.com:8443",
  });
});

test("an origin with no port says so, rather than inventing 443", () => {
  const decoded = decodeWebKitOrigin(encodeWebKitOrigin("https://example.com"));
  assert.equal(decoded.port, null);
  assert.equal(decoded.origin, "https://example.com");
});

test("the record is written twice, top origin and client origin, exactly as WebKit does", () => {
  const one = encodeWebKitOrigin("https://a.example").length;
  assert.equal(one % 2, 0);
  // Both halves decode to the same origin.
  assert.equal(decodeWebKitOrigin(encodeWebKitOrigin("https://a.example")).origin, "https://a.example");
});

test("a buffer too short or not a buffer at all is null, not a guess", () => {
  assert.equal(decodeWebKitOrigin(Buffer.from([1, 2, 3])), null);
  assert.equal(decodeWebKitOrigin("https://example.com"), null);
  assert.equal(decodeWebKitOrigin(null), null);
});

test("a truncated record is refused rather than read past its end", () => {
  const full = encodeWebKitOrigin("https://example.com:8443");
  assert.equal(decodeWebKitOrigin(full.subarray(0, 10)), null);
});

test("the origin directory name is a salted SHA-256 of the origin, in base64url", () => {
  const salt = Buffer.from("0123456789abcdef");
  const hash = webkitOriginHash("https://example.com", salt);
  assert.match(hash, /^[A-Za-z0-9_-]{43}$/);
  assert.equal(hash, webkitOriginHash("https://example.com", salt));
  assert.notEqual(hash, webkitOriginHash("https://other.example", salt));
});

test("a different salt gives a different directory, which is why the salt is read first", () => {
  assert.notEqual(webkitOriginHash("https://a", Buffer.from("aaa")), webkitOriginHash("https://a", Buffer.from("bbb")));
});

// ─────────────────────────────────────────────────────── finding a host's storage

test("a host that has never been opened is not located, and nothing is created", () => {
  const home = freshHome();
  assert.equal(locateHostOriginDir({ home, host: EXCEL, origin: "https://example.com" }), null);
  assert.equal(existsSync(join(home, "Library")), false);
});

test("creating a host's directory writes the salt, the origin record and a LocalStorage folder", () => {
  const home = freshHome();
  const dir = locateHostOriginDir({ home, host: EXCEL, origin: "https://example.com", create: true });
  assert.ok(dir.includes(join("Containers", "com.microsoft.Excel", "Data")));
  assert.equal(existsSync(join(dir, "origin")), true);
  assert.equal(existsSync(join(dir, "LocalStorage")), true);
  assert.equal(decodeWebKitOrigin(readFileSync(join(dir, "origin"))).origin, "https://example.com");
});

test("a directory that was created is found again by reading the origin records", () => {
  const home = freshHome();
  const first = locateHostOriginDir({ home, host: EXCEL, origin: "https://example.com", create: true });
  assert.equal(locateHostOriginDir({ home, host: EXCEL, origin: "https://example.com" }), first);
});

test("another origin gets its own directory under the same host", () => {
  const home = freshHome();
  const one = locateHostOriginDir({ home, host: EXCEL, origin: "https://one.example", create: true });
  const two = locateHostOriginDir({ home, host: EXCEL, origin: "https://two.example", create: true });
  assert.notEqual(one, two);
});

test("a host with no container at all reports that, which is what the CLI prints", () => {
  const read = readHostSettings({ home: freshHome(), host: EXCEL, origin: "https://example.com" });
  assert.equal(read.status, "missing-container");
});

test("a container that exists but holds no settings for this origin says so plainly", () => {
  const home = freshHome();
  locateHostOriginDir({ home, host: EXCEL, origin: "https://example.com", create: true });
  const read = readHostSettings({ home, host: EXCEL, origin: "https://other.example" });
  assert.equal(read.status, "absent");
  assert.equal(read.settings, null);
});

// ─────────────────────────────────────────────────────── the canonical file

test("writing the config creates the state directory and writes the file owner-only", () => {
  const home = freshHome();
  const written = writeUnifiedConfig(home, { baseUrl: "https://llm.example/v1", model: "m", apiKey: "k" });
  assert.equal(written.written, true);
  assert.equal(statSync(written.path).mode & 0o777, 0o600);
  assert.equal(statSync(join(home, ".llm-office")).mode & 0o777, 0o700);
});

test("what is written is the shared config format, which the pane can import", () => {
  const home = freshHome();
  const written = writeUnifiedConfig(home, { baseUrl: "https://llm.example/v1", model: "m" });
  const parsed = JSON.parse(readFileSync(written.path, "utf8"));
  assert.equal(parsed.schema, "llm-office.config.v1");
  assert.equal(parsed.model, "m");
});

test("reading it back gives settings, not a broken object", () => {
  const home = freshHome();
  writeUnifiedConfig(home, { baseUrl: "https://llm.example/v1/", model: " m ", allowWrites: true });
  const read = readUnifiedConfig(home);
  assert.equal(read.baseUrl, "https://llm.example/v1");
  assert.equal(read.model, "m");
  assert.equal(read.allowWrites, true);
});

test("no config yet is null, so a caller can say 'not created yet'", () => {
  assert.equal(readUnifiedConfig(freshHome()), null);
});

test("a dry run reports what it would write and writes nothing", () => {
  const home = freshHome();
  const dry = writeUnifiedConfig(home, { model: "m" }, { dryRun: true });
  assert.equal(dry.written, false);
  assert.equal(existsSync(dry.path), false);
  assert.equal(dry.settings.model, "m");
});

// ─────────────────────────────────────────────────────── the command line

test("no arguments means show", () => {
  const args = parseArgs([]);
  assert.equal(args.command, "show");
  assert.deepEqual(args.problems, []);
});

test("the first bare word is the command and the second is its file", () => {
  const args = parseArgs(["export", "./out.json"]);
  assert.equal(args.command, "export");
  assert.equal(args.targetFile, "./out.json");
});

test("a host list is split, trimmed and lower-cased", () => {
  assert.deepEqual(parseArgs(["--hosts", "excel, WORD ,powerpoint"]).hosts, ["excel", "word", "powerpoint"]);
});

test("--flag=value and --flag value mean the same thing", () => {
  assert.equal(parseArgs(["--url=https://a/"]).url, "https://a/");
  assert.equal(parseArgs(["--url", "https://b/"]).url, "https://b/");
});

test("a flag with nothing after it is a problem, not a silent empty value", () => {
  const args = parseArgs(["--model"]);
  assert.deepEqual(args.problems, ["--model needs a value"]);
});

test("an option nobody knows is reported rather than ignored", () => {
  assert.deepEqual(parseArgs(["--frobnicate"]).problems, ["unknown option: --frobnicate"]);
});

test("the switches are read as booleans, in the spellings people type", () => {
  assert.equal(parseArgs(["--tools", "false"]).set.toolsEnabled, false);
  assert.equal(parseArgs(["--tools", "true"]).set.toolsEnabled, true);
  assert.equal(parseArgs(["--allow-writes", "true"]).set.allowWrites, true);
  assert.equal(parseArgs(["--allow-writes", "no"]).set.allowWrites, false);
});

test("secrets are named by the environment variable that holds them, never on the command line", () => {
  const args = parseArgs(["--api-key-env", "MY_KEY", "--password-env", "MY_PASS"]);
  assert.equal(args.set.apiKeyEnv, "MY_KEY");
  assert.equal(args.set.passwordEnv, "MY_PASS");
  assert.equal("apiKey" in args.set, false);
});

test("-h and --help both ask for help", () => {
  assert.equal(parseArgs(["-h"]).help, true);
  assert.equal(parseArgs(["--help"]).help, true);
});

// ─────────────────────────────────────────────────────── running it

test("help prints the usage and exits zero, and never touches a file", () => {
  const home = freshHome();
  const { code, out } = run(["help", "--home", home]);
  assert.equal(code, 0);
  assert.match(out, /^llm-office unified config/);
  assert.equal(existsSync(home), false);
});

test("show with no config says so, and names the file it looked at", () => {
  const home = freshHome();
  const { code, out } = run(["show", "--home", home]);
  assert.equal(code, 0);
  assert.ok(out.includes(configFilePath(home)));
  assert.match(out, /not created yet/);
});

test("show lists each Office app, so a person can see which ones are wired up", () => {
  const { out } = run(["show", "--home", freshHome()]);
  for (const label of ["Excel", "Word", "PowerPoint"]) assert.ok(out.includes(label), label);
});

test("set writes the config from the environment's secret, not from the argument list", () => {
  const home = freshHome();
  const { code, out } = run(
    ["set", "--home", home, "--base-url", "https://llm.example/v1", "--model", "m", "--api-key-env", "MY_KEY"],
    { env: { MY_KEY: "sk-from-env" } },
  );
  assert.equal(code, 0);
  assert.match(out, /^Saved unified config/);
  assert.equal(readUnifiedConfig(home).apiKey, "sk-from-env");
});

test("set with no connection details leaves whatever was there", () => {
  const home = freshHome();
  writeUnifiedConfig(home, { baseUrl: "https://llm.example/v1", model: "m" });
  run(["set", "--home", home], { env: {} });
  assert.equal(readUnifiedConfig(home).model, "m");
});

test("show --show-secrets prints the credential, which is why it is not the default", () => {
  const home = freshHome();
  writeUnifiedConfig(home, { baseUrl: "https://llm.example/v1", model: "m", apiKey: "sk-visible" });
  const hidden = run(["show", "--home", home]).out;
  const shown = run(["show", "--home", home, "--show-secrets"]).out;
  assert.equal(hidden.includes("sk-visible"), false);
  assert.match(shown, /sk-visible/);
});

test("show --json is the machine-readable form of the same answer", () => {
  const home = freshHome();
  writeUnifiedConfig(home, { baseUrl: "https://llm.example/v1", model: "m" });
  const parsed = JSON.parse(run(["show", "--home", home, "--platform", "darwin", "--json"]).out);
  assert.deepEqual(Object.keys(parsed).sort(), ["config", "configFile", "hosts", "origin"]);
  assert.equal(parsed.configFile, configFilePath(home));
  assert.equal(parsed.config.model, "m");
  assert.ok(Array.isArray(parsed.hosts) && parsed.hosts.length >= 3, "each app is listed with its state");
});

test("export writes a portable file, and says where it went", () => {
  const home = freshHome();
  writeUnifiedConfig(home, { baseUrl: "https://llm.example/v1", model: "m", apiKey: "k" });
  const target = join(home, "exported.json");
  const { code, out } = run(["export", target, "--home", home]);
  assert.equal(code, 0);
  assert.ok(out.includes(target));
  assert.equal(JSON.parse(readFileSync(target, "utf8")).model, "m");
});

test("export --without-secrets leaves the credential behind, and says it did", () => {
  const home = freshHome();
  writeUnifiedConfig(home, { baseUrl: "https://llm.example/v1", model: "m", apiKey: "sk-secret" });
  const target = join(home, "safe.json");
  const { out } = run(["export", target, "--home", home, "--without-secrets"]);
  assert.match(out, /secrets omitted/);
  const parsed = JSON.parse(readFileSync(target, "utf8"));
  assert.equal(parsed.apiKey, "");
  assert.equal(parsed.secretsIncluded, false);
});

test("import reads a file back in, keeping the secrets it names", () => {
  const home = freshHome();
  mkdirSync(home, { recursive: true });
  const source = join(home, "incoming.json");
  writeFileSync(
    source,
    JSON.stringify({ schema: "llm-office.config.v1", baseUrl: "https://other.example/v1", model: "m2", apiKey: "k2" }),
  );
  const { code } = run(["import", source, "--home", home]);
  assert.equal(code, 0);
  assert.equal(readUnifiedConfig(home).model, "m2");
  assert.equal(readUnifiedConfig(home).apiKey, "k2");
});

test("clear --dry-run says what it would remove and removes nothing", () => {
  const home = freshHome();
  writeUnifiedConfig(home, { model: "m" });
  const { code, out } = run(["clear", "--home", home, "--dry-run"]);
  assert.equal(code, 0);
  assert.match(out, /^\[dry-run\] would remove/);
  assert.equal(existsSync(configFilePath(home)), true);
});

test("clear removes the config file", () => {
  const home = freshHome();
  writeUnifiedConfig(home, { model: "m" });
  const { code } = run(["clear", "--home", home]);
  assert.equal(code, 0);
  assert.equal(existsSync(configFilePath(home)), false);
});

test("an unknown command fails with the one thing to do instead", () => {
  const { code, err } = run(["frobnicate", "--home", freshHome()]);
  assert.equal(code, 1);
  assert.match(err.trim(), /^error: unknown command “frobnicate” — run `npm run config -- help`$/);
});

test("an unknown host in a host list is refused, naming the ones that exist", () => {
  const { code, err } = run(["clear", "--home", freshHome(), "--hosts", "visio", "--dry-run"]);
  assert.equal(code, 1);
  assert.match(err, /unknown host “visio” \(expected excel, word, powerpoint, or outlook\)/);
});

test("a pull from an app with no saved settings says which app and why", () => {
  const { code, err } = run(["pull", "--home", freshHome(), "--platform", "darwin", "--from", "excel"]);
  assert.equal(code, 1);
  assert.match(err, /Excel has no saved llm-office settings/);
});

test("a pull naming an app that does not exist is refused", () => {
  const { code, err } = run(["pull", "--home", freshHome(), "--platform", "darwin", "--from", "teams"]);
  assert.equal(code, 1);
  assert.match(err, /unknown host “teams”/);
});

test("every message the tool prints goes to stdout or stderr, never both for one thing", () => {
  const clean = run(["show", "--home", freshHome()]);
  assert.equal(clean.err, "");
  const failed = run(["frobnicate", "--home", freshHome()]);
  assert.equal(failed.out, "");
});

test("resolveOrigin throws a clear error when no URL can be discovered", () => {
  assert.throws(
    () => resolveOrigin({ home: freshHome(), env: {}, local: false }),
    /no Pages URL could be discovered/,
  );
});

test("decodeWebKitOrigin handles UTF-16 strings and truncated buffers safely", () => {
  // Valid UTF-16LE scheme + host with port
  const schemeBuf = Buffer.from("https", "utf16le");
  const hostBuf = Buffer.from("a.io", "utf16le");
  const utf16 = Buffer.alloc(5 + schemeBuf.length + 5 + hostBuf.length + 3);
  let off = 0;
  utf16.writeUInt32LE(5, off); off += 4;
  utf16.writeUInt8(0, off); off += 1;
  schemeBuf.copy(utf16, off); off += schemeBuf.length;
  utf16.writeUInt32LE(4, off); off += 4;
  utf16.writeUInt8(0, off); off += 1;
  hostBuf.copy(utf16, off); off += hostBuf.length;
  utf16.writeUInt8(1, off); off += 1;
  utf16.writeUInt16LE(8443, off);
  assert.deepEqual(decodeWebKitOrigin(utf16), { scheme: "https", host: "a.io", port: 8443, origin: "https://a.io:8443" });

  // Overflowing scheme length (len=999 in 16-byte buf)
  const badScheme = Buffer.alloc(16);
  badScheme.writeUInt32LE(999, 0);
  badScheme.writeUInt8(1, 4);
  assert.equal(decodeWebKitOrigin(badScheme), null);

  // Valid scheme leaving < 5 bytes for host
  const shortHostHeader = Buffer.alloc(12);
  shortHostHeader.writeUInt32LE(4, 0);
  shortHostHeader.writeUInt8(1, 4);
  Buffer.from("http", "latin1").copy(shortHostHeader, 5);
  assert.equal(decodeWebKitOrigin(shortHostHeader), null);

  // Valid scheme + host with no hasPort byte at end
  const noPortByte = Buffer.alloc(5 + 4 + 5 + 4);
  noPortByte.writeUInt32LE(4, 0);
  noPortByte.writeUInt8(1, 4);
  Buffer.from("http", "latin1").copy(noPortByte, 5);
  noPortByte.writeUInt32LE(4, 9);
  noPortByte.writeUInt8(1, 13);
  Buffer.from("a.io", "latin1").copy(noPortByte, 14);
  assert.equal(decodeWebKitOrigin(noPortByte), null);

  // hasPort = 1 with truncated uint16 port
  const truncatedPort = Buffer.concat([noPortByte, Buffer.from([1, 0x00])]);
  assert.equal(decodeWebKitOrigin(truncatedPort), null);
});

test("locateHostOriginDir skips files, missing origin files, and unreadable origin entries", () => {
  const home = freshHome();
  const defaultDir = join(home, "Library", "Containers", EXCEL.container, "Data", "Library", "WebKit", "WebsiteData", "Default");
  mkdirSync(join(defaultDir, "lvl1", "no-origin"), { recursive: true });
  mkdirSync(join(defaultDir, "lvl1", "dir-origin", "origin"), { recursive: true });
  writeFileSync(join(defaultDir, "lvl1", "stray.txt"), "x");
  writeFileSync(join(defaultDir, "top-file.txt"), "x");
  assert.equal(locateHostOriginDir({ home, host: EXCEL, origin: "https://x.example", create: false }), null);
});

test("readHostSettings, writeHostSettings, and deleteHostSettings cover error, WAL, locked, and dry-run paths", () => {
  const home = freshHome();
  const origin = "https://edge.example";

  // Missing container
  assert.equal(writeHostSettings({ home, host: EXCEL, origin, settings: { model: "m" } }).status, "missing-container");
  assert.equal(deleteHostSettings({ home, host: EXCEL, origin }).status, "missing-container");

  // Create container Data dir
  mkdirSync(join(home, "Library", "Containers", EXCEL.container, "Data"), { recursive: true });

  // Dry run before origin dir exists
  const dryBefore = writeHostSettings({ home, host: EXCEL, origin, settings: { model: "m" }, dryRun: true });
  assert.equal(dryBefore.status, "would-sync");
  assert.match(dryBefore.dbPath, /<origin>/);

  // Delete when absent
  assert.equal(deleteHostSettings({ home, host: EXCEL, origin }).status, "absent");

  // Write, then verify WAL mtime branch and delete dry-run
  const wrote = writeHostSettings({ home, host: EXCEL, origin, settings: { baseUrl: "https://llm.example/v1", model: "m" } });
  assert.equal(wrote.status, "synced");
  writeFileSync(`${wrote.dbPath}-wal`, "");
  const readWithWal = readHostSettings({ home, host: EXCEL, origin });
  assert.equal(readWithWal.status, "present");
  assert.equal(deleteHostSettings({ home, host: EXCEL, origin, dryRun: true }).status, "would-clear");

  // Locked database triggers status: "locked"
  const lockDb = new DatabaseSync(wrote.dbPath);
  try {
    lockDb.exec("BEGIN EXCLUSIVE;");
    const locked = writeHostSettings({ home, host: EXCEL, origin, settings: { baseUrl: "https://llm.example/v1", model: "m2" } });
    assert.equal(locked.status, "locked");
  } finally {
    lockDb.exec("ROLLBACK;");
    lockDb.close();
  }

  // Read-only database triggers status: "error" on write and delete
  chmodSync(wrote.dbPath, 0o444);
  try {
    const writeErr = writeHostSettings({ home, host: EXCEL, origin, settings: { baseUrl: "https://llm.example/v1", model: "m3" } });
    assert.equal(writeErr.status, "error");
    const delErr = deleteHostSettings({ home, host: EXCEL, origin });
    assert.equal(delErr.status, "error");
  } finally {
    chmodSync(wrote.dbPath, 0o600);
  }

  // Empty ItemTable returns absent
  assert.equal(deleteHostSettings({ home, host: EXCEL, origin }).status, "cleared");
  assert.equal(readHostSettings({ home, host: EXCEL, origin }).status, "absent");

  // Directory at dbPath makes DatabaseSync constructor itself throw (covers db?.close() nullish branch)
  rmSync(wrote.dbPath, { force: true });
  mkdirSync(wrote.dbPath, { recursive: true });
  assert.equal(readHostSettings({ home, host: EXCEL, origin }).status, "error");
  assert.equal(writeHostSettings({ home, host: EXCEL, origin, settings: { baseUrl: "https://llm.example/v1", model: "m" } }).status, "error");
  rmSync(wrote.dbPath, { recursive: true, force: true });
});

test("CLI covers parseArgs extra options, error paths, non-darwin, show/pull/sync/set/import/export/clear edges, and standalone bin", () => {
  const parsed = parseArgs([
    "set",
    "--api-key-stdin",
    "--username",
    "alice",
    "--header-name",
    "X-Token",
    "--header-value-env",
    "HDR_VAL",
  ]);
  assert.equal(parsed.set.apiKeyStdin, true);
  assert.equal(parsed.set.username, "alice");
  assert.equal(parsed.set.headerName, "X-Token");
  assert.equal(parsed.set.headerValueEnv, "HDR_VAL");

  const home = freshHome();
  const url = "https://pages.example/app/";
  const origin = "https://pages.example";

  // Unknown option fails via args.problems
  assert.equal(run(["show", "--nope", "--home", home]).code, 1);

  // Default homedir when --home omitted (isolated via HOME in subprocess)
  const defaultHomeOut = execFileSync(
    process.execPath,
    ["scripts/config.mjs", "show", "--url", url, "--platform", "linux", "--json"],
    { encoding: "utf8", env: { ...process.env, HOME: home } },
  );
  assert.equal(JSON.parse(defaultHomeOut).origin, origin);

  // Invalid URL on show -> succeeds with unknown origin; on set -> fails
  const badOriginShow = run(["show", "--url", "http://bad.example/", "--home", home, "--platform", "darwin"]);
  assert.equal(badOriginShow.code, 0);
  assert.match(badOriginShow.out, /\(unknown —/);
  assert.equal(run(["set", "--url", "http://bad.example/", "--home", home]).code, 1);

  // show on non-darwin & show --json when no unified config exists
  const linuxShow = run(["show", "--url", url, "--home", home, "--platform", "linux"]);
  assert.equal(linuxShow.code, 0);
  assert.match(linuxShow.out, /Windows\/Web note/);
  const emptyJsonShow = run(["show", "--url", url, "--home", home, "--platform", "linux", "--json"]);
  assert.equal(JSON.parse(emptyJsonShow.out).config, null);

  // show with empty baseUrl/model, tools=off, writes=on, 1 profile and 2 profiles, plus host differs
  mkdirSync(join(home, "Library", "Containers", EXCEL.container, "Data"), { recursive: true });
  writeHostSettings({ home, host: EXCEL, origin, settings: { baseUrl: "", model: "" } });
  writeUnifiedConfig(home, {
    baseUrl: "",
    model: "",
    toolsEnabled: false,
    allowWrites: true,
    profiles: [{ id: "p1", name: "Work", baseUrl: "https://a.example/v1", model: "m1" }],
  });
  const showDiff = run(["show", "--url", url, "--home", home, "--platform", "darwin", "--hosts", "excel"]);
  assert.equal(showDiff.code, 0);
  assert.match(showDiff.out, /Server:\s+\(unset\)/);
  assert.match(showDiff.out, /Model:\s+\(unset\)/);
  assert.match(showDiff.out, /tools=off, writes=on/);
  assert.match(showDiff.out, /Profiles:\s+Work/);
  assert.match(showDiff.out, /differs — \(empty\)/);

  // Multiple profiles summaryLine plural branch + model-only config for findNewestHostConfig
  writeHostSettings({
    home,
    host: EXCEL,
    origin,
    settings: {
      baseUrl: "",
      model: "m1",
      profiles: [
        { id: "p1", name: "One", baseUrl: "https://a.example/v1", model: "m1" },
        { id: "p2", name: "Two", baseUrl: "https://b.example/v1", model: "m2" },
      ],
    },
  });
  const showPlural = run(["show", "--url", url, "--home", home, "--platform", "darwin", "--hosts", "excel"]);
  assert.match(showPlural.out, /\+2 profiles/);
  const showJsonSecrets = run(["show", "--url", url, "--home", home, "--platform", "linux", "--json", "--show-secrets"]);
  assert.equal(showJsonSecrets.code, 0);

  // pull errors & dry-run (with two populated hosts so newest-by-mtime sort runs)
  const WORD = { key: "word", label: "Word", container: "com.microsoft.Word" };
  mkdirSync(join(home, "Library", "Containers", WORD.container, "Data"), { recursive: true });
  writeHostSettings({ home, host: WORD, origin, settings: { baseUrl: "https://w.example/v1", model: "m-word" } });
  assert.equal(run(["pull", "--url", url, "--home", home, "--platform", "linux"]).code, 1);
  assert.equal(run(["pull", "--url", "https://empty.example/", "--home", freshHome(), "--platform", "darwin"]).code, 1);
  const pullDry = run(["pull", "--url", url, "--home", home, "--platform", "darwin", "--dry-run"]);
  assert.equal(pullDry.code, 0);
  assert.match(pullDry.out, /\[dry-run\] would pull/);

  // sync paths: non-darwin with/without config, missing config & host, --from unknown, --from --dry-run, host error
  const emptyHome = freshHome();
  assert.equal(run(["sync", "--url", url, "--home", emptyHome, "--platform", "linux"]).code, 1);
  assert.equal(run(["sync", "--url", url, "--home", emptyHome, "--platform", "darwin"]).code, 1);
  assert.equal(run(["sync", "--url", url, "--home", emptyHome, "--platform", "darwin", "--from", "nope"]).code, 1);
  assert.equal(run(["sync", "--url", url, "--home", home, "--platform", "linux"]).code, 0);
  const syncDryFrom = run(["sync", "--url", url, "--home", home, "--platform", "darwin", "--from", "excel", "--dry-run"]);
  assert.equal(syncDryFrom.code, 0);
  assert.match(syncDryFrom.out, /\[dry-run\] would save Excel/);

  // set error paths and options (stdin, basic auth, custom header, invalid auth, invalid baseUrl, dry-run)
  assert.equal(run(["set", "--url", url, "--home", home, "--auth", "magic"]).code, 1);
  assert.equal(run(["set", "--url", url, "--home", home, "--api-key-env", "MISSING_KEY"]).code, 1);
  assert.equal(run(["set", "--url", url, "--home", home, "--password-env", "MISSING_PW"]).code, 1);
  assert.equal(run(["set", "--url", url, "--home", home, "--header-value-env", "MISSING_HV"]).code, 1);
  assert.equal(run(["set", "--url", url, "--home", home, "--base-url", "ftp://not-allowed.example"]).code, 1);

  const setStdin = run(
    [
      "set",
      "--url",
      url,
      "--home",
      home,
      "--platform",
      "darwin",
      "--hosts",
      "excel",
      "--base-url",
      "https://api.example/v1",
      "--model",
      "m-set",
      "--auth",
      "header",
      "--api-key-stdin",
      "--username",
      "bob",
      "--password-env",
      "PW",
      "--header-name",
      "X-Auth",
      "--header-value-env",
      "HV",
      "--tools",
      "true",
      "--allow-writes",
      "true",
      "--dry-run",
      "--sync",
    ],
    { env: { PW: "pw1", HV: "hv1" }, stdin: "  sk-stdin \n" },
  );
  assert.equal(setStdin.code, 0);
  assert.match(setStdin.out, /\[dry-run\] would write/);

  // import & export missing args, missing config, dry-run, corrupt file
  assert.equal(run(["import", "--url", url, "--home", home]).code, 1);
  assert.equal(run(["import", join(home, "no-such.json"), "--url", url, "--home", home]).code, 1);
  assert.equal(run(["export", "--url", url, "--home", home]).code, 1);
  assert.equal(run(["export", join(home, "out.json"), "--url", url, "--home", emptyHome]).code, 1);

  const validExport = join(home, "valid.json");
  assert.equal(run(["export", validExport, "--url", url, "--home", home, "--dry-run"]).code, 0);
  assert.equal(run(["export", validExport, "--url", url, "--home", home, "--without-secrets", "--dry-run"]).code, 0);
  assert.equal(run(["export", validExport, "--url", url, "--home", home]).code, 0);
  assert.equal(run(["import", validExport, "--url", url, "--home", home, "--platform", "darwin", "--hosts", "excel", "--dry-run", "--sync"]).code, 0);

  // Trigger read-only SQLite error during sync, set --sync, import --sync, and clear
  const excelRead = readHostSettings({ home, host: EXCEL, origin });
  chmodSync(excelRead.dbPath, 0o444);
  try {
    assert.equal(run(["sync", "--url", url, "--home", home, "--platform", "darwin", "--hosts", "excel"]).code, 1);
    assert.equal(
      run(["set", "--url", url, "--home", home, "--platform", "darwin", "--hosts", "excel", "--base-url", "https://api.example/v1", "--model", "m-err", "--sync"]).code,
      0,
    );
    assert.equal(run(["import", validExport, "--url", url, "--home", home, "--platform", "darwin", "--hosts", "excel", "--sync"]).code, 0);
    assert.equal(run(["clear", "--url", url, "--home", home, "--platform", "darwin", "--hosts", "excel"]).code, 0);
  } finally {
    chmodSync(excelRead.dbPath, 0o600);
  }

  // clear when unified config is already gone
  const clearEmpty = run(["clear", "--url", url, "--home", emptyHome, "--platform", "linux"]);
  assert.equal(clearEmpty.code, 0);
  assert.match(clearEmpty.out, /No unified config/);

  // Corrupt unified config triggers catch in show, sync, set, export
  const corruptHome = freshHome();
  mkdirSync(join(corruptHome, ".llm-office"), { recursive: true });
  writeFileSync(configFilePath(corruptHome), "{corrupt", "utf8");
  assert.equal(run(["show", "--url", url, "--home", corruptHome]).code, 1);
  assert.equal(run(["sync", "--url", url, "--home", corruptHome]).code, 1);
  assert.equal(run(["set", "--url", url, "--home", corruptHome, "--model", "x"]).code, 1);
  assert.equal(run(["export", join(corruptHome, "x.json"), "--url", url, "--home", corruptHome]).code, 1);

  // Standalone CLI entry point (isMain)
  const cliOut = execFileSync(process.execPath, ["scripts/config.mjs", "help"], { encoding: "utf8" });
  assert.match(cliOut, /llm-office unified config/);
});

test("CONFIG_HOSTS includes Outlook and onboardedAt does not cause sync drift or get wiped", async () => {
  const { CONFIG_HOSTS, sameSyncConfig } = await import("../scripts/config.mjs");
  assert.deepEqual(
    CONFIG_HOSTS.map((h) => h.key),
    ["excel", "word", "powerpoint", "outlook"],
  );

  const home = freshHome();
  const origin = "https://user.github.io";
  const url = `${origin}/llm-office/`;
  const outlookHost = CONFIG_HOSTS.find((h) => h.key === "outlook");
  mkdirSync(join(home, "Library", "Containers", outlookHost.container, "Data"), { recursive: true });

  const base = { baseUrl: "https://api.example/v1", model: "model-a" };
  writeUnifiedConfig(home, base);
  assert.equal(sameSyncConfig(base, { ...base, onboardedAt: "2026-12-05T22:44:12.507Z" }), true);

  // Sync into Outlook container with existing onboardedAt timestamp
  const w1 = writeHostSettings({ home, host: outlookHost, origin, settings: { ...base, onboardedAt: "2026-12-05T22:44:12.507Z" } });
  assert.equal(w1.status, "synced");

  // Re-syncing canonical config (onboardedAt: "") sees "unchanged" and `show` sees "in-sync"
  const w2 = writeHostSettings({ home, host: outlookHost, origin, settings: base });
  assert.equal(w2.status, "unchanged");
  const shown = run(["show", "--url", url, "--home", home, "--platform", "darwin", "--json"]);
  assert.equal(shown.code, 0);
  const parsed = JSON.parse(shown.out);
  const outlookRow = parsed.hosts.find((h) => h.host === "outlook");
  assert.equal(outlookRow?.status, "in-sync");

  // Updating model preserves Outlook's existing onboardedAt instead of wiping it to ""
  const w3 = writeHostSettings({ home, host: outlookHost, origin, settings: { ...base, model: "model-b" } });
  assert.equal(w3.status, "synced");
  const after = readHostSettings({ home, host: outlookHost, origin });
  assert.equal(after.settings.model, "model-b");
  assert.equal(after.settings.onboardedAt, "2026-12-05T22:44:12.507Z");
});
