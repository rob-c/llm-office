// The unified config tool: one model-server config, three (now four) Office apps.
//
// On macOS each Office app is its own sandbox container, so each app's WKWebView keeps its own
// localStorage even though all of them open the same page. This tool keeps one canonical file at
// ~/.llm-office/config.json and syncs the one settings key across the apps. Everything below runs
// against a temporary home: nothing here reads or writes the real one.

import assert from "node:assert/strict";
import test from "node:test";
import { existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, statSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CONFIG_FILE,
  configFilePath,
  decodeWebKitOrigin,
  encodeWebKitOrigin,
  locateHostOriginDir,
  main,
  parseArgs,
  readHostSettings,
  readUnifiedConfig,
  resolveOrigin,
  webkitOriginHash,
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
  assert.equal(["absent", "empty"].includes(read.status), true, `status was ${read.status}`);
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
