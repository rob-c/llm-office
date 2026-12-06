// Unified single-config export/import and macOS Excel/Word/PowerPoint WKWebView sync tests.
// Every CLI run uses a throwaway --home directory and never touches the real ~/Library/Containers.

import assert from "node:assert/strict";
import { chmodSync, existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, statSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import test from "node:test";
import {
  CONFIG_SCHEMA,
  exportConfig,
  importConfig,
  upsertProfile,
} from "../src/core/settings.js";
import {
  CONFIG_HOSTS,
  configFilePath,
  decodeWebKitOrigin,
  encodeWebKitOrigin,
  main,
  readHostSettings,
  readUnifiedConfig,
  webkitOriginHash,
} from "../scripts/config.mjs";
import { HOSTS } from "../scripts/sideload.mjs";

const PAGES_URL = "https://you.github.io/llm-office/";
const ORIGIN = "https://you.github.io";

const homes = [];
process.on("exit", () => {
  for (const h of homes) rmSync(h, { recursive: true, force: true });
});

function fakeHome(containers = CONFIG_HOSTS.map((h) => h.container)) {
  const home = mkdtempSync(join(tmpdir(), "llm-office-config-"));
  homes.push(home);
  for (const c of containers) {
    mkdirSync(join(home, "Library", "Containers", c, "Data", "Documents"), { recursive: true });
  }
  return home;
}

function runCli(argv, { env = {}, stdin = null } = {}) {
  const outLines = [];
  const errLines = [];
  const code = main(argv, {
    out: { write: (s) => outLines.push(s) },
    err: { write: (s) => errLines.push(s) },
    env,
    stdin,
  });
  return { code, out: outLines.join(""), err: errLines.join("") };
}

test("exportConfig and importConfig round-trip settings and profiles with optional secret stripping", () => {
  const base = upsertProfile(
    {
      baseUrl: "https://llm.example.test/v1",
      model: "qwen2.5:14b",
      authKind: "bearer",
      apiKey: "sk-super-secret-value",
      toolsEnabled: true,
      allowWrites: true,
    },
    "Primary GPU",
  );

  // Full export preserves secrets and profiles
  const fullJson = exportConfig(base, { includeSecrets: true });
  const parsed = JSON.parse(fullJson);
  assert.equal(parsed.schema, CONFIG_SCHEMA);
  assert.equal(parsed.secretsIncluded, true);
  assert.equal(parsed.apiKey, "sk-super-secret-value");
  assert.equal(importConfig(fullJson).apiKey, "sk-super-secret-value");
  assert.equal(importConfig(fullJson).profiles.length, 1);

  // Secret-free export strips keys everywhere, and import preserves existing matching origin keys
  const safeJson = exportConfig(base, { includeSecrets: false });
  assert.ok(!safeJson.includes("sk-super-secret-value"));
  const importedFresh = importConfig(safeJson);
  assert.equal(importedFresh.apiKey, "");
  assert.equal(importedFresh.profiles[0].apiKey, "");

  const mergedWithExisting = importConfig(safeJson, base);
  assert.equal(mergedWithExisting.apiKey, "sk-super-secret-value");
  assert.equal(mergedWithExisting.profiles[0].apiKey, "sk-super-secret-value");

  // Rejects bad JSON, wrong schema, and unrelated objects
  assert.throws(() => importConfig(""), /empty/i);
  assert.throws(() => importConfig("{bad"), /valid JSON/i);
  assert.throws(() => importConfig(JSON.stringify({ schema: "other.v9", model: "x" })), /Unsupported config schema/);
  assert.throws(() => importConfig(JSON.stringify({ hello: "world" })), /does not contain llm-office settings/);
});

test("WebKit binary origin encode/decode and salted hash work with and without explicit ports", () => {
  const noPort = encodeWebKitOrigin("https://you.github.io");
  const decNoPort = decodeWebKitOrigin(noPort);
  assert.deepEqual(decNoPort, { scheme: "https", host: "you.github.io", port: null, origin: "https://you.github.io" });

  const withPort = encodeWebKitOrigin("https://localhost:8443");
  const decWithPort = decodeWebKitOrigin(withPort);
  assert.deepEqual(decWithPort, { scheme: "https", host: "localhost", port: 8443, origin: "https://localhost:8443" });

  const salt = Buffer.from([1, 2, 3, 4, 5, 6, 7, 8]);
  const h1 = webkitOriginHash("https://you.github.io", salt);
  const h2 = webkitOriginHash("https://localhost:8443", salt);
  assert.notEqual(h1, h2);
  assert.match(h1, /^[A-Za-z0-9_-]{43}$/);
});

test("CLI set --sync writes 0600 unified config and syncs Excel, Word, and PowerPoint LocalStorage DBs", () => {
  const home = fakeHome();
  const res = runCli(
    [
      "set",
      "--home", home,
      "--platform", "darwin",
      "--url", PAGES_URL,
      "--base-url", "http://127.0.0.1:11434/v1",
      "--model", "qwen2.5:14b",
      "--auth", "bearer",
      "--api-key-env", "TEST_LLM_KEY",
      "--allow-writes", "true",
      "--sync",
    ],
    { env: { TEST_LLM_KEY: "sk-local-test-123" } },
  );
  assert.equal(res.code, 0, res.err || res.out);

  const file = configFilePath(home);
  assert.ok(existsSync(file), "unified config.json was created");
  if (process.platform !== "win32") {
    assert.equal(statSync(file).mode & 0o777, 0o600, "config.json is owner-only (0600)");
  }

  for (const host of HOSTS) {
    const read = readHostSettings({ home, host, origin: ORIGIN });
    assert.equal(read.status, "present", `${host.label} should have synced settings`);
    assert.equal(read.settings.baseUrl, "http://127.0.0.1:11434/v1");
    assert.equal(read.settings.model, "qwen2.5:14b");
    assert.equal(read.settings.apiKey, "sk-local-test-123");
    assert.equal(read.settings.allowWrites, true);
  }

  // show --json redacts secrets and reports all 4 hosts in-sync
  const show = runCli(["show", "--home", home, "--platform", "darwin", "--url", PAGES_URL, "--json"]);
  assert.equal(show.code, 0);
  assert.ok(!show.out.includes("sk-local-test-123"), "show must redact secrets by default");
  const parsed = JSON.parse(show.out);
  assert.deepEqual(parsed.hosts.map((h) => h.status), ["in-sync", "in-sync", "in-sync", "in-sync"]);

  // Re-syncing when already identical is a clean no-op ("unchanged")
  const again = runCli(["sync", "--home", home, "--platform", "darwin", "--url", PAGES_URL]);
  assert.equal(again.code, 0);
  assert.match(again.out, /Excel\s+unchanged/);
  assert.match(again.out, /Word\s+unchanged/);
  assert.match(again.out, /PowerPoint\s+unchanged/);
});

test("CLI pull, export, import, dry-run, and clear operate cleanly across all three apps", () => {
  const home = fakeHome();
  // Seed Excel only first
  assert.equal(
    runCli([
      "set", "--home", home, "--platform", "darwin", "--url", PAGES_URL,
      "--base-url", "https://api.example.test/v1", "--model", "llama-3.3-70b",
      "--auth", "none", "--hosts", "excel", "--sync",
    ]).code,
    0,
  );
  // Remove unified config so `sync` auto-pulls from Excel and fans out to Word & PowerPoint
  rmSync(configFilePath(home));
  assert.equal(readHostSettings({ home, host: HOSTS[1], origin: ORIGIN }).status, "absent");

  const dry = runCli(["sync", "--home", home, "--platform", "darwin", "--url", PAGES_URL, "--dry-run"]);
  assert.equal(dry.code, 0);
  assert.equal(existsSync(configFilePath(home)), false, "--dry-run must not write config.json");
  assert.equal(readHostSettings({ home, host: HOSTS[1], origin: ORIGIN }).status, "absent", "--dry-run must not touch Word");

  const synced = runCli(["sync", "--home", home, "--platform", "darwin", "--url", PAGES_URL]);
  assert.equal(synced.code, 0, synced.err || synced.out);
  assert.equal(readUnifiedConfig(home).model, "llama-3.3-70b");
  assert.equal(readHostSettings({ home, host: HOSTS[1], origin: ORIGIN }).settings.model, "llama-3.3-70b");
  assert.equal(readHostSettings({ home, host: HOSTS[2], origin: ORIGIN }).settings.model, "llama-3.3-70b");

  // Export & import round-trip
  const exportPath = join(home, "exported.json");
  assert.equal(runCli(["export", exportPath, "--home", home, "--without-secrets"]).code, 0);
  assert.equal(runCli(["clear", "--home", home, "--platform", "darwin", "--url", PAGES_URL]).code, 0);
  assert.equal(existsSync(configFilePath(home)), false);
  for (const host of HOSTS) {
    assert.equal(readHostSettings({ home, host, origin: ORIGIN }).status, "absent");
  }

  const imp = runCli(["import", exportPath, "--home", home, "--platform", "darwin", "--url", PAGES_URL, "--sync"]);
  assert.equal(imp.code, 0, imp.err || imp.out);
  assert.equal(readHostSettings({ home, host: HOSTS[0], origin: ORIGIN }).settings.model, "llama-3.3-70b");
});

test("scripts/config.mjs imports no networking modules", () => {
  const src = readFileSync(new URL("../scripts/config.mjs", import.meta.url), "utf8");
  assert.doesNotMatch(src, /node:(http|https|net|tls|dns|dgram)/);
  assert.doesNotMatch(src, /\.listen\s*\(/);
});
