#!/usr/bin/env node
// Unified single-config manager for llm-office across Excel, Word, and PowerPoint.
//
//   npm run config -- show
//   npm run config -- pull [--from excel|word|powerpoint]
//   npm run config -- sync [--from excel|word|powerpoint] [--hosts excel,word,powerpoint] [--dry-run]
//   npm run config -- set --base-url https://... --model ... [--api-key-env LLM_API_KEY] [--sync]
//   npm run config -- import ./llm-office-config.json [--sync]
//   npm run config -- export ./llm-office-config.json [--without-secrets]
//   npm run config -- clear [--hosts excel,word,powerpoint] [--dry-run]
//
// Why this exists:
//   On macOS, Excel, Word, and PowerPoint run in three separate App Sandbox containers
//   (~/Library/Containers/com.microsoft.<App>), so each app's WKWebView isolates its own
//   localStorage even though all three open the exact same llm-office URL.
//
//   This tool maintains one canonical config file at ~/.llm-office/config.json (chmod 0600)
//   and syncs the single `llm-office.settings.v1` key across all three Office apps' local
//   WebKit LocalStorage databases. Zero network calls, zero npm dependencies, zero daemons.

import { createHash, randomBytes } from "node:crypto";
import { chmodSync, existsSync, mkdirSync, readdirSync, readFileSync, rmSync, statSync, writeFileSync } from "node:fs";
import { homedir } from "node:os";
import { join, resolve } from "node:path";
import { DatabaseSync } from "node:sqlite";
import { fileURLToPath } from "node:url";
import {
  AUTH_KINDS,
  DEFAULTS,
  STORAGE_KEY,
  exportConfig,
  importConfig,
  normalise,
  redact,
  validate,
} from "../src/core/settings.js";
import { defaultPagesUrl, normalisePagesUrl } from "./manifest.mjs";
import { HOSTS, STATE_DIR, readState } from "./sideload.mjs";

export const CONFIG_FILE = "config.json";

const USAGE = `llm-office unified config — one model-server config shared across Excel, Word & PowerPoint.

  npm run config -- show [--show-secrets] [--json]
  npm run config -- pull [--from excel|word|powerpoint]
  npm run config -- sync [--from excel|word|powerpoint] [--hosts excel,word,powerpoint] [--dry-run]
  npm run config -- set  --base-url <url> --model <id> [--auth bearer|basic|header|none]
                         [--api-key-env VAR | --api-key-stdin] [--tools true|false]
                         [--allow-writes true|false] [--sync]
  npm run config -- import <file.json> [--sync]
  npm run config -- export <file.json> [--without-secrets]
  npm run config -- clear [--hosts excel,word,powerpoint] [--dry-run]
  npm run config -- help

Options:
  --url <pagesUrl>   Origin to sync (defaults to your sideloaded Pages URL).
  --hosts <list>     Comma-separated subset of excel,word,powerpoint (default: all three).
  --from <app>       Source Office app for pull / sync (excel, word, or powerpoint).
  --dry-run          Show what would be written without modifying any file.
  --home <dir>       Override home directory (used by automated tests).
  --platform <os>    Override platform (darwin, win32, linux).

The canonical config lives in ~/.llm-office/config.json (permissions 0600, owner-only).
Reload or reopen the llm-office task pane in running Office apps after syncing.`;

export function configFilePath(home = homedir()) {
  return join(home, STATE_DIR, CONFIG_FILE);
}

/** Resolve the origin (scheme://host[:port]) whose LocalStorage holds llm-office settings. */
export function resolveOrigin({ url = null, home = homedir(), env = process.env } = {}) {
  let raw = url;
  if (!raw) {
    const state = readState(home);
    if (state?.pagesUrl) raw = state.pagesUrl;
  }
  if (!raw) {
    // defaultPagesUrl answers null when nothing in this checkout, this environment or this git
    // remote names a Pages address — a fresh clone with no homepage is exactly that. Reading
    // `.url` off it turned `config show` on a new machine into "Cannot read properties of null".
    const discovered = defaultPagesUrl({ env });
    if (discovered?.url) raw = discovered.url;
  }
  if (!raw) {
    throw new Error("no Pages URL could be discovered: pass --url, set LLM_OFFICE_PAGES_URL, or run `npm run config -- pull` first");
  }
  const normalised = normalisePagesUrl(raw);
  return new URL(normalised).origin;
}

// ─────────────────────────────────────────────────────── WebKit LocalStorage format

/**
 * Encode one origin into WebKit's binary OriginStorageManager `origin` record:
 *   [uint32LE schemeLen][uint8 1][scheme latin1]
 *   [uint32LE hostLen][uint8 1][host latin1]
 *   [uint8 hasPort][optional uint16LE port]
 * Repeated twice (topOrigin + clientOrigin).
 */
function encodeSingleOrigin(originUrl) {
  const parsed = new URL(originUrl);
  const scheme = parsed.protocol.replace(/:$/, "");
  const host = parsed.hostname;
  const hasPort = parsed.port !== "";
  const schemeBuf = Buffer.from(scheme, "latin1");
  const hostBuf = Buffer.from(host, "latin1");
  const out = Buffer.alloc(4 + 1 + schemeBuf.length + 4 + 1 + hostBuf.length + 1 + (hasPort ? 2 : 0));
  let offset = 0;
  out.writeUInt32LE(schemeBuf.length, offset);
  offset += 4;
  out.writeUInt8(1, offset);
  offset += 1;
  schemeBuf.copy(out, offset);
  offset += schemeBuf.length;
  out.writeUInt32LE(hostBuf.length, offset);
  offset += 4;
  out.writeUInt8(1, offset);
  offset += 1;
  hostBuf.copy(out, offset);
  offset += hostBuf.length;
  if (hasPort) {
    out.writeUInt8(1, offset);
    offset += 1;
    out.writeUInt16LE(Number(parsed.port), offset);
  } else {
    out.writeUInt8(0, offset);
  }
  return out;
}

export function encodeWebKitOrigin(originUrl) {
  const one = encodeSingleOrigin(originUrl);
  return Buffer.concat([one, one]);
}

function readWebKitString(buf, offset) {
  if (offset + 5 > buf.length) return null;
  const len = buf.readUInt32LE(offset);
  const is8Bit = buf.readUInt8(offset + 4) === 1;
  const byteLen = is8Bit ? len : len * 2;
  if (offset + 5 + byteLen > buf.length) return null;
  const slice = buf.subarray(offset + 5, offset + 5 + byteLen);
  return { text: slice.toString(is8Bit ? "latin1" : "utf16le"), next: offset + 5 + byteLen };
}

export function decodeWebKitOrigin(buf) {
  if (!Buffer.isBuffer(buf) || buf.length < 12) return null;
  const scheme = readWebKitString(buf, 0);
  if (!scheme) return null;
  const host = readWebKitString(buf, scheme.next);
  if (!host || host.next >= buf.length) return null;
  const hasPort = buf.readUInt8(host.next);
  let port = null;
  if (hasPort === 1) {
    if (host.next + 3 > buf.length) return null;
    port = buf.readUInt16LE(host.next + 1);
  }
  const origin = `${scheme.text}://${host.text}${port ? `:${port}` : ""}`;
  return { scheme: scheme.text, host: host.text, port, origin };
}

/** WebKit's salted origin directory name: base64url(SHA-256(origin + salt)). */
export function webkitOriginHash(origin, saltBuf) {
  return createHash("sha256").update(origin, "utf8").update(saltBuf).digest("base64url");
}

function hostContainerDataDir(home, host) {
  return join(home, "Library", "Containers", host.container, "Data");
}

function hostDefaultWebsiteDataDir(home, host) {
  return join(hostContainerDataDir(home, host), "Library", "WebKit", "WebsiteData", "Default");
}

/** Locate (and optionally create) a macOS Office host's WebKit origin directory for `origin`. */
export function locateHostOriginDir({ home, host, origin, create = false }) {
  const defaultDir = hostDefaultWebsiteDataDir(home, host);
  if (existsSync(defaultDir)) {
    for (const d1 of readdirSync(defaultDir, { withFileTypes: true })) {
      if (!d1.isDirectory()) continue;
      const level1 = join(defaultDir, d1.name);
      for (const d2 of readdirSync(level1, { withFileTypes: true })) {
        if (!d2.isDirectory()) continue;
        const candidate = join(level1, d2.name);
        const originFile = join(candidate, "origin");
        if (!existsSync(originFile)) continue;
        try {
          const decoded = decodeWebKitOrigin(readFileSync(originFile));
          if (decoded?.origin === origin) return candidate;
        } catch {
          /* ignore unreadable origin files */
        }
      }
    }
  }

  const saltPath = join(defaultDir, "salt");
  if (existsSync(saltPath)) {
    const salt = readFileSync(saltPath);
    const hash = webkitOriginHash(origin, salt);
    const dir = join(defaultDir, hash, hash);
    if (create) {
      mkdirSync(join(dir, "LocalStorage"), { recursive: true });
      if (!existsSync(join(dir, "origin"))) writeFileSync(join(dir, "origin"), encodeWebKitOrigin(origin));
    }
    return dir;
  }

  if (!create) return null;
  mkdirSync(defaultDir, { recursive: true });
  const salt = randomBytes(8);
  writeFileSync(saltPath, salt);
  const hash = webkitOriginHash(origin, salt);
  const dir = join(defaultDir, hash, hash);
  mkdirSync(join(dir, "LocalStorage"), { recursive: true });
  writeFileSync(join(dir, "origin"), encodeWebKitOrigin(origin));
  return dir;
}

/** Read `llm-office.settings.v1` from a macOS Office host's WKWebView LocalStorage SQLite DB. */
export function readHostSettings({ home, host, origin }) {
  if (!existsSync(hostContainerDataDir(home, host))) {
    return { status: "missing-container", settings: null, mtimeMs: 0, dbPath: null };
  }
  const dir = locateHostOriginDir({ home, host, origin, create: false });
  if (!dir) return { status: "absent", settings: null, mtimeMs: 0, dbPath: null };
  const dbPath = join(dir, "LocalStorage", "localstorage.sqlite3");
  if (!existsSync(dbPath)) return { status: "absent", settings: null, mtimeMs: 0, dbPath };

  let db;
  try {
    db = new DatabaseSync(dbPath, { readOnly: true });
    const row = db.prepare("SELECT value FROM ItemTable WHERE key = ?").get(STORAGE_KEY);
    if (!row || !row.value) return { status: "absent", settings: null, mtimeMs: 0, dbPath };
    const text = Buffer.from(row.value).toString("utf16le");
    const settings = normalise(JSON.parse(text));
    const walPath = `${dbPath}-wal`;
    const mtimeMs = Math.max(
      statSync(dbPath).mtimeMs,
      existsSync(walPath) ? statSync(walPath).mtimeMs : 0,
    );
    return { status: "present", settings, mtimeMs, dbPath };
  } catch (err) {
    return { status: "error", error: err?.message ?? String(err), settings: null, mtimeMs: 0, dbPath };
  } finally {
    try {
      db?.close();
    } catch {
      /* ignore */
    }
  }
}

/** Write `llm-office.settings.v1` into a macOS Office host's WKWebView LocalStorage SQLite DB. */
export function writeHostSettings({ home, host, origin, settings, dryRun = false }) {
  if (!existsSync(hostContainerDataDir(home, host))) {
    return { status: "missing-container", dbPath: null };
  }
  const clean = normalise(settings);
  const existing = readHostSettings({ home, host, origin });
  if (existing.status === "present" && JSON.stringify(existing.settings) === JSON.stringify(clean)) {
    return { status: "unchanged", dbPath: existing.dbPath };
  }
  if (dryRun) {
    const dir = locateHostOriginDir({ home, host, origin, create: false });
    return { status: "would-sync", dbPath: dir ? join(dir, "LocalStorage", "localstorage.sqlite3") : join(hostDefaultWebsiteDataDir(home, host), "<origin>", "LocalStorage", "localstorage.sqlite3") };
  }
  const dir = locateHostOriginDir({ home, host, origin, create: true });
  const dbPath = join(dir, "LocalStorage", "localstorage.sqlite3");
  let db;
  try {
    db = new DatabaseSync(dbPath);
    db.exec("PRAGMA busy_timeout = 3000;");
    db.exec("CREATE TABLE IF NOT EXISTS ItemTable (key TEXT UNIQUE ON CONFLICT REPLACE, value BLOB NOT NULL ON CONFLICT FAIL);");
    const blob = Buffer.from(JSON.stringify(clean), "utf16le");
    db.prepare("INSERT OR REPLACE INTO ItemTable (key, value) VALUES (?, ?)").run(STORAGE_KEY, blob);
    try {
      db.exec("PRAGMA wal_checkpoint(TRUNCATE);");
    } catch {
      /* non-WAL database: nothing to checkpoint */
    }
    return { status: "synced", dbPath };
  } catch (err) {
    const msg = err?.message ?? String(err);
    if (/locked|busy/i.test(msg)) return { status: "locked", error: msg, dbPath };
    return { status: "error", error: msg, dbPath };
  } finally {
    try {
      db?.close();
    } catch {
      /* ignore */
    }
  }
}

/** Delete `llm-office.settings.v1` from a macOS Office host's WKWebView LocalStorage SQLite DB. */
export function deleteHostSettings({ home, host, origin, dryRun = false }) {
  const existing = readHostSettings({ home, host, origin });
  if (existing.status === "missing-container") return { status: "missing-container", dbPath: null };
  if (existing.status !== "present") return { status: "absent", dbPath: existing.dbPath };
  if (dryRun) return { status: "would-clear", dbPath: existing.dbPath };
  let db;
  try {
    db = new DatabaseSync(existing.dbPath);
    db.exec("PRAGMA busy_timeout = 3000;");
    db.prepare("DELETE FROM ItemTable WHERE key = ?").run(STORAGE_KEY);
    try {
      db.exec("PRAGMA wal_checkpoint(TRUNCATE);");
    } catch {
      /* ignore */
    }
    return { status: "cleared", dbPath: existing.dbPath };
  } catch (err) {
    return { status: "error", error: err?.message ?? String(err), dbPath: existing.dbPath };
  } finally {
    try {
      db?.close();
    } catch {
      /* ignore */
    }
  }
}

// ─────────────────────────────────────────────────────── Canonical ~/.llm-office/config.json

export function readUnifiedConfig(home = homedir()) {
  const file = configFilePath(home);
  if (!existsSync(file)) return null;
  return importConfig(readFileSync(file, "utf8"));
}

export function writeUnifiedConfig(home = homedir(), settings, { dryRun = false } = {}) {
  const file = configFilePath(home);
  const clean = normalise(settings);
  if (dryRun) return { path: file, settings: clean, written: false };
  const dir = join(home, STATE_DIR);
  mkdirSync(dir, { recursive: true, mode: 0o700 });
  writeFileSync(file, exportConfig(clean, { includeSecrets: true }), { encoding: "utf8", mode: 0o600 });
  try {
    chmodSync(file, 0o600);
  } catch {
    /* Windows ignores POSIX chmod */
  }
  return { path: file, settings: clean, written: true };
}

// ─────────────────────────────────────────────────────── CLI argument parsing

export function parseArgs(argv) {
  const args = {
    command: null,
    targetFile: null,
    url: null,
    hosts: null,
    from: null,
    home: null,
    platform: null,
    dryRun: false,
    sync: false,
    json: false,
    showSecrets: false,
    withoutSecrets: false,
    help: false,
    set: {},
    problems: [],
  };
  const positional = [];
  for (let i = 0; i < argv.length; i += 1) {
    const raw = String(argv[i]);
    const eq = raw.startsWith("--") ? raw.indexOf("=") : -1;
    const name = eq > 0 ? raw.slice(0, eq) : raw;
    const inline = eq > 0 ? raw.slice(eq + 1) : null;
    const value = () => {
      if (inline !== null) return inline;
      if (i + 1 >= argv.length || String(argv[i + 1]).startsWith("--")) {
        args.problems.push(`${name} needs a value`);
        return "";
      }
      i += 1;
      return String(argv[i]);
    };
    switch (name) {
      case "--url":
        args.url = value();
        break;
      case "--hosts":
        args.hosts = value().split(",").map((s) => s.trim().toLowerCase()).filter(Boolean);
        break;
      case "--from":
        args.from = value().trim().toLowerCase();
        break;
      case "--home":
        args.home = value();
        break;
      case "--platform":
        args.platform = value();
        break;
      case "--dry-run":
        args.dryRun = true;
        break;
      case "--sync":
        args.sync = true;
        break;
      case "--json":
        args.json = true;
        break;
      case "--show-secrets":
        args.showSecrets = true;
        break;
      case "--without-secrets":
        args.withoutSecrets = true;
        break;
      case "--base-url":
        args.set.baseUrl = value();
        break;
      case "--model":
        args.set.model = value();
        break;
      case "--auth":
        args.set.authKind = value().toLowerCase();
        break;
      case "--api-key-env":
        args.set.apiKeyEnv = value();
        break;
      case "--api-key-stdin":
        args.set.apiKeyStdin = true;
        break;
      case "--username":
        args.set.username = value();
        break;
      case "--password-env":
        args.set.passwordEnv = value();
        break;
      case "--header-name":
        args.set.headerName = value();
        break;
      case "--header-value-env":
        args.set.headerValueEnv = value();
        break;
      case "--tools":
        args.set.toolsEnabled = value().toLowerCase() !== "false";
        break;
      case "--allow-writes":
        args.set.allowWrites = value().toLowerCase() === "true";
        break;
      case "-h":
      case "--help":
        args.help = true;
        break;
      default:
        if (name.startsWith("-")) args.problems.push(`unknown option: ${name}`);
        else positional.push(raw);
    }
  }
  args.command = positional[0] ? positional[0].toLowerCase() : "show";
  args.targetFile = positional[1] ?? null;
  return args;
}

const OUTLOOK_HOST = { key: "outlook", label: "Outlook", container: "com.microsoft.Outlook" };
const ALL_HOSTS = [...HOSTS, OUTLOOK_HOST];

function selectHosts(requested) {
  if (!requested) return HOSTS;
  const out = [];
  for (const key of requested) {
    const hit = ALL_HOSTS.find((h) => h.key === key);
    if (!hit) throw new Error(`unknown host “${key}” (expected excel, word, powerpoint, or outlook)`);
    if (!out.includes(hit)) out.push(hit);
  }
  return out;
}

function summaryLine(settings) {
  const s = normalise(settings);
  const parts = [];
  if (s.model) parts.push(s.model);
  if (s.baseUrl) parts.push(`@ ${s.baseUrl}`);
  if (s.profiles.length) parts.push(`+${s.profiles.length} profile${s.profiles.length === 1 ? "" : "s"}`);
  return parts.join(" ") || "(empty)";
}

function findNewestHostConfig({ home, origin, fromKey }) {
  if (fromKey) {
    const host = HOSTS.find((h) => h.key === fromKey);
    if (!host) throw new Error(`unknown host “${fromKey}” (expected excel, word, or powerpoint)`);
    const read = readHostSettings({ home, host, origin });
    if (read.status !== "present") {
      throw new Error(`${host.label} has no saved llm-office settings for ${origin} (${read.status}).`);
    }
    return { host, ...read };
  }
  const found = HOSTS.map((host) => ({ host, ...readHostSettings({ home, host, origin }) }))
    .filter((entry) => entry.status === "present" && (entry.settings.baseUrl || entry.settings.model))
    .sort((a, b) => b.mtimeMs - a.mtimeMs);
  return found[0] ?? null;
}

// ─────────────────────────────────────────────────────── CLI entry point

export function main(argv, { out = process.stdout, err = process.stderr, env = process.env, stdin = null } = {}) {
  const say = (line = "") => out.write(`${line}\n`);
  const fail = (line) => {
    err.write(`error: ${line}\n`);
    return 1;
  };

  const args = parseArgs(argv);
  if (args.help || args.command === "help") {
    say(USAGE);
    return 0;
  }
  if (args.problems.length) return fail(args.problems.join("; "));

  const home = args.home ? resolve(args.home) : homedir();
  const platform = args.platform || process.platform;
  let hosts;
  let origin = null;
  // `show` and `path` answer questions about this machine, so an address it cannot discover is
  // a line of the answer rather than a reason to fail: the config file is still where it is.
  let originProblem = null;
  try {
    hosts = selectHosts(args.hosts);
  } catch (e) {
    return fail(e.message);
  }
  try {
    origin = resolveOrigin({ url: args.url, home, env });
  } catch (e) {
    // A machine that cannot name a Pages address can still say where its config file is, so
    // `show` and `path` answer with the question mark; anything that writes stops here.
    if (args.command !== "show" && args.command !== "path") return fail(e.message);
    originProblem = e.message;
  }

  const file = configFilePath(home);

  if (args.command === "show") {
    let unified = null;
    try {
      unified = readUnifiedConfig(home);
    } catch (e) {
      return fail(`cannot read ${file}: ${e.message}`);
    }
    const hostStates = platform === "darwin" && origin
      ? hosts.map((host) => {
          const read = readHostSettings({ home, host, origin });
          let sync = read.status;
          if (read.status === "present" && unified) {
            sync = JSON.stringify(read.settings) === JSON.stringify(unified) ? "in-sync" : "differs";
          }
          return { host: host.key, label: host.label, status: sync, summary: read.settings ? summaryLine(read.settings) : null };
        })
      : [];

    if (args.json) {
      const shown = unified ? (args.showSecrets ? unified : redact(unified)) : null;
      say(JSON.stringify({ configFile: file, origin, config: shown, hosts: hostStates }, null, 2));
      return 0;
    }

    say(`Unified config: ${file}`);
    say(`Origin:         ${origin ?? `(unknown — ${originProblem})`}`);
    if (!unified) {
      say("Config:         (not created yet — run `npm run config -- pull` or `npm run config -- sync`)");
    } else {
      const shown = args.showSecrets ? unified : redact(unified);
      say(`Server:         ${shown.baseUrl || "(unset)"}`);
      say(`Model:          ${shown.model || "(unset)"}`);
      say(`Auth:           ${shown.authKind}${shown.apiKey ? ` (key ${shown.apiKey})` : ""}`);
      say(`Permissions:    tools=${shown.toolsEnabled ? "on" : "off"}, writes=${shown.allowWrites ? "on" : "off"}`);
      say(`Profiles:       ${shown.profiles.length ? shown.profiles.map((p) => p.name).join(", ") : "(none)"}`);
    }
    if (platform === "darwin") {
      say("");
      for (const h of hostStates) {
        const detail = h.summary ? ` — ${h.summary}` : "";
        say(`  ${h.label.padEnd(11)} ${h.status}${detail}`);
      }
    } else {
      say("\nWindows/Web note: Office on Windows shares one WebView2 profile across Excel, Word & PowerPoint; use Export/Import JSON in Settings to move config between machines.");
    }
    return 0;
  }

  if (args.command === "pull") {
    if (platform !== "darwin") {
      return fail("pull reads macOS Office WKWebView stores; on this platform use Export JSON in the pane and `npm run config -- import <file>`.");
    }
    let picked;
    try {
      picked = findNewestHostConfig({ home, origin, fromKey: args.from });
    } catch (e) {
      return fail(e.message);
    }
    if (!picked) {
      return fail(`no Excel, Word, or PowerPoint config found for ${origin}. Configure llm-office in one app first, or use \`npm run config -- set\`.`);
    }
    if (args.dryRun) {
      say(`[dry-run] would pull from ${picked.host.label} (${summaryLine(picked.settings)}) -> ${file}`);
      return 0;
    }
    writeUnifiedConfig(home, picked.settings);
    say(`Pulled from ${picked.host.label} -> ${file}`);
    say(`  ${summaryLine(picked.settings)}`);
    return 0;
  }

  if (args.command === "sync") {
    let unified = null;
    try {
      unified = readUnifiedConfig(home);
    } catch (e) {
      return fail(`cannot read ${file}: ${e.message}`);
    }
    if (platform === "darwin" && (args.from || !unified)) {
      let picked;
      try {
        picked = findNewestHostConfig({ home, origin, fromKey: args.from });
      } catch (e) {
        return fail(e.message);
      }
      if (!picked) {
        return fail(`no unified config at ${file} and no saved settings found in Excel, Word, or PowerPoint for ${origin}.`);
      }
      unified = picked.settings;
      if (args.dryRun) {
        say(`[dry-run] would save ${picked.host.label} config -> ${file}`);
      } else {
        writeUnifiedConfig(home, unified);
        say(`Unified config saved from ${picked.host.label} -> ${file}`);
      }
    }
    if (!unified) return fail(`no config at ${file}; run \`npm run config -- set ...\` or \`import <file>\` first.`);
    if (platform !== "darwin") {
      say(`Unified config ready at ${file} (${summaryLine(unified)}).`);
      say("On Windows/Web, Office apps already share one browser profile; use Settings -> Import JSON if needed.");
      return 0;
    }

    say(`Syncing ${summaryLine(unified)} (${origin}):`);
    let hadError = false;
    let changed = 0;
    for (const host of hosts) {
      const res = writeHostSettings({ home, host, origin, settings: unified, dryRun: args.dryRun });
      if (res.status === "synced" || res.status === "would-sync") changed += 1;
      if (res.status === "error" || res.status === "locked") hadError = true;
      const extra = res.error ? ` (${res.error})` : "";
      say(`  ${host.label.padEnd(11)} ${res.status}${extra}`);
    }
    if (changed > 0 && !args.dryRun) {
      say("\nDone. If Excel, Word, or PowerPoint is currently open, close and reopen the llm-office task pane (or restart the app) so it reloads the synced config.");
    }
    return hadError ? 1 : 0;
  }

  if (args.command === "set") {
    let base = { ...DEFAULTS };
    try {
      base = readUnifiedConfig(home) ?? { ...DEFAULTS };
    } catch (e) {
      return fail(`cannot read ${file}: ${e.message}`);
    }
    const next = { ...base };
    if (args.set.baseUrl !== undefined) next.baseUrl = args.set.baseUrl;
    if (args.set.model !== undefined) next.model = args.set.model;
    if (args.set.authKind !== undefined) {
      if (!AUTH_KINDS.includes(args.set.authKind)) return fail(`--auth must be one of ${AUTH_KINDS.join(", ")}`);
      next.authKind = args.set.authKind;
    }
    if (args.set.apiKeyEnv !== undefined) {
      const v = env[args.set.apiKeyEnv];
      if (!v) return fail(`environment variable ${args.set.apiKeyEnv} is empty or unset`);
      next.apiKey = v;
    }
    if (args.set.apiKeyStdin) {
      const raw = stdin !== null ? stdin : readFileSync(0, "utf8");
      next.apiKey = String(raw).trim();
    }
    if (args.set.username !== undefined) next.username = args.set.username;
    if (args.set.passwordEnv !== undefined) {
      const v = env[args.set.passwordEnv];
      if (!v) return fail(`environment variable ${args.set.passwordEnv} is empty or unset`);
      next.password = v;
    }
    if (args.set.headerName !== undefined) next.headerName = args.set.headerName;
    if (args.set.headerValueEnv !== undefined) {
      const v = env[args.set.headerValueEnv];
      if (!v) return fail(`environment variable ${args.set.headerValueEnv} is empty or unset`);
      next.headerValue = v;
    }
    if (args.set.toolsEnabled !== undefined) next.toolsEnabled = args.set.toolsEnabled;
    if (args.set.allowWrites !== undefined) next.allowWrites = args.set.allowWrites;

    const check = validate(next);
    if (!check.ok) {
      return fail(Object.values(check.errors).join("; "));
    }
    if (args.dryRun) {
      say(`[dry-run] would write ${file} (${summaryLine(check.settings)})`);
    } else {
      writeUnifiedConfig(home, check.settings);
      say(`Saved unified config -> ${file}`);
      say(`  ${summaryLine(check.settings)}`);
    }
    if (args.sync && platform === "darwin") {
      for (const host of hosts) {
        const res = writeHostSettings({ home, host, origin, settings: check.settings, dryRun: args.dryRun });
        say(`  ${host.label.padEnd(11)} ${res.status}${res.error ? ` (${res.error})` : ""}`);
      }
    }
    return 0;
  }

  if (args.command === "import") {
    if (!args.targetFile) return fail("import needs a JSON file path");
    let imported;
    try {
      const existing = readUnifiedConfig(home);
      imported = importConfig(readFileSync(resolve(args.targetFile), "utf8"), existing);
    } catch (e) {
      return fail(e.message);
    }
    if (args.dryRun) {
      say(`[dry-run] would import ${args.targetFile} -> ${file} (${summaryLine(imported)})`);
    } else {
      writeUnifiedConfig(home, imported);
      say(`Imported ${args.targetFile} -> ${file} (${summaryLine(imported)})`);
    }
    if (args.sync && platform === "darwin") {
      for (const host of hosts) {
        const res = writeHostSettings({ home, host, origin, settings: imported, dryRun: args.dryRun });
        say(`  ${host.label.padEnd(11)} ${res.status}${res.error ? ` (${res.error})` : ""}`);
      }
    }
    return 0;
  }

  if (args.command === "export") {
    if (!args.targetFile) return fail("export needs an output JSON file path");
    let unified;
    try {
      unified = readUnifiedConfig(home);
    } catch (e) {
      return fail(e.message);
    }
    if (!unified) return fail(`no config at ${file}; run \`npm run config -- pull\` first.`);
    const dest = resolve(args.targetFile);
    const body = exportConfig(unified, { includeSecrets: !args.withoutSecrets });
    if (args.dryRun) {
      say(`[dry-run] would write ${dest} (${args.withoutSecrets ? "without secrets" : "with secrets"})`);
      return 0;
    }
    writeFileSync(dest, body, { encoding: "utf8", mode: 0o600 });
    say(`Exported unified config -> ${dest}${args.withoutSecrets ? " (secrets omitted)" : ""}`);
    return 0;
  }

  if (args.command === "clear") {
    if (existsSync(file)) {
      if (args.dryRun) say(`[dry-run] would remove ${file}`);
      else {
        rmSync(file, { force: true });
        say(`Removed ${file}`);
      }
    } else {
      say(`No unified config at ${file}`);
    }
    if (platform === "darwin") {
      for (const host of hosts) {
        const res = deleteHostSettings({ home, host, origin, dryRun: args.dryRun });
        say(`  ${host.label.padEnd(11)} ${res.status}${res.error ? ` (${res.error})` : ""}`);
      }
    }
    return 0;
  }

  return fail(`unknown command “${args.command}” — run \`npm run config -- help\``);
}

const isMain = process.argv[1] && resolve(fileURLToPath(import.meta.url)) === resolve(process.argv[1]);
if (isMain) {
  process.exitCode = main(process.argv.slice(2));
}
