#!/usr/bin/env node
// Global encrypted conversation history & changelog manager (~/.llm-office/history/).
//
//   npm run history -- list [--host excel|word|powerpoint] [--doc <docId>] [--json]
//   npm run history -- show <id> [--passphrase-env VAR] [--changelog-only] [--json]
//   npm run history -- import <file.json> [--passphrase-env VAR] [--reencrypt-passphrase-env VAR]
//   npm run history -- export <id> <out.json> [--passphrase-env VAR] [--out-passphrase-env VAR]
//   npm run history -- delete <id> [--dry-run]
//   npm run history -- clear [--dry-run]
//
// Every conversation + changelog is stored as one AES-256-GCM encrypted JSON file
// (`~/.llm-office/history/<id>.json`, mode 0600) using Node's built-in Web Crypto API
// (`crypto.subtle`) — zero external JS dependencies, zero network imports, and zero
// plaintext on disk so Spotlight/grep cannot index conversation content.

import { chmodSync, existsSync, mkdirSync, readdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { homedir } from "node:os";
import { join, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import {
  HISTORY_SCHEMA,
  decryptEnvelope,
  exportHistoryJson,
  formatChangelogMarkdown,
  importHistoryJson,
} from "../src/core/history.js";
import { STATE_DIR } from "./sideload.mjs";

export const HISTORY_DIR = "history";

const USAGE = `llm-office history — encrypted conversation & changelog archives in ~/.llm-office/history/.

  npm run history -- list   [--host excel|word|powerpoint] [--doc <docId>] [--json]
  npm run history -- show   <id> [--passphrase-env VAR] [--changelog-only] [--json]
  npm run history -- import <file.json> [--passphrase-env VAR] [--reencrypt-passphrase-env VAR]
  npm run history -- export <id> <out.json> [--passphrase-env VAR] [--out-passphrase-env VAR]
  npm run history -- delete <id> [--dry-run]
  npm run history -- clear  [--dry-run]
  npm run history -- help

Options:
  --home <dir>                    Override home directory (used by tests).
  --passphrase-env <VAR>          Read decryption passphrase from environment variable.
  --reencrypt-passphrase-env <V>  Re-encrypt imported archive with passphrase from env var.
  --out-passphrase-env <VAR>      Encrypt exported archive with passphrase from env var.
  --changelog-only                Print only the Markdown changelog in \`show\`.
  --dry-run                       Print planned actions without changing files.
  --json                          Machine-readable JSON output.

Files are stored in ~/.llm-office/history/<id>.json (chmod 0600) as AES-256-GCM envelopes.`;

export function historyDirPath(home = homedir()) {
  return join(home, STATE_DIR, HISTORY_DIR);
}

function safeId(id) {
  const s = String(id ?? "").trim();
  if (!/^[A-Za-z0-9._-]{3,120}$/.test(s)) {
    throw new Error(`invalid conversation id “${id}”`);
  }
  return s;
}

export function historyFilePath(home, id) {
  return join(historyDirPath(home), `${safeId(id)}.json`);
}

export function listEncryptedArchives(home = homedir()) {
  const dir = historyDirPath(home);
  if (!existsSync(dir)) return [];
  const items = [];
  for (const entry of readdirSync(dir, { withFileTypes: true })) {
    if (!entry.isFile() || !entry.name.endsWith(".json")) continue;
    const full = join(dir, entry.name);
    try {
      const env = JSON.parse(readFileSync(full, "utf8"));
      if (env?.schema !== HISTORY_SCHEMA) continue;
      const meta = env.meta ?? {};
      items.push({
        id: meta.id || entry.name.replace(/\.json$/, ""),
        host: meta.host || "office",
        docId: meta.docId || "unknown",
        createdAt: meta.createdAt || "",
        updatedAt: meta.updatedAt || "",
        turns: meta.turns ?? 0,
        changes: meta.changes ?? 0,
        locked: env.kdf === "pbkdf2-sha256",
        kdf: env.kdf || "opaque-v1",
        file: full,
      });
    } catch {
      /* skip non-archive files */
    }
  }
  return items.sort((a, b) => String(b.updatedAt).localeCompare(String(a.updatedAt)));
}

export async function writeEncryptedArchive(home, record, { passphrase = "" } = {}) {
  const dir = historyDirPath(home);
  mkdirSync(dir, { recursive: true, mode: 0o700 });
  const file = historyFilePath(home, record.id);
  const body = await exportHistoryJson(record, { passphrase });
  writeFileSync(file, body, { encoding: "utf8", mode: 0o600 });
  try {
    chmodSync(file, 0o600);
  } catch {
    /* ignore on Windows */
  }
  return file;
}

export function parseArgs(argv) {
  const args = {
    command: null,
    positional: [],
    home: null,
    host: null,
    doc: null,
    passphraseEnv: null,
    reencryptPassphraseEnv: null,
    outPassphraseEnv: null,
    changelogOnly: false,
    dryRun: false,
    json: false,
    help: false,
    problems: [],
  };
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
      case "--home":
        args.home = value();
        break;
      case "--host":
        args.host = value().toLowerCase();
        break;
      case "--doc":
        args.doc = value();
        break;
      case "--passphrase-env":
        args.passphraseEnv = value();
        break;
      case "--reencrypt-passphrase-env":
        args.reencryptPassphraseEnv = value();
        break;
      case "--out-passphrase-env":
        args.outPassphraseEnv = value();
        break;
      case "--changelog-only":
        args.changelogOnly = true;
        break;
      case "--dry-run":
        args.dryRun = true;
        break;
      case "--json":
        args.json = true;
        break;
      case "-h":
      case "--help":
        args.help = true;
        break;
      default:
        if (name.startsWith("-")) args.problems.push(`unknown option: ${name}`);
        else args.positional.push(raw);
    }
  }
  args.command = args.positional[0] ? args.positional[0].toLowerCase() : "list";
  return args;
}

export async function main(argv, { out = process.stdout, err = process.stderr, env = process.env } = {}) {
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
  const dir = historyDirPath(home);

  const envSecret = (varName) => {
    if (!varName) return "";
    const v = env[varName];
    if (!v) throw new Error(`environment variable ${varName} is empty or unset`);
    return v;
  };

  if (args.command === "list") {
    const items = listEncryptedArchives(home).filter(
      (item) => (!args.host || item.host === args.host) && (!args.doc || item.docId === args.doc),
    );
    if (args.json) {
      say(JSON.stringify({ dir, count: items.length, conversations: items }, null, 2));
      return 0;
    }
    say(`History folder: ${dir}`);
    if (!items.length) {
      say("  (no encrypted conversations stored yet — export from the pane or run `npm run history -- import <file.json>`)");
      return 0;
    }
    for (const item of items) {
      const lock = item.locked ? " [passphrase]" : " [aes-gcm]";
      say(`  ${item.id}  ${item.host.padEnd(10)}  ${item.updatedAt.slice(0, 19)}  ${item.turns} turns · ${item.changes} edits${lock}`);
    }
    return 0;
  }

  if (args.command === "show") {
    const id = args.positional[1];
    if (!id) return fail("show needs a conversation id (run `npm run history -- list`)");
    let file;
    let passphrase;
    try {
      file = historyFilePath(home, id);
      passphrase = envSecret(args.passphraseEnv);
    } catch (e) {
      return fail(e.message);
    }
    if (!existsSync(file)) return fail(`no conversation archive found at ${file}`);
    let record;
    try {
      const envelope = JSON.parse(readFileSync(file, "utf8"));
      record = await decryptEnvelope(envelope, { passphrase });
    } catch (e) {
      return fail(e.message);
    }
    if (args.json) {
      say(JSON.stringify(record, null, 2));
      return 0;
    }
    if (args.changelogOnly) {
      say(formatChangelogMarkdown(record));
      return 0;
    }
    say(formatChangelogMarkdown(record));
    say("\n## Transcript\n");
    for (const entry of record.transcript) {
      const who = entry.kind === "user" ? "User" : entry.kind === "warning" ? "Warning" : "Assistant";
      say(`### ${who}\n${entry.rawPrompt || entry.text}\n`);
    }
    return 0;
  }

  if (args.command === "import") {
    const src = args.positional[1];
    if (!src) return fail("import needs a JSON archive file path");
    let passphrase;
    let outPassphrase;
    let record;
    try {
      passphrase = envSecret(args.passphraseEnv);
      outPassphrase = envSecret(args.reencryptPassphraseEnv);
      record = await importHistoryJson(readFileSync(resolve(src), "utf8"), { passphrase });
    } catch (e) {
      return fail(e.message);
    }
    const target = historyFilePath(home, record.id);
    if (args.dryRun) {
      say(`[dry-run] would store encrypted archive ${record.id} -> ${target}`);
      return 0;
    }
    await writeEncryptedArchive(home, record, { passphrase: outPassphrase || passphrase });
    say(`Stored encrypted conversation ${record.id} -> ${target}`);
    say(`  ${record.host} · ${record.transcript.filter((t) => t.kind === "user").length} turns · ${record.journal.length} edits`);
    return 0;
  }

  if (args.command === "export") {
    const id = args.positional[1];
    const dest = args.positional[2];
    if (!id || !dest) return fail("export needs <id> <out.json>");
    let file;
    let passphrase;
    let outPassphrase;
    let record;
    try {
      file = historyFilePath(home, id);
      passphrase = envSecret(args.passphraseEnv);
      outPassphrase = envSecret(args.outPassphraseEnv);
      if (!existsSync(file)) throw new Error(`no conversation archive found at ${file}`);
      record = await decryptEnvelope(JSON.parse(readFileSync(file, "utf8")), { passphrase });
    } catch (e) {
      return fail(e.message);
    }
    const outPath = resolve(dest);
    if (args.dryRun) {
      say(`[dry-run] would export encrypted ${record.id} -> ${outPath}`);
      return 0;
    }
    const json = await exportHistoryJson(record, { passphrase: outPassphrase || passphrase });
    writeFileSync(outPath, json, { encoding: "utf8", mode: 0o600 });
    say(`Exported encrypted archive ${record.id} -> ${outPath}`);
    return 0;
  }

  if (args.command === "delete") {
    const id = args.positional[1];
    if (!id) return fail("delete needs a conversation id");
    let file;
    try {
      file = historyFilePath(home, id);
    } catch (e) {
      return fail(e.message);
    }
    if (!existsSync(file)) return fail(`no conversation archive found at ${file}`);
    if (args.dryRun) {
      say(`[dry-run] would delete ${file}`);
      return 0;
    }
    rmSync(file, { force: true });
    say(`Deleted ${file}`);
    return 0;
  }

  if (args.command === "clear") {
    const items = listEncryptedArchives(home);
    if (!items.length) {
      say(`No encrypted conversations in ${dir}`);
      return 0;
    }
    for (const item of items) {
      if (args.dryRun) say(`[dry-run] would delete ${item.file}`);
      else rmSync(item.file, { force: true });
    }
    say(`${args.dryRun ? "[dry-run] would remove" : "Removed"} ${items.length} encrypted conversation archive${items.length === 1 ? "" : "s"}.`);
    return 0;
  }

  return fail(`unknown command “${args.command}” — run \`npm run history -- help\``);
}

const isMain = process.argv[1] && resolve(fileURLToPath(import.meta.url)) === resolve(process.argv[1]);
if (isMain) {
  main(process.argv.slice(2)).then((code) => {
    process.exitCode = code;
  });
}
