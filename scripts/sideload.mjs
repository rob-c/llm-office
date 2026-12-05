#!/usr/bin/env node
// The sideloader: put this repository's one manifest where the Office apps on this machine
// look for a sideloaded add-in, and take it away again.
//
//   npm run sideload -- install --url https://you.github.io/llm-office/
//   npm run sideload -- status
//   npm run sideload -- uninstall
//   npm run sideload -- install --url … --hosts excel,word --dry-run
//
// What it does, and what it deliberately does not:
//
// - It renders manifests/manifest.xml locally with the Pages URL in it, using the same
//   renderer the build uses (scripts/manifest.mjs), so the manifest it installs is the one
//   GitHub Pages serves. No build has to have run, and nothing is fetched.
// - It makes no network request of any kind: no http, https, net, dns or tls module, no
//   fetch, no package. The only imports are node:fs, node:path, node:os, node:crypto,
//   node:child_process and node:url, all of them local to the machine.
// - It reads no settings and keeps no secret. The only thing it remembers is the Pages URL,
//   the hosts it installed for and the files it wrote — a model server, a key, a username and
//   a password are never seen by this file, so they cannot be printed or stored by it.
// - A run twice is a run once: the manifest is written byte for byte, and a file that already
//   holds those bytes is left alone.
// - Uninstall deletes a file only if its bytes are still the bytes this tool wrote (recorded
//   as a sha256 at install). Anything else in a wef folder is somebody else's and is left.
//
// Where the manifest goes:
//
//   macOS    ~/Library/Containers/com.microsoft.<App>/Data/Documents/wef/llm-office.xml, one
//            copy per app, created only if that app's container exists (a container appears
//            when the app has been installed and launched at least once).
//   Windows  the rendered manifest is written to ~/.llm-office/manifest.xml and that path is
//            registered under HKCU\Software\Microsoft\Office\16.0\WEF\Developer, keyed by the
//            add-in's Id. One value covers all three apps; Windows has no per-app folder.
//   other    the rendered manifest is written to ~/.llm-office/manifest.xml and the steps for
//            uploading it by hand are printed (this is also what Office on the web needs).
//
// State lives outside this repository, in ~/.llm-office/sideload.json, so `status` and
// `uninstall` need no flags after an install. --home points the whole thing at another home
// directory; the tests use that and never touch the real one.

import { existsSync, mkdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { createHash } from "node:crypto";
import { homedir } from "node:os";
import { join, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { spawnSync } from "node:child_process";
import { MANIFEST_FILE, OUTLOOK_MANIFEST_FILE, SELF_HOSTED_URL, defaultPagesUrl, manifestId, normalisePagesUrl, outlookManifestSource, renderManifest } from "./manifest.mjs";

/** The three Office apps this add-in is for, and where each keeps a sideloaded manifest. */
export const HOSTS = [
  { key: "excel", label: "Excel", container: "com.microsoft.Excel" },
  { key: "word", label: "Word", container: "com.microsoft.Word" },
  { key: "powerpoint", label: "PowerPoint", container: "com.microsoft.Powerpoint" },
];

/** The file name this tool owns inside a wef folder. A manual upload has a name of its own. */
export const INSTALLED_NAME = "llm-office.xml";
/** The state directory, beside the home directory rather than in the repository. */
export const STATE_DIR = ".llm-office";
/** The Windows key Office reads sideloaded manifests from, per add-in Id. */
export const REGISTRY_KEY = "HKCU\\Software\\Microsoft\\Office\\16.0\\WEF\\Developer";

const USAGE = `llm-office sideloader — one manifest, Excel + Word + PowerPoint (+ Outlook), no network.

  npm run sideload -- install [--url <url> | --self-hosted] [--hosts excel,word,powerpoint] [--dry-run]
  npm run sideload -- outlook [--url <url> | --self-hosted] [--dry-run]
  npm run sideload -- status  [--hosts …]
  npm run sideload -- uninstall [--hosts …] [--dry-run]
  npm run sideload -- help

  --url        the https address of the folder holding taskpane.html and the icons, ending in /.
               Remembered after the first install, so later commands need no flags. With no
               --url and nothing remembered, the pane is fetched from GitHub Pages: the
               LLM_OFFICE_PAGES_URL variable, package.json's "homepage", or the Pages address of
               this checkout's origin remote.
  --self-hosted  fetch the pane from this machine instead (npm run serve): the address is
               https://localhost:8443/ unless --url names another one of yours.
  --hosts      a subset of excel,word,powerpoint. The default is all three.
  --dry-run    print every directory, file and registry action; change nothing.
  --home       use another home directory (the tests use this; the state and the Office
               folders are both looked for under it).
  --platform   pretend to be darwin, win32 or linux (the tests use this).

Restart Excel, Word and PowerPoint after installing: a running app does not look for a new
manifest. The manifest cache lives in that app's wef folder, and deleting it forces a reread.`;

const sha256 = (text) => createHash("sha256").update(text, "utf8").digest("hex");
const hostByKey = (key) => HOSTS.find((host) => host.key === key) ?? null;

/** `--flag value` and `--flag=value` alike; anything else positional. */
export function parseArgs(argv) {
  const args = { command: null, url: null, selfHosted: false, hosts: null, home: null, platform: null, dryRun: false, help: false, problems: [] };
  const positional = [];
  for (let index = 0; index < argv.length; index += 1) {
    const raw = String(argv[index]);
    const split = raw.startsWith("--") ? raw.indexOf("=") : -1;
    const name = split > 0 ? raw.slice(0, split) : raw;
    const inline = split > 0 ? raw.slice(split + 1) : null;
    const value = () => {
      if (inline !== null) return inline;
      if (index + 1 >= argv.length || String(argv[index + 1]).startsWith("--")) {
        args.problems.push(`${name} needs a value`);
        return "";
      }
      index += 1;
      return String(argv[index]);
    };
    switch (name) {
      case "--url":
        args.url = value();
        break;
      case "--hosts":
        args.hosts = value().split(",").map((part) => part.trim().toLowerCase()).filter(Boolean);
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
      case "--self-hosted":
        args.selfHosted = true;
        break;
      case "--help":
      case "-h":
        args.help = true;
        break;
      default:
        if (raw.startsWith("-")) args.problems.push(`unknown option ${raw}`);
        else positional.push(raw);
    }
  }
  args.command = positional[0] ?? null;
  if (positional.length > 1) args.problems.push(`unexpected argument ${positional[1]}`);
  return args;
}

/** This tool's memory: what it installed, and the Pages URL to use next time. */
export function statefilePath(home) {
  return join(home, STATE_DIR, "sideload.json");
}

export function readState(home) {
  try {
    const parsed = JSON.parse(readFileSync(statefilePath(home), "utf8"));
    return {
      pagesUrl: typeof parsed.pagesUrl === "string" ? parsed.pagesUrl : null,
      platform: typeof parsed.platform === "string" ? parsed.platform : null,
      files: Array.isArray(parsed.files) ? parsed.files.filter((file) => file && file.path) : [],
      registry: parsed.registry && parsed.registry.key && parsed.registry.value ? parsed.registry : null,
    };
  } catch {
    return { pagesUrl: null, platform: null, files: [], registry: null };
  }
}

/**
 * Every filesystem and process action goes through here, so --dry-run is one switch rather
 * than one if-statement per action, and every action is printed either way.
 */
export function actions({ dryRun = false, out = process.stdout } = {}) {
  const say = (line) => out.write(`${line}\n`);
  const quote = (value) => (/[\s"]/.test(String(value)) ? `"${String(value).replaceAll('"', '\\"')}"` : String(value));
  return {
    dryRun,
    say,
    mkdir(path) {
      if (existsSync(path)) return "present";
      if (dryRun) {
        say(`[dry-run] would create ${path}`);
        return "would-create";
      }
      mkdirSync(path, { recursive: true });
      say(`created ${path}`);
      return "created";
    },
    write(path, text) {
      const wanted = sha256(text);
      const before = existsSync(path) ? sha256(readFileSync(path, "utf8")) : null;
      if (before === wanted) {
        say(`unchanged ${path} (already this file)`);
        return "unchanged";
      }
      if (dryRun) {
        say(`[dry-run] would write ${path} (${Buffer.byteLength(text)} bytes)`);
        return "would-write";
      }
      writeFileSync(path, text, "utf8");
      say(`${before === null ? "wrote" : "replaced"} ${path} (${Buffer.byteLength(text)} bytes)`);
      return before === null ? "wrote" : "replaced";
    },
    remove(path) {
      if (dryRun) {
        say(`[dry-run] would delete ${path}`);
        return "would-delete";
      }
      rmSync(path, { force: true });
      say(`deleted ${path}`);
      return "deleted";
    },
    exec(file, argv) {
      const line = [file, ...argv].map(quote).join(" ");
      if (dryRun) {
        say(`[dry-run] would run ${line}`);
        return { status: 0, stdout: "", stderr: "", dryRun: true };
      }
      const result = spawnSync(file, argv, { encoding: "utf8" });
      if (result.error) {
        say(`failed to run ${line}: ${result.error.message}`);
        return { status: -1, stdout: "", stderr: result.error.message, dryRun: false };
      }
      say(`ran ${line}`);
      // spawnSync with an encoding always gives strings, and a status of null when a signal
      // ended the process: -1 is the "it did not run to a verdict" answer.
      return { status: result.status ?? -1, stdout: result.stdout, stderr: result.stderr, dryRun: false };
    },
  };
}

/** The wef folder Office reads sideloaded manifests from, one per app on macOS. */
export function wefDir(home, host) {
  return join(home, "Library", "Containers", host.container, "Data", "Documents", "wef");
}

export function containerDir(home, host) {
  return join(home, "Library", "Containers", host.container);
}

// ──────────────────────────────────────────────────────────────────────────── install

function installMac({ a, home, hosts, xml }) {
  const files = [];
  let placed = 0;
  for (const host of hosts) {
    const container = containerDir(home, host);
    if (!existsSync(container)) {
      a.say(
        `${host.label}: skipped — ${container} does not exist. The app is not installed, or it has ` +
          `never been launched; open ${host.label} once, then run install again.`,
      );
      continue;
    }
    const dir = wefDir(home, host);
    a.mkdir(dir);
    const path = join(dir, INSTALLED_NAME);
    const how = a.write(path, xml);
    a.say(`${host.label}: ${a.dryRun ? "would install at" : "installed at"} ${path}${!a.dryRun && how === "unchanged" ? " (already installed)" : ""}`);
    if (how !== "would-write") {
      files.push({ host: host.key, path, sha256: sha256(xml) });
      placed += 1;
    }
  }
  return { files, registry: null, placed };
}

function installWindows({ a, home, xml }) {
  const dir = join(home, STATE_DIR);
  a.mkdir(dir);
  const path = join(dir, MANIFEST_FILE);
  const how = a.write(path, xml);
  const id = manifestId(xml);
  const result = a.exec("reg.exe", ["add", REGISTRY_KEY, "/v", id, "/t", "REG_SZ", "/d", path, "/f"]);
  a.say(`registry: ${REGISTRY_KEY}\\${id} = ${path}`);
  a.say("Windows has one sideload key rather than one folder per app, so this value is what Excel,");
  a.say("Word and PowerPoint all read; there is nothing per app to switch on or off.");
  const ok = result.status === 0;
  const registry = { key: REGISTRY_KEY, value: id, data: path, sha256: sha256(xml) };
  return {
    files: how === "would-write" || !ok ? [] : [{ host: "windows", path, sha256: sha256(xml) }],
    registry: how === "would-write" || !ok ? null : registry,
    placed: ok ? 1 : 0,
    failed: ok ? null : `reg.exe exited ${result.status}`,
  };
}

function installByHand({ a, home, platform, xml, url }) {
  const dir = join(home, STATE_DIR);
  a.mkdir(dir);
  const path = join(dir, MANIFEST_FILE);
  const how = a.write(path, xml);
  const placed = how === "would-write" ? 0 : 1;
  a.say("");
  a.say(`No sideload folder or registry key to write on ${platform}, so this is the manual route.`);
  a.say(`The rendered manifest is ${path}.`);
  a.say("");
  a.say("1. Publish the pane first: Office loads a task pane over https only, from an address it");
  a.say(`   can reach. This manifest points at ${url}.`);
  a.say(`2. For the manifest to be uploadable, serve it from that address too —`);
  a.say(`   ${url}manifest.xml — with taskpane.html and the five icon files beside it.`);
  a.say("3. In Excel, Word or PowerPoint on the web: Home → Add-ins → More Add-ins → My Add-ins →");
  a.say(`   Upload My Add-in, and choose ${path}.`);
  a.say("4. Reload the document. The ribbon then has an llm-office group with one button.");
  a.say("");
  a.say("On a Mac or Windows machine, run this command there instead and it places the manifest for you.");
  return { files: how === "would-write" ? [] : [{ host: platform, path, sha256: sha256(xml) }], registry: null, placed };
}

/**
 * Where the pane will be fetched from, and why that address: an explicit --url, then
 * --self-hosted, then the address remembered from the last install, then GitHub Pages.
 */
export function resolveSource({ args, state, fallback = null } = {}) {
  if (args?.url) return { raw: args.url, how: args.selfHosted ? "self-hosted, --url" : "--url" };
  if (args?.selfHosted) return { raw: SELF_HOSTED_URL, how: "self-hosted, the default address of npm run serve" };
  if (state?.pagesUrl) return { raw: state.pagesUrl, how: "remembered from the last install" };
  if (fallback?.url) return { raw: fallback.url, how: `the default: ${fallback.source}` };
  return null;
}

function commandInstall({ a, args, home, platform, hostList, fallback }) {
  const state = readState(home);
  const source = resolveSource({ args, state, fallback });
  if (!source) {
    a.say("install needs the address the pane is served from, once:");
    a.say("  npm run sideload -- install --url https://<user>.github.io/<repo>/");
    a.say("or, to fetch it from this machine instead of GitHub Pages:");
    a.say("  npm run serve     and then     npm run sideload -- install --self-hosted");
    return 2;
  }
  const raw = source.raw;
  let url;
  try {
    url = normalisePagesUrl(raw);
  } catch (error) {
    a.say(error.message);
    return 2;
  }
  let xml;
  try {
    xml = renderManifest({ pagesUrl: url });
  } catch (error) {
    a.say(error.message);
    return 1;
  }

  a.say(`pages url: ${url}${source.how === "--url" ? "" : ` (${source.how})`}`);
  if (new URL(url).hostname === "localhost" || new URL(url).hostname === "127.0.0.1") {
    a.say("           self-hosted on this machine: keep `npm run serve` running while Office is open");
  }
  a.say(`manifest:  ${MANIFEST_FILE}, rendered here, ${Buffer.byteLength(xml)} bytes, id ${manifestId(xml)}`);
  a.say(`hosts:     ${hostList.map((host) => host.label).join(", ")}${a.dryRun ? "  [dry-run: nothing will be written]" : ""}`);
  a.say("");

  const result =
    platform === "darwin"
      ? installMac({ a, home, hosts: hostList, xml })
      : platform === "win32"
        ? installWindows({ a, home, xml })
        : installByHand({ a, home, platform, xml, url });

  if (a.dryRun) {
    a.say("");
    a.say("Dry run: nothing above was done. Run the same command without --dry-run to do it.");
    return 0;
  }

  if (result.failed) {
    a.say(`install failed: ${result.failed}`);
    return 1;
  }

  // Remember what was installed and with which URL, so status and uninstall need no flags.
  const kept = state.files.filter((file) => !result.files.some((fresh) => fresh.path === file.path));
  const next = {
    version: 1,
    pagesUrl: url,
    platform,
    installedAt: new Date().toISOString(),
    hosts: hostList.map((host) => host.key),
    files: [...kept, ...result.files],
    registry: result.registry ?? state.registry,
  };
  // recursive: true makes this a no-op when the directory is already there, which it usually is.
  mkdirSync(join(home, STATE_DIR), { recursive: true });
  writeFileSync(statefilePath(home), `${JSON.stringify(next, null, 2)}\n`, "utf8");
  a.say(`remembered in ${statefilePath(home)}`);

  a.say("");
  if (result.placed === 0) {
    a.say("Nothing was installed. On macOS, launch each app once so its container is created, then retry.");
    return 1;
  }
  a.say("Restart Excel, Word and PowerPoint now: a running app does not look for a new manifest.");
  a.say("If the button does not appear, quit the app and delete its manifest cache — the wef folder");
  a.say("above is that cache. `npm run sideload -- status` shows what is installed and where.");
  return 0;
}

// ───────────────────────────────────────────────────────────────────────────── status

function commandStatus({ a, args, home, platform, hostList }) {
  const state = readState(home);
  a.say(`state:     ${statefilePath(home)}`);
  a.say(`pages url: ${state.pagesUrl ? state.pagesUrl : "(nothing installed yet)"}`);
  a.say(`platform:  ${platform}`);
  if (!state.files.length && !state.registry) {
    a.say("");
    a.say("This tool has not installed anything here. Install it with:");
    a.say("  npm run sideload -- install --url https://<user>.github.io/<repo>/");
    for (const host of hostList) a.say(`${host.label}: not installed`);
    return 0;
  }

  a.say("");
  for (const host of hostList) {
    const record = state.files.find((file) => file.host === host.key);
    if (!record) {
      a.say(`${host.label}: not installed by this tool`);
      continue;
    }
    if (!existsSync(record.path)) {
      a.say(`${host.label}: missing — ${record.path} is gone (uninstall again to forget it)`);
      continue;
    }
    const now = sha256(readFileSync(record.path, "utf8"));
    a.say(`${host.label}: installed — ${record.path}${now === record.sha256 ? "" : " (edited since this tool wrote it)"}`);
  }

  if (state.registry && platform === "win32") {
    const query = a.exec("reg.exe", ["query", state.registry.key, "/v", state.registry.value]);
    if (query.dryRun) a.say(`[dry-run] registry: would check ${state.registry.key}\\${state.registry.value}`);
    else if (query.status === 0 && query.stdout.includes(state.registry.data)) {
      a.say(`registry:  ${state.registry.key}\\${state.registry.value} = ${state.registry.data}`);
    } else a.say(`registry:  ${state.registry.key}\\${state.registry.value} is not set to this tool's manifest`);
  } else if (state.registry) {
    a.say(`registry:  ${state.registry.key}\\${state.registry.value} = ${state.registry.data} (recorded on Windows)`);
  }
  return 0;
}

// ────────────────────────────────────────────────────────────────────────── uninstall

function commandUninstall({ a, args, home, platform, hostList }) {
  const state = readState(home);
  const selected = hostList.map((host) => host.key);
  let removed = 0;
  let kept = [];
  let registry = state.registry;

  if (!state.files.length && !state.registry) {
    a.say("Nothing to remove: this tool has not installed anything under this home directory.");
    return 0;
  }

  for (const record of state.files) {
    const host = hostByKey(record.host);
    const label = host ? host.label : record.host;
    if (platform === "darwin" && host && !selected.includes(host.key)) {
      a.say(`${label}: left in place — not one of the hosts this run asks for`);
      kept.push(record);
      continue;
    }
    if (!existsSync(record.path)) {
      a.say(`${label}: already gone — ${record.path}`);
      continue;
    }
    const now = sha256(readFileSync(record.path, "utf8"));
    if (now !== record.sha256) {
      a.say(`${label}: left in place — ${record.path} has changed since this tool wrote it, so it is not ours to delete`);
      kept.push(record);
      continue;
    }
    a.remove(record.path);
    removed += 1;
  }

  if (registry && platform === "win32") {
    if (a.dryRun) {
      a.exec("reg.exe", ["query", registry.key, "/v", registry.value]);
      a.exec("reg.exe", ["delete", registry.key, "/v", registry.value, "/f"]);
    } else {
      const query = a.exec("reg.exe", ["query", registry.key, "/v", registry.value]);
      if (query.status === 0 && query.stdout.includes(registry.data)) {
        const deleted = a.exec("reg.exe", ["delete", registry.key, "/v", registry.value, "/f"]);
        if (deleted.status === 0) {
          a.say(`removed registry value ${registry.key}\\${registry.value}`);
          registry = null;
          removed += 1;
        } else {
          a.say(`could not remove registry value ${registry.value}: reg.exe exited ${deleted.status}`);
          kept = kept.concat([{ host: "windows-registry", path: registry.data, sha256: registry.sha256 ?? "" }]);
        }
      } else {
        a.say(`registry value ${registry.value} is not this tool's any more — left in place`);
      }
    }
  }

  if (a.dryRun) {
    a.say("");
    a.say("Dry run: nothing above was done, and the state file is unchanged.");
    return 0;
  }

  const next = { version: 1, pagesUrl: state.pagesUrl, platform, installedAt: new Date().toISOString(), hosts: [], files: kept, registry };
  mkdirSync(join(home, STATE_DIR), { recursive: true });
  writeFileSync(statefilePath(home), `${JSON.stringify(next, null, 2)}\n`, "utf8");
  a.say("");
  if (removed === 0) a.say("Nothing was removed.");
  else a.say(`Removed ${removed} item${removed === 1 ? "" : "s"}. Restart Excel, Word and PowerPoint to lose the button.`);
  a.say(`The Pages URL is still remembered in ${statefilePath(home)}; pass --url to change it.`);
  return 0;
}

function commandOutlook({ a, args, home, fallback }) {
  const state = readState(home);
  const source = resolveSource({ args, state, fallback });
  if (!source) {
    a.say("outlook needs the address the pane is served from:");
    a.say("  npm run sideload -- outlook --url https://<user>.github.io/<repo>/");
    a.say("or, to fetch it from this machine:");
    a.say("  npm run serve     and then     npm run sideload -- outlook --self-hosted");
    return 2;
  }
  let url;
  try {
    url = normalisePagesUrl(source.raw);
  } catch (error) {
    a.say(error.message);
    return 2;
  }
  let xml;
  try {
    xml = renderManifest({ pagesUrl: url, source: outlookManifestSource() });
  } catch (error) {
    a.say(error.message);
    return 1;
  }
  const dir = join(home, STATE_DIR);
  const path = join(dir, OUTLOOK_MANIFEST_FILE);
  a.say(`pages url: ${url}${source.how === "--url" ? "" : ` (${source.how})`}`);
  a.say(`manifest:  ${OUTLOOK_MANIFEST_FILE}, rendered here, ${Buffer.byteLength(xml)} bytes, id ${manifestId(xml)}`);
  a.say("");
  a.mkdir(dir);
  a.write(path, xml);
  a.say("");
  a.say("Outlook installs add-ins per mailbox (syncs automatically to Outlook for Mac, Windows, and Web):");
  a.say("  1. Open https://aka.ms/olksideload in your browser (sign in to your Outlook / Microsoft 365 account).");
  a.say("  2. Click 'My add-ins' -> 'Custom Addins' -> '+ Add a custom add-in' -> 'Add from file…'");
  a.say(`  3. Choose ${path} and click Install.`);
  a.say("  4. Restart Outlook for Mac (or reload Outlook on the web). Click the 'llm-office' button in any email or calendar invite.");
  return 0;
}

// ───────────────────────────────────────────────────────────────────────────── main

export function main(argv = process.argv.slice(2), { out = process.stdout, err = process.stderr, env = process.env } = {}) {
  const args = parseArgs(argv);
  const a = actions({ dryRun: args.dryRun, out });
  if (args.help || (!args.command && !args.problems.length)) {
    a.say(USAGE);
    return args.help ? 0 : 2;
  }
  if (args.problems.length) {
    for (const problem of args.problems) err.write(`${problem}\n`);
    err.write(`${USAGE.split("\n\n")[0]}\n`);
    return 2;
  }
  if (!["install", "outlook", "uninstall", "status", "help"].includes(args.command)) {
    err.write(`unknown command ${args.command}\n`);
    err.write(`${USAGE.split("\n\n")[0]}\n`);
    return 2;
  }
  if (args.command === "help") {
    a.say(USAGE);
    return 0;
  }

  if (args.hosts) {
    const unknown = args.hosts.filter((key) => !hostByKey(key));
    if (unknown.length) {
      err.write(`unknown host ${unknown.join(", ")}: choose from ${HOSTS.map((host) => host.key).join(", ")}\n`);
      return 2;
    }
  }
  const hostList = args.hosts ? HOSTS.filter((host) => args.hosts.includes(host.key)) : HOSTS;
  const home = resolve(args.home ?? homedir());
  const platform = args.platform ?? env.LLM_OFFICE_SIDELOAD_PLATFORM ?? process.platform;

  if (args.command === "install") {
    // GitHub Pages is where the pane comes from unless something says otherwise. With an
    // injected environment only the variable is consulted, never this checkout.
    const fallback = defaultPagesUrl({ env, local: env === process.env });
    return commandInstall({ a, args, home, platform, hostList, fallback });
  }
  if (args.command === "outlook") {
    const fallback = defaultPagesUrl({ env, local: env === process.env });
    return commandOutlook({ a, args, home, fallback });
  }
  if (args.command === "status") return commandStatus({ a, args, home, platform, hostList });
  return commandUninstall({ a, args, home, platform, hostList });
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  process.exit(main());
}
