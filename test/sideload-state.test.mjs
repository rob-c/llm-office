// Sideloading, as state rather than as a side effect.
//
// The sideloader writes a manifest into each Office app's container and remembers what it did, so
// `--uninstall` can put the machine back. Everything here runs against a temporary home: the
// paths, the state file's tolerance of damage, the argument parsing, and where the origin comes
// from when nobody says.

import assert from "node:assert/strict";
import test from "node:test";
import { existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  HOSTS,
  INSTALLED_NAME,
  REGISTRY_KEY,
  STATE_DIR,
  containerDir,
  main,
  parseArgs,
  readState,
  resolveSource,
  statefilePath,
  wefDir,
} from "../scripts/sideload.mjs";

const scratch = mkdtempSync(join(tmpdir(), "llm-office-sideload-test-"));
process.on("exit", () => rmSync(scratch, { recursive: true, force: true }));
let n = 0;
const freshHome = () => join(scratch, `home-${++n}`);

/** Run the CLI with captured streams. */
function run(argv, { env = {} } = {}) {
  let out = "";
  let err = "";
  const code = main(argv, { out: { write: (s) => (out += s) }, err: { write: (s) => (err += s) }, env });
  return { code, out, err };
}

// ─────────────────────────────────────────────────────── where things live

test("the three Office apps are the ones macOS keeps containers for", () => {
  assert.deepEqual(HOSTS.map((h) => h.key), ["excel", "word", "powerpoint"]);
  for (const host of HOSTS) assert.match(host.container, /^com\.microsoft\./);
});

test("the installed manifest has one name in every container", () => {
  assert.equal(INSTALLED_NAME, "llm-office.xml");
});

test("the state file lives in one directory under the home", () => {
  const home = freshHome();
  assert.equal(statefilePath(home), join(home, STATE_DIR, "sideload.json"));
});

test("each host's wef directory is where Office looks for a sideloaded add-in", () => {
  const home = freshHome();
  assert.equal(wefDir(home, HOSTS[0]), join(home, "Library", "Containers", "com.microsoft.Excel", "Data", "Documents", "wef"));
});

test("a host's container directory is the sandbox root, not the wef folder", () => {
  const home = freshHome();
  assert.equal(containerDir(home, HOSTS[1]), join(home, "Library", "Containers", "com.microsoft.Word"));
});

test("the Windows registry key is the developer sideload key, per user", () => {
  assert.match(REGISTRY_KEY, /^HKCU\\Software\\Microsoft\\Office\\16\.0\\WEF\\Developer$/);
});

// ─────────────────────────────────────────────────────── the state file

test("no state file means nothing has been installed, with the shape callers expect", () => {
  assert.deepEqual(readState(freshHome()), { pagesUrl: null, platform: null, files: [], registry: null });
});

test("the state file's URL survives a round trip", () => {
  const home = freshHome();
  mkdirSync(join(home, STATE_DIR), { recursive: true });
  writeFileSync(statefilePath(home), JSON.stringify({ pagesUrl: "https://user.github.io/llm-office/", platform: "darwin" }));
  const state = readState(home);
  assert.equal(state.pagesUrl, "https://user.github.io/llm-office/");
  assert.equal(state.platform, "darwin");
});

test("a damaged state file is read as 'nothing installed', not as a crash", () => {
  const home = freshHome();
  mkdirSync(join(home, STATE_DIR), { recursive: true });
  writeFileSync(statefilePath(home), "{not json");
  assert.deepEqual(readState(home), { pagesUrl: null, platform: null, files: [], registry: null });
});

test("a state file with the wrong shape still yields the four fields", () => {
  const home = freshHome();
  mkdirSync(join(home, STATE_DIR), { recursive: true });
  writeFileSync(statefilePath(home), JSON.stringify({ pagesUrl: 42, files: "nope" }));
  const state = readState(home);
  assert.deepEqual(Object.keys(state).sort(), ["files", "pagesUrl", "platform", "registry"]);
  assert.ok(Array.isArray(state.files));
});

// ─────────────────────────────────────────────────────── the command line

test("no arguments is a run of the default command, with nothing decided yet", () => {
  const args = parseArgs([]);
  assert.equal(args.command, null);
  assert.deepEqual(args.problems, []);
});

test("install takes a URL and a host list", () => {
  const args = parseArgs(["install", "--url", "https://a.example/x/", "--hosts", "excel,word"]);
  assert.equal(args.command, "install");
  assert.equal(args.url, "https://a.example/x/");
  assert.deepEqual(args.hosts, ["excel", "word"]);
});

test("--self-hosted is a switch, because that is a different kind of install", () => {
  assert.equal(parseArgs(["install", "--self-hosted"]).selfHosted, true);
});

test("the dry run and the help flag are switches too", () => {
  const args = parseArgs(["install", "--dry-run", "--help"]);
  assert.equal(args.dryRun, true);
  assert.equal(args.help, true);
});

test("--home and --platform exist so a test can point the tool somewhere harmless", () => {
  const args = parseArgs(["install", "--home", "/tmp/h", "--platform", "win32"]);
  assert.equal(args.home, "/tmp/h");
  assert.equal(args.platform, "win32");
});

test("an unknown option is reported rather than ignored", () => {
  assert.deepEqual(parseArgs(["--frobnicate"]).problems, ["unknown option --frobnicate"]);
});

test("an option with nothing after it is reported", () => {
  assert.deepEqual(parseArgs(["--url"]).problems, ["--url needs a value"]);
});

// ─────────────────────────────────────────────────────── where the origin comes from

test("an explicit URL is used as given, and the answer says so", () => {
  assert.deepEqual(resolveSource({ args: { url: "https://a.example/" }, state: readState(freshHome()) }), {
    raw: "https://a.example/",
    how: "--url",
  });
});

test("the remembered URL from the last install is used when none is given", () => {
  const state = { pagesUrl: "https://remembered.example/", platform: null, files: [], registry: null };
  assert.deepEqual(resolveSource({ args: {}, state }), { raw: "https://remembered.example/", how: "remembered from the last install" });
});

test("F11: resolveSource tolerates a null state or omitted args without throwing", () => {
  assert.equal(resolveSource({ args: {}, state: null }), null);
  assert.equal(resolveSource(), null);
});

test("--self-hosted means this machine's own server, and says so", () => {
  const found = resolveSource({ args: { selfHosted: true }, state: readState(freshHome()) });
  assert.equal(found.raw, "https://localhost:8443/");
  assert.match(found.how, /self-hosted/);
});

test("a caller can supply a fallback, which is what an unnamed install uses", () => {
  const found = resolveSource({ args: {}, state: readState(freshHome()), fallback: { url: "https://pages.example/x/", source: "package.json homepage" } });
  assert.equal(found.raw, "https://pages.example/x/");
  assert.match(found.how, /package\.json homepage/);
});

test("with nothing at all, there is no source, and the install says what to run", () => {
  assert.equal(resolveSource({ args: {}, state: readState(freshHome()) }), null);
});

// ─────────────────────────────────────────────────────── running it

test("a platform with no containers prints the manual steps instead of failing", () => {
  const home = freshHome();
  const { code, out } = run(["install", "--url", "https://a.example/x/", "--home", home, "--platform", "linux", "--dry-run"]);
  assert.equal(code, 0);
  assert.match(out, /manual|Windows|registry|upload/i);
});

test("a dry run writes no manifest into any container", () => {
  const home = freshHome();
  run(["install", "--url", "https://a.example/x/", "--home", home, "--platform", "darwin", "--dry-run"]);
  assert.equal(readState(home).files.length, 0);
});

test("a container that is not there yet is skipped, and said so", () => {
  const home = freshHome();
  const { code, out } = run(["install", "--url", "https://user.github.io/llm-office/", "--home", home, "--platform", "darwin"]);
  assert.equal(code, 1, "a skipped host is not a success");
  assert.match(out, /skipped/);
});

test("a dry run says what it would write and writes nothing at all", () => {
  const home = freshHome();
  run(["install", "--url", "https://user.github.io/llm-office/", "--home", home, "--platform", "darwin", "--dry-run"]);
  assert.equal(readState(home).files.length, 0);
});

test("help prints usage and changes nothing", () => {
  const home = freshHome();
  const { code, out } = run(["help", "--home", home]);
  assert.equal(code, 0);
  assert.match(out, /sideload|install|llm-office/i);
});

test("an install remembers the URL it used, so a later uninstall knows what to remove", () => {
  const home = freshHome();
  const url = "https://user.github.io/llm-office/";
  run(["install", "--url", url, "--home", home, "--platform", "darwin"]);
  const state = readState(home);
  assert.equal(state.pagesUrl, url);
});

/** A home with all three Office containers present, as a machine that has opened them has. */
function homeWithContainers() {
  const home = freshHome();
  for (const host of HOSTS) mkdirSync(wefDir(home, host), { recursive: true });
  return home;
}

test("the installed manifest names the Pages URL it was rendered with", () => {
  const home = homeWithContainers();
  const url = "https://user.github.io/llm-office/";
  const { code } = run(["install", "--url", url, "--home", home, "--platform", "darwin"]);
  assert.equal(code, 0);
  const xml = readFileSync(join(wefDir(home, HOSTS[0]), INSTALLED_NAME), "utf8");
  assert.ok(xml.includes(url));
  assert.equal(xml.includes("__PAGES_URL__"), false);
});

test("an install writes one manifest per app, and remembers each with its checksum", () => {
  const home = homeWithContainers();
  run(["install", "--url", "https://user.github.io/llm-office/", "--home", home, "--platform", "darwin"]);
  const state = readState(home);
  assert.deepEqual(state.files.map((f) => f.host), ["excel", "word", "powerpoint"]);
  for (const file of state.files) assert.match(file.sha256, /^[0-9a-f]{64}$/);
});

test("every app gets the same manifest, because there is one pane", () => {
  const home = homeWithContainers();
  run(["install", "--url", "https://user.github.io/llm-office/", "--home", home, "--platform", "darwin"]);
  const xmls = HOSTS.map((host) => readFileSync(join(wefDir(home, host), INSTALLED_NAME), "utf8"));
  assert.equal(new Set(xmls).size, 1);
});

test("uninstalling removes every manifest it wrote, and says it did", () => {
  const home = homeWithContainers();
  run(["install", "--url", "https://user.github.io/llm-office/", "--home", home, "--platform", "darwin"]);
  const { code, out } = run(["uninstall", "--url", "https://user.github.io/llm-office/", "--home", home, "--platform", "darwin"]);
  assert.equal(code, 0);
  assert.match(out, /deleted/);
  for (const host of HOSTS) assert.equal(existsSync(join(wefDir(home, host), INSTALLED_NAME)), false);
});

test("a self-hosted install says the server has to keep running", () => {
  const home = homeWithContainers();
  const { code, out } = run(["install", "--self-hosted", "--home", home, "--platform", "darwin"]);
  assert.equal(code, 0);
  assert.match(out, /keep `npm run serve` running/);
});

test("outlook writes a mailbox manifest for explicit URL, self-hosted, and refuses missing/invalid/broken URLs", () => {
  const home = freshHome();

  const missing = run(["outlook", "--home", home]);
  assert.equal(missing.code, 2);
  assert.match(missing.out, /outlook needs the address the pane is served from/);

  const badUrl = run(["outlook", "--home", home, "--url", "http://insecure.example/"]);
  assert.equal(badUrl.code, 2);
  assert.match(badUrl.out, /https/i);

  const brokenRender = run(["outlook", "--home", home, "--url", "https://you.github.io/__PAGES_URL__/"]);
  assert.equal(brokenRender.code, 1);
  assert.match(brokenRender.out, /__PAGES_URL__/);

  const explicit = run(["outlook", "--home", home, "--url", "https://user.github.io/llm-office/"]);
  assert.equal(explicit.code, 0);
  assert.match(explicit.out, /pages url: https:\/\/user\.github\.io\/llm-office\/\n/);
  assert.match(explicit.out, /manifest-outlook\.xml/);
  const written = readFileSync(join(home, ".llm-office", "manifest-outlook.xml"), "utf8");
  assert.ok(written.includes("https://user.github.io/llm-office/"));

  const selfHosted = run(["outlook", "--home", home, "--self-hosted", "--dry-run"]);
  assert.equal(selfHosted.code, 0);
  assert.match(selfHosted.out, /pages url: https:\/\/localhost:8443\/ \(self-hosted/);
});
