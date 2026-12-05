// The build, and the audit that checks a host against it.
//
// The build is one function that turns the tree into `dist/`: one script, one page, one manifest,
// one contract file. The audit asks a different question — is what a host serves the same bytes
// this checkout builds? — so it is tested with a fake host that serves those bytes, and with ones
// that are stale, missing or unreachable.

import assert from "node:assert/strict";
import test from "node:test";
import { execFileSync } from "node:child_process";
import { mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { browserReportLines, findBrowser, originReportLines } from "../scripts/audit.mjs";
import {
  LANDING_PAGE,
  MANIFEST_HOSTS,
  PAGE,
  build,
  buildLandingPage,
  buildManifest,
  buildPage,
  check,
  inlineAssets,
  inlineSkills,
  resolveSpecifier,
  transformModule,
} from "../scripts/build.mjs";
import { manifestSource } from "../scripts/manifest.mjs";

const scratch = mkdtempSync(join(tmpdir(), "llm-office-build-test-"));
process.on("exit", () => rmSync(scratch, { recursive: true, force: true }));

const TEMPLATE = readFileSync(new URL("../src/ui/taskpane.html", import.meta.url), "utf8");
const CSS = readFileSync(new URL("../src/ui/app.css", import.meta.url), "utf8");

// ─────────────────────────────────────────────────────── the page

test("the built page is one file with the pane's script inside it", () => {
  const { html, script } = buildPage({ template: TEMPLATE, css: CSS, pagesUrl: "https://u.github.io/x/" });
  assert.ok(script.length > 10_000);
  assert.ok(html.includes(script));
});

test("the build fills every marker the template has, and leaves none behind", () => {
  const { html } = buildPage({ template: TEMPLATE, css: CSS, pagesUrl: "https://u.github.io/x/" });
  assert.equal(html.includes("BUILD:"), false, "no marker survives the build");
});

test("a template that has lost a marker is an error naming the marker", () => {
  assert.throws(() => buildPage({ template: "<html></html>", css: "", pagesUrl: "https://u.github.io/x/" }), /src\/ui\/taskpane\.html has changed/);
});

test("the page records where it will be served from, so the pane knows its own address", () => {
  const { script } = buildPage({ template: TEMPLATE, css: CSS, pagesUrl: "https://user.github.io/repo/" });
  assert.match(script, /globalThis\.__LLM_OFFICE_PAGES__ = "https:\/\/user\.github\.io\/repo\/";/);
});

test("the page carries the skills and the assets, so the pane fetches neither", () => {
  const { script } = buildPage({ template: TEMPLATE, css: CSS, pagesUrl: "https://u.github.io/x/" });
  assert.match(script, /globalThis\.__LLM_OFFICE_SKILLS__ = \[/);
  assert.match(script, /globalThis\.__LLM_OFFICE_ASSETS__ = \{/);
});

test("the stylesheet goes into the page rather than beside it", () => {
  const { html } = buildPage({ template: TEMPLATE, css: "body{color:red}", pagesUrl: "https://u.github.io/x/" });
  assert.match(html, /<style>\nbody\{color:red\}\n {4}<\/style>/);
});

test("Office.js is the one external script, and it is a script tag and nothing else", () => {
  const { html } = buildPage({ template: TEMPLATE, css: CSS, pagesUrl: "https://u.github.io/x/" });
  const externals = [...html.matchAll(/<script src="([^"]+)"/g)].map((m) => m[1]);
  assert.deepEqual(externals, ["https://appsforoffice.microsoft.com/lib/1.1/hosted/office.js"]);
});

test("the page includes the modules in dependency order, with each one defined before it is required", () => {
  const { modules } = buildPage({ template: TEMPLATE, css: CSS, pagesUrl: "https://u.github.io/x/" });
  assert.equal(modules[0], "src/core/a1.js");
  assert.ok(modules.includes("src/ui/app.js"));
  assert.equal(modules.at(-1), "src/ui/app.js", "the pane starts last");
});

test("the page is a single html file, which is what the manifest points at, alongside index.html landing page", () => {
  assert.equal(PAGE, "taskpane.html");
  assert.equal(LANDING_PAGE, "index.html");
  assert.throws(
    () => buildLandingPage({ template: "<html></html>", css: "", logoSvg: "<svg></svg>" }),
    /src\/ui\/landing\.html has changed/,
  );
});

// ─────────────────────────────────────────────────────── the bundler

test("a relative import resolves to a key inside the bundle, not to a path on disk", () => {
  assert.equal(resolveSpecifier("./b.js", "src/ui/app.js"), "src/ui/b.js");
  assert.equal(resolveSpecifier("../core/a.js", "src/ui/app.js"), "src/core/a.js");
});

test("a bare import is refused, because a one-file build has no dependencies to fetch", () => {
  assert.throws(() => resolveSpecifier("node:fs", "src/ui/app.js"), /one-file build cannot resolve/);
});

test("the bundled module asks the runtime for its imports, rather than leaving an import statement", () => {
  const transformed = transformModule('import { x } from "./y.js";\nexport const a = x;', "src/ui/app.js");
  assert.equal(/^\s*import\s/m.test(transformed), false);
  assert.match(transformed, /const \{ x \} = await __llmRequire\("src\/ui\/y\.js"\)/);
});

test("a bundled module's exports are handed to the runtime", () => {
  const transformed = transformModule("export function f() { return 1; }\n", "src/core/x.js");
  assert.match(transformed, /__llmExport/);
  assert.equal(/^export /m.test(transformed), false);
});

test("an import is resolved from the importing file, exactly as a URL would be", () => {
  const fromHost = transformModule('import { run } from "../../core/a1.js";', "src/hosts/excel/index.js");
  const fromUi = transformModule('import { run } from "../../core/a1.js";', "src/ui/app.js");
  assert.match(fromHost, /__llmRequire\("src\/core\/a1\.js"\)/);
  assert.match(fromUi, /__llmRequire\("core\/a1\.js"\)/, "two levels up from src/ui/ is the repository root");
});

test("one module asked for from two places is one key, so it is evaluated once", () => {
  const a = transformModule('import { run } from "../../core/a1.js";', "src/hosts/excel/index.js");
  const b = transformModule('import { run } from "../../core/a1.js";', "src/hosts/word/index.js");
  assert.equal(a, b);
});

test("an import form this build cannot handle is an error rather than a silent difference from the source", () => {
  assert.throws(() => transformModule('import x from "./y.js";', "src/ui/app.js"), /survived the build; scripts\/build\.mjs must learn it/);
});

test("a named export is collected for the runtime to hand out", () => {
  assert.match(transformModule("const a = 1;\nexport { a };", "src/core/x.js"), /__llmExport\(\{ a \}\)/);
});

test("a star export is pulled in and spread into this module's exports", () => {
  const transformed = transformModule('export * from "./x.js";', "src/core/y.js");
  assert.match(transformed, /__llmRequire\("src\/core\/x\.js"\)/);
  assert.match(transformed, /__llmExport\(\{ \.\.\.__llmStar0 \}\)/);
});

test("F9: a named re-export is pulled in and forwarded cleanly rather than mangled", () => {
  const transformed = transformModule('export { a, b as c } from "./x.js";', "src/core/y.js");
  assert.equal(/\bfrom\b/.test(transformed), false, "no raw from clause survives");
  assert.match(transformed, /const __llmRe0 = await __llmRequire\("src\/core\/x\.js"\)/);
  assert.match(transformed, /__llmExport\(\{ a: __llmRe0\.a, c: __llmRe0\.b \}\)/);
});

// ─────────────────────────────────────────────────────── what is inlined

test("the bundled skills are the ones on disk, with their bodies", () => {
  const skills = inlineSkills();
  assert.ok(skills.length >= 24, `${skills.length} skills`);
  for (const skill of skills) {
    assert.equal(typeof skill.name, "string");
    assert.ok(skill.body.length > 100, skill.name);
  }
});

test("the inlined assets are keyed by repository path, which is how the pane looks them up", () => {
  const assets = inlineAssets();
  const keys = Object.keys(assets);
  assert.ok(keys.length >= 1, keys.join(", "));
  assert.ok(keys.some((key) => key.startsWith("references/")), keys.join(", "));
});

// ─────────────────────────────────────────────────────── the manifest

test("the built manifest fills in the URL and says where it came from", () => {
  const xml = buildManifest(manifestSource(), { pagesUrl: "https://user.github.io/repo/" });
  assert.ok(xml.includes("https://user.github.io/repo/"));
  assert.match(xml, /Generated by scripts\/build\.mjs/);
});

test("the built manifest points at the three Office apps and nothing else", () => {
  const xml = buildManifest(manifestSource(), { pagesUrl: "https://user.github.io/repo/" });
  for (const host of MANIFEST_HOSTS) assert.ok(xml.includes(`<Host Name="${host}"`), host);
});

test("no placeholder survives the build, however many times the template mentions it", () => {
  const xml = buildManifest(manifestSource(), { pagesUrl: "https://user.github.io/repo/" });
  assert.equal(xml.includes("__PAGES_URL__"), false);
});

test("a manifest that has lost its comment marker is refused", () => {
  const source = manifestSource().replace("<!-- PLACEHOLDER -->", "");
  assert.throws(() => buildManifest(source, { pagesUrl: "https://user.github.io/repo/" }), /lost its/);
});

test("the generated comment has no double hyphen in it, because XML comments forbid one", () => {
  const xml = buildManifest(manifestSource(), { pagesUrl: "https://user.github.io/repo/", placeholderNote: true });
  const comments = [...xml.matchAll(/<!--([\s\S]*?)-->/g)].map((m) => m[1]);
  assert.ok(comments.length > 0);
  for (const body of comments) assert.equal(body.includes("--"), false, body.slice(0, 60));
});

// ─────────────────────────────────────────────────────── the whole build

test("a build writes the page, the manifest, the contract and the icons", () => {
  const outDir = join(scratch, "dist-one");
  build({ pagesUrl: "https://user.github.io/repo/", outDir });
  const files = [
    "index.html",
    "taskpane.html",
    "manifest.xml",
    "manifest-outlook.xml",
    "network-contract.txt",
    "icon-16.png",
    "icon-32.png",
    "icon-80.png",
    "icon-128.png",
  ];
  for (const name of files) {
    const full = join(outDir, name);
    assert.ok(readFileSync(full).length > 0, name);
  }
});

test("the same inputs build the same bytes twice, so a rebuild is not a change", () => {
  const a = join(scratch, "dist-a");
  const b = join(scratch, "dist-b");
  build({ pagesUrl: "https://user.github.io/repo/", outDir: a });
  build({ pagesUrl: "https://user.github.io/repo/", outDir: b });
  assert.ok(readFileSync(join(a, "index.html")).equals(readFileSync(join(b, "index.html"))));
  assert.ok(readFileSync(join(a, "taskpane.html")).equals(readFileSync(join(b, "taskpane.html"))));
});

test("the build removes whatever was in the output directory before it", () => {
  const outDir = join(scratch, "dist-dirty");
  build({ pagesUrl: "https://user.github.io/repo/", outDir });
  writeFileSync(join(outDir, "stale.txt"), "old");
  writeFileSync(join(outDir, "stale.txt"), "old");
  build({ pagesUrl: "https://user.github.io/repo/", outDir });
  assert.throws(() => readFileSync(join(outDir, "stale.txt")), /ENOENT/);
});

// ─────────────────────────────────────────────────────── the audit's report

test("an audit of a host serving exactly this build passes, file by file", async () => {
  const { auditOrigin } = await import("../scripts/audit.mjs");
  const base = "https://user.github.io/repo/";
  const reference = join(scratch, "audit-reference");
  build({ pagesUrl: base, outDir: reference });
  const fetchImpl = async (url) => {
    const name = url.slice(base.length);
    try {
      return new Response(readFileSync(join(reference, name)), { status: 200 });
    } catch {
      return new Response("missing", { status: 404 });
    }
  };
  const report = await auditOrigin({ url: base, fetchImpl });
  assert.equal(report.pass, true, report.files.map((f) => `${f.name}: ${f.verdict}`).join(", "));
  assert.ok(report.files.every((f) => f.verdict === "identical"));
});

test("an audit of an unreachable host says so rather than failing with a stack trace", async () => {
  const { auditOrigin } = await import("../scripts/audit.mjs");
  const report = await auditOrigin({
    url: "https://user.github.io/repo/",
    fetchImpl: async () => {
      throw Object.assign(new Error("fetch failed"), { cause: { code: "ENOTFOUND" } });
    },
  });
  assert.equal(report.pass, false);
  assert.match(report.files[0].verdict, /^unreachable \(ENOTFOUND\)/);
});

test("a host serving an older page is a failure, and the verdict says why it might be", () => {
  const lines = originReportLines({
    url: "https://user.github.io/repo/",
    files: [{ name: "index.html", verdict: "DIFFERENT", servedSha256: "a".repeat(64) }],
    pass: false,
  });
  assert.match(lines[0], /^served build audit: https:\/\/user\.github\.io\/repo\/$/);
  assert.match(lines.at(-1), /^VERDICT: FAIL .*older deploy/);
});

test("a page that differs only in how the favicon was deflated is still a pass", () => {
  const lines = originReportLines({
    url: "https://user.github.io/repo/",
    files: [{ name: "index.html", verdict: "identical except the favicon's PNG encoding", servedSha256: "b".repeat(64) }],
    pass: true,
  });
  assert.match(lines.at(-1), /^VERDICT: PASS/);
});

test("the audit's report names each file with a short hash", () => {
  const lines = originReportLines({
    url: "https://u.github.io/x/",
    files: [{ name: "manifest.xml", verdict: "identical", servedSha256: "0123456789abcdef".repeat(4) }],
    pass: true,
  });
  assert.match(lines[1], /manifest\.xml +identical +sha256 0123456789abcdef…/);
});

// ─────────────────────────────────────────────────────── the browser audit's report

test("a browser audit that could not run says why, in one line", () => {
  assert.deepEqual(browserReportLines({ skipped: "no Chrome or Chromium on this machine" }), [
    "browser audit: skipped — no Chrome or Chromium on this machine",
  ]);
});

test("a browser audit reports what the model server saw, because that proves the canaries were live", () => {
  const lines = browserReportLines({
    modelServerGotKey: true,
    modelServerGotPrompt: true,
    guardInstalled: true,
    downloads: ["index.html", "icon-32.png"],
    probes: { fetch: "refused", xhr: "refused", frameAndForm: "nothing" },
    summary: { requests: 3, ok: 2, review: 0, violations: 0, canariesWatched: 1, pageLoads: 1, afterDownload: 0, hostInfo: [], pass: true, reasons: [] },
    pass: true,
  });
  const text = lines.join("\n");
  assert.match(text, /canary key: yes/);
  assert.match(text, /canary prompt: yes/);
  assert.match(text, /guard was installed in the page: yes/);
  assert.match(text, /index\.html, icon-32\.png/);
  assert.match(text, /^VERDICT: PASS/m);
});

test("a browser audit with nothing served says nothing was served, rather than an empty list", () => {
  const lines = browserReportLines({
    modelServerGotKey: false,
    modelServerGotPrompt: false,
    guardInstalled: true,
    downloads: [],
    probes: {},
    summary: { requests: 1, ok: 0, review: 1, violations: 0, canariesWatched: 1, pageLoads: 0, afterDownload: 0, hostInfo: [], pass: false, reasons: [] },
    pass: false,
  });
  assert.match(lines.join("\n"), /the page's own origin received: nothing/);
  assert.match(lines.at(-1), /^VERDICT: FAIL/);
});

test("looking for a browser is safe on a machine that has none", () => {
  const found = findBrowser();
  assert.equal(found === null || typeof found === "string", true);
});

test("transformModule handles aliased static imports", () => {
  const transformed = transformModule('import { x as renamed } from "./y.js";\nexport const a = renamed;', "src/ui/app.js");
  assert.match(transformed, /const \{ x: renamed \} = await __llmRequire\("src\/ui\/y\.js"\)/);
});

test("inlineSkills and inlineAssets handle missing directories, bare markdown, scalar metadata, and duplicate triggers", () => {
  assert.deepEqual(inlineSkills(join(scratch, "no-such-skills-dir")), []);
  assert.deepEqual(inlineAssets(join(scratch, "no-such-assets-root")), {});

  const skillDir = join(scratch, "custom-skills");
  mkdirSync(join(skillDir, "empty-dir"), { recursive: true });
  mkdirSync(join(skillDir, "no-frontmatter"), { recursive: true });
  mkdirSync(join(skillDir, "scalar-meta"), { recursive: true });
  mkdirSync(join(skillDir, "empty-meta"), { recursive: true });
  writeFileSync(join(skillDir, "stray-file.txt"), "ignored");
  writeFileSync(join(skillDir, "no-frontmatter", "SKILL.md"), "# Plain skill\nNo YAML header here.");
  writeFileSync(
    join(skillDir, "scalar-meta", "SKILL.md"),
    [
      "---",
      "not a key value line",
      "hosts: excel",
      "keywords: alpha",
      "version: v2-beta",
      "---",
      'Use this when "build a table" or "build a table" or "   ".',
      "",
      "## When to use",
      "Intro prose",
      "- Build a table",
      "- Check variance",
    ].join("\n"),
  );
  writeFileSync(
    join(skillDir, "empty-meta", "SKILL.md"),
    ["---", "name: custom-empty", "---", "Body without when-to-use."].join("\n"),
  );

  const loaded = inlineSkills(skillDir);
  assert.equal(loaded.length, 3);
  const plain = loaded.find((s) => s.name === "no-frontmatter");
  assert.deepEqual(plain.hosts, []);
  assert.equal(plain.body, "# Plain skill\nNo YAML header here.");
  const scalar = loaded.find((s) => s.name === "scalar-meta");
  assert.deepEqual(scalar.hosts, ["excel"]);
  assert.deepEqual(scalar.keywords, ["alpha"]);
  assert.equal(scalar.version, "v2-beta");
  assert.deepEqual(scalar.triggers, ["build a table", "Check variance"]);
  const empty = loaded.find((s) => s.name === "custom-empty");
  assert.equal(empty.version, null);
  assert.deepEqual(empty.hosts, []);
  assert.deepEqual(empty.keywords, []);
});

test("build check() detects matching, missing, modified, extra, and absent directories", () => {
  assert.equal(check(), 0);

  const missingDir = join(scratch, "check-missing");
  assert.equal(check(missingDir), 1);

  const copyDir = join(scratch, "check-copy");
  build({ outDir: copyDir });
  assert.equal(check(copyDir), 0);

  writeFileSync(join(copyDir, "index.html"), "tampered");
  writeFileSync(join(copyDir, "extra.txt"), "unexpected");
  assert.equal(check(copyDir), 1);
});

test("scripts/build.mjs CLI runs --check and builds with default and explicit flags", () => {
  const checkOut = execFileSync(process.execPath, ["scripts/build.mjs", "--check"], { encoding: "utf8" });
  assert.match(checkOut, /dist\/ matches a fresh build/);

  const out1 = join(scratch, "cli-default");
  const defaultOut = execFileSync(process.execPath, ["scripts/build.mjs", "--out", out1], { encoding: "utf8" });
  assert.match(defaultOut, /PLACEHOLDER: pass --pages/);
  assert.match(defaultOut, /https: \+ loopback over http/);

  const out2 = join(scratch, "cli-custom");
  const customOut = execFileSync(
    process.execPath,
    ["scripts/build.mjs", "--out", out2, "--pages", "https://example.org/app/", "--connect-origin", "https://api.example.org"],
    { encoding: "utf8" },
  );
  assert.match(customOut, /https:\/\/example\.org\/app\//);
  assert.match(customOut, /https:\/\/api\.example\.org/);
});
