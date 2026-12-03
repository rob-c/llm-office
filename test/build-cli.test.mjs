// The build, as a command: the comparison against a committed bundle, and the summary the
// command prints.
//
// The comparison is the thing `npm run verify` is for, so each way it can differ gets its own
// case: a file that is missing, a file whose bytes changed, and a file in the committed folder
// that this tree does not build at all.

import assert from "node:assert/strict";
import test from "node:test";
import { existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { join, relative } from "node:path";
import { tmpdir } from "node:os";
import { spawnSync } from "node:child_process";
import { fileURLToPath } from "node:url";

import { DEFAULT_PAGES_URL, PAGE, ROOT, build, buildCli, buildManifest, buildPage, bundle, check, transformModule } from "../scripts/build.mjs";

const homes = [];
process.on("exit", () => {
  for (const home of homes) rmSync(home, { recursive: true, force: true });
});

/** Bundle a tree written out on disk, so the import graph can be walked without the real one. */
function bundleFrom(files, entry) {
  const root = scratch();
  for (const [name, content] of Object.entries(files)) {
    mkdirSync(join(root, name, ".."), { recursive: true });
    writeFileSync(join(root, name), content, "utf8");
  }
  return bundle(entry, root);
}

function scratch() {
  const dir = mkdtempSync(join(tmpdir(), "llm-office-build-test-"));
  homes.push(dir);
  return dir;
}

function recorder() {
  const out = [];
  const err = [];
  return { out: (line) => out.push(line), err: (line) => err.push(line), text: () => out.join("\n"), errors: () => err.join("\n") };
}

/** A build that writes exactly the files given, so the comparison can be tested on its own. */
const fakeBuild = (files) => (options) => {
  mkdirSync(options.outDir, { recursive: true });
  for (const [name, content] of Object.entries(files)) writeFileSync(join(options.outDir, name), content, "utf8");
  return { outDir: options.outDir, raw: 1234 * 8, gzip: 300, modules: ["a.js"], manifests: ["manifest.xml"] };
};

test("a committed folder that matches the build line for line passes", () => {
  const committed = scratch();
  writeFileSync(join(committed, "index.html"), "the page", "utf8");
  writeFileSync(join(committed, "manifest.xml"), "<OfficeApp/>", "utf8");
  const io = recorder();
  const code = check({ committed, scratch: scratch(), buildOnce: fakeBuild({ "index.html": "the page", "manifest.xml": "<OfficeApp/>" }), ...io });
  assert.equal(code, 0, io.errors());
  assert.match(io.text(), /matches a fresh build: 2 files, 9\.6 kB page/);
});

test("a file the build makes and the folder does not have is named", () => {
  const committed = scratch();
  writeFileSync(join(committed, "index.html"), "the page", "utf8");
  const io = recorder();
  assert.equal(check({ committed, scratch: scratch(), buildOnce: fakeBuild({ "index.html": "the page", "icon-16.png": "png" }), ...io }), 1);
  assert.match(io.errors(), /icon-16\.png: missing from /);
  assert.match(io.errors(), /is not what this tree builds/);
});

test("a file whose bytes changed is named, and so is one this tree would not build", () => {
  const committed = scratch();
  writeFileSync(join(committed, "index.html"), "an older page", "utf8");
  writeFileSync(join(committed, "leftover.txt"), "from an older build", "utf8");
  const io = recorder();
  assert.equal(check({ committed, scratch: scratch(), buildOnce: fakeBuild({ "index.html": "the page" }), ...io }), 1);
  assert.match(io.errors(), /index\.html: .* differs from a fresh build/);
  assert.match(io.errors(), /leftover\.txt: in .* but not built by this tree/);
});

test("a committed folder that is not there at all is every file missing, not a crash", () => {
  const committed = join(scratch(), "not-built-yet");
  const io = recorder();
  assert.equal(check({ committed, scratch: scratch(), buildOnce: fakeBuild({ "index.html": "the page" }), ...io }), 1);
  assert.match(io.errors(), /index\.html: missing from/);
});

// ──────────────────────────────────────────────────────── the command itself

test("--check compares dist/ with a fresh build of this tree, and it matches", () => {
  const io = recorder();
  assert.equal(buildCli(["--check"], io), 0, io.errors());
  assert.match(io.text(), new RegExp(`^${ROOT.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")}/dist/ matches a fresh build: \\d+ files`));
});

test("a build into another folder prints what it made, and where the pane will be served from", () => {
  const target = join(scratch(), "site");
  const io = recorder();
  assert.equal(buildCli(["--out", target, "--pages", "https://llm.corp.example/llm/", "--connect-origin", "https://llm.corp.example"], io), 0, io.errors());
  const text = io.text();
  assert.match(text, new RegExp(`built ${relative(ROOT, target)}/`));
  assert.match(text, new RegExp(`${PAGE}  \\d+\\.\\d kB raw, \\d+\\.\\d kB gzipped — \\d+ modules, one script`));
  assert.match(text, /icon-16\.png/);
  assert.match(text, /manifest\.xml  \(Workbook, Document, Presentation\)/);
  assert.match(text, /network-contract\.txt/);
  assert.match(text, /pages {4}https:\/\/llm\.corp\.example\/llm\//);
  assert.match(text, /connect {2}https:\/\/llm\.corp\.example/);
  assert.ok(existsSync(join(target, PAGE)));
  assert.ok(existsSync(join(target, "manifest.xml")));
});

test("a build with nothing said about the address says the address is a placeholder", () => {
  const target = join(scratch(), "site");
  const io = recorder();
  buildCli(["--out", target], io);
  assert.match(io.text(), new RegExp(`pages {4}${DEFAULT_PAGES_URL.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")} \\(PLACEHOLDER: pass --pages\\)`));
  assert.match(io.text(), /connect {2}https: \+ loopback over http/, "no pinning means the policy's own answer");
});

test("the build runs as a program: --check exits on the answer, and a build writes where it was told", () => {
  const script = fileURLToPath(new URL("../scripts/build.mjs", import.meta.url));
  assert.match(readFileSync(script, "utf8"), /^#!\/usr\/bin\/env node\n/);
  const verified = spawnSync(process.execPath, [script, "--check"], { encoding: "utf8" });
  assert.equal(verified.status, 0, verified.stderr);
  const target = join(scratch(), "cli-site");
  const built = spawnSync(process.execPath, [script, "--out", target], { encoding: "utf8" });
  assert.equal(built.status, 0, built.stderr);
  assert.ok(existsSync(join(target, PAGE)));
  assert.match(built.stdout, /\(PLACEHOLDER: pass --pages\)/);
});

test("a module that exports a list, or renames on the way out, is bundled like any other", () => {
  // The tree itself writes `export function` and `export const`; the list form is supported
  // because a module may be written either way, so it is tested directly.
  const body = transformModule(
    ["const one = 1;", "const two = 2;", "export { one, two as second };"].join("\n"),
    "src/example.js",
  );
  const exported = body.slice(body.indexOf("__llmExport("));
  assert.match(exported, /one/);
  assert.match(exported, /second: two/);
  assert.equal(/^[ \t]*export\s/m.test(body), false, "no export statement survives");
});

test("an import a one-file build cannot resolve, or cannot express, is an error that names the file", () => {
  // A package: the page has no server to fetch it from, and this build will not pretend.
  assert.throws(() => transformModule('import { readFileSync } from "node:fs";', "src/example.js"), /src\/example\.js imports "node:fs", which a one-file build cannot resolve/);
  // A default import is a shape the transform does not handle: it says so rather than shipping
  // a module with an import statement still in it.
  assert.throws(() => bundleFrom({ "src/entry.js": 'import x from "./other.js";\nexport const y = x;' }, "src/entry.js"), /a import statement survived the build; scripts\/build\.mjs must learn it/);
});

test("an aliased import is bundled under the name the module uses, and nothing else", () => {
  const body = transformModule(['import { one as uno, two } from "./other.js";', "export const sum = uno + two;"].join("\n"), "src/example.js");
  assert.match(body, /const \{ one: uno, two \} = await __llmRequire\("src\/other\.js"\);/);
});

test("a template that has lost a marker, or a manifest that has, is an error rather than a quiet page", () => {
  const template = '<!doctype html><html><head><!-- BUILD:META --></head><body></body></html>';
  assert.throws(() => buildPage({ template, css: "", pagesUrl: "https://you.github.io/llm-office/", origins: null }), /src\/ui\/taskpane\.html has changed: <!-- BUILD:FAVICON --> is not there/);

  assert.throws(() => buildManifest("<OfficeApp><!-- no marker here --></OfficeApp>", { pagesUrl: "https://you.github.io/llm-office/" }), /a manifest lost its <!-- PLACEHOLDER --> marker/);
  // A manifest whose template has no placeholder is refused by the renderer underneath, which is
  // what stops an unrendered manifest ever reaching a build.
  assert.throws(
    () => buildManifest("<OfficeApp><!-- PLACEHOLDER -->__PAGES_URL__</OfficeApp>", { pagesUrl: "https://you.github.io/__PAGES_URL__/" }),
    /still contains __PAGES_URL__ after rendering/,
    "an address that carries the placeholder would put it back in the manifest",
  );
});

test("with no --out, the build goes to dist/ and says so", () => {
  const io = recorder();
  // The build itself is faked: the point here is which folder it would have written to.
  // The build is faked and writes nowhere that matters: it only reports which folder it was
  // pointed at.
  const writes = [];
  const code = buildCli([], {
    ...io,
    buildOnce: (options) => {
      writes.push(options.outDir);
      return { outDir: options.outDir, raw: 1024, gzip: 512, modules: ["a.js"], manifests: ["manifest.xml"] };
    },
  });
  assert.equal(code, 0, io.errors());
  assert.deepEqual(writes, [join(ROOT, "dist")], "the default output is dist/");
  assert.match(io.text(), /^built dist\/$/m);
});

test("with no streams given, the build's own command speaks to the console", () => {
  // The defaults are what a person running `npm run build` gets: console.log and console.error,
  // spied on here so the test's own output stays readable.
  const said = [];
  const logged = console.log;
  const errored = console.error;
  console.log = (line) => said.push(`out ${line}`);
  console.error = (line) => said.push(`err ${line}`);
  try {
    assert.equal(buildCli(["--check"]), 0);
    // And the comparison itself, with its own defaults: once passing, once failing.
    const committed = scratch();
    writeFileSync(join(committed, "index.html"), "the page", "utf8");
    assert.equal(check({ committed, scratch: scratch(), buildOnce: fakeBuild({ "index.html": "the page" }) }), 0);
    assert.equal(check({ committed, scratch: scratch(), buildOnce: fakeBuild({ "index.html": "a different page" }) }), 1);
    // --check hands its own streams to the comparison, which is how a difference reaches stderr.
    assert.equal(
      buildCli(["--check"], {
        checkOnce: ({ err }) => {
          err("a difference in the build");
          return 1;
        },
      }),
      1,
    );
  } finally {
    console.log = logged;
    console.error = errored;
  }
  assert.match(said.join("\n"), /^out .*dist\/ matches a fresh build/m);
  assert.match(said.join("\n"), /^err .* is not what this tree builds:/m);
});
