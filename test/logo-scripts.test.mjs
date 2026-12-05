// The two scripts that are about the mark rather than about the add-in: `npm run logo`, which
// writes the vector files from the geometry in scripts/icons.mjs, and `npm run preview`, which
// renders the contact sheet in docs/.
//
// Both are run against a throwaway tree, so a test can be stale, can be fresh, and can fail
// without touching the repository's own assets.

import assert from "node:assert/strict";
import test from "node:test";
import { existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { tmpdir } from "node:os";
import { spawnSync } from "node:child_process";
import { fileURLToPath } from "node:url";

import { logoFiles } from "../scripts/icons.mjs";
import { logoMain } from "../scripts/logo.mjs";
import { previewMain } from "../scripts/preview.mjs";

const homes = [];
process.on("exit", () => {
  for (const home of homes) rmSync(home, { recursive: true, force: true });
});

function scratch() {
  const dir = mkdtempSync(join(tmpdir(), "llm-office-logo-"));
  homes.push(dir);
  return dir;
}

function recorder() {
  const out = [];
  const err = [];
  return { out: (line) => out.push(line), err: (line) => err.push(line), text: () => out.join("\n"), errors: () => err.join("\n") };
}

// ─────────────────────────────────────────────────────────── npm run logo

test("the logo files are written from the geometry, and a second run writes nothing", () => {
  const root = scratch();
  const io = recorder();
  assert.equal(logoMain([], { root, ...io }), 0);
  for (const [path, content] of Object.entries(logoFiles())) {
    assert.equal(readFileSync(join(root, path), "utf8"), content, `${path} was not written`);
  }
  assert.match(io.text(), /^wrote /m);

  const again = recorder();
  assert.equal(logoMain([], { root, ...again }), 0);
  assert.match(again.text(), /the logo files match scripts\/icons\.mjs/);
  assert.equal(/^wrote /m.test(again.text()), false, "nothing was rewritten");
});

test("--check names every stale file and writes nothing", () => {
  const root = scratch();
  logoMain([], { root, ...recorder() });
  const first = Object.keys(logoFiles())[0];
  writeFileSync(join(root, first), "<svg>hand edited</svg>", "utf8");

  const io = recorder();
  assert.equal(logoMain(["--check"], { root, ...io }), 1);
  assert.equal(io.errors(), `stale: ${first}\nRun \`npm run logo\` to regenerate.`);
  assert.equal(readFileSync(join(root, first), "utf8"), "<svg>hand edited</svg>", "a check does not repair what it finds");

  // A file that is missing is stale by definition.
  rmSync(join(root, first));
  const missing = recorder();
  assert.equal(logoMain(["--check"], { root, ...missing }), 1);
  assert.match(missing.errors(), new RegExp(`stale: ${first.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")}`));
});

test("--check on a tree that matches says nothing is wrong, and exits 0", () => {
  const root = scratch();
  logoMain([], { root, ...recorder() });
  const io = recorder();
  assert.equal(logoMain(["--check"], { root, ...io }), 0);
  assert.equal(io.errors(), "");
  assert.match(io.text(), /match scripts\/icons\.mjs/);
});

test("the script runs as a program, with a shebang and an exit code", () => {
  const script = fileURLToPath(new URL("../scripts/logo.mjs", import.meta.url));
  assert.match(readFileSync(script, "utf8"), /^#!\/usr\/bin\/env node\n/);
  const check = spawnSync(process.execPath, [script, "--check"], { encoding: "utf8" });
  assert.equal(check.status, 0, check.stderr, "the repository's own logo files match their source");
});

// ──────────────────────────────────────────────────────── npm run preview

test("the contact sheet is a page with both panels, every size, and nothing fetched", () => {
  // The page is built at import time from the icons and the two lockups in assets/.
  const source = readFileSync(fileURLToPath(new URL("../scripts/preview.mjs", import.meta.url)), "utf8");
  assert.match(source, /data:image\/svg\+xml,/);
  assert.match(source, /data:image\/png;base64,/);
  assert.match(source, /panel\("light", LOCKUP\)/);
  assert.match(source, /panel\("dark", LOCKUP_DARK\)/);
  assert.match(source, /SIZES = \[128, 80, 64, 32, 16\]/);
  // No http address anywhere: everything the page shows is inside it.
  const addresses = [...source.matchAll(/https?:\/\/[^\s"'`]+/g)].map((match) => match[0]).filter((url) => !url.startsWith("http://www.w3.org"));
  assert.deepEqual(addresses, []);
});

test("with a browser, the sheet is rendered and the working folder is thrown away", () => {
  const root = scratch();
  mkdirSync(join(root, "assets"), { recursive: true });
  for (const lockup of ["logo-lockup.svg", "logo-lockup-dark.svg"]) {
    writeFileSync(join(root, "assets", lockup), `<svg xmlns="http://www.w3.org/2000/svg"><text>${lockup}</text></svg>`, "utf8");
  }
  const io = recorder();
  let ran = null;
  const code = previewMain([], {
    root,
    candidates: ["/fake/chrome"],
    exists: () => true,
    exec: (file, argv) => {
      ran = { file, argv };
      // A real browser writes the screenshot; this one does the same.
      const target = argv.find((arg) => arg.startsWith("--screenshot=")).split("=")[1];
      writeFileSync(target, "PNG", "utf8");
    },
    ...io,
  });
  assert.equal(code, 0, io.errors());
  assert.equal(ran.file, "/fake/chrome");
  assert.equal(ran.argv.includes("--headless"), true);
  assert.match(io.text(), /^wrote docs\/logo-preview\.png — 128, 80, 64, 32, 16 px on white and on dark, plus both lockups/);
  assert.ok(existsSync(join(root, "docs", "logo-preview.png")));
});

test("with no browser, the page is left where a person can open it, and the run fails", () => {
  const root = scratch();
  mkdirSync(join(root, "assets"), { recursive: true });
  for (const lockup of ["logo-lockup.svg", "logo-lockup-dark.svg"]) writeFileSync(join(root, "assets", lockup), "<svg/>", "utf8");
  const io = recorder();
  assert.equal(previewMain([], { root, candidates: [], exists: () => false, ...io }), 1);
  assert.match(io.errors(), /No Chromium-family browser was found for the contact sheet/);
  assert.match(io.errors(), /Set CHROME to one, or open docs\/logo-preview\.html/);
  const page = readFileSync(join(root, "docs", "logo-preview.html"), "utf8");
  assert.match(page, /^<!doctype html>/);
  assert.match(page, /llm-office logo preview/);
});

test("a browser that fails, or writes nothing, is reported with what to do next", () => {
  const root = scratch();
  mkdirSync(join(root, "assets"), { recursive: true });
  for (const lockup of ["logo-lockup.svg", "logo-lockup-dark.svg"]) writeFileSync(join(root, "assets", lockup), "<svg/>", "utf8");

  const failed = recorder();
  const thrown = Object.assign(new Error("boom"), { stderr: "first line\nsecond line\nthird line\n" });
  assert.equal(
    previewMain([], {
      root,
      candidates: ["/fake/chrome"],
      exists: (path) => path === "/fake/chrome",
      exec: () => {
        throw thrown;
      },
      ...failed,
    }),
    1,
  );
  assert.match(failed.errors(), /\/fake\/chrome did not render the contact sheet: second line third line/, "the last two lines, and no more");
  assert.match(failed.errors(), /The page it was given is still there: /);

  // A browser that exits cleanly without writing anything is not a success either.
  const quiet = recorder();
  assert.equal(
    previewMain([], {
      root,
      candidates: ["/fake/chrome"],
      exists: (path) => path === "/fake/chrome" || existsSync(join(root, path)),
      exec: () => {},
      ...quiet,
    }),
    1,
  );
  assert.match(quiet.errors(), /The browser exited without writing .*logo-preview\.png/);
});

test("a browser that fails without saying why is reported with its exit code", () => {
  const root = scratch();
  mkdirSync(join(root, "assets"), { recursive: true });
  for (const lockup of ["logo-lockup.svg", "logo-lockup-dark.svg"]) writeFileSync(join(root, "assets", lockup), "<svg/>", "utf8");
  const io = recorder();
  assert.equal(
    previewMain([], {
      root,
      candidates: ["/fake/chrome"],
      exists: (path) => path === "/fake/chrome",
      exec: () => {
        throw Object.assign(new Error("spawn failed"), { status: 7 });
      },
      ...io,
    }),
    1,
  );
  assert.match(io.errors(), /did not render the contact sheet: exit 7/);
});

test("npm run preview as a program: a browser that writes nothing is an exit code, not a crash", () => {
  const script = fileURLToPath(new URL("../scripts/preview.mjs", import.meta.url));
  assert.match(readFileSync(script, "utf8"), /^#!\/usr\/bin\/env node\n/);
  // CHROME is the first candidate. A directory exists and cannot be executed, so the run gets
  // a browser that will not start: the failure branch, and nothing in the repository written.
  const notABrowser = scratch();
  const result = spawnSync(process.execPath, [script], { encoding: "utf8", env: { ...process.env, CHROME: notABrowser } });
  assert.equal(result.status, 1, result.stderr);
  assert.match(result.stderr, /did not render the contact sheet: /);
  assert.match(result.stderr, /The page it was given is still there: /);
});

test("with no streams given, both scripts speak to the console", () => {
  const said = [];
  const logged = console.log;
  const errored = console.error;
  console.log = (line) => said.push(`out ${line}`);
  console.error = (line) => said.push(`err ${line}`);
  try {
    const root = scratch();
    assert.equal(logoMain([], { root }), 0);
    assert.equal(logoMain(["--check"], { root }), 0);
    // And once with a file that has gone, so the error stream is spoken to as well.
    const stale = scratch();
    logoMain([], { root: stale });
    rmSync(join(stale, Object.keys(logoFiles())[0]));
    assert.equal(logoMain(["--check"], { root: stale }), 1);
    mkdirSync(join(root, "assets"), { recursive: true });
    for (const lockup of ["logo-lockup.svg", "logo-lockup-dark.svg"]) writeFileSync(join(root, "assets", lockup), "<svg/>", "utf8");
    assert.equal(previewMain([], { root, candidates: [], exists: () => false }), 1);
    // A browser that writes the picture: the success line goes to the console too.
    assert.equal(
      previewMain([], {
        root,
        candidates: ["/fake/chrome"],
        exists: (path) => path === "/fake/chrome" || existsSync(path),
        exec: (_file, argv) => writeFileSync(argv.find((arg) => arg.startsWith("--screenshot=")).split("=")[1], "PNG", "utf8"),
      }),
      0,
    );
  } finally {
    console.log = logged;
    console.error = errored;
  }
  assert.match(said.join("\n"), /^out wrote /m);
  assert.match(said.join("\n"), /^err stale: /m);
  assert.match(said.join("\n"), /^err No Chromium-family browser was found/m);
  assert.match(said.join("\n"), /^out wrote docs\/logo-preview\.png/m);
});
