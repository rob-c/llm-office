// The map of what the suite covers, as a check rather than a claim.
//
// The point of a large suite is that a new module cannot arrive without one: this file
// walks the import graph out of every test file and fails if a module under src/core or
// src/hosts is never reached. It also pins the two modules that are deliberately not
// reached, with the reason each one is different.

import assert from "node:assert/strict";
import test from "node:test";
import { readFileSync, readdirSync } from "node:fs";
import { dirname, join, relative, resolve } from "node:path";
import { fileURLToPath } from "node:url";

const ROOT = resolve(dirname(fileURLToPath(import.meta.url)), "..");

/** Every .js file under a directory, by path relative to the repository. */
function filesUnder(dir) {
  const out = [];
  const walk = (current) => {
    for (const entry of readdirSync(current, { withFileTypes: true })) {
      const full = join(current, entry.name);
      if (entry.isDirectory()) walk(full);
      else if (entry.name.endsWith(".js") || entry.name.endsWith(".mjs")) out.push(full);
    }
  };
  walk(join(ROOT, dir));
  return out;
}

/** The relative specifiers one file imports, whether statically or dynamically. */
function importsOf(path) {
  const source = readFileSync(path, "utf8");
  const specs = [];
  const pattern = /from\s+"(\.[^"]+)"|import\s+"(\.[^"]+)"|import\(\s*"(\.[^"]+)"\s*\)/g;
  for (const match of source.matchAll(pattern)) specs.push(match[1] ?? match[2] ?? match[3]);
  return specs;
}

/** Everything reachable from the test suite, as absolute paths. */
function reachable() {
  const seen = new Set();
  const queue = [...readdirSync(join(ROOT, "test")).filter((f) => f.endsWith(".mjs")).map((f) => join(ROOT, "test", f))];
  while (queue.length) {
    const path = queue.pop();
    if (seen.has(path)) continue;
    seen.add(path);
    for (const spec of importsOf(path)) {
      const next = resolve(dirname(path), spec);
      if (!seen.has(next)) {
        try {
          readFileSync(next, "utf8");
        } catch {
          continue; // a specifier that is not a file (a package, a generated asset)
        }
        queue.push(next);
      }
    }
  }
  return seen;
}

const REACHED = reachable();
const rel = (path) => relative(ROOT, path);

/** Modules that are deliberately not imported by any test, and why. */
const NOT_REACHED = {
  "src/ui/app.js": "the pane's 3,000-line DOM controller: it needs a document and Office.js, so it is exercised piecewise through the core modules it calls",
};

test("the import graph was actually walked, rather than returning nothing", () => {
  const files = [...REACHED].filter((p) => rel(p).startsWith("src/"));
  assert.ok(files.length > 30, `only ${files.length} src modules reached`);
});

test("every core module is reached by the suite, so a new one cannot arrive untested", () => {
  const unreached = filesUnder("src/core")
    .filter((path) => !REACHED.has(path))
    .map(rel);
  assert.deepEqual(unreached, [], `no test reaches: ${unreached.join(", ")}`);
});

test("every host adapter module is reached by the suite", () => {
  const unreached = filesUnder("src/hosts")
    .filter((path) => !REACHED.has(path))
    .map(rel);
  assert.deepEqual(unreached, []);
});

test("the only unreached source file is the one listed, with its reason", () => {
  const unreached = filesUnder("src")
    .filter((path) => !REACHED.has(path))
    .map(rel)
    .sort();
  assert.deepEqual(unreached, Object.keys(NOT_REACHED).sort());
});

test("the pane's markup and stylesheet ship as files, not as a build-time string", () => {
  // Neither is imported by anything, and neither needs to be: they are read by the build.
  for (const file of ["src/ui/taskpane.html", "src/ui/app.css"]) {
    assert.ok(readFileSync(join(ROOT, file), "utf8").length > 0, file);
  }
});

// ─────────────────────────────────────────────────────── the one generated module

test("the pane's header mark is inline SVG with no xmlns, which is what keeps www.w3.org out of the page", async () => {
  const { LOGO_MARK_SVG } = await import("../src/ui/logo.js");
  assert.match(LOGO_MARK_SVG, /^<svg /);
  assert.match(LOGO_MARK_SVG, /<\/svg>$/);
  assert.equal(/<svg[^>]*xmlns/.test(LOGO_MARK_SVG), false, "an xmlns attribute here ships an address the contract does not explain");
});

test("the mark carries no address of any kind", async () => {
  const { LOGO_MARK_SVG } = await import("../src/ui/logo.js");
  assert.equal(/https?:\/\//.test(LOGO_MARK_SVG), false);
});

test("the mark is drawn from the palette rather than fetched", async () => {
  const { LOGO_MARK_SVG } = await import("../src/ui/logo.js");
  assert.match(LOGO_MARK_SVG, /#[0-9A-F]{6}/i);
  assert.equal(/<image|xlink:href/.test(LOGO_MARK_SVG), false);
});
