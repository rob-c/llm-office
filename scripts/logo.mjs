#!/usr/bin/env node
// Writes the logo's vector files from the geometry in scripts/icons.mjs:
//
//   npm run logo              # assets/logo*.svg, assets/logo-recipe.md and src/ui/logo.js
//   npm run logo -- --check   # exit 1 if any of them is stale, write nothing
//
// The PNG icons are not written here: scripts/build.mjs draws them into dist/ from the same
// numbers. After changing the mark, run this, then `npm run build`, then `npm run preview` and
// look at docs/logo-preview.png.

import { mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, join, resolve } from "node:path";
import { fileURLToPath } from "node:url";

import { logoFiles } from "./icons.mjs";

export const ROOT = join(fileURLToPath(new URL(".", import.meta.url)), "..");

/**
 * Write — or check — the logo's vector files.
 *
 * @param {string[]} [argv]        `--check` writes nothing and reports staleness instead
 * @param {object} [o]
 * @param {string} [o.root]        the tree to write into
 * @param {Function} [o.out]       where "wrote …" goes
 * @param {Function} [o.err]       where "stale: …" goes
 * @returns {number} 0 when everything matches (or was written), 1 when --check found a stale file
 */
export function logoMain(argv = process.argv.slice(2), { root = ROOT, out = (line) => console.log(line), err = (line) => console.error(line) } = {}) {
  const check = argv.includes("--check");
  let stale = 0;
  for (const [path, content] of Object.entries(logoFiles())) {
    const file = join(root, path);
    let current = null;
    try {
      current = readFileSync(file, "utf8");
    } catch {
      // Not there yet: it is stale by definition.
    }
    if (current === content) continue;
    stale += 1;
    if (check) {
      err(`stale: ${path}`);
    } else {
      mkdirSync(dirname(file), { recursive: true });
      writeFileSync(file, content, "utf8");
      out(`wrote ${path}`);
    }
  }

  if (check && stale) {
    err("Run `npm run logo` to regenerate.");
    return 1;
  }
  if (!stale) out("the logo files match scripts/icons.mjs");
  return 0;
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  process.exit(logoMain());
}
