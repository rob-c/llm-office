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
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";

import { logoFiles } from "./icons.mjs";

const ROOT = join(fileURLToPath(new URL(".", import.meta.url)), "..");
const check = process.argv.includes("--check");

let stale = 0;
for (const [path, content] of Object.entries(logoFiles())) {
  const file = join(ROOT, path);
  let current = null;
  try {
    current = readFileSync(file, "utf8");
  } catch {
    // Not there yet: it is stale by definition.
  }
  if (current === content) continue;
  stale += 1;
  if (check) {
    console.error(`stale: ${path}`);
  } else {
    mkdirSync(dirname(file), { recursive: true });
    writeFileSync(file, content, "utf8");
    console.log(`wrote ${path}`);
  }
}

if (check && stale) {
  console.error("Run `npm run logo` to regenerate.");
  process.exit(1);
}
if (!stale) console.log("the logo files match scripts/icons.mjs");
