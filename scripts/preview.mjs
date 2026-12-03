#!/usr/bin/env node
// The contact sheet: docs/logo-preview.png, the mark at every size on a white and a dark
// background, and both lockups. Nobody believes an icon set until they have seen it at 16 px
// next to the one they designed, and this is the picture that settles it.
//
//   npm run preview
//
// A Chromium-family browser renders it, because a browser is the one SVG renderer every
// machine already has. The build itself needs nothing but Node — the icons in dist/ are drawn
// by scripts/icons.mjs — so this command is for looking at the mark, not for shipping it.
// The five sizes are the PNG icons themselves, exactly the bytes the build writes into dist/,
// and the lockups are the files in assets/. Everything is placed as a data: URL, so no page
// here points at anything outside itself.

import { execFileSync } from "node:child_process";
import { existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { join, resolve } from "node:path";
import { tmpdir } from "node:os";
import { fileURLToPath } from "node:url";

import { icon, LOCKUP as LOCKUP_BOX } from "./icons.mjs";

export const ROOT = join(fileURLToPath(new URL(".", import.meta.url)), "..");
const OUT = join(ROOT, "docs", "logo-preview.png");
const SIZES = [128, 80, 64, 32, 16];

const CANDIDATES = [
  process.env.CHROME,
  "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
  "/Applications/Chromium.app/Contents/MacOS/Chromium",
  "/Applications/Brave Browser.app/Contents/MacOS/Brave Browser",
  "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
  "/usr/bin/google-chrome",
  "/usr/bin/chromium",
  "/usr/bin/chromium-browser",
  "/snap/bin/chromium",
  "C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe",
  "C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe",
].filter(Boolean);

const asset = (name) => readFileSync(join(ROOT, "assets", name), "utf8");
const dataUri = (svg) => `data:image/svg+xml,${encodeURIComponent(svg)}`;

const pngUri = (size) => `data:image/png;base64,${icon(size).toString("base64")}`;
const LOCKUP = dataUri(asset("logo-lockup.svg"));
const LOCKUP_DARK = dataUri(asset("logo-lockup-dark.svg"));

/** One panel: the five sizes at their real pixels, then the lockup for this background. */
function panel(theme, lockup) {
  const sizes = SIZES.map((size) => {
    return `<figure><img src="${pngUri(size)}" width="${size}" height="${size}" alt="the mark at ${size} px"><figcaption>${size} px</figcaption></figure>`;
  }).join("\n      ");
  return `<section class="panel ${theme}">
    <h1>llm-office — the mark on ${theme === "light" ? "white" : "dark"}</h1>
    <div class="sizes">
      ${sizes}
    </div>
    <div class="lockup"><img src="${lockup}" width="${LOCKUP_BOX.width}" height="${LOCKUP_BOX.height}" alt="the llm-office lockup"></div>
  </section>`;
}

const HTML = `<!doctype html>
<html lang="en"><head><meta charset="utf-8"><title>llm-office logo preview</title>
<style>
  :root { color-scheme: light; }
  * { box-sizing: border-box; }
  body {
    margin: 0;
    padding: 22px;
    width: 1000px;
    background: #eef0f4;
    font: 12px/1.4 -apple-system, BlinkMacSystemFont, "Segoe UI", system-ui, Roboto, Arial, sans-serif;
    color: #1b1b1c;
  }
  .panel { border-radius: 14px; padding: 18px 22px 14px; margin-bottom: 18px; box-shadow: 0 1px 2px rgba(11,18,32,.10); }
  .panel.light { background: #ffffff; }
  .panel.dark { background: #0b1220; color: #f1f5f9; }
  h1 { margin: 0 0 14px; font-size: 11px; font-weight: 600; letter-spacing: .08em; text-transform: uppercase; opacity: .55; }
  .sizes { display: flex; align-items: flex-end; gap: 34px; }
  figure { margin: 0; text-align: center; }
  figure img { display: block; }
  figcaption { margin-top: 8px; font-size: 10px; opacity: .5; letter-spacing: .04em; }
  .lockup { margin-top: 18px; padding-top: 14px; border-top: 1px solid rgba(120,130,150,.22); }
  .lockup img { display: block; }
</style></head>
<body>
  ${panel("light", LOCKUP)}
  ${panel("dark", LOCKUP_DARK)}
</body></html>`;

/**
 * Render the contact sheet.
 *
 * @param {string[]} [argv]  nothing is read from it yet; kept so the entry point has one shape
 * @param {object} [o]
 * @param {string} [o.root]        the tree whose assets and docs folder are used
 * @param {string[]} [o.candidates] browser binaries to look for, in order
 * @param {Function} [o.exists]    how to tell whether one is there
 * @param {Function} [o.exec]      how the browser is run
 * @param {Function} [o.out]
 * @param {Function} [o.err]
 * @returns {number} 0 when the picture was written
 */
export function previewMain(argv = process.argv.slice(2), { root = ROOT, candidates = CANDIDATES, exists = existsSync, exec = execFileSync, out = (line) => console.log(line), err = (line) => console.error(line) } = {}) {
  void argv;
  const target = join(root, "docs", "logo-preview.png");
  const browser = candidates.find((candidate) => exists(candidate));
  mkdirSync(join(root, "docs"), { recursive: true });

  if (!browser) {
    err("No Chromium-family browser was found for the contact sheet.");
    err(`Set CHROME to one, or open ${join("docs", "logo-preview.html")} and screenshot it.`);
    writeFileSync(join(root, "docs", "logo-preview.html"), HTML, "utf8");
    return 1;
  }

  const work = mkdtempSync(join(tmpdir(), "llm-office-preview-"));
  const page = join(work, "preview.html");
  writeFileSync(page, HTML, "utf8");

  let failure = null;
  try {
    exec(
      browser,
      [
        "--headless",
        "--disable-gpu",
        "--no-sandbox",
        "--no-first-run",
        "--no-default-browser-check",
        "--disable-extensions",
        "--hide-scrollbars",
        "--force-device-scale-factor=1",
        `--user-data-dir=${join(work, "profile")}`,
        // Two panels of a fixed height, plus a little slack so a wider font cannot clip the
        // bottom lockup: the sheet is a picture to look at, not a layout to maintain.
        "--window-size=1000,760",
        `--screenshot=${target}`,
        `file://${page}`,
      ],
      { stdio: ["ignore", "ignore", "pipe"] },
    );
  } catch (error) {
    failure = String(error.stderr ?? "").trim() || `exit ${error.status}`;
  }

  // The page stays behind when the render failed, because opening it by hand is the next step.
  if (failure) {
    err(`${browser} did not render the contact sheet: ${failure.split("\n").slice(-2).join(" ")}`);
    err(`The page it was given is still there: ${page}`);
    return 1;
  }
  if (!exists(target)) {
    err(`The browser exited without writing ${target}`);
    return 1;
  }
  rmSync(work, { recursive: true, force: true });
  out(`wrote ${join("docs", "logo-preview.png")} — ${SIZES.join(", ")} px on white and on dark, plus both lockups`);
  return 0;
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  process.exit(previewMain());
}
