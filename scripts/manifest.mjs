#!/usr/bin/env node
// The one manifest, rendered: manifests/manifest.xml has a single parameter — the Pages URL —
// and this module is the only code that fills it in. Two callers use it, and they must not be
// able to disagree:
//
//   scripts/build.mjs      writes dist/manifest.xml, which is what GitHub Pages serves
//   scripts/sideload.mjs   writes the same bytes where a local Office app looks for a
//                          sideloaded add-in, with no build step and no network
//
// Rendering is a string replacement of __PAGES_URL__, deliberately: no XML library, no
// dependency, and the template stays readable in a diff.

import { execFileSync } from "node:child_process";
import { readFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";

export const ROOT = join(dirname(fileURLToPath(import.meta.url)), "..");
/** The manifest's file name, source and build output alike. */
export const MANIFEST_FILE = "manifest.xml";
/** Outlook MailApp manifest (Office XML requires Mailbox add-ins in a separate MailApp file). */
export const OUTLOOK_MANIFEST_FILE = "manifest-outlook.xml";
/** Where the templates live, relative to the repository root. */
export const MANIFEST_SOURCE = join("manifests", MANIFEST_FILE);
export const OUTLOOK_MANIFEST_SOURCE = join("manifests", OUTLOOK_MANIFEST_FILE);
/** The template's one parameter. */
export const PAGES_PLACEHOLDER = "__PAGES_URL__";
/** The value __PAGES_URL__ takes when nobody says otherwise: obviously not a real host. */
export const DEFAULT_PAGES_URL = "https://your-github-user.github.io/llm-office/";
/** Where `npm run serve` serves the pane from, and what `sideload install --self-hosted` points Office at. */
export const SELF_HOSTED_PORT = 8443;
export const SELF_HOSTED_URL = `https://localhost:${SELF_HOSTED_PORT}/`;

/** The template, as written. */
export function manifestSource(root = ROOT) {
  return readFileSync(join(root, MANIFEST_SOURCE), "utf8");
}

/** The Outlook MailApp manifest template, as written. */
export function outlookManifestSource(root = ROOT) {
  return readFileSync(join(root, OUTLOOK_MANIFEST_SOURCE), "utf8");
}

/**
 * The manifest with the Pages URL in it — the bytes dist/ is served with and the bytes the
 * sideloader puts in a wef folder.
 * @param {{pagesUrl: string, source?: string}} o
 */
export function renderManifest({ pagesUrl, source = manifestSource() }) {
  if (!pagesUrl) throw new Error("a manifest needs the Pages URL to render: pass --url or --pages");
  const filled = source.replaceAll(PAGES_PLACEHOLDER, pagesUrl);
  if (filled.includes(PAGES_PLACEHOLDER)) {
    throw new Error(`the manifest still contains ${PAGES_PLACEHOLDER} after rendering`);
  }
  return filled;
}

/** The add-in's Id, which is also the name the Windows sideload registry value uses. */
export function manifestId(xml) {
  const match = xml.match(/<Id>([0-9a-fA-F-]{36})<\/Id>/);
  if (!match) throw new Error("the manifest has no <Id> GUID");
  return match[1];
}

/**
 * A base a page can be loaded from: https, absolute, ending in a slash. Office will not load a
 * task pane from anything else, so both callers refuse it here rather than at the host.
 */
export function normalisePagesUrl(value) {
  let url;
  try {
    url = new URL(String(value ?? ""));
  } catch {
    throw new Error("--url must be the https address the bundle is served from, e.g. --url https://you.github.io/llm-office/");
  }
  if (url.protocol !== "https:") throw new Error(`the Pages URL must be https, not ${url.protocol.replace(":", "")}`);
  if (url.search || url.hash) throw new Error("the Pages URL must not carry a query or a fragment");
  if (url.username || url.password) throw new Error("the Pages URL must not carry a username or a password");
  const path = url.pathname.endsWith("/") ? url.pathname : `${url.pathname}/`;
  return `${url.origin}${path}`;
}

/** `git@github.com:Owner/repo.git` or `https://github.com/Owner/repo` → that repository's Pages address. */
export function pagesUrlFromRemote(remote) {
  const match = /github\.com[:/]+([^/\s]+)\/([^/\s]+?)(?:\.git)?\/?$/i.exec(String(remote ?? "").trim());
  if (!match) return null;
  const owner = match[1].toLowerCase();
  const repo = match[2];
  // A repository named owner.github.io is served at the root; every other one under its name.
  return repo.toLowerCase() === `${owner}.github.io` ? `https://${owner}.github.io/` : `https://${owner}.github.io/${repo}/`;
}

/**
 * Where the pane is fetched from when nobody says: GitHub Pages. In order — the
 * LLM_OFFICE_PAGES_URL variable, package.json's "homepage", then the Pages address of this
 * checkout's `origin` remote, which is where .github/workflows/pages.yml publishes it. Read
 * from local files only; nothing is contacted. Null when none of them names an address.
 */
export function defaultPagesUrl({ env = process.env, root = ROOT, remote = undefined, local = true } = {}) {
  const candidates = [];
  if (env?.LLM_OFFICE_PAGES_URL) candidates.push([env.LLM_OFFICE_PAGES_URL, "LLM_OFFICE_PAGES_URL"]);
  // `local: false` is for a caller with an injected environment (the tests): the variable
  // only, so the answer does not depend on which checkout the test happens to run in.
  if (!local) root = null;
  try {
    if (!root) throw new Error("no checkout to read");
    const homepage = JSON.parse(readFileSync(join(root, "package.json"), "utf8")).homepage;
    if (typeof homepage === "string" && homepage) candidates.push([homepage, "package.json homepage"]);
  } catch {
    // No package.json to read: fall through to the remote.
  }
  let origin = remote;
  if (!root) origin = remote ?? null;
  if (origin === undefined) {
    try {
      origin = execFileSync("git", ["-C", root, "config", "--get", "remote.origin.url"], { encoding: "utf8", stdio: ["ignore", "pipe", "ignore"] }).trim();
    } catch {
      origin = null;
    }
  }
  const fromRemote = pagesUrlFromRemote(origin);
  if (fromRemote) candidates.push([fromRemote, "GitHub Pages for this checkout's origin remote"]);
  for (const [value, source] of candidates) {
    try {
      return { url: normalisePagesUrl(value), source };
    } catch {
      // Not an https address: try the next source.
    }
  }
  return null;
}
