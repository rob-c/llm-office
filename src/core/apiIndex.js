// A small, curated Office.js reference the model can consult (docs/11 §8).
//
// The point is not completeness: it is that the model reads a real signature instead
// of inventing an API. `references/officejs.json` is the data; this is the search.
//
// This module is loaded by the pane as well as by Node, so it must not import
// anything from `node:` at the top level - one such import stops the whole pane.

import { readAsset } from "./assets.js";

const INDEX_URL = new URL("../../references/officejs.json", import.meta.url);
let cache = null;

/** Node (tests, scripts): read the index from disk, synchronously. */
export function loadApiIndex(path = INDEX_URL) {
  if (cache) return cache;
  const fs = globalThis.process?.getBuiltinModule?.("node:fs");
  if (!fs) throw new Error("the API index is not loaded: call fetchApiIndex() first");
  cache = JSON.parse(fs.readFileSync(path, "utf8"));
  return cache;
}

/**
 * The pane: fetch the index once from the add-in server.
 *
 * `fetchImpl` and `platform` are injectable so the fetch path can be exercised under
 * `node --test`, where `process.getBuiltinModule` always exists and would otherwise short-
 * circuit to the filesystem. The pane passes neither.
 *
 * @param {string} [url]
 * @param {{fetchImpl?: Function, platform?: {getBuiltinModule?: Function}|undefined, reset?: boolean}} [opts]
 */
export async function fetchApiIndex(url = INDEX_URL, { fetchImpl = fetch, platform = globalThis.process, reset = false } = {}) {
  if (reset) cache = null;
  if (cache) return cache;
  const filesystem = platform === null ? null : platform?.getBuiltinModule;
  if (filesystem) return loadApiIndex();
  // Beside the pane when a server serves it; inlined in the direct build (core/assets.js).
  cache = JSON.parse(await readAsset(url, { fetchImpl }));
  return cache;
}

/**
 * @param {string} query free text: an API name, a host, or a task word
 * @param {{host?: string, limit?: number, index?: object}} [opts]
 */
export function searchApi(query, { host = null, limit = 5, index = null } = {}) {
  const q = String(query ?? "").trim();
  if (!q) return { query, matches: [], note: "give an API name, a host, or a task word" };
  const data = index ?? loadApiIndex();
  const words = q.split(/\s+/).filter(Boolean).map((raw) => ({
    low: raw.toLowerCase(),
    parts: raw.replace(/([a-z])([A-Z])/g, "$1 $2").toLowerCase().split(/[^a-z0-9]+/).filter(Boolean),
  }));

  const scored = [];
  for (const entry of data.entries) {
    if (host && entry.host.toLowerCase() !== host.toLowerCase()) continue;
    const nameLow = entry.name.toLowerCase();
    const haystack = `${entry.host} ${entry.name} ${entry.signature} ${entry.note}`.toLowerCase();
    let score = 0;
    for (const { low, parts } of words) {
      if (nameLow === low) score += 10;
      else if (nameLow.includes(low)) score += 5;
      else if (haystack.includes(low)) score += 1;
      else if (parts.length > 1 && parts.every((p) => haystack.includes(p))) score += 1;
    }
    if (score > 0) scored.push({ entry, score });
  }

  scored.sort((a, b) => b.score - a.score || a.entry.name.localeCompare(b.entry.name));
  return { query, matches: scored.slice(0, limit).map((s) => s.entry) };
}

/** One line per match, for a tool result. */
export function formatMatches(result) {
  if (!result.matches.length) return `No API matched “${result.query}”. ${result.note ?? ""}`.trim();
  return result.matches
    .map((m) => `${m.host} · ${m.name} (${m.since})\n  ${m.signature}\n  ${m.note}`)
    .join("\n");
}
