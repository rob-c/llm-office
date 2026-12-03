// Where the pane's own data files come from: the copy (`ui/strings/en-GB.json`) and
// the Office.js reference (`references/officejs.json`).
//
// On the server they are fetched from the add-in's own origin. The direct build has
// no origin of its own to fetch from, so scripts/build-direct.mjs writes them into
// the page as `globalThis.__LLM_OFFICE_ASSETS__`, keyed by repository path, and the callers
// below read whichever they were given.

/** The inlined table, when this page is a direct build. */
export const inlinedAssets = () => {
  const table = globalThis.__LLM_OFFICE_ASSETS__;
  return table && typeof table === "object" ? table : null;
};

/** The text of an asset, by the URL the caller already resolved. */
export async function readAsset(url, { fetchImpl = fetch } = {}) {
  const where = url instanceof URL ? url : new URL(url);
  const inlined = inlinedAssets();
  if (inlined) {
    const key = where.pathname.replace(/^\/+/, "");
    const text = inlined[key];
    // A direct build missing a file it reads is broken, and saying so beats a fetch to
    // a host that has nothing there.
    if (typeof text !== "string") throw new Error(`${key} is not in this build`);
    return text;
  }
  const res = await fetchImpl(where);
  if (!res.ok) throw new Error(`could not load ${where.pathname} (${res.status})`);
  return res.text();
}
