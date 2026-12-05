// Where the pane's own data files come from.
//
// Two builds exist: the served one, which fetches its strings and the Office.js reference from
// its own origin, and the direct one, which has no origin and carries them inside the page. The
// same call has to work in both, and the direct build must never reach for the network — that
// is the whole point of it.

import assert from "node:assert/strict";
import test from "node:test";

import { inlinedAssets, readAsset } from "../src/core/assets.js";

const clear = () => {
  delete globalThis.__LLM_OFFICE_ASSETS__;
};

test("a served build fetches the file from the address the caller resolved", async (t) => {
  t.after(clear);
  clear();
  const seen = [];
  const text = await readAsset("https://pages.example/llm-office/strings/en-GB.json", {
    fetchImpl: async (url) => {
      seen.push(String(url));
      return { ok: true, status: 200, text: async () => '{"greeting":"hello"}' };
    },
  });
  assert.equal(text, '{"greeting":"hello"}');
  assert.deepEqual(seen, ["https://pages.example/llm-office/strings/en-GB.json"]);
  // A URL object is as good as a string.
  await readAsset(new URL("https://pages.example/a.json"), { fetchImpl: async () => ({ ok: true, text: async () => "x" }) });
  assert.equal(seen.length, 1, "the URL object was resolved, not fetched twice");
});

test("a file the origin does not have is an error that names it and its status", async (t) => {
  t.after(clear);
  clear();
  await assert.rejects(() => readAsset("https://pages.example/missing.json", { fetchImpl: async () => ({ ok: false, status: 404 }) }), /could not load \/missing\.json \(404\)/);
});

test("a direct build reads the copy carried inside the page, and never fetches", async (t) => {
  t.after(clear);
  globalThis.__LLM_OFFICE_ASSETS__ = { "ui/strings/en-GB.json": '{"greeting":"hi"}' };
  assert.deepEqual(inlinedAssets(), { "ui/strings/en-GB.json": '{"greeting":"hi"}' });
  const text = await readAsset("https://bundle.invalid/ui/strings/en-GB.json", {
    fetchImpl: async () => assert.fail("a direct build has no origin to fetch from"),
  });
  assert.equal(text, '{"greeting":"hi"}');
});

test("a direct build that is missing a file it reads says so instead of fetching", async (t) => {
  t.after(clear);
  globalThis.__LLM_OFFICE_ASSETS__ = {};
  await assert.rejects(() => readAsset("https://bundle.invalid/references/officejs.json", { fetchImpl: async () => assert.fail("no fetch") }), /references\/officejs\.json is not in this build/);
});

test("a table that is not a table is not an inlined build", (t) => {
  t.after(clear);
  globalThis.__LLM_OFFICE_ASSETS__ = "not a table";
  assert.equal(inlinedAssets(), null);
  globalThis.__LLM_OFFICE_ASSETS__ = null;
  assert.equal(inlinedAssets(), null);
  clear();
  assert.equal(inlinedAssets(), null);
});
