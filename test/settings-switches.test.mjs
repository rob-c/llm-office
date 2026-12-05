// The two switches on the settings screen that decide what the model can do, and the storage
// underneath them.
//
// `toolsFor` and `systemPromptFor` are the old single-document tool set; this file is about the
// pair of booleans the user actually owns — "offer the document tools" and "let them write" —
// and about a settings screen that keeps working when the webview will not store anything.

import assert from "node:assert/strict";
import test from "node:test";
import { DEFAULTS, STORAGE_KEY, clearSettings, loadSettings, normalise, saveSettings } from "../src/core/settings.js";

/** A browser Storage, as a Map: the same getItem/setItem/removeItem surface. */
class MemoryStorage {
  #map = new Map();
  getItem(key) {
    return this.#map.has(key) ? this.#map.get(key) : null;
  }
  setItem(key, value) {
    this.#map.set(key, String(value));
  }
  removeItem(key) {
    this.#map.delete(key);
  }
}

const settings = (over = {}) => ({ baseUrl: "https://llm.example/v1", model: "m", apiKey: "k", ...over });

// ─────────────────────────────────────────────────────── the switches

test("the document tools are offered by default, and writing is not", () => {
  assert.equal(DEFAULTS.toolsEnabled, true);
  assert.equal(DEFAULTS.allowWrites, false);
});

test("a settings object with no opinion takes the defaults", () => {
  const normalised = normalise({});
  assert.equal(normalised.toolsEnabled, true);
  assert.equal(normalised.allowWrites, false);
});

test("the switches are kept as booleans, whatever was stored", () => {
  assert.equal(normalise({ toolsEnabled: "yes" }).toolsEnabled, true);
  assert.equal(normalise({ toolsEnabled: 0 }).toolsEnabled, false);
  assert.equal(normalise({ allowWrites: 1 }).allowWrites, true);
  assert.equal(normalise({ allowWrites: "" }).allowWrites, false);
});

test("turning the tools off does not turn writing on, or the other way round", () => {
  const off = normalise({ toolsEnabled: false, allowWrites: false });
  assert.equal(off.toolsEnabled, false);
  assert.equal(off.allowWrites, false);
});

test("an unknown key in stored settings is dropped rather than carried around", () => {
  assert.equal("somethingElse" in normalise({ somethingElse: 1 }), false);
});

test("every string field is trimmed, so a pasted key with a space still works", () => {
  const normalised = normalise({ apiKey: "  k  ", model: "  m  ", headerValue: " v " });
  assert.equal(normalised.apiKey, "k");
  assert.equal(normalised.model, "m");
  assert.equal(normalised.headerValue, "v");
});

test("an auth kind nobody recognises falls back to bearer", () => {
  assert.equal(normalise({ authKind: "magic" }).authKind, "bearer");
  assert.equal(normalise({ authKind: "none" }).authKind, "none");
});

// ─────────────────────────────────────────────────────── storing them

test("saving writes the settings under one key, normalised", () => {
  const storage = new MemoryStorage();
  const { settings: saved, stored } = saveSettings(storage, settings({ baseUrl: "https://llm.example/v1/" }));
  assert.equal(stored, true);
  assert.equal(saved.baseUrl, "https://llm.example/v1");
  const raw = JSON.parse(storage.getItem(STORAGE_KEY));
  assert.equal(raw.baseUrl, "https://llm.example/v1");
});

test("what was saved is what is loaded", () => {
  const storage = new MemoryStorage();
  saveSettings(storage, settings({ allowWrites: true }));
  assert.equal(loadSettings(storage).allowWrites, true);
});

test("a webview that blocks storage is told apart from one that keeps it", () => {
  const blocked = {
    getItem: () => null,
    setItem: () => {
      throw new Error("QuotaExceededError: the webview is partitioned");
    },
  };
  const result = saveSettings(blocked, settings());
  assert.equal(result.stored, false);
  assert.equal(result.settings.model, "m", "the settings still apply for this session");
});

test("no storage at all is not an error, it is a session-only settings screen", () => {
  const result = saveSettings(undefined, settings());
  assert.equal(result.stored, false);
  assert.equal(result.settings.model, "m");
});

test("storage that throws on read gives empty settings rather than a broken pane", () => {
  const hostile = {
    getItem: () => {
      throw new Error("SecurityError");
    },
  };
  assert.deepEqual(loadSettings(hostile), { ...DEFAULTS });
});

test("a half-written value in storage is empty settings, not a crash", () => {
  const storage = new MemoryStorage();
  storage.setItem(STORAGE_KEY, '{"baseUrl":"https://h/v1","model":');
  assert.deepEqual(loadSettings(storage), { ...DEFAULTS });
});

test("nothing stored is the defaults", () => {
  assert.deepEqual(loadSettings(new MemoryStorage()), { ...DEFAULTS });
  assert.deepEqual(loadSettings(undefined), { ...DEFAULTS });
});

test("clearing says whether there was anything to clear", () => {
  const storage = new MemoryStorage();
  assert.equal(clearSettings(storage), false);
  saveSettings(storage, settings());
  assert.equal(clearSettings(storage), true);
  assert.equal(storage.getItem(STORAGE_KEY), null);
});

test("clearing a storage that refuses removes nothing and reports nothing", () => {
  const hostile = {
    getItem: () => {
      throw new Error("SecurityError");
    },
    removeItem: () => {},
  };
  assert.equal(clearSettings(hostile), false);
});

test("the storage key names the schema version, so a format change can be migrated", () => {
  assert.match(STORAGE_KEY, /^llm-office\.settings\.v\d+$/);
});
