// C1: the settings screen's storage, and nothing else's.
//
// These are the functions the pane calls (src/ui/app.js imports this module), so a pass
// here is a statement about the shipped code, not about a copy of it.

import assert from "node:assert/strict";
import test from "node:test";
import {
  AUTH_KINDS,
  DEFAULTS,
  STORAGE_KEY,
  authHeaders,
  clearSettings,
  endpoint,
  loadSettings,
  normalise,
  normaliseBaseUrl,
  originOf,
  redact,
  saveSettings,
  validate,
} from "../src/core/settings.js";

/** The browser's Storage, as a Map: the same getItem/setItem/removeItem surface. */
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
  get size() {
    return this.#map.size;
  }
  keys() {
    return [...this.#map.keys()];
  }
}

const FILLED = {
  baseUrl: "http://127.0.0.1:11434/v1",
  model: "qwen2.5:7b",
  authKind: "bearer",
  apiKey: "sk-not-a-real-key",
  username: "",
  password: "",
  headerName: "",
  headerValue: "",
  toolsEnabled: true,
  allowWrites: false,
};

test("settings survive a reload because they are in storage, not in the page", () => {
  const storage = new MemoryStorage();
  saveSettings(storage, FILLED);
  // A reload is a new call to loadSettings with the same storage and nothing else.
  const reloaded = loadSettings(storage);
  assert.equal(reloaded.baseUrl, FILLED.baseUrl);
  assert.equal(reloaded.model, FILLED.model);
  assert.equal(reloaded.apiKey, FILLED.apiKey);
  assert.equal(reloaded.authKind, "bearer");
});

test("one key, and only one: nothing else is written to local storage", () => {
  const storage = new MemoryStorage();
  saveSettings(storage, FILLED);
  saveSettings(storage, { ...FILLED, model: "other-model" });
  assert.deepEqual(storage.keys(), [STORAGE_KEY]);
  assert.equal(loadSettings(storage).model, "other-model");
});

test("clear removes every trace of the settings, including the credentials", () => {
  const storage = new MemoryStorage();
  saveSettings(storage, { ...FILLED, authKind: "basic", username: "someone", password: "hunter2" });
  assert.equal(storage.size, 1);
  assert.equal(clearSettings(storage), true);
  assert.equal(storage.size, 0);
  assert.deepEqual(loadSettings(storage), { ...DEFAULTS });
  // Clearing twice is not an error; it just says there was nothing left.
  assert.equal(clearSettings(storage), false);
});

test("a credential never appears in a base URL, and is refused if it is in one", () => {
  const check = validate({ ...FILLED, baseUrl: "https://user:pass@example.test/v1" });
  assert.equal(check.ok, false);
  assert.match(check.errors.baseUrl, /auth fields/);
});

test("an empty or broken blob means empty settings, not a failure to start", () => {
  const storage = new MemoryStorage();
  storage.setItem(STORAGE_KEY, "{not json");
  assert.deepEqual(loadSettings(storage), { ...DEFAULTS });
});

test("a base URL pasted with the endpoint on the end is the same base URL", () => {
  assert.equal(normaliseBaseUrl("http://localhost:11434/v1/chat/completions"), "http://localhost:11434/v1");
  assert.equal(normaliseBaseUrl("  https://api.example.test/v1/models/  "), "https://api.example.test/v1");
  assert.equal(normaliseBaseUrl("https://api.example.test/v1/"), "https://api.example.test/v1");
  assert.equal(endpoint(FILLED, "models"), "http://127.0.0.1:11434/v1/models");
  assert.equal(endpoint(FILLED, "/chat/completions"), "http://127.0.0.1:11434/v1/chat/completions");
  assert.equal(originOf(FILLED.baseUrl), "http://127.0.0.1:11434");
});

test("the three ways of proving who is asking produce exactly one header each", () => {
  assert.deepEqual(authHeaders({ ...FILLED, authKind: "bearer", apiKey: "abc" }), { authorization: "Bearer abc" });
  assert.deepEqual(authHeaders({ ...FILLED, authKind: "basic", username: "me", password: "pässword" }), {
    // base64 of "me:pässword" in UTF-8
    authorization: `Basic ${Buffer.from("me:pässword", "utf8").toString("base64")}`,
  });
  assert.deepEqual(authHeaders({ ...FILLED, authKind: "header", headerName: "X-Api-Key", headerValue: "k" }), { "x-api-key": "k" });
  assert.deepEqual(authHeaders({ ...FILLED, authKind: "none", apiKey: "abc" }), {});
  for (const kind of AUTH_KINDS) assert.equal(typeof kind, "string");
});

test("what must be filled in is enforced, and what is merely odd is a warning", () => {
  const empty = validate({ ...DEFAULTS });
  assert.equal(empty.ok, false);
  assert.ok(empty.errors.baseUrl);
  assert.ok(empty.errors.model);

  const basic = validate({ ...FILLED, authKind: "basic", username: "", password: "" });
  assert.equal(basic.ok, false);
  assert.ok(basic.errors.username);

  const header = validate({ ...FILLED, authKind: "header", headerName: "bad header", headerValue: "x" });
  assert.equal(header.ok, false);
  assert.ok(header.errors.headerName);

  // A LAN server over plain http cannot work from an https page: worth saying, not blocking.
  const lan = validate({ ...FILLED, baseUrl: "http://192.168.1.9:8080/v1" });
  assert.equal(lan.ok, true);
  assert.match(lan.warnings.baseUrl, /localhost/);

  const loopback = validate({ ...FILLED, baseUrl: "http://localhost:11434/v1" });
  assert.equal(loopback.warnings.baseUrl, undefined);

  const noKey = validate({ ...FILLED, authKind: "bearer", apiKey: "" });
  assert.equal(noKey.ok, true);
  assert.ok(noKey.warnings.apiKey);
});

test("a settings object shown to a person has no secrets in it", () => {
  const shown = redact({ ...FILLED, apiKey: "secret", password: "also-secret", headerValue: "third-secret" });
  const text = JSON.stringify(shown);
  assert.ok(!text.includes("secret"));
  assert.equal(shown.model, FILLED.model);
});

test("normalise drops unknown keys, so the storage blob cannot grow a payload", () => {
  const out = normalise({ ...FILLED, injected: "x", __proto__: { polluted: true } });
  assert.equal(out.injected, undefined);
  assert.equal({}.polluted, undefined);
});

test("plain http is promised only for the two hosts the page's policy allows", () => {
  // The shipped connect-src is `https:` plus http://localhost:* and http://127.0.0.1:*.
  // Those two, and no third: an http address this screen did not warn about would be
  // accepted by the guard and then blocked by the policy, and the pane would have to
  // describe that as "could not be reached".
  for (const baseUrl of ["http://localhost:11434/v1", "http://127.0.0.1:11434/v1"]) {
    assert.equal(validate({ ...FILLED, baseUrl }).warnings.baseUrl, undefined, baseUrl);
  }
  for (const baseUrl of ["http://[::1]:11434/v1", "http://192.168.1.9:8080/v1", "http://gpu-box.local:8000/v1"]) {
    assert.match(validate({ ...FILLED, baseUrl }).warnings.baseUrl, /localhost/, baseUrl);
  }
});

test("settings are kept for the session when the browser refuses to store them", () => {
  // Office on the web can run this pane in a partitioned or blocked storage bucket. Save
  // must still work — the turn goes out either way — and it must not claim persistence.
  const refused = {
    getItem: () => null,
    setItem() {
      throw new Error("SecurityError: storage is blocked or partitioned");
    },
    removeItem() {},
  };
  const session = saveSettings(refused, { ...FILLED, apiKey: "sk-session-only" });
  assert.equal(session.stored, false);
  assert.equal(session.settings.apiKey, "sk-session-only");
  assert.equal(session.settings.baseUrl, FILLED.baseUrl);

  // A browser that does store them says so, and the value of a reload is unchanged.
  const storage = new MemoryStorage();
  const kept = saveSettings(storage, FILLED);
  assert.equal(kept.stored, true);
  assert.equal(kept.settings.model, FILLED.model);
  assert.equal(loadSettings(storage).model, FILLED.model);

  // No storage object at all is the same answer as a refusing one, not a success.
  assert.equal(saveSettings(undefined, FILLED).stored, false);
});
