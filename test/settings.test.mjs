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
  isLoopbackHost,
  loadSettings,
  normalise,
  normaliseBaseUrl,
  originOf,
  redact,
  requestHeaders,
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

// ─────────────────────────────── the edges: broken storage, a host that is not a URL

test("a storage that throws is the same as a storage with nothing in it", () => {
  const broken = {
    getItem() {
      throw new Error("SecurityError: access to storage is denied");
    },
    setItem() {},
    removeItem() {},
  };
  assert.deepEqual(loadSettings(broken), { ...DEFAULTS }, "a browser that refuses to be read is not a failure to start");
  assert.equal(clearSettings(broken), false, "and clearing it reports nothing was there");
  // No storage at all is the same answer, on every one of the three calls.
  assert.deepEqual(loadSettings(undefined), { ...DEFAULTS });
  assert.equal(clearSettings(undefined), false);
  assert.deepEqual(saveSettings(undefined, FILLED).settings, normalise(FILLED));
});

test("a base URL that is not a URL has no origin and is not a loopback host", () => {
  assert.equal(originOf("not a url"), "");
  assert.equal(originOf(""), "");
  assert.equal(isLoopbackHost("not a url"), false);
  assert.equal(isLoopbackHost(""), false);
  assert.equal(isLoopbackHost("http://localhost:11434/v1"), true);
  assert.equal(isLoopbackHost("http://127.0.0.1:11434/v1"), true);
  assert.equal(isLoopbackHost("http://[::1]:11434/v1"), false, "an IPv6 loopback literal is not one of the two allowed hosts");
});

test("basic auth with only one half still sends what it has", () => {
  assert.deepEqual(authHeaders({ ...FILLED, authKind: "basic", username: "me", password: "" }), {
    authorization: `Basic ${Buffer.from("me:", "utf8").toString("base64")}`,
  });
  assert.deepEqual(authHeaders({ ...FILLED, authKind: "header", headerName: "", headerValue: "x" }), {}, "a header with no name sends nothing");
  assert.deepEqual(authHeaders({ ...FILLED, authKind: "bearer", apiKey: "" }), {}, "and neither does a key with no value");
});

test("redacting settings that hold no secrets leaves nothing to redact", () => {
  const nothing = redact({ ...DEFAULTS });
  assert.equal(nothing.apiKey, "");
  assert.equal(nothing.password, "");
  assert.equal(nothing.headerValue, "");
});

test("a base URL that is not a URL, and a scheme that is neither http nor https", () => {
  const nonsense = validate({ ...FILLED, baseUrl: "not a url" });
  assert.equal(nonsense.ok, false);
  assert.match(nonsense.errors.baseUrl, /That is not a URL/);

  const ftp = validate({ ...FILLED, baseUrl: "ftp://files.example/v1" });
  assert.equal(ftp.ok, false);
  assert.match(ftp.errors.baseUrl, /Only http and https are supported, not ftp/);
});

test("request headers carry the JSON type, one credential and whatever else is asked for", () => {
  const headers = requestHeaders({ ...FILLED, authKind: "bearer", apiKey: "abc" });
  assert.deepEqual(headers, { "content-type": "application/json", authorization: "Bearer abc" });
  // A caller's own header wins over one of the same name, and nothing else is added.
  assert.deepEqual(requestHeaders({ ...FILLED, authKind: "none" }, { "x-extra": "1" }), { "content-type": "application/json", "x-extra": "1" });
});

test("settings built from nothing at all are the defaults, and an unknown method is not kept", () => {
  assert.deepEqual(normalise(undefined), { ...DEFAULTS });
  assert.deepEqual(normalise(null), { ...DEFAULTS });
  // An authKind that is not one of the four is not carried through: it falls back to the default,
  // because a settings screen must never store something the request code cannot act on.
  assert.equal(normalise({ ...FILLED, authKind: "magic" }).authKind, "bearer");
  assert.equal(normalise({ ...FILLED, authKind: "basic" }).authKind, "basic");
  // A base URL of nothing is nothing, not the string "undefined".
  assert.equal(normaliseBaseUrl(null), "");
  assert.equal(normaliseBaseUrl(undefined), "");
  // endpoint() takes a settings object or a bare base URL, and both mean the same endpoint.
  assert.equal(endpoint({ ...FILLED }, "chat/completions"), "http://127.0.0.1:11434/v1/chat/completions");
  assert.equal(endpoint(FILLED.baseUrl, "chat/completions"), "http://127.0.0.1:11434/v1/chat/completions");
});

test("followConventions, onboardedAt, and labelPolicy normalise cleanly and survive config export/import", async () => {
  const { exportConfig, importConfig } = await import("../src/core/settings.js");
  const custom = normalise({
    ...FILLED,
    followConventions: false,
    visionMode: "on",
    onboardedAt: "2026-12-05T10:00:00.000Z",
    labelPolicy: { threshold: "Highly Confidential", unknownIsRestricted: true },
  });
  assert.equal(custom.followConventions, false);
  assert.equal(custom.visionMode, "on");
  assert.equal(custom.onboardedAt, "2026-12-05T10:00:00.000Z");
  assert.deepEqual(custom.labelPolicy, { threshold: "highly confidential", unknownIsRestricted: true });

  const fallback = normalise({ visionMode: "invalid", labelPolicy: { threshold: "unknown-tier" } });
  assert.equal(fallback.visionMode, "auto");
  assert.deepEqual(fallback.labelPolicy, { threshold: "confidential", unknownIsRestricted: false });

  const roundTrip = importConfig(exportConfig(custom));
  assert.equal(roundTrip.followConventions, false);
  assert.equal(roundTrip.onboardedAt, "2026-12-05T10:00:00.000Z");
  assert.deepEqual(roundTrip.labelPolicy, { threshold: "highly confidential", unknownIsRestricted: true });

  assert.equal(importConfig({ onboardedAt: "2026-12-05T00:00:00.000Z" }).onboardedAt, "2026-12-05T00:00:00.000Z");
  assert.equal(importConfig({ labelPolicy: { threshold: "internal", unknownIsRestricted: true } }).labelPolicy.threshold, "internal");
});
