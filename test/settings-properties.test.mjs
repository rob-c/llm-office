// The settings layer, under generated input, checking what must hold for *any* settings object.
//
// Settings arrive from a settings screen, a config file, a profile switch and a sideloaded state
// file — four writers, one shape. So the properties are about the shape staying still
// (`normalise` is idempotent), about a secret never escaping (redaction, headers), and about a
// round trip through the portable file preserving what it says it preserves.

import assert from "node:assert/strict";
import test from "node:test";
import {
  AUTH_KINDS,
  authHeaders,
  endpoint,
  exportConfig,
  importConfig,
  normalise,
  normaliseBaseUrl,
  originOf,
  redact,
  requestHeaders,
  upsertProfile,
  applyProfile,
  validate,
} from "../src/core/settings.js";

/** mulberry32: the same sequence every run. */
function seeded(seed) {
  let state = seed >>> 0;
  return () => {
    state = (state + 0x6d2b79f5) >>> 0;
    let t = state;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}
const random = seeded(0xbecafe);
const pick = (list) => list[Math.floor(random() * list.length)];
const between = (lo, hi) => lo + Math.floor(random() * (hi - lo + 1));
const repeat = (n, make) => Array.from({ length: n }, (_, i) => make(i));

const BASES = [
  "",
  "https://llm.example/v1",
  "https://llm.example/v1/",
  "http://localhost:11434/v1",
  "http://127.0.0.1:8080",
  "https://llm.example:8443/v1/chat/completions",
  "https://llm.example/v1/models",
  "nonsense",
  "  https://spaced.example/v1  ",
];
const SECRETS = ["sk-live-1234", "hunter2", "Bearer-ish token", "nøkkel-✓", "  padded secret  "];

/** A settings blob as one of the four writers might produce it. */
function settingsBlob() {
  const authKind = pick(AUTH_KINDS);
  return {
    baseUrl: pick(BASES),
    model: pick(["", "gpt-x", "llama3:8b", "  spaced  "]),
    authKind,
    apiKey: pick([...SECRETS, ""]),
    username: pick(["", "ann", "bob"]),
    password: pick([...SECRETS, ""]),
    headerName: pick(["", "X-API-Key", "api-key"]),
    headerValue: pick([...SECRETS, ""]),
    toolsEnabled: pick([true, false, 1, 0, "yes"]),
    allowWrites: pick([true, false, 1, 0]),
    profiles: repeat(between(0, 3), () => ({
      name: pick(["", "work", "home"]),
      baseUrl: pick(BASES),
      model: pick(["", "m1", "m2"]),
      authKind: pick(AUTH_KINDS),
      apiKey: pick([...SECRETS, ""]),
    })),
    customSkills: repeat(between(0, 2), () => ({ command: pick(["", "/x", "My Skill"]), prompt: pick(["", "do it"]) })),
  };
}

const BLOBS = repeat(20, () => settingsBlob());

// ─────────────────────────────────────────────────────── the shape stays still

for (const [index, blob] of BLOBS.entries()) {
  test(`normalise #${index + 1} is idempotent`, () => {
    const once = normalise(blob);
    assert.deepEqual(normalise(once), once);
  });
}

for (const [index, blob] of BLOBS.entries()) {
  test(`normalise #${index + 1} keeps every field the screen reads, and no others`, () => {
    const settings = normalise(blob);
    assert.deepEqual(Object.keys(settings).sort(), [
      "allowWrites",
      "apiKey",
      "authKind",
      "baseUrl",
      "customSkills",
      "followConventions",
      "headerName",
      "headerValue",
      "labelPolicy",
      "model",
      "onboardedAt",
      "password",
      "profiles",
      "toolsEnabled",
      "username",
      "visionMode",
    ]);
    assert.equal(typeof settings.toolsEnabled, "boolean");
    assert.equal(typeof settings.allowWrites, "boolean");
    assert.ok(AUTH_KINDS.includes(settings.authKind));
    assert.ok(Array.isArray(settings.profiles));
    assert.ok(Array.isArray(settings.customSkills));
  });
}

for (const [index, blob] of BLOBS.entries()) {
  test(`normalise #${index + 1} leaves a base URL the rest of the code can join a path onto`, () => {
    const settings = normalise(blob);
    assert.equal(settings.baseUrl, normaliseBaseUrl(settings.baseUrl));
    assert.equal(settings.baseUrl.endsWith("/"), false, settings.baseUrl);
    assert.equal(endpoint(settings, "models").startsWith(settings.baseUrl === "" ? "/" : settings.baseUrl), true);
  });
}

for (const [index, blob] of BLOBS.entries()) {
  test(`normalise #${index + 1} keeps a profile once per id`, () => {
    const ids = normalise(blob).profiles.map((p) => p.id);
    assert.equal(new Set(ids).size, ids.length);
    for (const profile of normalise(blob).profiles) {
      assert.ok(profile.name.length > 0, "a profile always has a name to show");
      assert.ok(AUTH_KINDS.includes(profile.authKind));
    }
  });
}

// ─────────────────────────────────────────────────────── a secret never escapes

for (const [index, blob] of BLOBS.entries()) {
  test(`redact #${index + 1} never shows a credential`, () => {
    const shown = JSON.stringify(redact(blob));
    for (const secret of SECRETS) {
      assert.equal(shown.includes(secret.trim()), false, `${JSON.stringify(secret)} appeared in the redacted settings`);
    }
  });
}

for (const [index, blob] of BLOBS.entries()) {
  test(`authHeaders #${index + 1} sets at most one credential header`, () => {
    const headers = authHeaders(blob);
    const names = Object.keys(headers);
    assert.ok(names.length <= 1, JSON.stringify(headers));
    if (names.length) assert.ok(["authorization", "x-api-key", "api-key"].includes(names[0]), names[0]);
  });
}

for (const [index, blob] of BLOBS.entries()) {
  test(`requestHeaders #${index + 1} is JSON plus one credential, and nothing else`, () => {
    const headers = requestHeaders(blob);
    assert.equal(headers["content-type"], "application/json");
    const credentialHeaders = Object.keys(headers).filter((name) => name !== "content-type");
    assert.ok(credentialHeaders.length <= 1, JSON.stringify(headers));
  });
}

for (const [index, blob] of BLOBS.entries()) {
  test(`a credential never reaches a URL: endpoint #${index + 1}`, () => {
    const settings = normalise(blob);
    const url = endpoint(settings, "chat/completions");
    for (const secret of SECRETS) assert.equal(url.includes(secret.trim()), false, url);
  });
}

// ─────────────────────────────────────────────────────── the origin

for (const base of BASES.filter((b) => b.trim() && !b.includes("nonsense"))) {
  test(`originOf("${base.trim()}") is the scheme and host it was written with`, () => {
    const settings = normalise({ baseUrl: base });
    const origin = originOf(settings.baseUrl);
    assert.match(origin, /^https?:\/\/[^/]+$/, origin);
    assert.ok(settings.baseUrl.startsWith(origin), `${settings.baseUrl} does not start with ${origin}`);
  });
}

// ─────────────────────────────────────────────────────── the portable file

for (const [index, blob] of BLOBS.entries()) {
  test(`export → import #${index + 1} preserves the connection the file describes`, () => {
    const settings = normalise(blob);
    const back = importConfig(exportConfig(settings));
    assert.equal(back.baseUrl, settings.baseUrl);
    assert.equal(back.model, settings.model);
    assert.equal(back.authKind, settings.authKind);
    assert.equal(back.toolsEnabled, settings.toolsEnabled);
    assert.equal(back.allowWrites, settings.allowWrites);
    assert.equal(back.profiles.length, settings.profiles.length);
  });
}

for (const [index, blob] of BLOBS.entries()) {
  test(`an export without secrets #${index + 1} carries none of them`, () => {
    const settings = normalise(blob);
    const text = exportConfig(settings, { includeSecrets: false });
    const parsed = JSON.parse(text);
    assert.equal(parsed.secretsIncluded, false);
    for (const key of ["apiKey", "password", "headerValue"]) assert.equal(parsed[key], "", key);
    for (const secret of SECRETS) assert.equal(text.includes(secret.trim()), false, JSON.stringify(secret));
  });
}

for (const [index, blob] of BLOBS.entries()) {
  test(`an export #${index + 1} round-trips through JSON without losing a profile`, () => {
    const settings = normalise(blob);
    const parsed = JSON.parse(exportConfig(settings));
    assert.equal(parsed.schema, "llm-office.config.v1");
    assert.equal(parsed.profiles.length, settings.profiles.length);
  });
}

// ─────────────────────────────────────────────────────── validation agrees with normalise

for (const [index, blob] of BLOBS.entries()) {
  test(`validate #${index + 1} reports on the settings it normalised, and never throws`, () => {
    const result = validate(blob);
    assert.equal(typeof result.ok, "boolean");
    assert.equal(result.ok, Object.keys(result.errors).length === 0);
    assert.deepEqual(normalise(result.settings), result.settings, "the settings it judged are normalised");
    for (const message of Object.values(result.errors)) assert.equal(typeof message, "string");
    for (const message of Object.values(result.warnings)) assert.equal(typeof message, "string");
  });
}

// ─────────────────────────────────────────────────────── profiles

const PROFILE_BLOBS = repeat(10, () => settingsBlob());

for (const [index, blob] of PROFILE_BLOBS.entries()) {
  test(`saving the same profile twice #${index + 1} leaves one of it`, () => {
    const once = upsertProfile(normalise(blob), "work");
    const twice = upsertProfile(once, "work");
    assert.equal(twice.profiles.filter((p) => p.name === "work").length, 1);
    assert.deepEqual(normalise(twice), twice);
  });
}

for (const [index, blob] of PROFILE_BLOBS.entries()) {
  test(`applying a profile #${index + 1} gives back the connection it stored`, () => {
    const saved = upsertProfile(normalise(blob), "work");
    if (!saved.profiles.length) return;
    const applied = applyProfile(saved, saved.profiles[0].id);
    assert.equal(applied.baseUrl, saved.profiles[0].baseUrl);
    assert.equal(applied.model, saved.profiles[0].model);
    assert.equal(applied.authKind, saved.profiles[0].authKind);
    assert.equal(applied.toolsEnabled, saved.toolsEnabled, "switching server does not change permissions");
  });
}
