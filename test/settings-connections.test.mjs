// The connection half of the settings screen: the base URL, the credential, the saved
// profiles, the user's own `/` commands, and the portable config file.
//
// One rule runs through all of it: the credential appears in exactly one place — a header on
// a request to the origin that was typed in. So the tests below are as much about what is
// *not* produced (a credential in an endpoint, in a redacted object, in an export with
// secrets off) as about what is.

import assert from "node:assert/strict";
import test from "node:test";
import {
  AUTH_KINDS,
  CONFIG_SCHEMA,
  DEFAULTS,
  applyProfile,
  authHeaders,
  deleteCustomSkill,
  deleteProfile,
  endpoint,
  exportConfig,
  importConfig,
  isLoopbackHost,
  normalise,
  normaliseBaseUrl,
  originOf,
  redact,
  requestHeaders,
  upsertCustomSkill,
  upsertProfile,
  validate,
} from "../src/core/settings.js";

const base = (over = {}) => ({ baseUrl: "https://llm.example/v1", model: "m", apiKey: "k", ...over });

// ─────────────────────────────────────────────────────── the base URL

test("a base URL loses its trailing slash", () => {
  assert.equal(normaliseBaseUrl("https://host/v1/"), "https://host/v1");
});

test("a pasted endpoint is trimmed back to the base, because that is the common mistake", () => {
  for (const pasted of [
    "https://host/v1/chat/completions",
    "https://host/v1/completions",
    "https://host/v1/models",
  ]) {
    assert.equal(normaliseBaseUrl(pasted), "https://host/v1", pasted);
  }
});

test("the endpoint suffix is matched whatever its case", () => {
  assert.equal(normaliseBaseUrl("https://host/v1/Chat/Completions"), "https://host/v1");
});

test("a bare origin with no path is left alone", () => {
  assert.equal(normaliseBaseUrl("http://localhost:11434"), "http://localhost:11434");
});

test("no base URL at all is the empty string, not the word undefined", () => {
  assert.equal(normaliseBaseUrl(null), "");
  assert.equal(normaliseBaseUrl(undefined), "");
  assert.equal(normaliseBaseUrl("   "), "");
});

// ─────────────────────────────────────────────────────── origins and loopback

test("the origin drops the path and keeps the port", () => {
  assert.equal(originOf("https://host:8443/v1/chat/completions"), "https://host:8443");
  assert.equal(originOf("http://127.0.0.1:11434/v1"), "http://127.0.0.1:11434");
});

test("something that is not a URL has no origin", () => {
  assert.equal(originOf("nope"), "");
  assert.equal(originOf(""), "");
});

test("loopback is localhost and 127.0.0.1, and nothing else", () => {
  assert.equal(isLoopbackHost("http://localhost:11434/v1"), true);
  assert.equal(isLoopbackHost("http://127.0.0.1:11434/v1"), true);
  assert.equal(isLoopbackHost("https://llm.example/v1"), false);
  assert.equal(isLoopbackHost("http://192.168.1.5:8080/v1"), false);
});

// ─────────────────────────────────────────────────────── credentials

test("a bearer credential is one authorization header", () => {
  assert.deepEqual(authHeaders({ authKind: "bearer", apiKey: "k" }), { authorization: "Bearer k" });
});

test("basic auth is the pair, base64 encoded", () => {
  assert.deepEqual(authHeaders({ authKind: "basic", username: "u", password: "p" }), {
    authorization: `Basic ${Buffer.from("u:p").toString("base64")}`,
  });
});

test("basic auth with no password still sends the name", () => {
  assert.deepEqual(authHeaders({ authKind: "basic", username: "u" }), {
    authorization: `Basic ${Buffer.from("u:").toString("base64")}`,
  });
});

test("a custom header is lower-cased, because HTTP header names are", () => {
  assert.deepEqual(authHeaders({ authKind: "header", headerName: "X-API-Key", headerValue: "v" }), { "x-api-key": "v" });
});

test("a custom header with no value is not sent", () => {
  assert.deepEqual(authHeaders({ authKind: "header", headerName: "X-API-Key" }), {});
});

test("authKind none sends nothing, even when a key is stored", () => {
  assert.deepEqual(authHeaders({ authKind: "none", apiKey: "k" }), {});
});

test("a bearer setting with no key sends no header at all", () => {
  assert.deepEqual(authHeaders({ authKind: "bearer" }), {});
});

test("there are exactly four ways to authenticate", () => {
  assert.deepEqual(AUTH_KINDS, ["bearer", "basic", "header", "none"]);
});

test("request headers are JSON plus the credential plus whatever the caller adds", () => {
  assert.deepEqual(requestHeaders({ authKind: "bearer", apiKey: "k" }, { accept: "text/event-stream" }), {
    "content-type": "application/json",
    authorization: "Bearer k",
    accept: "text/event-stream",
  });
});

test("a request header set by the caller wins over the default", () => {
  assert.equal(requestHeaders({ authKind: "none" }, { "content-type": "text/plain" })["content-type"], "text/plain");
});

test("the endpoint is the base plus the path, with the slash counted once", () => {
  assert.equal(endpoint({ baseUrl: "https://host/v1/" }, "models"), "https://host/v1/models");
  assert.equal(endpoint({ baseUrl: "https://host/v1" }, "/models"), "https://host/v1/models");
});

test("the endpoint accepts a bare base URL string as well as a settings object", () => {
  assert.equal(endpoint("https://host/v1/chat/completions", "chat/completions"), "https://host/v1/chat/completions");
});

// ─────────────────────────────────────────────────────── redaction

test("every secret is replaced before a settings object is shown anywhere", () => {
  const shown = redact(base({ password: "pw", headerValue: "hv" }));
  assert.equal(shown.apiKey, "••••");
  assert.equal(shown.password, "••••");
  assert.equal(shown.headerValue, "••••");
});

test("a secret that is not set stays empty rather than showing dots for nothing", () => {
  const shown = redact(base({ apiKey: "" }));
  assert.equal(shown.apiKey, "");
});

test("a saved profile's secret is redacted too", () => {
  const shown = redact({ profiles: [{ name: "p", baseUrl: "https://a/v1", model: "m", apiKey: "ka" }] });
  assert.equal(shown.profiles[0].apiKey, "••••");
});

test("redaction leaves the harmless fields readable", () => {
  const shown = redact(base());
  assert.equal(shown.baseUrl, "https://llm.example/v1");
  assert.equal(shown.model, "m");
  assert.equal(shown.authKind, "bearer");
});

// ─────────────────────────────────────────────────────── saved profiles

test("saving a profile stores the connection, not the tool permissions", () => {
  const saved = upsertProfile(base({ allowWrites: true }), "work");
  assert.equal(saved.profiles[0].name, "work");
  assert.equal(saved.profiles[0].baseUrl, "https://llm.example/v1");
  assert.equal("allowWrites" in saved.profiles[0], false);
});

test("a profile with no name is named after its model and origin", () => {
  const saved = upsertProfile(base());
  assert.equal(saved.profiles[0].name, "m (https://llm.example)");
});

test("saving the same name twice updates it rather than piling up", () => {
  const once = upsertProfile(base({ apiKey: "first" }), "work");
  const twice = upsertProfile({ ...once, apiKey: "second" }, "Work");
  assert.equal(twice.profiles.length, 1);
  assert.equal(twice.profiles[0].apiKey, "second");
});

test("saving the same name in a different case is still the same profile", () => {
  const once = upsertProfile(base(), "Work");
  assert.equal(upsertProfile(once, "work").profiles.length, 1);
});

test("the newest profile is first, because that is the one just used", () => {
  const one = upsertProfile(base(), "one");
  const two = upsertProfile({ ...one, model: "m2" }, "two");
  assert.equal(two.profiles[0].name, "two");
});

test("at most twelve profiles are kept", () => {
  let settings = base();
  for (let i = 0; i < 20; i += 1) settings = upsertProfile({ ...settings, model: `m${i}` }, `p${i}`);
  assert.equal(settings.profiles.length, 12);
  assert.equal(settings.profiles[0].name, "p19");
});

test("applying a profile switches the connection and leaves the switches alone", () => {
  const saved = upsertProfile(base({ allowWrites: true, toolsEnabled: true }), "work");
  const other = normalise({ ...saved, authKind: "none", apiKey: "" });
  const applied = applyProfile(other, saved.profiles[0].id);
  assert.equal(applied.baseUrl, "https://llm.example/v1");
  assert.equal(applied.apiKey, "k");
  assert.equal(applied.allowWrites, true);
});

test("applying a profile that is not there changes nothing", () => {
  const settings = base();
  assert.deepEqual(applyProfile(settings, "nope"), normalise(settings));
});

test("deleting a profile removes exactly that one", () => {
  const one = upsertProfile(base(), "one");
  const two = upsertProfile({ ...one, model: "m2" }, "two");
  const left = deleteProfile(two, two.profiles[0].id);
  assert.equal(left.profiles.length, 1);
  assert.equal(left.profiles[0].name, "one");
});

test("a profile with neither a URL nor a model is dropped, because it names nothing", () => {
  assert.equal(normalise({ profiles: [{ name: "empty" }] }).profiles.length, 0);
});

test("two profiles with the same id are only kept once", () => {
  const profiles = [
    { id: "same", name: "a", baseUrl: "https://a/v1", model: "m" },
    { id: "same", name: "b", baseUrl: "https://b/v1", model: "m" },
  ];
  assert.equal(normalise({ profiles }).profiles.length, 1);
});

// ─────────────────────────────────────────────────────── the user's own commands

test("a custom skill's command is slugged from whatever was typed", () => {
  const saved = upsertCustomSkill({}, { command: "/My Thing!", prompt: "do it" });
  assert.equal(saved.customSkills[0].command, "my-thing");
});

test("a custom skill keeps only the hosts it can run in", () => {
  const saved = upsertCustomSkill({}, { command: "x", prompt: "y", hosts: ["excel", "bogus", "Word"] });
  assert.deepEqual(saved.customSkills[0].hosts, ["excel", "word"]);
});

test("a custom skill with no command or no prompt is not saved", () => {
  assert.equal(upsertCustomSkill({}, { command: "", prompt: "y" }).customSkills.length, 0);
  assert.equal(upsertCustomSkill({}, { command: "x", prompt: "" }).customSkills.length, 0);
});

test("a custom skill gets a stable id from its command and hosts", () => {
  const a = upsertCustomSkill({}, { command: "x", prompt: "y", hosts: ["excel"] }).customSkills[0];
  const b = upsertCustomSkill({}, { command: "x", prompt: "different", hosts: ["excel"] }).customSkills[0];
  assert.equal(a.id, b.id);
});

test("saving the same command twice updates it", () => {
  const once = upsertCustomSkill({}, { command: "x", prompt: "first" });
  const twice = upsertCustomSkill(once, { command: "x", prompt: "second" });
  assert.equal(twice.customSkills.length, 1);
  assert.equal(twice.customSkills[0].prompt, "second");
});

test("a custom skill can be deleted by command or by id", () => {
  const saved = upsertCustomSkill({}, { command: "x", prompt: "y" });
  assert.equal(deleteCustomSkill(saved, "x").customSkills.length, 0);
  assert.equal(deleteCustomSkill(saved, saved.customSkills[0].id).customSkills.length, 0);
});

test("at most thirty custom skills are kept", () => {
  let settings = {};
  for (let i = 0; i < 40; i += 1) settings = upsertCustomSkill(settings, { command: `c${i}`, prompt: "p" });
  assert.equal(settings.customSkills.length, 30);
});

// ─────────────────────────────────────────────────────── the portable config

test("an exported config names its schema and says whether secrets are in it", () => {
  const parsed = JSON.parse(exportConfig(base()));
  assert.equal(parsed.schema, CONFIG_SCHEMA);
  assert.equal(parsed.secretsIncluded, true);
  assert.equal(parsed.apiKey, "k");
});

test("an export without secrets leaves the credential fields present but empty", () => {
  const parsed = JSON.parse(exportConfig(base({ password: "p", headerValue: "h" }), { includeSecrets: false }));
  assert.equal(parsed.secretsIncluded, false);
  assert.equal(parsed.apiKey, "");
  assert.equal(parsed.password, "");
  assert.equal(parsed.headerValue, "");
});

test("an export without secrets strips the saved profiles' secrets too", () => {
  const saved = upsertProfile(base(), "work");
  const parsed = JSON.parse(exportConfig(saved, { includeSecrets: false }));
  assert.equal(parsed.profiles[0].apiKey, "");
});

test("an exported config ends with a newline, so it looks like a text file", () => {
  assert.match(exportConfig(base()), /\n$/);
});

test("an imported config with secrets is used as it stands", () => {
  assert.equal(importConfig(exportConfig(base())).apiKey, "k");
});

test("an imported config without secrets keeps the credentials already on this machine", () => {
  const existing = base({ apiKey: "kept", password: "pw" });
  const imported = importConfig(exportConfig(existing, { includeSecrets: false }), existing);
  assert.equal(imported.apiKey, "kept");
  assert.equal(imported.password, "pw");
});

test("a profile's credential is kept across a secrets-free import by matching the profile", () => {
  const existing = upsertProfile(base(), "work");
  const imported = importConfig(exportConfig(existing, { includeSecrets: false }), existing);
  assert.equal(imported.profiles[0].apiKey, "k");
});

test("an empty config is its own error", () => {
  assert.throws(() => importConfig("   "), /Config is empty\./);
});

test("a config that is not JSON says so plainly", () => {
  assert.throws(() => importConfig("{nope"), /That is not valid JSON config\./);
});

test("a JSON array is not a config", () => {
  assert.throws(() => importConfig("[1,2]"), /Config must be a JSON object\./);
});

test("a config can be given already parsed", () => {
  assert.equal(importConfig({ model: "from-object" }).model, "from-object");
});

test("an imported config is normalised, so a hand-edited file cannot smuggle in a field", () => {
  const imported = importConfig({ model: "m", mystery: "x" });
  assert.equal("mystery" in imported, false);
});

// ─────────────────────────────────────────────────────── validation

test("a complete connection validates, and says nothing", () => {
  const result = validate(base());
  assert.equal(result.ok, true);
  assert.deepEqual(result.errors, {});
  assert.deepEqual(result.warnings, {});
});

test("an empty settings screen has two errors, both about what is missing", () => {
  const result = validate({});
  assert.equal(result.ok, false);
  assert.ok(result.errors.baseUrl);
  assert.ok(result.errors.model);
});

test("a base URL that is not a URL is refused with the shape it needs", () => {
  assert.match(validate({ baseUrl: "llm.example", model: "m" }).errors.baseUrl, /not a URL/);
});

test("only http and https are supported, and the refusal names what was typed", () => {
  assert.match(validate({ baseUrl: "ftp://h/v1", model: "m" }).errors.baseUrl, /not ftp/);
});

test("plain http to anything but loopback is a warning, not an error — the policy blocks it, not us", () => {
  const result = validate({ baseUrl: "http://192.168.1.5:8080/v1", model: "m", apiKey: "k" });
  assert.equal(result.ok, true);
  assert.match(result.warnings.baseUrl, /only to localhost or 127\.0\.0\.1/);
});

test("plain http to localhost is not even a warning: that is the common case", () => {
  assert.equal(validate({ baseUrl: "http://localhost:11434/v1", model: "m", apiKey: "k" }).warnings.baseUrl, undefined);
});

test("credentials in the URL are refused, because a URL is copied and cached", () => {
  assert.match(validate({ baseUrl: "https://u:p@host/v1", model: "m" }).errors.baseUrl, /auth fields, not in the URL/);
});

test("basic auth without a username is refused", () => {
  assert.match(validate(base({ authKind: "basic", username: "" })).errors.username, /needs a username/);
});

test("a custom header needs both a name and a value", () => {
  const result = validate(base({ authKind: "header" }));
  assert.ok(result.errors.headerName);
  assert.ok(result.errors.headerValue);
});

test("a header name with a space in it is refused", () => {
  assert.match(validate(base({ authKind: "header", headerName: "bad name", headerValue: "v" })).errors.headerName, /not a valid header name/);
});

test("a header name of the legal punctuation is accepted", () => {
  assert.equal(validate(base({ authKind: "header", headerName: "x-api_key.v1", headerValue: "v" })).ok, true);
});

test("no key on a bearer connection is a warning, because a local server does not need one", () => {
  const result = validate({ baseUrl: "https://h/v1", model: "m" });
  assert.equal(result.ok, true);
  assert.match(result.warnings.apiKey, /no Authorization header/);
});

test("validation hands back the normalised settings it judged", () => {
  const result = validate({ baseUrl: "https://h/v1/", model: "m", authKind: "nonsense" });
  assert.equal(result.settings.baseUrl, "https://h/v1");
  assert.equal(result.settings.authKind, DEFAULTS.authKind);
});
