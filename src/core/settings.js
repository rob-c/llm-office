// Settings: everything this add-in knows about your model server, and nowhere else.
//
// One object, one local-storage key, on this machine only. It is read when the pane
// opens, written when you press Save, and removed when you press "Clear settings".
// Nothing in this file talks to a network, a URL or a log: a settings object goes in
// and settings come out. The key is never put in the page's address, never sent to
// anybody but the base URL you typed, and never written anywhere but `localStorage`.
//
// Every function takes its storage as an argument rather than reading the global, so
// the tests exercise exactly the code the pane runs, with a Map where the browser has
// a Storage.

/** The one key this add-in owns in localStorage. Clearing settings removes it. */
export const STORAGE_KEY = "llm-office.settings.v1";

/** How a request proves who is asking. `none` is for servers with auth switched off. */
export const AUTH_KINDS = ["bearer", "basic", "header", "none"];
/** Whether the configured model can see images & document captures. */
export const VISION_MODES = ["on", "auto", "off"];

/** A settings object with nothing in it. Never a default server: there isn't one. */
export const DEFAULTS = Object.freeze({
  baseUrl: "",
  model: "",
  authKind: "bearer",
  apiKey: "",
  username: "",
  password: "",
  headerName: "",
  headerValue: "",
  /** Offer the document tools (read the selection, insert text) to the model. */
  toolsEnabled: true,
  /** Let a tool write into the document without asking again. Off unless chosen. */
  allowWrites: false,
  /** Follow the open document's formatting conventions in the system prompt. */
  followConventions: true,
  /** Whether the configured model can see images: on (default), auto (only when /models advertises it), or off. */
  visionMode: "on",
  /** ISO timestamp once the in-pane first-run walkthrough has been completed. */
  onboardedAt: "",
  /** Local-only sensitivity label policy (never contacts any service). */
  labelPolicy: { threshold: "confidential", unknownIsRestricted: false },
  /** Optional saved model-server profiles (stored inside this same single key). */
  profiles: [],
  /** Optional user-defined `/` slash skills synced via settings & ~/.llm-office/config.json. */
  customSkills: [],
});

/** The fields that are strings, so normalise() can be exhaustive rather than clever. */
const STRING_FIELDS = ["baseUrl", "model", "apiKey", "username", "password", "headerName", "headerValue"];

/** Normalise one saved server profile, dropping any unknown keys. */
function normaliseProfile(raw) {
  if (!raw || typeof raw !== "object") return null;
  const baseUrl = normaliseBaseUrl(raw.baseUrl);
  const model = String(raw.model ?? "").trim();
  const name = String(raw.name ?? "").trim() || model || baseUrl;
  if (!baseUrl && !model) return null;
  const id = String(raw.id ?? "").trim() || `p_${Math.abs(hashText(`${name}|${baseUrl}|${model}`)).toString(36)}`;
  return {
    id,
    name: name.slice(0, 60),
    baseUrl,
    model,
    authKind: AUTH_KINDS.includes(raw.authKind) ? raw.authKind : DEFAULTS.authKind,
    apiKey: String(raw.apiKey ?? "").trim(),
    username: String(raw.username ?? "").trim(),
    password: String(raw.password ?? "").trim(),
    headerName: String(raw.headerName ?? "").trim(),
    headerValue: String(raw.headerValue ?? "").trim(),
  };
}

const SKILL_HOSTS = new Set(["excel", "word", "powerpoint", "outlook"]);

/** Normalise one user-defined `/` slash skill. */
function normaliseCustomSkill(raw) {
  if (!raw || typeof raw !== "object") return null;
  const slug = String(raw.command ?? raw.name ?? "")
    .trim()
    .replace(/^\/+/, "")
    .toLowerCase()
    .replace(/[^a-z0-9-]+/g, "-")
    .replace(/^-+|-+$/g, "")
    .slice(0, 32);
  const prompt = String(raw.prompt ?? "").trim().slice(0, 2000);
  if (!slug || !prompt) return null;
  const hosts = Array.isArray(raw.hosts)
    ? [
        ...new Set(
          raw.hosts
            .map((h) => {
              const lower = String(h).toLowerCase();
              return lower === "ppt" ? "powerpoint" : lower;
            })
            .filter((h) => SKILL_HOSTS.has(h)),
        ),
      ]
    : [];
  const title = String(raw.title ?? "").trim().slice(0, 60) || slug.replace(/-/g, " ");
  const id = String(raw.id ?? "").trim() || `sk_${Math.abs(hashText(`${slug}|${hosts.join(",")}`)).toString(36)}`;
  return { id, command: slug, title, hosts, prompt };
}

function hashText(text) {
  let h = 2166136261;
  for (let i = 0; i < text.length; i += 1) {
    h ^= text.charCodeAt(i);
    h = Math.imul(h, 16777619);
  }
  return h >>> 0;
}

/**
 * A base URL the way the rest of the code wants it: no trailing slash, and no
 * endpoint on the end.
 *
 * People paste `scheme://host/v1/chat/completions` into a field that wants
 * `scheme://host/v1`, because every other tool asks for the other one. Both are
 * accepted and both mean the same thing, so the mistake costs nothing.
 */
export function normaliseBaseUrl(raw) {
  const trimmed = String(raw ?? "").trim();
  if (!trimmed) return "";
  const qIdx = trimmed.indexOf("?");
  const query = qIdx === -1 ? "" : trimmed.slice(qIdx);
  let value = (qIdx === -1 ? trimmed : trimmed.slice(0, qIdx)).replace(/\/+$/, "");
  for (const tail of ["/chat/completions", "/completions", "/models"]) {
    if (value.toLowerCase().endsWith(tail)) {
      value = value.slice(0, -tail.length);
      break;
    }
  }
  return `${value.replace(/\/+$/, "")}${query}`;
}

const LABEL_THRESHOLDS = ["public", "general", "internal", "confidential", "highly confidential"];

function normaliseLabelPolicy(raw) {
  const thresholdRaw = String(raw?.threshold ?? DEFAULTS.labelPolicy.threshold).trim().toLowerCase();
  const threshold = LABEL_THRESHOLDS.includes(thresholdRaw) ? thresholdRaw : DEFAULTS.labelPolicy.threshold;
  return {
    threshold,
    unknownIsRestricted: Boolean(raw?.unknownIsRestricted),
  };
}

/** A settings object from anything: unknown keys dropped, strings trimmed, kind checked. */
export function normalise(settings) {
  const out = { ...DEFAULTS };
  for (const field of STRING_FIELDS) out[field] = String(settings?.[field] ?? "").trim();
  out.baseUrl = normaliseBaseUrl(out.baseUrl);
  out.authKind = AUTH_KINDS.includes(settings?.authKind) ? settings.authKind : DEFAULTS.authKind;
  out.toolsEnabled = settings?.toolsEnabled === undefined ? DEFAULTS.toolsEnabled : Boolean(settings.toolsEnabled);
  out.allowWrites = Boolean(settings?.allowWrites);
  out.followConventions = settings?.followConventions === undefined ? DEFAULTS.followConventions : Boolean(settings.followConventions);
  out.visionMode = VISION_MODES.includes(settings?.visionMode) ? settings.visionMode : DEFAULTS.visionMode;
  out.onboardedAt = String(settings?.onboardedAt ?? "").trim();
  out.labelPolicy = normaliseLabelPolicy(settings?.labelPolicy);
  const seen = new Set();
  const profiles = [];
  if (Array.isArray(settings?.profiles)) {
    for (const raw of settings.profiles) {
      const p = normaliseProfile(raw);
      if (!p || seen.has(p.id)) continue;
      seen.add(p.id);
      profiles.push(p);
      if (profiles.length >= 12) break;
    }
  }
  out.profiles = profiles;
  const seenSkills = new Set();
  const customSkills = [];
  if (Array.isArray(settings?.customSkills)) {
    for (const raw of settings.customSkills) {
      const sk = normaliseCustomSkill(raw);
      if (!sk || seenSkills.has(sk.command)) continue;
      seenSkills.add(sk.command);
      customSkills.push(sk);
      if (customSkills.length >= 30) break;
    }
  }
  out.customSkills = customSkills;
  return out;
}

/** The origin a base URL points at, or "" when it is not a URL yet. */
export function originOf(baseUrl) {
  try {
    return new URL(normaliseBaseUrl(baseUrl)).origin;
  } catch {
    return "";
  }
}

/**
 * Loopback is the one plain-http address a browser will talk to from an https page — and
 * the policy is narrower still: src/core/csp.js allows `localhost` and `127.0.0.1` over
 * plain http and nothing else, so this is the same pair. An IPv6 loopback literal would be
 * treated as secure by the browser and then blocked by our own connect-src, which is a
 * failure nobody could diagnose from the message; it is warned about with every other
 * non-loopback http address instead.
 */
export function isLoopbackHost(baseUrl) {
  try {
    const { hostname } = new URL(normaliseBaseUrl(baseUrl));
    return hostname === "localhost" || hostname === "127.0.0.1";
  } catch {
    return false;
  }
}

/**
 * What must be true before a request can be made, and what is merely worth saying.
 * `errors` stop the Save button; `warnings` are shown beside the field and still save,
 * because a LAN server over https is a normal thing and so is a proxy with no auth.
 */
export function validate(settings) {
  const s = normalise(settings);
  const errors = {};
  const warnings = {};

  if (!s.baseUrl) {
    errors.baseUrl = "Enter the full base URL of your model server: scheme, host, port, and the path before /chat/completions.";
  } else {
    let url = null;
    try {
      url = new URL(s.baseUrl);
    } catch {
      errors.baseUrl = "That is not a URL. It needs a scheme and a host.";
    }
    if (url) {
      if (url.protocol !== "http:" && url.protocol !== "https:") {
        errors.baseUrl = `Only http and https are supported, not ${url.protocol.replace(":", "")}.`;
      } else if (url.protocol === "http:" && !isLoopbackHost(s.baseUrl)) {
        warnings.baseUrl =
          "Plain http works only to localhost or 127.0.0.1, which is what this page's policy allows. To any other address — a LAN name, 192.168.x.x, [::1] — it is blocked before a request is made: use https, or put the server on localhost.";
      }
      if (url.username || url.password) {
        errors.baseUrl = "Put credentials in the auth fields, not in the URL: a URL is copied, logged and cached.";
      }
    }
  }

  if (!s.model) errors.model = "Type a model id, or list the server's models and pick one.";

  if (s.authKind === "basic" && !s.username) errors.username = "Basic auth needs a username.";
  if (s.authKind === "header") {
    if (!s.headerName) errors.headerName = "Name the header, e.g. api-key";
    else if (!/^[A-Za-z0-9!#$%&'*+.^_`|~-]+$/.test(s.headerName)) errors.headerName = "That is not a valid header name.";
    if (!s.headerValue) errors.headerValue = "Give the header's value.";
  }
  if (s.authKind === "bearer" && !s.apiKey) {
    warnings.apiKey = "No key: the request goes out with no Authorization header. Fine for a local server, refused by most hosted ones.";
  }

  return { ok: Object.keys(errors).length === 0, errors, warnings, settings: s };
}

/** What is stored on this machine, or the empty settings, or nothing at all if it is broken. */
export function loadSettings(storage = globalThis.localStorage) {
  let raw = null;
  try {
    raw = storage?.getItem?.(STORAGE_KEY) ?? null;
  } catch {
    return normalise({});
  }
  if (!raw) return normalise({});
  try {
    const parsed = JSON.parse(raw);
    return normalise(parsed);
  } catch {
    // A half-written or hand-edited blob is not a reason to fail to start; it is a
    // reason to show an empty settings screen.
    return normalise({});
  }
}

/**
 * Write the settings. Returns the settings that are now in force and whether this browser
 * would keep them, so a caller can reload from truth and can say plainly when it would not.
 *
 * The write is allowed to fail: an Office webview can partition or block local storage, and
 * a settings screen that throws on Save is worse than one that says "these last until the
 * pane closes". Nothing is swallowed silently — `stored` is the answer.
 */
export function saveSettings(storage, settings) {
  const saved = normalise(settings);
  if (typeof storage?.setItem !== "function") return { settings: saved, stored: false };
  try {
    storage.setItem(STORAGE_KEY, JSON.stringify(saved));
    return { settings: saved, stored: true };
  } catch {
    return { settings: saved, stored: false };
  }
}

/** Remove everything this add-in ever stored, and say whether anything was there. */
export function clearSettings(storage) {
  let had = false;
  try {
    had = storage?.getItem?.(STORAGE_KEY) != null;
    storage?.removeItem?.(STORAGE_KEY);
  } catch {
    had = false;
  }
  return had;
}

/** UTF-8 → base64 without depending on `unescape` or a Buffer. */
function base64(text) {
  const bytes = new TextEncoder().encode(text);
  let binary = "";
  for (const byte of bytes) binary += String.fromCharCode(byte);
  return btoa(binary);
}

/**
 * The credential headers for one request. Exactly one of these is ever set, and the
 * value goes nowhere else.
 */
export function authHeaders(settings) {
  const s = normalise(settings);
  if (s.authKind === "bearer" && s.apiKey) return { authorization: `Bearer ${s.apiKey}` };
  if (s.authKind === "basic" && (s.username || s.password)) {
    return { authorization: `Basic ${base64(`${s.username}:${s.password}`)}` };
  }
  if (s.authKind === "header" && s.headerName && s.headerValue) return { [s.headerName.toLowerCase()]: s.headerValue };
  return {};
}

/** Headers for a JSON request to the model server, credential included. */
export function requestHeaders(settings, extra = {}) {
  return { "content-type": "application/json", ...authHeaders(settings), ...extra };
}

/** `<base>/<path>`, with the base already normalised and any query string preserved. */
export function endpoint(settings, path) {
  const base = normaliseBaseUrl(typeof settings === "string" ? settings : settings?.baseUrl);
  const cleanPath = String(path).replace(/^\/+/, "");
  const qIdx = base.indexOf("?");
  if (qIdx === -1) return `${base}/${cleanPath}`;
  return `${base.slice(0, qIdx)}/${cleanPath}${base.slice(qIdx)}`;
}

/** A settings object with every secret replaced, for anywhere a settings object is shown. */
export function redact(settings) {
  const s = normalise(settings);
  const secret = (value) => (value ? "••••" : "");
  return {
    ...s,
    apiKey: secret(s.apiKey),
    password: secret(s.password),
    headerValue: secret(s.headerValue),
    profiles: s.profiles.map((p) => ({
      ...p,
      apiKey: secret(p.apiKey),
      password: secret(p.password),
      headerValue: secret(p.headerValue),
    })),
  };
}

/** Save or update the current connection as a named profile inside the same settings object. */
export function upsertProfile(settings, name = "") {
  const s = normalise(settings);
  const label = String(name ?? "").trim() || `${s.model || "server"} (${originOf(s.baseUrl) || "local"})`;
  const entry = normaliseProfile({
    name: label,
    baseUrl: s.baseUrl,
    model: s.model,
    authKind: s.authKind,
    apiKey: s.apiKey,
    username: s.username,
    password: s.password,
    headerName: s.headerName,
    headerValue: s.headerValue,
  });
  if (!entry) return s;
  const rest = s.profiles.filter((p) => p.id !== entry.id && p.name.toLowerCase() !== entry.name.toLowerCase());
  return normalise({ ...s, profiles: [entry, ...rest].slice(0, 12) });
}

/** Switch active connection fields to a saved profile without touching tool permissions. */
export function applyProfile(settings, profileId) {
  const s = normalise(settings);
  const hit = s.profiles.find((p) => p.id === profileId);
  if (!hit) return s;
  return normalise({
    ...s,
    baseUrl: hit.baseUrl,
    model: hit.model,
    authKind: hit.authKind,
    apiKey: hit.apiKey,
    username: hit.username,
    password: hit.password,
    headerName: hit.headerName,
    headerValue: hit.headerValue,
  });
}

/** Remove a saved profile by id. */
export function deleteProfile(settings, profileId) {
  const s = normalise(settings);
  return normalise({ ...s, profiles: s.profiles.filter((p) => p.id !== profileId) });
}

/** Add or update a user-defined `/` slash skill inside the single settings object. */
export function upsertCustomSkill(settings, skill) {
  const s = normalise(settings);
  const entry = normaliseCustomSkill(skill);
  if (!entry) return s;
  const rest = s.customSkills.filter((x) => x.id !== entry.id && x.command !== entry.command);
  return normalise({ ...s, customSkills: [entry, ...rest].slice(0, 30) });
}

/** Remove a user-defined `/` slash skill by id or command slug. */
export function deleteCustomSkill(settings, idOrCommand) {
  const s = normalise(settings);
  return normalise({ ...s, customSkills: s.customSkills.filter((x) => x.id !== idOrCommand && x.command !== idOrCommand) });
}

/** Portable single-file config format shared across Excel, Word, PowerPoint, and the CLI. */
export const CONFIG_SCHEMA = "llm-office.config.v1";

const SECRET_FIELDS = ["apiKey", "password", "headerValue"];
const KNOWN_IMPORT_KEYS = [
  "baseUrl",
  "model",
  "authKind",
  "apiKey",
  "username",
  "password",
  "headerName",
  "headerValue",
  "toolsEnabled",
  "allowWrites",
  "followConventions",
  "visionMode",
  "onboardedAt",
  "labelPolicy",
  "profiles",
  "customSkills",
];

/**
 * Serialise settings into a portable JSON config bundle.
 * Set `includeSecrets: false` to omit API keys, passwords, and custom header values.
 */
export function exportConfig(settings, { includeSecrets = true } = {}) {
  const s = normalise(settings);
  const strip = (obj) => {
    const copy = { ...obj };
    for (const key of SECRET_FIELDS) copy[key] = "";
    return copy;
  };
  const body = includeSecrets ? s : { ...strip(s), profiles: s.profiles.map(strip) };
  return `${JSON.stringify({ schema: CONFIG_SCHEMA, secretsIncluded: Boolean(includeSecrets), ...body }, null, 2)}\n`;
}

/**
 * Parse and normalise an imported JSON config bundle (from clipboard, file, or ~/.llm-office/config.json).
 * When a bundle was exported without secrets (`secretsIncluded: false`), any matching existing
 * credentials for the same server origin / profile id are preserved.
 */
export function importConfig(raw, existing = null) {
  let parsed = raw;
  if (typeof raw === "string") {
    const trimmed = raw.trim();
    if (!trimmed) throw new Error("Config is empty.");
    try {
      parsed = JSON.parse(trimmed);
    } catch {
      throw new Error("That is not valid JSON config.");
    }
  }
  if (!parsed || typeof parsed !== "object" || Array.isArray(parsed)) {
    throw new Error("Config must be a JSON object.");
  }
  if (parsed.schema !== undefined && parsed.schema !== CONFIG_SCHEMA) {
    throw new Error(`Unsupported config schema “${parsed.schema}” (expected ${CONFIG_SCHEMA}).`);
  }
  if (!KNOWN_IMPORT_KEYS.some((key) => key in parsed)) {
    throw new Error("JSON object does not contain llm-office settings.");
  }
  const imported = normalise(parsed);
  if (parsed.secretsIncluded === false && existing) {
    const prev = normalise(existing);
    if (imported.baseUrl && originOf(imported.baseUrl) === originOf(prev.baseUrl)) {
      for (const key of SECRET_FIELDS) if (!imported[key] && prev[key]) imported[key] = prev[key];
    }
    const prevById = new Map(prev.profiles.map((p) => [p.id, p]));
    imported.profiles = imported.profiles.map((p) => {
      const hit = prevById.get(p.id);
      if (!hit || originOf(p.baseUrl) !== originOf(hit.baseUrl)) return p;
      const merged = { ...p };
      for (const key of SECRET_FIELDS) if (!merged[key] && hit[key]) merged[key] = hit[key];
      return merged;
    });
  }
  return imported;
}
