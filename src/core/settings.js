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
});

/** The fields that are strings, so normalise() can be exhaustive rather than clever. */
const STRING_FIELDS = ["baseUrl", "model", "apiKey", "username", "password", "headerName", "headerValue"];

/**
 * A base URL the way the rest of the code wants it: no trailing slash, and no
 * endpoint on the end.
 *
 * People paste `scheme://host/v1/chat/completions` into a field that wants
 * `scheme://host/v1`, because every other tool asks for the other one. Both are
 * accepted and both mean the same thing, so the mistake costs nothing.
 */
export function normaliseBaseUrl(raw) {
  let value = String(raw ?? "").trim().replace(/\/+$/, "");
  if (!value) return "";
  for (const tail of ["/chat/completions", "/completions", "/models"]) {
    if (value.toLowerCase().endsWith(tail)) {
      value = value.slice(0, -tail.length);
      break;
    }
  }
  return value.replace(/\/+$/, "");
}

/** A settings object from anything: unknown keys dropped, strings trimmed, kind checked. */
export function normalise(settings) {
  const out = { ...DEFAULTS };
  for (const field of STRING_FIELDS) out[field] = String(settings?.[field] ?? "").trim();
  out.baseUrl = normaliseBaseUrl(out.baseUrl);
  out.authKind = AUTH_KINDS.includes(settings?.authKind) ? settings.authKind : DEFAULTS.authKind;
  out.toolsEnabled = settings?.toolsEnabled === undefined ? DEFAULTS.toolsEnabled : Boolean(settings.toolsEnabled);
  out.allowWrites = Boolean(settings?.allowWrites);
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
    return { ...DEFAULTS };
  }
  if (!raw) return { ...DEFAULTS };
  try {
    const parsed = JSON.parse(raw);
    return normalise(parsed);
  } catch {
    // A half-written or hand-edited blob is not a reason to fail to start; it is a
    // reason to show an empty settings screen.
    return { ...DEFAULTS };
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

/** `<base>/<path>`, with the base already normalised. */
export function endpoint(settings, path) {
  const base = normaliseBaseUrl(typeof settings === "string" ? settings : settings?.baseUrl);
  return `${base}/${String(path).replace(/^\/+/, "")}`;
}

/** A settings object with every secret replaced, for anywhere a settings object is shown. */
export function redact(settings) {
  const s = normalise(settings);
  const secret = (value) => (value ? "••••" : "");
  return { ...s, apiKey: secret(s.apiKey), password: secret(s.password), headerValue: secret(s.headerValue) };
}
