// The client: GET {base}/models and POST {base}/chat/completions, and nothing else.
//
// It is written against `fetch` alone, so the same code is used by the pane in Office
// and by the tests in Node, and there is one copy of the rules. Two of those rules are
// worth naming:
//
//   · the only origin it will call is the one in the settings object it was built with.
//     With a guard in front (core/guard.js) that is enforced before the request exists;
//     without one, `assertOrigin` refuses anyway. Both are belt and braces, on purpose.
//   · a credential appears in exactly one place: a header on a request to that origin.
//     Nothing here writes one to a message, an error, a URL or an object handed to the UI.
//
// Errors carry a `code` the pane branches on, so the UI says "the key was refused"
// rather than parsing an English sentence.

import { endpoint, normalise, originOf, requestHeaders } from "./settings.js";

/** The two routes of the OpenAI-compatible API used here. */
export const MODELS_PATH = "models";
export const CHAT_PATH = "chat/completions";

/** An error with something the pane can act on, rather than a stack trace. */
export class LlmError extends Error {
  constructor(message, { status = 0, code = null, detail = "", retryAfterMs = null, retried = false } = {}) {
    super(message);
    this.name = "LlmError";
    this.status = status;
    this.code = code;
    this.detail = detail;
    this.retryAfterMs = retryAfterMs;
    this.retried = retried;
  }
}

/** Said when the browser cannot tell a refused key from an unreachable server. */
export const UNREACHABLE =
  "The server refused the key, refused the cross-origin request, or could not be reached. A browser cannot tell these apart.";

export function codeForStatus(status) {
  if (status === 401 || status === 403) return "AUTH";
  if (status === 404) return "NOT_FOUND";
  if (status === 429) return "RATE_LIMIT";
  if (status === 408 || status === 504) return "TIMEOUT";
  if (status >= 400 && status < 500) return "BAD_REQUEST";
  return "UPSTREAM";
}

/** Whatever the server said, as one short line: OpenAI, Ollama and vLLM all differ. */
export async function readErrorBody(res) {
  let text = "";
  try {
    text = await res.text();
  } catch {
    return "";
  }
  try {
    const parsed = JSON.parse(text);
    const err = parsed?.error;
    if (typeof err === "string") return err;
    if (err?.message) return err.message;
    if (parsed?.detail) return typeof parsed.detail === "string" ? parsed.detail : JSON.stringify(parsed.detail);
    if (parsed?.message) return String(parsed.message);
  } catch {
    /* not JSON: a proxy's HTML page, or a plain sentence */
  }
  return text.replace(/\s+/g, " ").trim().slice(0, 300);
}

/** Read optional vision capability metadata already returned by GET {base}/models, or null if absent. */
function detectModelVision(m) {
  if (typeof m?.vision === "boolean") return m.vision;
  if (Array.isArray(m?.capabilities)) return m.capabilities.some((c) => /vision|image/i.test(String(c)));
  const mods = m?.architecture?.input_modalities ?? m?.modalities;
  if (Array.isArray(mods)) return mods.some((x) => /image|vision/i.test(String(x)));
  return null;
}

/** `{ data: [...] }` → `[{ id, name, ownedBy, vision? }]`, in the server's order. */
export function modelsFrom(body) {
  const data = Array.isArray(body?.data) ? body.data : Array.isArray(body) ? body : [];
  return data
    .map((m) => {
      if (typeof m === "string") return { id: m, name: m, ownedBy: "" };
      const vision = detectModelVision(m);
      return {
        id: String(m?.id ?? ""),
        name: String(m?.name || m?.id || ""),
        ownedBy: String(m?.owned_by ?? ""),
        ...(vision !== null ? { vision } : {}),
      };
    })
    .filter((m) => m.id);
}

const RETRYABLE = new Set([408, 425, 429, 500, 502, 503, 504]);
const QUOTA_ERROR = /insufficient.?quota|quota.?exceeded|exceeded your current quota|billing|out of credits|credit balance|payment required/i;

/** Parse a Retry-After header (seconds or HTTP-date) into non-negative milliseconds, or null. */
export function parseRetryAfterMs(retryAfter) {
  if (retryAfter == null) return null;
  if (typeof retryAfter === "number") return Number.isFinite(retryAfter) ? Math.max(0, retryAfter * 1000) : null;
  const trimmed = String(retryAfter).trim();
  if (!trimmed) return null;
  const seconds = Number(trimmed);
  if (Number.isFinite(seconds)) return Math.max(0, seconds * 1000);
  const at = Date.parse(trimmed);
  return Number.isNaN(at) ? null : Math.max(0, at - Date.now());
}

/** How long to wait before attempt n+1: `Retry-After` when given, capped, plus jitter. */
export function retryDelay(attempt, retryAfter = null, { baseMs = 500, maxMs = 8000 } = {}) {
  const jitter = Math.floor(Math.random() * 150);
  const parsed = parseRetryAfterMs(retryAfter);
  if (parsed !== null) return Math.min(parsed, maxMs) + jitter;
  return Math.min(baseMs * 2 ** (attempt - 1), maxMs) + jitter;
}

/** The body of one chat turn. `stream: true` is not optional here; it is what the pane reads. */
export function chatPayload({ model, messages, tools = null, temperature = null, maxTokens = null }) {
  const payload = { model, messages, stream: true };
  if (Array.isArray(tools) && tools.length) {
    payload.tools = tools;
    payload.tool_choice = "auto";
  }
  if (typeof temperature === "number") payload.temperature = temperature;
  if (typeof maxTokens === "number") payload.max_tokens = maxTokens;
  return payload;
}

/**
 * @param {object} o
 * @param {object} o.settings            the settings object (core/settings.js)
 * @param {Function} [o.fetchImpl]       the real fetch (injected in tests)
 * @param {object} [o.guard]             a guard from core/guard.js; its fetch refuses other origins
 * @param {number} [o.timeoutMs]         how long one chat request may run
 * @param {number} [o.retries]           extra attempts for a request that has not streamed yet
 */
export function createLlmClient({
  settings,
  fetchImpl = globalThis.fetch,
  guard = null,
  timeoutMs = 180_000,
  retries = 2,
  sleep = (ms, signal = null) =>
    new Promise((resolve, reject) => {
      if (signal?.aborted) return reject(signal.reason);
      const onAbort = () => {
        clearTimeout(timer);
        reject(signal.reason);
      };
      const timer = setTimeout(() => {
        signal?.removeEventListener?.("abort", onAbort);
        resolve();
      }, ms);
      signal?.addEventListener?.("abort", onAbort, { once: true });
    }),
} = {}) {
  const cfg = () => normalise(settings);

  /** Refuse a base URL that would send a credential anywhere but where it was typed. */
  function assertOrigin(s) {
    const base = originOf(s.baseUrl);
    if (!base) throw new LlmError("No usable base URL in the settings.", { status: 0, code: "NOT_CONFIGURED" });
    if (guard && !guard.allows(`${base}/`)) {
      throw new LlmError(`Refusing to call ${base}: it is not the origin the settings name.`, { status: 0, code: "BLOCKED" });
    }
    return base;
  }

  const call = (url, init) => (guard ? guard.fetch(url, init) : fetchImpl(url, init));

  /** GET {base}/models. One attempt, thirty seconds, credential attached. */
  async function listModels({ signal = null, timeoutMs: listTimeoutMs = 30_000 } = {}) {
    const s = cfg();
    const base = assertOrigin(s);
    const ctrl = new AbortController();
    const timer = setTimeout(() => ctrl.abort(new DOMException("The operation timed out.", "TimeoutError")), listTimeoutMs);
    const combined = signal ? AbortSignal.any([ctrl.signal, signal]) : ctrl.signal;
    try {
      let res;
      try {
        res = await call(endpoint(s, MODELS_PATH), {
          method: "GET",
          headers: requestHeaders(s),
          signal: combined,
          redirect: "error",
        });
      } catch (error) {
        if (signal?.aborted) throw error;
        throw asUnreachable(error, base);
      }
      if (!res.ok) {
        throw new LlmError(`The server answered ${res.status} when asked for its models.`, {
          status: res.status,
          code: codeForStatus(res.status),
          detail: await readErrorBody(res),
          retryAfterMs: parseRetryAfterMs(res.headers?.get?.("retry-after")),
        });
      }
      let body = null;
      try {
        body = await res.json();
      } catch {
        throw new LlmError("The model list was not JSON.", { status: res.status, code: "BAD_RESPONSE" });
      }
      return modelsFrom(body);
    } finally {
      clearTimeout(timer);
    }
  }

  /**
   * POST {base}/chat/completions and hand back the streaming Response, so the caller
   * can read the bytes as they arrive. A retry happens only before any byte has been
   * read: once a stream has started, a retry would duplicate the answer.
   */
  async function chat(payload, { signal = null } = {}) {
    const s = cfg();
    const base = assertOrigin(s);
    const url = endpoint(s, CHAT_PATH);
    const attempts = 1 + Math.max(0, Number(retries) || 0);
    let last = null;

    for (let attempt = 1; attempt <= attempts; attempt += 1) {
      // Timeout covers connecting, response headers, and error body reads; once an OK stream
      // begins, clear it so long actively-streaming replies are not cut off mid-sentence.
      const ctrl = new AbortController();
      const timer = setTimeout(() => ctrl.abort(new DOMException("The operation timed out.", "TimeoutError")), timeoutMs);
      const combined = signal ? AbortSignal.any([ctrl.signal, signal]) : ctrl.signal;
      let res;
      let detail = "";
      try {
        try {
          res = await call(url, {
            method: "POST",
            headers: requestHeaders(s),
            body: JSON.stringify(payload),
            signal: combined,
            redirect: "error",
          });
        } catch (error) {
          if (signal?.aborted) throw error; // the person pressed Stop: never retry that
          last = asUnreachable(error, base);
          last.retried = attempt > 1;
          res = null;
        }
        if (res?.ok) return res;
        if (res) detail = await readErrorBody(res);
      } finally {
        clearTimeout(timer);
      }
      if (!res) {
        if (attempt < attempts) await sleep(retryDelay(attempt), signal);
        continue;
      }
      const retryHeader = res.headers?.get?.("retry-after") ?? null;
      const retryAfterMs = parseRetryAfterMs(retryHeader);
      last = new LlmError(`The server answered ${res.status}.`, {
        status: res.status,
        code: codeForStatus(res.status),
        detail,
        retryAfterMs,
        retried: attempt > 1,
      });
      const retryable = RETRYABLE.has(res.status) && !(res.status === 429 && QUOTA_ERROR.test(detail));
      if (!retryable) throw last;
      if (attempt < attempts) await sleep(retryDelay(attempt, retryHeader), signal);
    }
    throw last;
  }

  return { settings: cfg, listModels, chat, assertOrigin };
}

/**
 * A network failure, as the pane has to describe it. A cross-origin refusal arrives
 * with no readable response, so "refused the key" and "could not be reached" are the
 * same event from inside a webview; the message says both rather than guessing.
 */
function asUnreachable(error, base) {
  if (error instanceof LlmError) return error;
  const name = String(error?.name ?? "");
  const message = String(error?.message ?? error);
  if (/^AbortError|TimeoutError/i.test(name) || /timed? ?out|abort/i.test(message)) {
    return new LlmError(`No answer from ${base} in time.`, { status: 0, code: "TIMEOUT", detail: message });
  }
  const blocked = message.includes("llm-office network guard");
  return new LlmError(blocked ? message : UNREACHABLE, { status: 0, code: blocked ? "BLOCKED" : "UNREACHABLE", detail: message });
}
