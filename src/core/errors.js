// Error types that cross module boundaries.
//
// The point of the codes is that the model can *read* them and repair, and the
// UI can map them to one sentence each. A stringly-typed error is the reason
// agent products show "something went wrong" forever.

export class HostError extends Error {
  /**
   * @param {string} code one of CODES
   * @param {string} message human-readable, shown to the model and (sometimes) the user
   * @param {{retryable?: boolean, detail?: unknown}} [opts]
   */
  constructor(code, message, { retryable = false, detail = undefined } = {}) {
    super(message);
    this.name = "HostError";
    this.code = code;
    this.retryable = retryable;
    this.detail = detail;
  }
}

export const CODES = {
  BUSY: "HOST_BUSY",
  MISMATCH: "DOCUMENT_MISMATCH",
  READ_ONLY: "DOCUMENT_READ_ONLY",
  NO_SELECTION: "NO_SELECTION",
  INVALID: "INVALID_ARGUMENT",
  BOUNDS: "OUT_OF_BOUNDS",
  TOO_LARGE: "TOO_LARGE",
  UNSUPPORTED: "UNSUPPORTED",
  API: "HOST_API_ERROR",
  TIMEOUT: "TIMEOUT",
  NOT_OPEN: "DOCUMENT_NOT_OPEN",
  POLICY: "POLICY_REFUSED",
};

/** Normalise anything thrown by an adapter into a HostError-shaped value. */
export function asHostError(err) {
  if (err instanceof HostError) return err;
  const base = String(err?.message || err);
  const loc = err?.debugInfo?.errorLocation ? ` (${err.debugInfo.errorLocation})` : "";
  const message = `${base}${loc}`;
  const code = err?.code || CODES.API;
  // Office.js surfaces busy/blocked work with these fragments.
  const retryable = /busy|another action|blocked|still running/i.test(message);
  return new HostError(typeof code === "string" ? code : CODES.API, message, { retryable });
}

/** One JSON-friendly shape for tool results, whatever the host threw. */
export function toolPayload(name, value) {
  return { ok: true, tool: name, result: value };
}

export function toolFailure(name, err) {
  const e = asHostError(err);
  return { ok: false, tool: name, error: e.message, code: e.code, retryable: e.retryable };
}

// ─────────────────────────────────────────── a turn that failed (docs/05 §9, 14 §6)

/**
 * What to tell the user when a turn fails, and the one or two useful things to offer.
 * Never "something went wrong": each failure has a name, a sentence and a next step.
 *
 * The code comes from the server (ElmError.code) where it has one; older messages and
 * network failures are recognised from their text.
 *
 * @param {string} message  the error text, which may contain the server's JSON body
 * @returns {{kind: string, title: string, body: string, offer: Array<"retry"|"models">}}
 */
export function describeTurnError(message) {
  const text = String(message ?? "");
  const status = Number(/\bHTTP (\d{3})\b/.exec(text)?.[1] ?? /\breturned (\d{3})\b/.exec(text)?.[1] ?? 0);
  const is = (pattern, ...statuses) => statuses.includes(status) || (pattern && pattern.test(text));

  if (is(/unauthor|forbidden|api key/i, 401, 403)) {
    return { kind: "auth", title: "The server did not accept the credential", body: "Check your API key, username/password, or custom header in Settings.", offer: [] };
  }
  if (is(/rate limit/i, 429)) {
    return { kind: "rate", title: "Rate limit reached", body: "The server asked us to slow down. Wait a few seconds and try again.", offer: ["retry"] };
  }
  if (is(/timed? ?out|aborted/i, 408, 504)) {
    return { kind: "timeout", title: "The server took too long to answer", body: "Nothing was changed. A shorter prompt or smaller range usually gets through.", offer: ["retry"] };
  }
  if (is(/model.*not (found|available)|empty model list/i, 404)) {
    return { kind: "model", title: "That model is not available", body: "Check the model id in Settings or press List models.", offer: [] };
  }
  if (is(null, 400, 413, 422)) {
    return { kind: "request", title: "The server rejected the request", body: "This is usually a conversation that outgrew the model's context window or a mismatched endpoint path.", offer: [] };
  }
  if (status >= 500 || /fetch|network|ECONN|gateway|upstream|could not reach/i.test(text)) {
    return { kind: "gateway", title: "Could not reach the model server", body: "Check the base URL, CORS headers, and credential in Settings.", offer: ["retry"] };
  }
  return { kind: "other", title: "That turn stopped", body: text.length && text.length < 180 ? text : "The model returned an error.", offer: ["retry"] };
}
