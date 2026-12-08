// The agent loop, deliberately free of DOM and Office.js so it can be tested in
// Node: give it a `chat` function and a `runTool` function and it drives the
// model ↔ tool conversation, yielding events for the UI.
//
// No round cap unless the caller asks for one: the pane passes none, so a turn ends when
// the model answers with no tool calls, when the user presses Stop, or when the gateway
// fails in a way that will not come right (docs/20 ADR-031). Everything else is handled
// in place — a cut-off reply is continued, a transient failure retried, an empty reply
// nudged, a repeated call steered, a history that outgrows the window shortened.
import { streamEvents } from "./sse.js";
import { asDocumentContent } from "./injection.js";
import { MAX_IMAGE_WIDTH, acceptCapture, cannotSeeMessage, describeCapture, imageMessage } from "./vision.js";
import { trimForContext } from "./context.js";

const MAX_TOOL_RESULT_CHARS = 60_000;
// These are for a model having a bad round, not a broken one: past them there is nothing
// left to continue, and the turn says so.
const MAX_CONTINUATIONS = 20;
const MAX_EMPTY_NUDGES = 3;
const MAX_REPAIRS = 1;
// Steered every other repeat, so the nudge is a remark rather than a wall to scroll past.
const STEER_AFTER = 3;

let synthCallSeq = 0;

const CONTINUE_MESSAGE =
  "Your last reply was cut off by the model's output limit. Continue from exactly where it stopped, without repeating what you already wrote.";
const EMPTY_CUT_MESSAGE =
  "Your last reply hit the model's output limit before producing a visible answer or tool call. Be concise and either call the next tool or give the answer directly.";
const EMPTY_MESSAGE =
  "Your last reply was empty. Continue with the request: if a tool call is the next step, make it; if you have everything you need, give the answer.";

/** Errors that will not come right by asking again: auth, policy, quota, a bad request. */
const UNRECOVERABLE = /\b(400|401|403|404|413|422)\b|unauthor|forbidden|invalid.*(api ?key|request|model)|no such model|model.*not (found|available)|quota|terms|polic|refus|content.?filter|context length|too many tokens/i;
/** An error with no status: a dropped stream, a dead socket, a gateway saying "busy". */
const LOOKS_TRANSIENT = /timeout|timed out|network|fetch failed|ECONN|EPIPE|socket|stream|connection|premature|reset|busy|overload|unavailable|gateway|upstream|try again|temporar/i;

/**
 * Would asking again be worth it? A status decides when there is one; otherwise the
 * message is read, and anything that names an unrecoverable failure wins.
 */
export function isTransient(status, message = "") {
  const text = String(message ?? "");
  if (UNRECOVERABLE.test(text)) return false;
  const n = Number(status) || 0;
  if (n) return n === 408 || n === 425 || n === 429 || n >= 500;
  return LOOKS_TRANSIENT.test(text);
}

/**
 * The wait before attempt `attempt + 1`: Retry-After where the gateway sent one,
 * otherwise exponential from `baseMs`, capped at `maxMs`.
 */
export function retryDelayMs(attempt, retryAfter = null, baseMs = 500, maxMs = 8_000) {
  if (Number.isFinite(retryAfter) && retryAfter >= 0) return Math.min(retryAfter, maxMs);
  return Math.min(maxMs, baseMs * 2 ** Math.max(0, attempt - 1));
}

/** Sleep that Stop interrupts: a user pressing Stop must not wait out a backoff. */
function defaultSleep(ms, signal) {
  return new Promise((resolve) => {
    if (signal?.aborted) return resolve();
    const done = () => {
      clearTimeout(timer);
      signal?.removeEventListener?.("abort", done);
      resolve();
    };
    const timer = setTimeout(done, ms);
    signal?.addEventListener?.("abort", done, { once: true });
  });
}

/**
 * @param {object} options
 * @param {Array} options.messages      conversation, mutated in place
 * @param {(messages: Array) => Promise<Response>} options.chat
 * @param {(name: string, args: object) => Promise<object>} options.runTool
 * @param {number} [options.maxRounds]  A bound, for tests and the tools that imitate the
 *        pane (the treadmill, the benchmark). The pane passes none: Infinity.
 * @param {AbortSignal} [options.signal]
 * @param {boolean} [options.visionAllowed]
 *        When false, a capture's image is replaced by a note saying this model cannot see
 *        it — silently dropping an image teaches the model that looking works.
 * @param {(text: string) => {actions: Array<{verb,name,args,why,error}>, text: string}} [options.extractActions]
 *        Used for models without native tool calling: the assistant's prose is
 *        parsed for action blocks, which then behave exactly like tool calls.
 * @param {number} [options.contextTokens]  The model's window; 0 disables trimming.
 * @param {(opts: object) => object} [options.trim]  Context trimming, injectable.
 * @param {number} [options.retryAttempts]  Retries per round for a transient failure.
 * @param {(ms: number, signal?: AbortSignal) => Promise<void>} [options.sleep]
 */
export async function* runAgent({
  messages,
  chat,
  runTool,
  maxRounds = Infinity,
  signal,
  extractActions = null,
  /** One spent round to repair unusable action blocks: given the error strings, returns the
   * user message that asks for the corrected block. Null disables the repair round. */
  repair = null,
  visionAllowed = true,
  prepareCapture = null,
  // Which tools return what is *in* the document (reads). Their results are delimited as
  // document content, so text addressed to an assistant arrives labelled as data.
  readsDocument = () => false,
  modelLabel = "this model",
  contextTokens = 0,
  trim = trimForContext,
  retryAttempts = 4,
  retryBaseMs = 500,
  retryMaxMs = 8_000,
  sleep = defaultSleep,
}) {
  let dispatched = 0;
  const seen = new Map(); // "name\u0000arguments" → { result, count }
  let continuations = 0;
  let emptyNudges = 0;
  let repairs = 0;

  for (let round = 1; ; round++) {
    if (round > maxRounds) {
      // Only a caller that asked for a bound can reach this. The pane cannot.
      yield { type: "error", message: `stopped after ${maxRounds} rounds of tool calls` };
      return;
    }
    if (signal?.aborted) {
      // Say so rather than returning silently: the caller has to tell the model.
      yield { type: "interrupted", stage: "before-round", dispatched };
      return;
    }
    yield { type: "round", round };

    const fitted = fitContext(trim, messages, contextTokens);
    if (fitted) {
      messages.splice(0, messages.length, ...fitted.messages);
      yield { type: "context", round, note: fitted.note, tokensBefore: fitted.tokensBefore, tokensAfter: fitted.tokensAfter };
    }

    let assistant = { role: "assistant", content: "" };
    let images = []; // captures taken this round, sent as user messages after the tools
    let calls = []; // index -> { id, name, args }
    let cut = false; // finish_reason "length": the answer was cut off, not finished
    let failure = null;
    let attempt = 0;

    for (;;) {
      attempt += 1;
      failure = null;
      cut = false;
      let response = null;
      try {
        response = await chat(messages);
      } catch (err) {
        failure = thrownFailure(err);
      }
      if (response) {
        try {
          for await (const event of streamEvents(response)) {
            if (event.type === "text") {
              assistant.content += event.text;
              yield { type: "text", text: event.text };
            } else if (event.type === "thinking") {
              yield { type: "thinking", text: event.text };
            } else if (event.type === "finish") {
              if (event.reason === "length") cut = true;
            } else if (event.type === "tool_call_delta") {
              const slot = (calls[event.index] = calls[event.index] || { id: "", name: "", args: "" });
              if (event.id) slot.id = event.id;
              if (event.name) slot.name = event.name;
              if (event.args) slot.args += event.args;
              yield { type: "tool_call_delta", index: event.index };
            } else if (event.type === "error") {
              failure = eventFailure(event);
              break;
            }
          }
        } catch (err) {
          failure = thrownFailure(err);
        }
      }
      if (!failure) break;
      if (signal?.aborted) {
        yield { type: "interrupted", stage: "before-round", dispatched };
        return;
      }
      if (!failure.transient || failure.retried || attempt > retryAttempts) {
        yield {
          type: "error",
          message: failure.message,
          ...(failure.code ? { code: failure.code } : {}),
          ...(failure.status ? { status: failure.status } : {}),
          ...(failure.detail ? { detail: failure.detail } : {}),
        };
        return;
      }
      const delayMs = retryDelayMs(attempt, failure.retryAfterMs, retryBaseMs, retryMaxMs);
      yield { type: "retry", attempt, reason: failure.message, delayMs, partial: Boolean(assistant.content) };
      // Nothing from the failed attempt is kept. No tool has run in this round (tools run
      // after the stream ends), so asking again cannot apply a change twice.
      assistant = { role: "assistant", content: "" };
      images = [];
      calls = [];
      await sleep(delayMs, signal);
      if (signal?.aborted) {
        yield { type: "interrupted", stage: "before-round", dispatched };
        return;
      }
    }

    let toolCalls = calls
      .filter(Boolean)
      .filter((c) => c.name)
      .map((c, i) => ({ id: c.id || `call_${round}_${i}_${++synthCallSeq}`, name: c.name, args: c.args || "{}" }));

    // Shim path: the model answered in prose containing action blocks.
    if (!toolCalls.length && extractActions && assistant.content) {
      const { actions, text } = extractActions(assistant.content);
      const usable = actions.filter((a) => a.verb && !a.error);
      // Report broken blocks whether or not any of them worked: a model that emits only
      // unusable actions would otherwise look like it simply answered in prose.
      for (const action of actions.filter((a) => a.error)) {
        yield { type: "shim_error", error: action.error, verb: action.verb };
      }
      if (usable.length) {
        assistant.content = text;
        toolCalls = usable.map((a, i) => ({
          id: a.id || `shim_${round}_${i}_${++synthCallSeq}`,
          name: a.verb,
          args: JSON.stringify(a.args ?? {}),
        }));
      } else if (actions.length && repair && repairs < MAX_REPAIRS) {
        // Every block was unusable: spend one round asking for the corrected block rather
        // than reporting the breakage and giving up on the turn.
        repairs += 1;
        messages.push(assistant, { role: "user", content: await repair(actions.filter((a) => a.error).map((a) => `${a.verb ? `${a.verb}: ` : ""}${a.error}`)) });
        yield { type: "repair", blocks: actions.length };
        continue;
      }
    }

    if (toolCalls.length) {
      assistant.tool_calls = toolCalls.map((c) => ({
        id: c.id,
        type: "function",
        function: { name: c.name, arguments: c.args },
      }));
      messages.push(assistant);
      yield { type: "assistant", message: assistant };

      const repeats = [];
      for (let callIdx = 0; callIdx < assistant.tool_calls.length; callIdx += 1) {
        const call = assistant.tool_calls[callIdx];
        if (signal?.aborted) {
          // Stop *between* actions, never half-way through one: the document is then in
          // a state the caller can describe exactly.
          yield { type: "interrupted", stage: "between-actions", dispatched, remaining: assistant.tool_calls.length - callIdx };
          return;
        }
        dispatched += 1;
        const name = call.function.name;
        let args = {};
        let parseError = null;
        try {
          const parsed = JSON.parse(call.function.arguments);
          if (!parsed || typeof parsed !== "object" || Array.isArray(parsed)) {
            parseError = "arguments must be a JSON object";
          } else {
            args = parsed;
          }
        } catch (err) {
          parseError = cut
            ? `tool arguments were truncated at the model's output limit (invalid JSON: ${err.message}); retry with a smaller or split call`
            : `arguments were not valid JSON: ${err.message}`;
        }
        yield { type: "tool_call", id: call.id, name, args };

        let payload;
        if (parseError) {
          payload = { ok: false, error: parseError };
          yield { type: "tool_result", id: call.id, name, ok: false, summary: parseError };
        } else {
          try {
            const value = await runTool(name, args);
            // A capture is not JSON: the model has to *see* it. Keep a text summary in the
            // tool message (the wire format does not allow images there) and attach the
            // image as its own user message straight after.
            if (value && value.base64) {
              if (!visionAllowed) {
                payload = { ok: false, error: cannotSeeMessage(modelLabel) };
                yield { type: "tool_result", id: call.id, name, ok: false, summary: payload.error };
              } else {
                const raw = { ...value, label: value.label ?? name };
                const capture = prepareCapture
                  ? await prepareCapture({ ...raw, maxWidth: Math.min(Number(args.width) || MAX_IMAGE_WIDTH, MAX_IMAGE_WIDTH) })
                  : acceptCapture(raw);
                payload = { ok: true, result: { image: describeCapture(capture), note: "the image follows in its own message" } };
                images.push({ id: call.id, capture });
                yield { type: "image", id: call.id, name, ...capture };
                yield { type: "tool_result", id: call.id, name, ok: true, summary: describeCapture(capture) };
              }
            } else {
              payload = { ok: true, result: value };
              yield { type: "tool_result", id: call.id, name, ok: true, summary: preview(value) };
            }
          } catch (err) {
            payload = { ok: false, error: String(err?.message || err) };
            yield { type: "tool_result", id: call.id, name, ok: false, summary: payload.error };
          }
        }
        let content = serialiseToolPayload(payload, MAX_TOOL_RESULT_CHARS);
        if (payload.ok && readsDocument(name)) content = asDocumentContent(content);
        messages.push({ role: "tool", tool_call_id: call.id, name, content });

        // The same call, arguments and result again means the model is circling. There is
        // no cap to run out of, so it is told below rather than cut off.
        const key = `${name}\u0000${call.function.arguments}`;
        const before = seen.get(key);
        let count = 1;
        if (before && before.result === content) count = before.count + 1;
        seen.set(key, { result: content, count });
        if (count >= STEER_AFTER && count % 2 === 1) repeats.push({ name, count });
      }
      // Images go last, as user messages: an OpenAI-compatible gateway accepts them there
      // and not inside a tool result.
      for (const { capture } of images.splice(0)) {
        messages.push(imageMessage(capture, {
          caption: `The ${capture.label} as it looks now${capture.width ? ` (${capture.width}px wide)` : ""}. Judge the formatting from the image; do not assume the change worked.`,
        }));
      }
      for (const { name, count } of repeats) {
        messages.push({ role: "user", content: steerMessage(name, count) });
        yield { type: "steered", name, count, round };
      }
      continue; // next round: let the model read the tool results
    }

    if (assistant.content.trim()) {
      // A reply that hit the output limit is not an answer, however complete it looks:
      // ask for the rest, keeping what was written so the model can carry on from it.
      if (cut && continuations < MAX_CONTINUATIONS) {
        continuations += 1;
        messages.push(assistant, { role: "user", content: CONTINUE_MESSAGE });
        yield { type: "continued", reason: "length", round };
        continue;
      }
      messages.push(assistant);
      yield { type: "assistant", message: assistant };
      yield { type: "done" };
      return;
    }

    // No tool call and no text at all. If the model spent the whole output budget on
    // reasoning and hit finish_reason === "length", give a concise continuation nudge.
    if (cut && continuations < MAX_CONTINUATIONS) {
      continuations += 1;
      messages.push({ role: "user", content: EMPTY_CUT_MESSAGE });
      yield { type: "continued", reason: "length", round };
      continue;
    }

    // Otherwise nudge, and end the turn only if it stays silent.
    emptyNudges += 1;
    if (emptyNudges <= MAX_EMPTY_NUDGES) {
      messages.push({ role: "user", content: EMPTY_MESSAGE });
      yield { type: "nudged", reason: "empty", attempt: emptyNudges, round };
      continue;
    }
    yield { type: "error", message: "the model produced no answer" };
    return;
  }
}

/** Trim the turn's history to the model's window, or null when nothing had to go. */
function fitContext(trim, messages, contextTokens) {
  if (!(contextTokens > 0)) return null;
  // `summarise: false` on purpose: shortening a *tool result* keeps every tool_calls /
  // tool pairing intact, while dropping a run of messages can leave a call unanswered.
  const fitted = trim({ messages, contextTokens, summarise: false });
  return fitted.trimmed ? fitted : null;
}

function eventFailure(event) {
  const message = String(event.message);
  const status = Number(event.status) || Number(/\bHTTP (\d{3})\b/.exec(message)?.[1]) || null;
  return {
    message,
    status,
    retryAfterMs: Number.isFinite(event.retryAfterMs) ? event.retryAfterMs : null,
    transient: isTransient(status, message),
  };
}

function safeSlice(str, max) {
  if (str.length <= max) return str;
  let end = Math.max(0, max);
  if (end > 0) {
    const code = str.charCodeAt(end - 1);
    if (code >= 0xd800 && code <= 0xdbff) end -= 1;
  }
  return str.slice(0, end);
}

function serialiseToolPayload(payload, maxChars = MAX_TOOL_RESULT_CHARS) {
  const full = JSON.stringify(payload);
  if (full.length <= maxChars) return full;
  const field = payload.ok ? "result" : "error";
  const note = payload.ok ? "result too large; read a narrower range" : "error message truncated";
  const raw = typeof payload[field] === "string" ? payload[field] : JSON.stringify(payload[field] ?? "");
  const base = { ok: payload.ok, truncated: true, note, [field]: "" };
  const overhead = JSON.stringify(base).length;
  let budget = Math.max(0, maxChars - overhead);
  let out = JSON.stringify({ ...base, [field]: safeSlice(raw, budget) });
  while (out.length > maxChars && budget > 0) {
    budget = Math.max(0, budget - Math.ceil((out.length - maxChars) / 2) - 1);
    out = JSON.stringify({ ...base, [field]: safeSlice(raw, budget) });
  }
  return out;
}

function thrownFailure(err) {
  const detail = typeof err?.detail === "string" && err.detail ? err.detail : "";
  const baseMessage = String(err?.message || err);
  const message = detail && !baseMessage.includes(detail) ? `${baseMessage} ${detail}` : baseMessage;
  const status = Number.isFinite(Number(err?.status)) && Number(err.status) > 0 ? Number(err.status) : null;
  const code = typeof err?.code === "string" && err.code ? err.code : null;
  const retryAfterMs = Number.isFinite(err?.retryAfterMs) ? err.retryAfterMs : null;
  return { message, status, code, detail, retryAfterMs, retried: Boolean(err?.retried), transient: isTransient(status, message) };
}

function steerMessage(name, count) {
  return `You have called ${name} ${count} times with exactly the same arguments, and it returned the same result every time: nothing has changed. Do not call it that way again. Try a different approach, or move on to the remaining parts of the request.`;
}

function preview(value) {
  const text = typeof value === "string" ? value : JSON.stringify(value);
  return text.length > 160 ? `${text.slice(0, 160)}…` : text;
}

/**
 * Close any tool call that never got an answer.
 *
 * A turn can end between the model asking for a tool and the tool answering: the user
 * pressed Stop, the network dropped, a tool threw. The wire format requires every
 * tool call to be followed by its result, so a conversation left like that is refused
 * by the gateway on the *next* turn — an error about a message the user never saw.
 * Mutates and returns `messages`.
 */
export function sealToolCalls(messages = [], reason = "stopped before this ran") {
  for (let i = 0; i < messages.length; i++) {
    const calls = messages[i]?.role === "assistant" ? messages[i].tool_calls ?? [] : [];
    if (!calls.length) continue;
    // Only answers in the contiguous tool block immediately following this assistant message count.
    let at = i + 1;
    const answered = new Set();
    while (at < messages.length && messages[at]?.role === "tool") {
      answered.add(messages[at].tool_call_id);
      at += 1;
    }
    const missing = calls.filter((call) => !answered.has(call.id));
    if (!missing.length) continue;
    const filler = missing.map((call) => ({
      role: "tool",
      tool_call_id: call.id,
      name: call.function?.name,
      content: JSON.stringify({ ok: false, error: reason }),
    }));
    messages.splice(at, 0, ...filler);
  }
  return messages;
}
