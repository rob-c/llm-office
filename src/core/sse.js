// An OpenAI-compatible streaming response, turned into small uniform events.
//
// Three shapes are handled, because servers differ: real SSE (`data: {...}` frames), a
// whole JSON answer sent where a stream was asked for (some proxies do this), and an
// error object in the middle of a stream. Nothing here parses HTTP; core/client.js owns
// the request and core/tools.js owns the loop that consumes these events.

const DONE = "[DONE]";

/** An error object's HTTP-ish status, when it carries one. */
function statusOf(error) {
  const code = error?.code ?? error?.status;
  const number = Number(code);
  return Number.isFinite(number) && number >= 100 && number < 600 ? number : null;
}

/**
 * One server chunk → zero or more events.
 *
 * `reasoning_content` is vLLM/Qwen-shaped chain-of-thought and is reported separately,
 * so the pane can show it in a quieter style rather than in the answer.
 */
export function classifyChunk(chunk) {
  if (chunk?.error) {
    const message = typeof chunk.error === "string" ? chunk.error : chunk.error?.message || "upstream error";
    const status = statusOf(chunk.error);
    return [{ type: "error", message, ...(status ? { status } : {}) }];
  }
  const choice = chunk?.choices?.[0];
  if (!choice) return [];
  const delta = choice.delta || choice.message || {};
  const events = [];
  const reasoning = typeof delta.reasoning_content === "string" ? delta.reasoning_content : typeof delta.reasoning === "string" ? delta.reasoning : "";
  if (reasoning) {
    events.push({ type: "thinking", text: reasoning });
  }
  if (typeof delta.content === "string" && delta.content) events.push({ type: "text", text: delta.content });
  for (const call of delta.tool_calls || []) {
    events.push({
      type: "tool_call_delta",
      index: call.index ?? 0,
      id: call.id,
      name: call.function?.name,
      args: call.function?.arguments ?? "",
    });
  }
  if (choice.finish_reason) events.push({ type: "finish", reason: choice.finish_reason });
  return events;
}

/** How long the server asked us to wait, in ms, from `Retry-After`. */
export function retryAfterMs(headers) {
  const raw = headers?.get?.("retry-after");
  if (!raw) return null;
  const seconds = Number(raw);
  if (Number.isFinite(seconds)) return Math.max(0, Math.round(seconds * 1000));
  const at = Date.parse(raw);
  return Number.isFinite(at) ? Math.max(0, at - Date.now()) : null;
}

/**
 * @param {Response} response
 * @returns {AsyncGenerator<object>} events from classifyChunk(), plus `error` frames
 */
export async function* streamEvents(response) {
  const type = response.headers?.get?.("content-type") || "";

  if (!response.ok) {
    let detail = "";
    try {
      detail = await response.text();
    } catch {
      /* nothing readable */
    }
    const wait = retryAfterMs(response.headers);
    yield {
      type: "error",
      message: `HTTP ${response.status} ${detail.replace(/\s+/g, " ").slice(0, 300)}`.trim(),
      status: response.status,
      ...(wait === null ? {} : { retryAfterMs: wait }),
    };
    return;
  }

  if (!type.includes("text/event-stream") || !response.body) {
    // A buffered answer, or a server that ignored `stream: true`.
    const text = await response.text();
    const body = text.trim().startsWith("data:") ? text.replace(/^data:\s*/gm, "") : text;
    let chunk = null;
    try {
      chunk = JSON.parse(body);
    } catch {
      yield { type: "error", message: `Could not read the response: ${body.slice(0, 200)}` };
      return;
    }
    for (const event of classifyChunk(chunk)) yield event;
    return;
  }

  const reader = response.body.getReader();
  const decoder = new TextDecoder();
  let buffer = "";
  for (;;) {
    const { done, value } = await reader.read();
    if (done) break;
    buffer += decoder.decode(value, { stream: true });
    // Frames end at a blank line; \r\n tolerated. The tail is a partial frame and stays
    // in the buffer until the next read completes it.
    const frames = buffer.split(/\r?\n\r?\n/);
    // split() always yields at least one element, so the tail is always a string.
    buffer = frames.pop();
    for (const frame of frames) {
      const data = frame
        .split(/\r?\n/)
        .filter((line) => line.startsWith("data:"))
        .map((line) => line.slice(5).trimStart())
        .join("\n");
      if (!data) continue; // a keep-alive comment, or an `event:` line with no data
      if (data.trim() === DONE) return;
      let chunk;
      try {
        chunk = JSON.parse(data);
      } catch {
        continue;
      }
      for (const event of classifyChunk(chunk)) yield event;
    }
  }
}
