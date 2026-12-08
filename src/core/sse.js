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
export function classifyChunk(chunk, callState = null) {
  if (chunk?.error || chunk?.type === "error") {
    const errObj = chunk.error ?? chunk;
    const message = typeof errObj === "string" ? errObj : errObj?.message || "upstream error";
    const status = statusOf(errObj) ?? statusOf(chunk);
    return [{ type: "error", message, ...(status ? { status } : {}) }];
  }
  const choice = chunk?.choices?.[0];
  if (!choice) return [];
  const delta = choice.delta || choice.message || {};
  const events = [];
  const reasoning =
    typeof delta.reasoning_content === "string" && delta.reasoning_content
      ? delta.reasoning_content
      : typeof delta.reasoning === "string"
        ? delta.reasoning
        : "";
  if (reasoning) {
    events.push({ type: "thinking", text: reasoning });
  }
  if (typeof delta.content === "string" && delta.content) events.push({ type: "text", text: delta.content });
  const toolCalls = delta.tool_calls || [];
  for (let i = 0; i < toolCalls.length; i += 1) {
    const call = toolCalls[i];
    let index;
    if (typeof call.index === "number") {
      index = call.index;
      if (callState) callState.nextIndex = Math.max(callState.nextIndex, index);
    } else if (callState) {
      if (call.id && call.id !== callState.lastId) {
        callState.nextIndex += 1;
        callState.lastId = call.id;
      } else if (callState.nextIndex < 0) {
        callState.nextIndex = 0;
      }
      index = callState.nextIndex + (call.id ? 0 : i);
    } else {
      index = i;
    }
    const rawArgs = call.function?.arguments;
    const args = typeof rawArgs === "string" ? rawArgs : rawArgs && typeof rawArgs === "object" ? JSON.stringify(rawArgs) : "";
    events.push({
      type: "tool_call_delta",
      index,
      id: call.id,
      name: call.function?.name,
      args,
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

  // Split inline `<think>...</think>` blocks emitted inside delta.content by local servers
  // (Ollama, llama.cpp, LM Studio) into `thinking` events so they render in the trace drawer.
  let inThink = false;
  let thinkCarry = "";
  function* splitThink(text) {
    let buf = thinkCarry + text;
    thinkCarry = "";
    while (buf.length) {
      if (!inThink) {
        const open = buf.indexOf("<think>");
        if (open !== -1) {
          if (open > 0) yield { type: "text", text: buf.slice(0, open) };
          inThink = true;
          buf = buf.slice(open + 7);
          continue;
        }
        const partial = buf.match(/<(?:t(?:h(?:i(?:n(?:k)?)?)?)?)?$/);
        if (partial && partial[0].length >= 1) {
          const cut = buf.length - partial[0].length;
          if (cut > 0) yield { type: "text", text: buf.slice(0, cut) };
          thinkCarry = partial[0];
          break;
        }
        yield { type: "text", text: buf };
        break;
      } else {
        const close = buf.indexOf("</think>");
        if (close !== -1) {
          if (close > 0) yield { type: "thinking", text: buf.slice(0, close) };
          inThink = false;
          buf = buf.slice(close + 8);
          continue;
        }
        const partial = buf.match(/<(?:\/(?:t(?:h(?:i(?:n(?:k)?)?)?)?)?)?$/);
        if (partial && partial[0].length >= 1) {
          const cut = buf.length - partial[0].length;
          if (cut > 0) yield { type: "thinking", text: buf.slice(0, cut) };
          thinkCarry = partial[0];
          break;
        }
        yield { type: "thinking", text: buf };
        break;
      }
    }
  }
  function* flushThink() {
    if (!thinkCarry) return;
    const tail = thinkCarry;
    thinkCarry = "";
    yield { type: inThink ? "thinking" : "text", text: tail };
  }
  const callState = { nextIndex: -1, lastId: null };
  function* emitChunk(chunk) {
    for (const ev of classifyChunk(chunk, callState)) {
      if (ev.type === "text") yield* splitThink(ev.text);
      else {
        if (ev.type === "finish" || ev.type === "tool_call_delta") yield* flushThink();
        yield ev;
      }
    }
  }
  function* parseFrame(frame) {
    const lines = frame.split(/\r?\n/);
    const eventType = lines.find((line) => line.startsWith("event:"))?.slice(6).trim() || "";
    const data = lines
      .filter((line) => line.startsWith("data:"))
      .map((line) => line.slice(5).trimStart())
      .join("\n");
    if (!data) return false;
    if (data.trim() === DONE) return true;
    let chunk;
    try {
      chunk = JSON.parse(data);
    } catch {
      if (eventType === "error") {
        yield { type: "error", message: data.trim() || "upstream error" };
      }
      return false;
    }
    if (eventType === "error" && !chunk?.error && chunk?.type !== "error") {
      chunk = typeof chunk === "object" && chunk ? { ...chunk, type: "error" } : { type: "error", message: String(chunk) };
    }
    yield* emitChunk(chunk);
    return false;
  }

  if (!type.includes("text/event-stream") || !response.body) {
    // A buffered JSON answer, or multi-frame SSE sent without an event-stream header.
    const text = await response.text();
    const trimmed = text.trimStart();
    if (trimmed.startsWith("data:") || trimmed.startsWith("event:") || trimmed.startsWith(":")) {
      for (const frame of text.split(/\r?\n\r?\n/)) {
        const ended = yield* parseFrame(frame);
        if (ended) break;
      }
      yield* flushThink();
      return;
    }
    let chunk = null;
    try {
      chunk = JSON.parse(text);
    } catch {
      yield { type: "error", message: `Could not read the response: ${text.slice(0, 200)}` };
      return;
    }
    yield* emitChunk(chunk);
    yield* flushThink();
    return;
  }

  const reader = response.body.getReader();
  const decoder = new TextDecoder();
  let buffer = "";
  let finished = false;
  try {
    for (;;) {
      const { done, value } = await reader.read();
      if (done) {
        finished = true;
        buffer += decoder.decode();
        if (buffer.trim()) yield* parseFrame(buffer);
        yield* flushThink();
        break;
      }
      buffer += decoder.decode(value, { stream: true });
      // Frames end at a blank line; \r\n tolerated. The tail is a partial frame and stays
      // in the buffer until the next read completes it.
      const frames = buffer.split(/\r?\n\r?\n/);
      // split() always yields at least one element, so the tail is always a string.
      buffer = frames.pop();
      for (const frame of frames) {
        const ended = yield* parseFrame(frame);
        if (ended) {
          yield* flushThink();
          return;
        }
      }
    }
  } finally {
    if (!finished) {
      try {
        await reader.cancel?.();
      } catch {
        /* ignore cancel errors on already-closed streams */
      }
    }
    reader.releaseLock?.();
  }
}
