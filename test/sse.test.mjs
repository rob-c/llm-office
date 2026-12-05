// The stream parser, on its own: frames, keep-alives, [DONE], a buffered answer where a
// stream was asked for, and an error in the middle of a stream.

import assert from "node:assert/strict";
import test from "node:test";
import { classifyChunk, retryAfterMs, streamEvents } from "../src/core/sse.js";
import { DONE, textChunk } from "../support/stub-server.mjs";

/** A Response whose body arrives in the pieces given, so frame boundaries are tested. */
function streamResponse(pieces, headers = { "content-type": "text/event-stream" }) {
  const encoder = new TextEncoder();
  const body = new ReadableStream({
    start(controller) {
      for (const piece of pieces) controller.enqueue(encoder.encode(piece));
      controller.close();
    },
  });
  return new Response(body, { status: 200, headers });
}

/** A Response that is not a stream: a status, some headers, and a body as one piece of text. */
function fakeResponse({ ok = true, status = 200, headers = new Headers(), text = async () => "", body = null } = {}) {
  return { ok, status, headers, text, body };
}

async function collect(response) {
  const events = [];
  for await (const event of streamEvents(response)) events.push(event);
  return events;
}

test("one chunk becomes at most one event per thing it carries", () => {
  assert.deepEqual(classifyChunk({ choices: [{ delta: { content: "hi" } }] }), [{ type: "text", text: "hi" }]);
  assert.deepEqual(classifyChunk({ choices: [{ delta: { reasoning_content: "thinking" } }] }), [{ type: "thinking", text: "thinking" }]);
  assert.deepEqual(classifyChunk({ choices: [{ delta: { tool_calls: [{ index: 0, id: "a", function: { name: "read_selection", arguments: "{" } }] } }] }), [
    { type: "tool_call_delta", index: 0, id: "a", name: "read_selection", args: "{" },
  ]);
  assert.deepEqual(classifyChunk({ choices: [{ delta: {}, finish_reason: "stop" }] }), [{ type: "finish", reason: "stop" }]);
  assert.deepEqual(classifyChunk({ error: { message: "boom", code: 429 } }), [{ type: "error", message: "boom", status: 429 }]);
  assert.deepEqual(classifyChunk({ choices: [] }), []);
  assert.deepEqual(classifyChunk(null), []);
});

test("frames split across reads are still frames, and keep-alives are ignored", async () => {
  const frames = [
    textChunk("Hel"),
    ": keep-alive\n\n",
    textChunk("lo"),
    textChunk("", { finish_reason: "stop" }),
    DONE,
  ].join("");
  // Cut the stream in the middle of a JSON object, on purpose.
  const pieces = [frames.slice(0, 17), frames.slice(17, 41), frames.slice(41)];
  const events = await collect(streamResponse(pieces));
  const text = events.filter((event) => event.type === "text").map((event) => event.text).join("");
  assert.equal(text, "Hello");
  assert.equal(events.at(-1).type, "finish");
});

test("[DONE] ends the stream, and nothing after it is read", async () => {
  const events = await collect(streamResponse([textChunk("a"), DONE, textChunk("never"), textChunk("arrives")]));
  assert.deepEqual(
    events.map((event) => event.type),
    ["text"],
  );
});

test("a buffered JSON answer where a stream was asked for is read as one answer", async () => {
  const body = JSON.stringify({ choices: [{ index: 0, message: { role: "assistant", content: "one shot" }, finish_reason: "stop" }] });
  const events = await collect(streamResponse([body], { "content-type": "application/json" }));
  assert.deepEqual(
    events.map((event) => event.type),
    ["text", "finish"],
  );
});

test("a non-2xx response becomes an error event carrying the server's words", async () => {
  const response = new Response(JSON.stringify({ error: { message: "no such model" } }), {
    status: 404,
    headers: { "content-type": "application/json" },
  });
  const events = await collect(response);
  assert.equal(events.length, 1);
  assert.equal(events[0].type, "error");
  assert.equal(events[0].status, 404);
  assert.match(events[0].message, /404/);
  assert.match(events[0].message, /no such model/);
});

test("a frame that is not JSON is skipped rather than thrown away with the stream", async () => {
  const events = await collect(streamResponse(["data: {not json\n\n", textChunk("after")]));
  assert.deepEqual(
    events.map((event) => event.type),
    ["text"],
  );
});

// ─────────────────────────────────────────── the Retry-After on a failed stream

test("a failure carries the wait the server asked for, in whichever form it said it", async () => {
  const asSeconds = await collect(fakeResponse({ ok: false, status: 429, headers: new Headers({ "retry-after": "3" }), text: async () => "slow down" }));
  assert.equal(asSeconds[0].type, "error");
  assert.equal(asSeconds[0].status, 429);
  assert.equal(asSeconds[0].retryAfterMs, 3000);
  assert.match(asSeconds[0].message, /HTTP 429 slow down/);

  // An HTTP-date, as a date in the future and as one already past.
  const soon = new Date(Date.now() + 2000).toUTCString();
  const asDate = await collect((fakeResponse({ ok: false, status: 503, headers: new Headers({ "retry-after": soon }), text: async () => "" })));
  assert.ok(asDate[0].retryAfterMs >= 0 && asDate[0].retryAfterMs <= 2100, `a date becomes a delay — got ${asDate[0].retryAfterMs}`);
  const past = new Date(Date.now() - 10_000).toUTCString();
  assert.equal(retryAfterMs(new Headers({ "retry-after": past })), 0, "a date gone by means go now");

  // Nothing usable: no wait is claimed rather than a made-up one.
  assert.equal(retryAfterMs(new Headers()), null);
  assert.equal(retryAfterMs(undefined), null, "a response with no headers at all has no wait");
  assert.equal(retryAfterMs({ get: () => "not a date" }), null);
  const noWait = await collect((fakeResponse({ ok: false, status: 500, headers: new Headers(), text: async () => "broken" })));
  assert.equal("retryAfterMs" in noWait[0], false);
});

test("a body that cannot be read is still an error event, not a second failure", async () => {
  const events = await collect(
    fakeResponse({
      ok: false,
      status: 502,
      text: async () => {
        throw new Error("connection reset");
      },
    }),
  );
  assert.equal(events.length, 1);
  assert.equal(events[0].type, "error");
  assert.match(events[0].message, /HTTP 502/);
});

test("an answer that is neither a stream nor JSON says so, with the start of what it got", async () => {
  const events = await collect(fakeResponse({ ok: true, status: 200, headers: new Headers({ "content-type": "text/html" }), text: async () => "<html>a proxy's error page</html>" }));
  assert.equal(events.length, 1);
  assert.equal(events[0].type, "error");
  assert.match(events[0].message, /Could not read the response: <html>/);
});

test("every shape of chunk a server can send becomes events, and nothing else does", () => {
  // An error as a string, as an object with a message, and as an object with neither.
  assert.deepEqual(classifyChunk({ error: "a plain sentence" }), [{ type: "error", message: "a plain sentence" }]);
  assert.deepEqual(classifyChunk({ error: { message: "nested" } }), [{ type: "error", message: "nested" }]);
  assert.deepEqual(classifyChunk({ error: {} }), [{ type: "error", message: "upstream error" }]);
  assert.deepEqual(classifyChunk({ error: { code: 429 } }), [{ type: "error", message: "upstream error", status: 429 }], "a status is carried when there is one");

  // A choice with no delta at all (an Ollama-shaped `message`), and one with neither.
  assert.deepEqual(classifyChunk({ choices: [{ delta: {} }] }), []);
  assert.deepEqual(classifyChunk({ choices: [{ message: { content: "a whole message" } }] }), [{ type: "text", text: "a whole message" }]);
  assert.deepEqual(classifyChunk({ choices: [{}] }), []);
  assert.deepEqual(classifyChunk({}), [], "a chunk with no choices says nothing");
  assert.deepEqual(classifyChunk(null), []);

  // A tool call that names nothing yet: the index and the arguments are still filled in, because
  // the assembly that follows matches on the index.
  assert.deepEqual(classifyChunk({ choices: [{ delta: { tool_calls: [{ function: {} }] } }] }), [
    { type: "tool_call_delta", index: 0, id: undefined, name: undefined, args: "" },
  ]);
  assert.deepEqual(classifyChunk({ choices: [{ delta: { tool_calls: [{ id: "call_9", function: { name: "read_selection" } }] } }] }), [
    { type: "tool_call_delta", index: 0, id: "call_9", name: "read_selection", args: "" },
  ]);
  // A finish with no reason is not a finish.
  assert.deepEqual(classifyChunk({ choices: [{ delta: { content: "x" }, finish_reason: null }] }), [{ type: "text", text: "x" }]);
});

test("a buffered answer that arrives already written as SSE is unwrapped first", async () => {
  // Some proxies pass the frames through with a plain content-type: the `data:` prefix is not
  // JSON, so it is removed before the answer is parsed.
  const events = await collect(fakeResponse({ ok: true, headers: new Headers({ "content-type": "application/json" }), text: async () => 'data: {"choices":[{"delta":{"content":"unwrapped"}}]}' }));
  assert.deepEqual(events, [{ type: "text", text: "unwrapped" }]);
});
