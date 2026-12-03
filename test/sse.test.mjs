// The stream parser, on its own: frames, keep-alives, [DONE], a buffered answer where a
// stream was asked for, and an error in the middle of a stream.

import assert from "node:assert/strict";
import test from "node:test";
import { classifyChunk, streamEvents } from "../src/core/sse.js";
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
