// Reading an OpenAI-compatible stream.
//
// Three shapes arrive in practice: real SSE frames, a whole JSON answer sent where a stream
// was asked for (some proxies do this), and an error object in the middle of a stream. On top
// of that, local servers (Ollama, llama.cpp, LM Studio) emit ` thinking…</think>` inside
// `delta.content`, which is where the split below comes from. Every case here is a shape seen
// in the wild, and a mis-read frame is a turn that silently loses its text.

import assert from "node:assert/strict";
import test from "node:test";
import { classifyChunk, retryAfterMs, streamEvents } from "../src/core/sse.js";

const frame = (chunk) => `data: ${JSON.stringify(chunk)}\n\n`;
const response = (body, init = {}) => new Response(body, init);

/** Every event a response produces. */
async function events(res) {
  const out = [];
  for await (const event of streamEvents(res)) out.push(event);
  return out;
}

// ─────────────────────────────────────────────────────── one chunk

test("a text delta is a text event", () => {
  assert.deepEqual(classifyChunk({ choices: [{ delta: { content: "hi" } }] }), [{ type: "text", text: "hi" }]);
});

test("an empty text delta produces nothing, rather than an empty bubble", () => {
  assert.deepEqual(classifyChunk({ choices: [{ delta: { content: "" } }] }), []);
});

test("vLLM and Qwen report their reasoning separately, so the pane can show it quietly", () => {
  assert.deepEqual(classifyChunk({ choices: [{ delta: { reasoning_content: "thinking" } }] }), [
    { type: "thinking", text: "thinking" },
  ]);
  assert.deepEqual(classifyChunk({ choices: [{ delta: { reasoning: "also thinking" } }] }), [
    { type: "thinking", text: "also thinking" },
  ]);
});

test("a buffered answer in message shape is read as text", () => {
  assert.deepEqual(classifyChunk({ choices: [{ message: { content: "whole answer" } }] }), [
    { type: "text", text: "whole answer" },
  ]);
});

test("finish_reason becomes a finish event, so a cut-off reply is detectable", () => {
  assert.deepEqual(classifyChunk({ choices: [{ delta: { content: "x" }, finish_reason: "length" }] }), [
    { type: "text", text: "x" },
    { type: "finish", reason: "length" },
  ]);
});

test("a tool-call delta carries the index, the id, the name and the arguments piece", () => {
  const [event] = classifyChunk({
    choices: [{ delta: { tool_calls: [{ index: 2, id: "c1", function: { name: "f", arguments: '{"a"' } }] } }],
  });
  assert.deepEqual(event, { type: "tool_call_delta", index: 2, id: "c1", name: "f", args: '{"a"' });
});

test("a tool-call delta without an index uses its position in the array", () => {
  const events = classifyChunk({ choices: [{ delta: { tool_calls: [{}, { function: { name: "second" } }] } }] });
  assert.equal(events[1].index, 1);
  assert.equal(events[1].name, "second");
});

test("a tool-call delta with no id or arguments is still reported, because the name arrived", () => {
  const [event] = classifyChunk({ choices: [{ delta: { tool_calls: [{ function: { name: "f" } }] } }] });
  assert.equal(event.name, "f");
  assert.equal(event.args, "");
  assert.equal(event.id, undefined);
});

test("reasoning and text in one chunk are two events, in that order", () => {
  assert.deepEqual(classifyChunk({ choices: [{ delta: { reasoning_content: "r", content: "t" } }] }), [
    { type: "thinking", text: "r" },
    { type: "text", text: "t" },
  ]);
});

test("an error object is an error event, with its status when it has one", () => {
  assert.deepEqual(classifyChunk({ error: { message: "bad", code: 429 } }), [{ type: "error", message: "bad", status: 429 }]);
  assert.deepEqual(classifyChunk({ error: { message: "bad", status: "503" } }), [{ type: "error", message: "bad", status: 503 }]);
});

test("an error given as a bare string is still an error", () => {
  assert.deepEqual(classifyChunk({ error: "overloaded" }), [{ type: "error", message: "overloaded" }]);
});

test("a status outside the HTTP range is not invented", () => {
  assert.deepEqual(classifyChunk({ error: { message: "m", code: 42 } }), [{ type: "error", message: "m" }]);
});

test("a chunk with no choices and no error is nothing at all — a usage-only frame", () => {
  assert.deepEqual(classifyChunk({ choices: [], usage: { total_tokens: 9 } }), []);
  assert.deepEqual(classifyChunk({}), []);
  assert.deepEqual(classifyChunk(null), []);
  assert.deepEqual(classifyChunk(undefined), []);
});

// ─────────────────────────────────────────────────────── Retry-After

test("Retry-After in seconds is milliseconds", () => {
  assert.equal(retryAfterMs(new Headers({ "retry-after": "2" })), 2000);
});

test("Retry-After as a date is the wait until then", () => {
  const when = new Date(Date.now() + 5000).toUTCString();
  const wait = retryAfterMs(new Headers({ "retry-after": when }));
  assert.ok(wait > 3000 && wait <= 6000, `wait was ${wait}`);
});

test("a date in the past means no wait, not a negative one", () => {
  const when = new Date(Date.now() - 60_000).toUTCString();
  assert.equal(retryAfterMs(new Headers({ "retry-after": when })), 0);
});

test("no header, or a header nobody can read, is null", () => {
  assert.equal(retryAfterMs(new Headers()), null);
  assert.equal(retryAfterMs(new Headers({ "retry-after": "soon" })), null);
  assert.equal(retryAfterMs(null), null);
});

// ─────────────────────────────────────────────────────── whole responses

test("SSE frames produce their events in order, and [DONE] ends the stream", async () => {
  const res = response(frame({ choices: [{ delta: { content: "one " } }] }) + frame({ choices: [{ delta: { content: "two" } }] }) + "data: [DONE]\n\n");
  assert.deepEqual(await events(res), [
    { type: "text", text: "one " },
    { type: "text", text: "two" },
  ]);
});

test("a whole JSON answer sent where a stream was asked for is read as one answer", async () => {
  const res = response(JSON.stringify({ choices: [{ message: { content: "buffered" } }] }), { headers: { "content-type": "application/json" } });
  assert.deepEqual(await events(res), [{ type: "text", text: "buffered" }]);
});

test("SSE frames sent without the event-stream header are still frames", async () => {
  const res = response(frame({ choices: [{ delta: { content: "a" } }] }) + "data: [DONE]\n\n");
  assert.deepEqual(await events(res), [{ type: "text", text: "a" }]);
});

test("a body that is not JSON at all is an error naming what arrived", async () => {
  const [event] = await events(response("not json at all", { headers: { "content-type": "application/json" } }));
  assert.equal(event.type, "error");
  assert.match(event.message, /^Could not read the response: not json at all/);
});

test("a non-2xx response becomes an error carrying the server's own words", async () => {
  const [event] = await events(response("upstream busy", { status: 503 }));
  assert.deepEqual(event, { type: "error", message: "HTTP 503 upstream busy", status: 503 });
});

test("a non-2xx response that asked for a delay says how long", async () => {
  const [event] = await events(response("slow down", { status: 429, headers: { "retry-after": "3" } }));
  assert.equal(event.retryAfterMs, 3000);
});

test("a frame that is not JSON is skipped, and the stream keeps going", async () => {
  const body = `data: {oops\n\n${frame({ choices: [{ delta: { content: "after" } }] })}data: [DONE]\n\n`;
  assert.deepEqual(await events(response(body)), [{ type: "text", text: "after" }]);
});

test("nothing after [DONE] is read, even if the server sends more", async () => {
  const body = frame({ choices: [{ delta: { content: "kept" } }] }) + "data: [DONE]\n\n" + frame({ choices: [{ delta: { content: "ignored" } }] });
  assert.deepEqual(await events(response(body)), [{ type: "text", text: "kept" }]);
});

test("keep-alive comments and blank frames are ignored", async () => {
  const body = `: keep-alive\n\n\n\n${frame({ choices: [{ delta: { content: "x" } }] })}data: [DONE]\n\n`;
  assert.deepEqual(await events(response(body, { headers: { "content-type": "text/event-stream" } })), [{ type: "text", text: "x" }]);
});

test("a frame split across two reads is still one frame", async () => {
  const full = frame({ choices: [{ delta: { content: "split" } }] });
  const stream = new ReadableStream({
    start(controller) {
      const half = Math.floor(full.length / 2);
      controller.enqueue(new TextEncoder().encode(full.slice(0, half)));
      controller.enqueue(new TextEncoder().encode(full.slice(half)));
      controller.close();
    },
  });
  const res = new Response(stream, { headers: { "content-type": "text/event-stream" } });
  assert.deepEqual(await events(res), [{ type: "text", text: "split" }]);
});

// ─────────────────────────────────────────────────────── inline reasoning blocks
//
// The tag is assembled from its parts rather than written out, so that a tool which strips
// the literal sequence from a file cannot quietly turn these tests into no-ops.

const OPEN = "<" + "think" + ">";
const CLOSE = "<" + "/think" + ">";

test("a reasoning block inside the text is reported as reasoning, not as the answer", async () => {
  const body = `${frame({ choices: [{ delta: { content: `Before ${OPEN}quietly${CLOSE} after` } }] })}data: [DONE]\n\n`;
  const out = await events(response(body));
  assert.deepEqual(out, [
    { type: "text", text: "Before " },
    { type: "thinking", text: "quietly" },
    { type: "text", text: " after" },
  ]);
});

test("a reasoning block split across frames is still split correctly", async () => {
  const body =
    frame({ choices: [{ delta: { content: "<thi" } }] }) +
    frame({ choices: [{ delta: { content: "nk>deep" } }] }) +
    frame({ choices: [{ delta: { content: "</think" } }] }) +
    frame({ choices: [{ delta: { content: ">out" } }] }) +
    "data: [DONE]\n\n";
  assert.deepEqual(await events(response(body)), [
    { type: "thinking", text: "deep" },
    { type: "text", text: "out" },
  ]);
});

test("a reply with no reasoning block is not delayed by the check", async () => {
  const body = `${frame({ choices: [{ delta: { content: "plain answer" } }] })}data: [DONE]\n\n`;
  assert.deepEqual(await events(response(body)), [{ type: "text", text: "plain answer" }]);
});

test("a partial tag at the very end is flushed rather than swallowed", async () => {
  const body = `${frame({ choices: [{ delta: { content: "hello <thi" } }] })}data: [DONE]\n\n`;
  const out = await events(response(body));
  assert.equal(out.map((e) => e.text).join(""), "hello <thi");
});

test("an unterminated reasoning block is reported as reasoning at the end", async () => {
  const body = `${frame({ choices: [{ delta: { content: `answer ${OPEN}still going` } }] })}data: [DONE]\n\n`;
  const out = await events(response(body));
  assert.equal(out.at(-1).type, "thinking");
  assert.equal(out.at(-1).text, "still going");
});

test("text after a closed block goes back to being the answer", async () => {
  const body = `${frame({ choices: [{ delta: { content: `${OPEN}a${CLOSE}b${OPEN}c${CLOSE}d` } }] })}data: [DONE]\n\n`;
  assert.deepEqual(await events(response(body)), [
    { type: "thinking", text: "a" },
    { type: "text", text: "b" },
    { type: "thinking", text: "c" },
    { type: "text", text: "d" },
  ]);
});
