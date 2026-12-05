// Fitting a long conversation into the model's window.
//
// The failure this prevents is a hard 400 from the gateway in the middle of a piece of
// work. The fix is unglamorous and ordered: drop the bulkiest, least-needed thing first —
// old tool results — then summarise the head of the conversation into one line. Every
// step is pure, so every step can be checked without a network or a clock.

import assert from "node:assert/strict";
import test from "node:test";
import { DEFAULT_RATIO, KEEP_TOOL_RESULTS, TOOL_MARKER, trimForContext } from "../src/core/context.js";

/** A conversation with `n` tool results of `chars` each, plus a system prompt and a question. */
function conversation({ tools = 10, chars = 4000, question = "hi" } = {}) {
  return [
    { role: "system", content: "system prompt" },
    ...Array.from({ length: tools }, () => ({ role: "tool", content: "T".repeat(chars) })),
    { role: "user", content: question },
  ];
}

// ─────────────────────────────────────────────────────── under the budget

test("a conversation that already fits is handed back untouched", () => {
  const messages = [
    { role: "system", content: "sys" },
    { role: "user", content: "hello" },
  ];
  const result = trimForContext({ messages, contextTokens: 32_768 });
  assert.equal(result.messages, messages, "the same array, not a copy");
  assert.equal(result.trimmed, false);
  assert.equal(result.note, "");
});

test("the counts are reported even when nothing was trimmed", () => {
  const result = trimForContext({ messages: [{ role: "user", content: "a".repeat(400) }], contextTokens: 32_768 });
  assert.equal(result.tokensBefore, 100);
  assert.equal(result.tokensAfter, 100);
});

test("the budget is a fraction of the window, with a floor under it", () => {
  assert.equal(DEFAULT_RATIO, 0.7);
  // 1024 tokens minimum, so a tiny window still gets a real budget rather than nothing.
  const result = trimForContext({ messages: [{ role: "user", content: "a".repeat(2000) }], contextTokens: 10 });
  assert.equal(result.trimmed, false);
});

// ─────────────────────────────────────────────────────── tool results first

test("old tool results are replaced with a marker, keeping every newer one", () => {
  const result = trimForContext({ messages: conversation(), contextTokens: 2000, summarise: false });
  assert.equal(result.trimmedToolResults, 4, `${10} results minus the ${KEEP_TOOL_RESULTS} kept`);
  const tools = result.messages.filter((m) => m.role === "tool");
  assert.equal(tools.filter((m) => m.content === TOOL_MARKER).length, 4);
});

test("the most recent tool results are the ones kept, because the model is still using them", () => {
  const result = trimForContext({ messages: conversation(), contextTokens: 2000, summarise: false });
  const tools = result.messages.filter((m) => m.role === "tool");
  assert.equal(tools.at(-1).content.startsWith("T"), true);
  assert.equal(tools[0].content, TOOL_MARKER);
});

test("trimming starts with the oldest result, not the newest", () => {
  const total = KEEP_TOOL_RESULTS + 2;
  const messages = [
    { role: "system", content: "sys" },
    ...Array.from({ length: total }, (_, i) => ({ role: "tool", content: `result-${i}`.padEnd(4000, "x") })),
    { role: "user", content: "hi" },
  ];
  const result = trimForContext({ messages, contextTokens: 2000, summarise: false });
  const trimmed = result.messages.filter((m) => m.content === TOOL_MARKER).length;
  assert.equal(trimmed, total - KEEP_TOOL_RESULTS, "exactly the surplus was trimmed");
  // The oldest were the ones dropped, so the ones left are the newest, in order.
  const kept = result.messages.filter((m) => m.role === "tool" && m.content !== TOOL_MARKER);
  assert.equal(kept.length, KEEP_TOOL_RESULTS);
  assert.match(kept[0].content, /^result-2/);
  assert.match(kept.at(-1).content, /^result-7/);
});

test("a tool result that is already a marker is not trimmed twice", () => {
  const messages = [
    { role: "system", content: "sys" },
    { role: "tool", content: TOOL_MARKER },
    ...Array.from({ length: KEEP_TOOL_RESULTS + 1 }, () => ({ role: "tool", content: "T".repeat(4000) })),
    { role: "user", content: "hi" },
  ];
  const result = trimForContext({ messages, contextTokens: 2000, summarise: false });
  assert.equal(result.messages[1].content, TOOL_MARKER);
});

test("summarise: false stops after the tool results, for a turn in progress", () => {
  const result = trimForContext({ messages: conversation(), contextTokens: 2000, summarise: false });
  assert.equal(result.summarised, 0);
  assert.equal(result.messages[0].content, "system prompt");
});

test("the note counts what was trimmed, in the singular when it is one thing", () => {
  assert.match(
    trimForContext({ messages: conversation(), contextTokens: 2000 }).note,
    /^4 earlier tool results trimmed/,
  );
});

// ─────────────────────────────────────────────────────── then the head

test("when trimming results is not enough, the head becomes one system line", () => {
  const result = trimForContext({ messages: conversation(), contextTokens: 2000 });
  assert.ok(result.summarised > 0);
  assert.ok(result.tokensAfter < result.tokensBefore);
});

test("the summary keeps the system prompt, in front, exactly as it was", () => {
  const result = trimForContext({ messages: conversation(), contextTokens: 2000 });
  assert.equal(result.messages[0].content, "system prompt");
});

test("the last user message survives the summary, because that is the question", () => {
  const result = trimForContext({ messages: conversation({ question: "what changed?" }), contextTokens: 2000 });
  assert.equal(result.messages.at(-1).content, "what changed?");
});

test("the summary records what the user asked along the way, clipped", () => {
  const messages = [
    { role: "system", content: "sys" },
    { role: "user", content: "first question" },
    { role: "assistant", content: "an answer" },
    ...Array.from({ length: 10 }, () => ({ role: "tool", content: "T".repeat(4000) })),
    { role: "user", content: "second question" },
  ];
  const result = trimForContext({ messages, contextTokens: 2000 });
  const summary = result.messages.find((m) => m.role === "system" && /Earlier in this session/.test(m.content));
  assert.ok(summary, "a summary line was written");
  assert.match(summary.content, /- first question/);
  assert.ok(!summary.content.includes("second question"), "the current question is not part of the history");
});

test("a head with no user turns still gets a summary line rather than an empty one", () => {
  const result = trimForContext({ messages: conversation(), contextTokens: 2000 });
  const summary = result.messages.find((m) => m.role === "system" && /Earlier in this session/.test(m.content));
  assert.match(summary.content, /\(no user turns\)/);
});

test("the note names both kinds of trimming when both happened", () => {
  const note = trimForContext({ messages: conversation(), contextTokens: 2000 }).note;
  assert.match(note, /earlier tool results trimmed/);
  assert.match(note, /earlier messages summarised/);
  assert.match(note, /to fit the model's context\.$/);
});

test("the original messages are not mutated by any of this", () => {
  const messages = conversation();
  trimForContext({ messages, contextTokens: 2000 });
  assert.equal(messages.filter((m) => m.role === "tool")[0].content.length, 4000);
});

test("the trim can be run twice without changing its answer", () => {
  const once = trimForContext({ messages: conversation(), contextTokens: 2000 });
  const twice = trimForContext({ messages: once.messages, contextTokens: 2000 });
  assert.equal(twice.trimmed, false, "the second pass is already inside the budget");
});

test("an empty conversation is nothing to trim", () => {
  const result = trimForContext({ messages: [], contextTokens: 100 });
  assert.deepEqual(result.messages, []);
  assert.equal(result.trimmed, false);
});

test("the tool-results-to-keep count is the caller's to set", () => {
  const result = trimForContext({ messages: conversation(), contextTokens: 2000, summarise: false, keepToolResults: 1 });
  assert.equal(result.trimmedToolResults, 9);
});
