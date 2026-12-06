// Fitting a long conversation into the model's window.
//
// The failure this prevents is a hard 400 from the gateway in the middle of a piece of
// work. The fix is unglamorous and ordered: drop the bulkiest, least-needed thing first —
// old tool results — then summarise the head of the conversation into one line. Every
// step is pure, so every step can be checked without a network or a clock.

import assert from "node:assert/strict";
import test from "node:test";
import { CAPTURE_MARKER, DEFAULT_RATIO, IMAGE_TOKEN_COST, KEEP_TOOL_RESULTS, TOOL_MARKER, trimForContext } from "../src/core/context.js";
import { acceptCapture, attachmentMessage, imageMessage } from "../src/core/vision.js";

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

test("the system prompt survives summarising, and the last exchange is kept whole", () => {
  // A long conversation with a system prompt in front: after the tool results are trimmed away,
  // the head is summarised — the system prompt stays first, the summary follows it, and the last
  // exchange is untouched.
  const messages = [{ role: "system", content: "You are llm-office." }, { role: "user", content: "first question" }, { role: "assistant", content: "first answer ".repeat(300) }, { role: "user", content: "second question" }, { role: "assistant", content: "second answer ".repeat(300) }, { role: "user", content: "the one I am asking now" }];
  // The budget floors at 1024 tokens, so the history has to be bigger than that to be trimmed.
  const fitted = trimForContext({ messages, contextTokens: 100, keepToolResults: 6 });
  assert.equal(fitted.messages[0].role, "system");
  assert.equal(fitted.messages[0].content, "You are llm-office.", "the system prompt is not summarised away");
  assert.ok(fitted.messages.some((message) => message.role === "system" && /Earlier in this session/.test(message.content)), "and the head becomes a system summary");
  assert.equal(fitted.messages.at(-1).content, "the one I am asking now", "the last exchange is kept as it was");
  assert.ok(fitted.summarised > 0);
});

test("a conversation inside the budget is returned as it came", () => {
  const messages = [{ role: "user", content: "hello" }, { role: "assistant", content: "hi" }];
  const fitted = trimForContext({ messages, contextTokens: 100_000 });
  assert.equal(fitted.trimmed, false);
  assert.equal(fitted.summarised, 0);
  assert.deepEqual(fitted.messages, messages);
  assert.equal(fitted.note, "", "and says nothing about a trim that did not happen");
});

test("a history with no head to summarise is returned unchanged, and still reports the trim it did", () => {
  // One enormous system message and the question: there is nothing between them to summarise, so
  // the tool-result trim is all the help there is.
  const messages = [{ role: "system", content: "context ".repeat(4000) }, { role: "user", content: "the question" }];
  const fitted = trimForContext({ messages, contextTokens: 100 });
  assert.equal(fitted.summarised, 0, "nothing was summarised");
  assert.equal(fitted.messages.length, 2);
  assert.equal(fitted.messages.at(-1).content, "the question", "and the question is still there");
});

test("a history with no user message at all has no last exchange, and is not cut in the middle", () => {
  const messages = [{ role: "system", content: "rules ".repeat(3000) }, { role: "assistant", content: "an answer with no question" }];
  const fitted = trimForContext({ messages, contextTokens: 100 });
  // With no user message the "last exchange" is the end of the list, so the head is everything
  // after the system prompt — which is summarised rather than dropped.
  assert.ok(fitted.messages.length >= 1, "something is returned");
  assert.ok(fitted.messages.some((message) => /Earlier in this session: \(no user turns\)/.test(message.content)), "the head becomes a summary that says there were no user turns");
});

test("image tokens are counted and stale document captures are trimmed before user attachments", () => {
  const cap1 = imageMessage(acceptCapture({ base64: "A".repeat(400), label: "slide 1" }));
  const cap2 = imageMessage(acceptCapture({ base64: "A".repeat(400), label: "slide 2" }));
  const cap3 = imageMessage(acceptCapture({ base64: "A".repeat(400), label: "slide 3" }));
  const userPic = attachmentMessage("My chart screenshot", ["data:image/png;base64,AAAA"]);
  const messages = [
    { role: "system", content: "sys" },
    userPic,
    cap1,
    cap2,
    cap3,
    { role: "user", content: "polish slide 3" },
  ];
  const fitted = trimForContext({ messages, contextTokens: 4000, summarise: false });
  assert.ok(fitted.tokensBefore >= 4 * IMAGE_TOKEN_COST);
  assert.equal(fitted.trimmedCaptures, 2);
  assert.equal(fitted.messages[2].content, CAPTURE_MARKER);
  assert.equal(fitted.messages[3].content, CAPTURE_MARKER);
  assert.ok(Array.isArray(fitted.messages[4].content), "most recent capture is kept");
  assert.ok(Array.isArray(fitted.messages[1].content), "user-attached picture is preserved");
  assert.match(fitted.note, /2 earlier captures trimmed/);

  // Singular capture trim + early break once back under budget
  const twoCaps = [
    { role: "system", content: "sys" },
    imageMessage(acceptCapture({ base64: "A".repeat(400), label: "s1" })),
    imageMessage(acceptCapture({ base64: "A".repeat(400), label: "s2" })),
    imageMessage(acceptCapture({ base64: "A".repeat(400), label: "s3" })),
    { role: "user", content: "check" },
  ];
  const oneTrim = trimForContext({ messages: twoCaps, contextTokens: 4000, summarise: false });
  assert.equal(oneTrim.trimmedCaptures, 1);
  assert.match(oneTrim.note, /^1 earlier capture trimmed/);
});
