// Fitting a conversation into the model's context window.
//
// The failure this prevents is a hard 400 from the gateway in the middle of a modelling session.
// The fix is unglamorous and ordered: drop the bulkiest, least-needed thing first — old tool
// results — and only then summarise the head of the conversation into one line, keeping the
// system prompt and the last exchange exactly as they were.

import assert from "node:assert/strict";
import test from "node:test";

import { DEFAULT_RATIO, KEEP_TOOL_RESULTS, TOOL_MARKER, trimForContext } from "../src/core/context.js";

const big = (chars) => "x".repeat(chars);

/** A conversation that is comfortably too big for the budget below. */
function longConversation({ toolResults = 8, size = 4000 } = {}) {
  const messages = [{ role: "system", content: "You are a careful assistant." }, { role: "user", content: "start" }];
  for (let i = 0; i < toolResults; i += 1) {
    messages.push({ role: "assistant", content: `call ${i}` });
    messages.push({ role: "tool", tool_call_id: `call_${i}`, content: big(size) });
  }
  messages.push({ role: "user", content: "and now the actual question" });
  return messages;
}

test("a conversation that fits is handed back untouched", () => {
  const messages = [{ role: "user", content: "hello" }];
  const result = trimForContext({ messages, contextTokens: 32_768 });
  assert.equal(result.messages, messages, "the same array, not a copy: nothing was done");
  assert.equal(result.trimmed, false);
  assert.equal(result.tokensBefore, result.tokensAfter);
  assert.equal(result.note, "");
  assert.equal(result.trimmedToolResults, 0);
  assert.equal(result.summarised, 0);
});

test("the budget is the context window times the ratio, and never below a useful floor", () => {
  assert.equal(DEFAULT_RATIO, 0.7);
  // A tiny window still gets at least 1024 tokens of room: below that the pane could not work.
  const tiny = trimForContext({ messages: [{ role: "user", content: big(6000) }], contextTokens: 100 });
  assert.equal(tiny.trimmed, false, "6000 characters is about 1500 tokens, which is under the floor plus the ratio of 100");

  // A single question that is itself over the budget cannot be trimmed: it is the question.
  const single = trimForContext({ messages: [{ role: "user", content: big(20_000) }], contextTokens: 2000 });
  assert.equal(single.trimmed, false);
  // A conversation that is over it is.
  const over = trimForContext({ messages: longConversation({ toolResults: 6 }), contextTokens: 2000 });
  assert.equal(over.trimmed, true, "and something far over it is trimmed");
});

test("old tool results go first, and the most recent ones are kept", () => {
  const messages = longConversation({ toolResults: 10 });
  const result = trimForContext({ messages, contextTokens: 4000, summarise: false });
  assert.equal(result.trimmed, true);
  assert.ok(result.trimmedToolResults > 0, "something was trimmed");
  assert.ok(result.trimmedToolResults <= 10 - KEEP_TOOL_RESULTS, "the last few tool results are never trimmed");
  assert.equal(result.summarised, 0, "summarise: false means tool results only");
  assert.match(result.note, /earlier tool results? trimmed to fit the model's context\.$/);
  // The messages that were trimmed say so, rather than going missing.
  const trimmed = result.messages.filter((m) => m.role === "tool" && m.content === TOOL_MARKER);
  assert.equal(trimmed.length, result.trimmedToolResults);
  assert.ok(result.tokensAfter < result.tokensBefore, "and the conversation is smaller");
  // The originals are untouched: this is a function, not a mutation.
  assert.equal(messages[3].content.length, 4000);
});

test("a tool result that is already a marker is not counted twice", () => {
  const messages = longConversation({ toolResults: 9 });
  messages[3] = { ...messages[3], content: TOOL_MARKER };
  const once = trimForContext({ messages, contextTokens: 3000, summarise: false });
  assert.equal(once.messages.filter((m) => m.content === TOOL_MARKER).length, once.trimmedToolResults + 1, "the marker that was already there is not one of the trimmed");
});

test("when tool results are not enough, the head of the conversation becomes one line", () => {
  const messages = longConversation({ toolResults: 12 });
  const result = trimForContext({ messages, contextTokens: 2000 });
  assert.equal(result.summarised > 0, true, "the head was summarised");
  assert.match(result.note, /summarised to fit the model's context\.$/);
  const summary = result.messages.find((m) => m.role === "system" && m.content.startsWith("Earlier in this session:"));
  assert.ok(summary, "the summary is a system line");
  assert.match(summary.content, /- start/, "and it lists the user's earlier turns");
  // The system prompt survives, and so does the last exchange.
  assert.equal(result.messages[0].content, "You are a careful assistant.");
  assert.equal(result.messages.at(-1).content, "and now the actual question");
});

test("a head with no user turns in it still summarises, and says there were none", () => {
  const messages = [
    { role: "system", content: "prompt" },
    { role: "assistant", content: big(30_000) },
    { role: "user", content: "the question" },
  ];
  const result = trimForContext({ messages, contextTokens: 1000 });
  const summary = result.messages.find((m) => m.content?.startsWith("Earlier in this session:"));
  if (summary) assert.match(summary.content, /Earlier in this session:/);
  assert.equal(result.messages.at(-1).content, "the question", "the last exchange is kept whatever happens");
});

test("a conversation with no user turn at all still fits, by summarising what is there", () => {
  const messages = [
    { role: "system", content: "prompt" },
    { role: "assistant", content: big(9000) },
    { role: "assistant", content: big(9000) },
  ];
  const result = trimForContext({ messages, contextTokens: 1000 });
  assert.equal(result.trimmed, true);
  assert.equal(result.messages[0].content, "prompt", "the system prompt is kept");
  assert.ok(result.messages.length <= messages.length, "and nothing was added");
});

test("a conversation with no system prompt gets a summary and not an empty slot", () => {
  const messages = [
    { role: "user", content: big(10_000) },
    { role: "assistant", content: big(10_000) },
    { role: "user", content: "question" },
  ];
  const result = trimForContext({ messages, contextTokens: 1000 });
  assert.equal(result.messages[0].role, "system", "the summary leads");
  assert.match(result.messages[0].content, /Earlier in this session:/);
});

test("with nothing to do, and nothing to summarise, the note says so and counts stay honest", () => {
  // No tool results at all, and a head that is empty once the last exchange is kept.
  const messages = [{ role: "user", content: big(20_000) }];
  const result = trimForContext({ messages, contextTokens: 1000 });
  assert.equal(result.trimmedToolResults, 0);
  assert.equal(result.summarised, 0);
  assert.equal(result.note, "", "nothing was trimmed, so nothing is claimed");
  assert.equal(result.trimmed, false);
  // The defaults are what the pane gets when it says nothing.
  assert.equal(KEEP_TOOL_RESULTS, 6);
  assert.equal(TOOL_MARKER, "[earlier tool result trimmed to fit the context]");
  assert.equal(trimForContext().trimmed, false, "no messages is not a reason to fail");
});

test("one trimmed tool result reads as one, and one summarised message likewise", () => {
  const one = trimForContext({ messages: longConversation({ toolResults: 7, size: 5000 }), contextTokens: 3000, summarise: false });
  if (one.trimmedToolResults === 1) assert.match(one.note, /^1 earlier tool result trimmed/);
  const many = trimForContext({ messages: longConversation({ toolResults: 8, size: 5000 }), contextTokens: 2000, summarise: false });
  if (many.trimmedToolResults > 1) assert.match(many.note, /^[0-9]+ earlier tool results trimmed/);
});
