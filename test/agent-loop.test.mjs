// The agent loop's pure parts: is a failure worth retrying, how long to wait, and how a turn
// that stopped with tool calls unanswered is made valid again.
//
// The behaviour worth pinning is what it does when things go wrong, because that is where a
// person's work is at stake. A transient gateway error is retried and nothing is kept from the
// failed attempt (no tool has run yet, so a retry cannot apply a change twice). A reply cut off
// at the output limit is continued rather than treated as an answer. A model that answers in
// prose with action blocks in it is understood. Broken blocks are reported and can cost one
// repair round. Silence is nudged twice, then given up on. And Stop is honoured between rounds
// rather than turned into a silent return.

import assert from "node:assert/strict";
import test from "node:test";

import { isTransient, retryDelayMs, runAgent, sealToolCalls } from "../src/core/agent.js";
import { DONE, textChunk, toolChunk } from "../support/stub-server.mjs";

/** Every event an async iterator yields, in order. */
async function collect(iterator) {
  const events = [];
  for await (const event of iterator) events.push(event);
  return events;
}

const types = (events) => events.map((event) => event.type);


// ────────────────────────────────────────────────────────── the small pieces

test("a failure is transient when the gateway says so, by status or by its words", () => {
  for (const status of [408, 425, 429, 500, 502, 503, 504]) assert.equal(isTransient(status), true, `${status} is worth another go`);
  for (const status of [400, 401, 403, 404, 422]) assert.equal(isTransient(status), false, `${status} will not get better`);
  assert.equal(isTransient(0, "socket hang up"), true);
  assert.equal(isTransient(0, "ECONNRESET"), true);
  assert.equal(isTransient(0, "the model said no"), false);
  assert.equal(isTransient(0, ""), false);
});

test("the wait doubles from the base and is capped, unless the server named one", () => {
  assert.equal(retryDelayMs(1, null, 500, 8000), 500);
  assert.equal(retryDelayMs(2, null, 500, 8000), 1000);
  assert.equal(retryDelayMs(3, null, 500, 8000), 2000);
  assert.equal(retryDelayMs(9, null, 500, 8000), 8000, "never longer than the cap");
  assert.equal(retryDelayMs(1, 250, 500, 8000), 250, "the server's own Retry-After wins");
  assert.equal(retryDelayMs(1, 60_000, 500, 8000), 8000, "but not past the cap");
  assert.equal(retryDelayMs(0, null, 500, 8000), 500, "an attempt number below one still waits the base");
});

test("a turn that stopped with tool calls unanswered is sealed, so the next request is valid", () => {
  const messages = [
    { role: "user", content: "go" },
    { role: "assistant", content: null, tool_calls: [{ id: "c1", function: { name: "excel.read_range" } }, { id: "c2", function: { name: "excel.list_sheets" } }] },
    { role: "tool", tool_call_id: "c1", content: "ok" },
  ];
  const sealed = sealToolCalls(messages, "stopped before this ran");
  assert.equal(sealed.length, 4, "one filler per unanswered call");
  assert.equal(sealed[3].tool_call_id, "c2", "the filler goes after the results that did arrive");
  assert.match(sealed[3].content, /stopped before this ran/);
  // Everything already answered is left alone, and sealing twice adds nothing.
  assert.equal(sealToolCalls(sealed).length, 4);
  // A message with no tool calls, and a message list with nothing in it, are untouched.
  assert.deepEqual(sealToolCalls([{ role: "user", content: "x" }]).length, 1);
  assert.deepEqual(sealToolCalls(), []);
});

// ───────────────────────────────────────────── the round loop, with a scripted chat
//
// A stub server would make every wrong guess cost a real request and a real backoff. A `chat`
// that hands back prepared responses makes a mistake fail in a millisecond, which is the only
// way to iterate on the ordering of the loop's events.

/** A Response carrying the SSE text of `frames`, the way a streaming server writes it. */
function sseResponse(frames) {
  const body = new ReadableStream({
    start(controller) {
      controller.enqueue(new TextEncoder().encode(frames.join("")));
      controller.close();
    },
  });
  return new Response(body, { status: 200, headers: { "content-type": "text/event-stream" } });
}

/** A chat that answers with each response in turn, then repeats the last one. */
function scripted(...responses) {
  let at = 0;
  const calls = [];
  const chat = async (messages) => {
    calls.push(messages);
    const next = responses[Math.min(at, responses.length - 1)];
    at += 1;
    return next();
  };
  return { chat, calls, get rounds() { return at; } };
}

const answer = (text, reason = "stop") => () => sseResponse([textChunk(text, { finish_reason: reason }), DONE]);
const silence = () => sseResponse([textChunk("", { finish_reason: "stop" }), DONE]);

test("a transient failure is retried, and the answer that follows is the one kept", async () => {
  const script = scripted(() => new Response(JSON.stringify({ error: { message: "overloaded" } }), { status: 503 }), answer("second time lucky"));
  const events = await collect(runAgent({ messages: [{ role: "user", content: "x" }], chat: script.chat, runTool: async () => ({}), retryAttempts: 2, sleep: async () => {} }));
  assert.deepEqual(types(events), ["round", "retry", "text", "assistant", "done"], "a transient failure is announced as a retry, not as an error; the retry stays inside the round");
  assert.equal(script.rounds, 2);
  assert.equal(events.at(-2).message.content, "second time lucky");
});

test("a reply cut off at the output limit is continued, and the two halves are one answer", async () => {
  const script = scripted(answer("the first half", "length"), answer(" and the rest."));
  const events = await collect(runAgent({ messages: [{ role: "user", content: "x" }], chat: script.chat, runTool: async () => ({}) }));
  assert.ok(types(events).includes("continued"));
  assert.equal(events.find((event) => event.type === "continued").reason, "length");
  // The loop continues *from* what was written: the first half is put into the conversation
  // and a "carry on" message follows it, so the second request already holds the first half.
  assert.match(JSON.stringify(script.calls[1]), /the first half/, "the first half is in the conversation the retry sees");
  assert.match(events.at(-2).message.content, /and the rest\./, "and the assistant message that ends the turn is what came after it");
  assert.equal(events.at(-1).type, "done");
});

test("silence is nudged twice, then given up on", async () => {
  const script = scripted(silence, silence, silence);
  const events = await collect(runAgent({ messages: [{ role: "user", content: "x" }], chat: script.chat, runTool: async () => ({}) }));
  const nudges = events.filter((event) => event.type === "nudged");
  assert.equal(nudges.length >= 2, true, `more than one nudge before giving up (saw ${nudges.length})`);
  assert.deepEqual(nudges.map((event) => event.attempt), [...nudges.keys()].map((i) => i + 1), "each nudge counts itself");
  assert.equal(events.at(-1).type, "error");
  assert.match(events.at(-1).message, /produced no answer/);
});

test("blocks that cannot be used buy exactly one repair round", async () => {
  const script = scripted(answer("trying"), answer("fixed"));
  const repaired = [];
  const events = await collect(
    runAgent({
      messages: [{ role: "user", content: "x" }],
      chat: script.chat,
      runTool: async () => ({ text: "ok" }),
      // The first answer carries a broken block; the repaired answer carries none, or the
      // loop would keep asking for a repair for ever.
      extractActions: (() => {
        let calls = 0;
        return () => {
          calls += 1;
          return calls === 1 ? { text: "trying", actions: [{ verb: "excel.write_range", error: "no address" }] } : { text: "fixed", actions: [] };
        };
      })(),
      repair: async (errors) => {
        repaired.push(...errors);
        return "please fix: no address";
      },
    }),
  );
  assert.deepEqual(repaired, ["excel.write_range: no address"]);
  assert.ok(types(events).includes("shim_error"), "the broken block is named for the person");
  assert.deepEqual(types(events).filter((type) => type === "repair").length, 1, "one repair round, not a loop");
  assert.equal(events.at(-1).type, "done");
});

test("a tool that runs is dispatched, its result goes back, and the next round answers", async () => {
  const script = scripted(
    () => sseResponse([toolChunk(0, { id: "c1", name: "excel.list_sheets", args: "{}" }), textChunk("", { finish_reason: "tool_calls" }), DONE]),
    answer("there are three sheets"),
  );
  const ran = [];
  const events = await collect(
    runAgent({
      messages: [{ role: "user", content: "x" }],
      chat: script.chat,
      runTool: async (name, args) => {
        ran.push({ name, args });
        return { text: "Sheet1, Sheet2, Sheet3" };
      },
    }),
  );
  assert.deepEqual(ran, [{ name: "excel.list_sheets", args: {} }]);
  const names = types(events);
  assert.ok(names.includes("tool_call") && names.includes("tool_result"), names.join(","));
  assert.equal(events.at(-2).message.content, "there are three sheets");
  // The tool result is in the conversation the next round saw.
  assert.match(JSON.stringify(script.calls[1]), /Sheet1, Sheet2, Sheet3/);
});

test("a streamed status that is worth retrying waits on its own clock, and a Stop interrupts the wait", async () => {
  // No `sleep` injected: this is the real one, and the point of the test is that it answers.
  const abort = new AbortController();
  const responses = [new Response("{}", { status: 503 }), sseResponse([textChunk("done", { finish_reason: "stop" }), DONE])];
  let call = 0;
  const chat = async () => {
    const answer = responses[Math.min(call, responses.length - 1)];
    call += 1;
    return answer;
  };
  const events = await collect(runAgent({ messages: [{ role: "user", content: "hi" }], chat, retryBaseMs: 1, retryMaxMs: 2, signal: abort.signal, runTool: async () => ({}) }));
  assert.ok(types(events).includes("retry"), "the refusal is announced");
  assert.equal(events.at(-1).type, "done");

  // The same, with the person pressing Stop while the retry is waiting: it stops there.
  const stopped = new AbortController();
  let calls = 0;
  const chatStopped = async () => {
    calls += 1;
    if (calls === 1) {
      setTimeout(() => stopped.abort(), 1);
      return new Response("{}", { status: 503 });
    }
    return sseResponse([textChunk("too late", { finish_reason: "stop" }), DONE]);
  };
  const interruptEvents = await collect(runAgent({ messages: [{ role: "user", content: "hi" }], chat: chatStopped, retryBaseMs: 20, retryMaxMs: 20, signal: stopped.signal, runTool: async () => ({}) }));
  const interrupt = interruptEvents.find((event) => event.type === "interrupted");
  assert.ok(interrupt, `the turn reports being interrupted: ${JSON.stringify(interruptEvents.map((e) => e.type))}`);
  assert.equal(interrupt.stage, "before-round");
});

test("a history too long for the window is trimmed before the round, and the trim is announced", async () => {
  // Ten tool results in one history: more than KEEP_TOOL_RESULTS, so the token-poor trim that
  // keeps every tool_calls/tool pairing intact has something to shorten.
  const big = "y".repeat(3000);
  const messages = [{ role: "user", content: "first" }];
  for (let index = 0; index < 10; index += 1) {
    messages.push({ role: "assistant", content: "", tool_calls: [{ id: `c${index}`, type: "function", function: { name: "excel.read_range", arguments: "{}" } }] });
    messages.push({ role: "tool", tool_call_id: `c${index}`, content: big });
  }
  messages.push({ role: "user", content: "and now?" });

  const events = await collect(
    runAgent({
      messages,
      chat: async () => sseResponse([textChunk("short answer", { finish_reason: "stop" }), DONE]),
      runTool: async () => ({ ok: true }),
      contextTokens: 2_000,
      sleep: async () => {},
    }),
  );
  const context = events.find((event) => event.type === "context");
  assert.ok(context, `the trim is announced: ${JSON.stringify(types(events))}`);
  assert.equal(context.round, 1);
  assert.ok(context.tokensAfter < context.tokensBefore, "and it made the history smaller");
  assert.ok(context.note, "with a note saying what went");
});

test("an action block with no id of its own is given one, and still runs", async () => {
  const run = [];
  // The block is in the first answer only: an extractor that keeps finding it asks for the same
  // action for ever, and the loop is exactly what it looks like.
  let blocksSeen = 0;
  const events = await collect(
    runAgent({
      messages: [{ role: "user", content: "write it" }],
      chat: scripted(
        () => sseResponse([textChunk("Here is what I would write:\n```action\n{}\n```", { finish_reason: "stop" }), DONE]),
        () => sseResponse([textChunk("all done", { finish_reason: "stop" }), DONE]),
      ).chat,
      extractActions: () => {
        blocksSeen += 1;
        return blocksSeen === 1 ? { actions: [{ verb: "word.insert_text", args: { text: "hello" } }], text: "writing it" } : { actions: [], text: "" };
      },
      runTool: async (name, args) => {
        run.push({ name, args });
        return { ok: true };
      },
      sleep: async () => {},
    }),
  );
  assert.equal(run.length, 1, "the action was dispatched");
  // runTool is handed the name and arguments; the id belongs to the message the agent built.
  assert.equal(run[0].name, "word.insert_text");
  assert.deepEqual(run[0].args, { text: "hello" });
  const message = events.find((event) => event.type === "assistant" && event.message?.tool_calls?.length)?.message;
  assert.match(message.tool_calls[0].id, /^shim_/, "with an id the agent made up for it");
  assert.equal(message.tool_calls[0].function.name, "word.insert_text");
  assert.ok(types(events).includes("tool_result"));
});
