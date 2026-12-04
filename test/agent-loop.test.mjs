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
