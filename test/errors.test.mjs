// Errors that cross module boundaries, and the one sentence a person sees for each.
//
// The codes exist so a model can read a failure and repair it. describeTurnError exists
// so a person never sees "something went wrong": every failure has a name, a sentence,
// and the one or two things worth offering.

import assert from "node:assert/strict";
import test from "node:test";
import {
  CODES,
  HostError,
  asHostError,
  describeTurnError,
  toolFailure,
  toolPayload,
} from "../src/core/errors.js";

// ─────────────────────────────────────────────────────── HostError

test("a HostError carries a code, and is not retryable unless it says so", () => {
  const err = new HostError(CODES.BOUNDS, "A1 is outside the range");
  assert.equal(err.name, "HostError");
  assert.equal(err.code, "OUT_OF_BOUNDS");
  assert.equal(err.retryable, false);
  assert.ok(err instanceof Error);
});

test("a HostError can say it is worth retrying", () => {
  assert.equal(new HostError(CODES.BUSY, "busy", { retryable: true }).retryable, true);
});

test("a HostError can carry a detail for the log", () => {
  assert.deepEqual(new HostError(CODES.API, "x", { detail: { status: 500 } }).detail, { status: 500 });
});

test("every code is a distinct, upper-snake string", () => {
  const values = Object.values(CODES);
  assert.equal(new Set(values).size, values.length);
  for (const code of values) assert.match(code, /^[A-Z][A-Z0-9_]*$/, code);
});

// ─────────────────────────────────────────────────────── normalising what was thrown

test("a HostError passes through as itself", () => {
  const original = new HostError(CODES.INVALID, "no");
  assert.equal(asHostError(original), original);
});

test("a plain Error becomes a host API error with its message, while read-only errors map to READ_ONLY", () => {
  const plain = asHostError(new Error("unexpected host failure"));
  assert.equal(plain.code, CODES.API);
  assert.equal(plain.message, "unexpected host failure");

  const ro = asHostError(new Error("the file is read-only"));
  assert.equal(ro.code, CODES.READ_ONLY);
  assert.equal(ro.message, "the file is read-only");
});

test("a busy host is marked retryable, because the repair is to ask again", () => {
  for (const message of ["The host is busy", "another action is still running", "blocked by the user"]) {
    assert.equal(asHostError(new Error(message)).retryable, true, message);
  }
});

test("an ordinary failure is not marked retryable", () => {
  assert.equal(asHostError(new Error("A1 is not a cell")).retryable, false);
});

test("an error that already has a code keeps it", () => {
  const err = { code: CODES.TIMEOUT, message: "took too long" };
  assert.equal(asHostError(err).code, CODES.TIMEOUT);
});

test("a non-string code is treated as no code at all", () => {
  assert.equal(asHostError({ code: 500, message: "x" }).code, CODES.API);
});

test("something thrown that is not an Error at all still becomes one", () => {
  assert.equal(asHostError("plain string").message, "plain string");
  assert.equal(asHostError(undefined).message, "undefined");
});

// ─────────────────────────────────────────────────────── tool result shapes

test("a successful tool result says which tool and what it returned", () => {
  assert.deepEqual(toolPayload("excel.read_range", { values: [[1]] }), {
    ok: true,
    tool: "excel.read_range",
    result: { values: [[1]] },
  });
});

test("a failed tool result carries the message, the code and whether to retry", () => {
  assert.deepEqual(toolFailure("excel.read_range", new HostError(CODES.BOUNDS, "off the sheet")), {
    ok: false,
    tool: "excel.read_range",
    error: "off the sheet",
    code: "OUT_OF_BOUNDS",
    retryable: false,
  });
});

test("a failure that was not a HostError is normalised before it is reported", () => {
  const failure = toolFailure("excel.read_range", new Error("The host is busy"));
  assert.equal(failure.code, CODES.API);
  assert.equal(failure.retryable, true);
});

// ─────────────────────────────────────────────────────── the sentence a person reads

const TURN_ERRORS = [
  ["HTTP 401 Unauthorised", "auth"],
  ["HTTP 403 Forbidden", "auth"],
  ["the api key was rejected", "auth"],
  ["HTTP 429 Too Many Requests", "rate"],
  ["rate limit exceeded", "rate"],
  ["HTTP 504", "timeout"],
  ["the request timed out", "timeout"],
  ["model gpt-x not found", "model"],
  ["HTTP 400 bad request", "request"],
  ["HTTP 413 payload too large", "request"],
  ["HTTP 422 unprocessable", "request"],
  ["fetch failed", "gateway"],
  ["ECONNREFUSED 127.0.0.1:11434", "gateway"],
  ["HTTP 502 bad gateway", "gateway"],
  ["HTTP 503 unavailable", "gateway"],
  ["the gateway said upstream is down", "gateway"],
];
for (const [message, kind] of TURN_ERRORS) {
  test(`${JSON.stringify(message)} is told to the user as a ${kind} failure`, () => {
    assert.equal(describeTurnError(message).kind, kind);
  });
}

test("only the failures that asking again can fix offer a retry", () => {
  assert.deepEqual(describeTurnError("HTTP 401").offer, []);
  assert.deepEqual(describeTurnError("HTTP 400").offer, []);
  assert.deepEqual(describeTurnError("model x not found").offer, []);
  assert.deepEqual(describeTurnError("HTTP 429").offer, ["retry"]);
  assert.deepEqual(describeTurnError("fetch failed").offer, ["retry"]);
});

test("every failure has a title and a body, neither of them empty", () => {
  for (const [message] of TURN_ERRORS) {
    const described = describeTurnError(message);
    assert.ok(described.title.length > 5, message);
    assert.ok(described.body.length > 10, message);
  }
});

test("an unrecognised error keeps its own words when they are short enough to read", () => {
  const described = describeTurnError("the model said no");
  assert.equal(described.kind, "other");
  assert.equal(described.body, "the model said no");
  assert.deepEqual(described.offer, ["retry"]);
});

test("an unrecognised error with a wall of text gets a sentence instead of the wall", () => {
  assert.equal(describeTurnError("z".repeat(400)).body, "The model returned an error.");
});

test("no message at all still produces something a person can act on", () => {
  const described = describeTurnError(undefined);
  assert.equal(described.kind, "other");
  assert.equal(described.body, "The model returned an error.");
});

test("the auth sentence points at Settings, because that is where the fix is", () => {
  assert.match(describeTurnError("HTTP 401").body, /Settings/);
});

test("the timeout sentence says nothing was changed", () => {
  assert.match(describeTurnError("timed out").body, /Nothing was changed/);
});
