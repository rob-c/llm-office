// Colours and errors: the two shapes that cross every host boundary.
//
// A colour is whatever a model wrote; Office takes `#RRGGBB` and nothing else. An error is a
// code, a sentence and whether trying again could help — because a stringly-typed error is how
// an assistant ends up saying "something went wrong" forever.

import assert from "node:assert/strict";
import test from "node:test";

import { normaliseColour, normaliseColours } from "../src/core/colour.js";
import { CODES, HostError, asHostError, describeTurnError, toolFailure, toolPayload } from "../src/core/errors.js";

// ──────────────────────────────────────────────────────────────── colours

test("a colour is accepted in every way a person writes one, and comes back as #RRGGBB", () => {
  assert.equal(normaliseColour("#0277bd"), "#0277BD");
  assert.equal(normaliseColour("0277BD"), "#0277BD");
  assert.equal(normaliseColour("  #1B5E20  "), "#1B5E20");
  assert.equal(normaliseColour("#27b"), "#2277BB", "three digits are doubled, as CSS does it");
  assert.equal(normaliseColour("FFF"), "#FFFFFF");
});

test("an absent colour means leave it alone, and none is a colour only where it is allowed", () => {
  assert.equal(normaliseColour(undefined), undefined);
  assert.equal(normaliseColour(null), undefined);
  assert.equal(normaliseColour("   "), undefined);
  assert.throws(() => normaliseColour("none"), /“none” is not/, "the word is not a colour unless the caller allows it");
  assert.equal(normaliseColour("none", "outline", { none: true }), "none");
  assert.equal(normaliseColour("NONE", "outline", { none: true }), "none");
});

test("something that is not a colour is refused with the shape it should have had", () => {
  for (const bad of ["red", "#12345", "#1234567", "gggggg", "#xyz", "0x1234"]) {
    assert.throws(() => normaliseColour(bad, "fillColor"), (error) => {
      assert.ok(error instanceof HostError);
      assert.equal(error.code, CODES.INVALID);
      assert.match(error.message, /^fillColor must be a colour like #1B5E20/);
      assert.match(error.message, /is not$/);
      return true;
    }, JSON.stringify(bad));
  }
  // A long value is shortened in the message, so an error does not paste a novel into the chat.
  const long = capture(() => normaliseColour("x".repeat(50), "fill"));
  assert.match(long.message, /“x{20}…” is not/);
});

test("a list of colours is normalised in order, and nothing sent is nothing to do", () => {
  assert.deepEqual(normaliseColours(["#0277bd", "f00"]), ["#0277BD", "#FF0000"]);
  assert.equal(normaliseColours(undefined), undefined);
  assert.equal(normaliseColours(null), undefined);
  assert.equal(normaliseColours([]), undefined, "an empty list is no list");
  assert.throws(() => normaliseColours("#0277bd"), /colours is a list of colours/);
  assert.throws(() => normaliseColours(["#0277bd", "red"]), /colours\[1\] must be a colour/);
});

/** The error a call throws, so its message can be read. */
function capture(fn) {
  try {
    fn();
  } catch (error) {
    return error;
  }
  throw new Error("nothing was thrown");
}

// ───────────────────────────────────────────────────────────────── errors

test("an error carries a code, a sentence and whether trying again could help", () => {
  const error = new HostError(CODES.BUSY, "the document is busy", { retryable: true, detail: { at: 1 } });
  assert.ok(error instanceof Error);
  assert.equal(error.name, "HostError");
  assert.equal(error.code, "HOST_BUSY");
  assert.equal(error.retryable, true);
  assert.deepEqual(error.detail, { at: 1 });
  assert.equal(new HostError(CODES.API, "x").retryable, false, "not retryable unless it says so");
  for (const [name, code] of Object.entries(CODES)) assert.equal(typeof code, "string", `${name} is a code`);
});

test("anything thrown by a host becomes a host error, and busy work is recognisable", () => {
  const already = new HostError(CODES.INVALID, "bad argument");
  assert.equal(asHostError(already), already, "a host error is passed through as itself");

  const plain = asHostError(new Error("the workbook is busy"));
  assert.equal(plain.code, CODES.API);
  assert.equal(plain.retryable, true, "Office's own word for it is recognised");

  const blocked = asHostError(new Error("another action is still running"));
  assert.equal(blocked.retryable, true);

  const coded = asHostError(Object.assign(new Error("no selection"), { code: CODES.NO_SELECTION }));
  assert.equal(coded.code, CODES.NO_SELECTION, "a code already on the error is kept");

  const numeric = asHostError(Object.assign(new Error("odd"), { code: 500 }));
  assert.equal(numeric.code, CODES.API, "a code that is not a string is not a code");

  const string = asHostError("plain text");
  assert.equal(string.message, "plain text");
});

test("a tool's success and failure are one JSON-friendly shape each", () => {
  assert.deepEqual(toolPayload("excel.read_range", { values: [[1]] }), { ok: true, tool: "excel.read_range", result: { values: [[1]] } });
  assert.deepEqual(toolFailure("excel.read_range", new HostError(CODES.BOUNDS, "past the end", { retryable: true })), {
    ok: false,
    tool: "excel.read_range",
    error: "past the end",
    code: "OUT_OF_BOUNDS",
    retryable: true,
  });
});

// ──────────────────────────────────────────────────────── a failed turn

test("every failure a person can meet has a name, a sentence and what to do next", () => {
  const cases = [
    ["HTTP 401 Unauthorized", "auth", /did not accept the credential/],
    ["forbidden", "auth", /did not accept the credential/],
    ["the api key was refused", "auth", /credential/],
    ["HTTP 429 rate limit", "rate", /Rate limit reached/],
    ["HTTP 408", "timeout", /took too long/],
    ["the request timed out", "timeout", /too long/],
    ["HTTP 504 gateway timeout", "timeout", /too long/],
    ["model qwen is not available", "model", /not available/],
    ["an empty model list came back", "model", /not available/],
    ["HTTP 404", "model", /not available/],
    ["HTTP 400", "request", /rejected the request/],
    ["HTTP 413", "request", /rejected/],
    ["HTTP 422", "request", /rejected/],
    ["HTTP 500", "gateway", /Could not reach/],
    ["fetch failed", "gateway", /Could not reach/],
    ["ECONNREFUSED", "gateway", /Could not reach/],
    ["something odd happened", "other", /That turn stopped/],
  ];
  for (const [message, kind, body] of cases) {
    const described = describeTurnError(message);
    assert.equal(described.kind, kind, `${message} is a ${kind} failure`);
    assert.match(described.title, body);
    assert.ok(described.title.length > 5);
    assert.ok(Array.isArray(described.offer));
  }
});

test("a retry is offered where retrying could help, and not where it cannot", () => {
  assert.deepEqual(describeTurnError("HTTP 429").offer, ["retry"]);
  assert.deepEqual(describeTurnError("HTTP 401").offer, [], "the same key will be refused again");
  assert.deepEqual(describeTurnError("model not found").offer, []);
});

test("a failure with no words at all still says something, and a long one is not pasted in", () => {
  assert.equal(describeTurnError("").body, "The model returned an error.");
  assert.equal(describeTurnError(null).kind, "other");
  assert.equal(describeTurnError(undefined).title, "That turn stopped");
  const long = describeTurnError("x".repeat(500));
  assert.equal(long.body, "The model returned an error.", "a wall of text is not the message");
  // Something short and unrecognised is quoted, because it is the server's own words.
  assert.equal(describeTurnError("the model fell over").body, "the model fell over");
  // A 5xx is a gateway failure whatever it says, and a 400 is the request's fault.
  assert.equal(describeTurnError("HTTP 503").kind, "gateway");
  assert.equal(describeTurnError("HTTP 400 with a long explanation").kind, "request");
  assert.equal(describeTurnError("HTTP 404").kind, "model", "a 404 is the model id, in this API");
});
