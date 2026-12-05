// One colour normaliser for every host.
//
// Live, 2026-12-01: Word refused a bare `0277BD` and coloured half a table before it did.
// The fix was a single normaliser with a single refusal message, and these tests are what
// stop the next adapter from growing its own copy.

import assert from "node:assert/strict";
import test from "node:test";
import { normaliseColour, normaliseColours } from "../src/core/colour.js";
import { CODES, HostError } from "../src/core/errors.js";

test("six hex digits come back as #RRGGBB, uppercased", () => {
  assert.equal(normaliseColour("#1b5e20"), "#1B5E20");
});

test("a bare six-digit colour is accepted — a person writes it that way", () => {
  assert.equal(normaliseColour("0277BD"), "#0277BD");
});

test("three hex digits are expanded, so the host never sees #RGB", () => {
  assert.equal(normaliseColour("#27B"), "#2277BB");
  assert.equal(normaliseColour("27B"), "#2277BB");
  assert.equal(normaliseColour("fff"), "#FFFFFF");
});

test("surrounding space is ignored", () => {
  assert.equal(normaliseColour("   #1B5E20 \n"), "#1B5E20");
});

test("no colour at all is not an error: it means leave this one alone", () => {
  for (const absent of [undefined, null, "", "   "]) {
    assert.equal(normaliseColour(absent), undefined, String(absent));
  }
});

test('the word "none" is refused unless the caller asked for it', () => {
  assert.throws(() => normaliseColour("none"), /is not$/);
  assert.equal(normaliseColour("none", "outline", { none: true }), "none");
  assert.equal(normaliseColour("NONE", "outline", { none: true }), "none");
});

test("a colour word is refused, not guessed at", () => {
  for (const word of ["blue", "red", "lightgrey"]) {
    assert.throws(() => normaliseColour(word), HostError, word);
  }
});

test("four and five digit colours are refused: they are neither shape", () => {
  for (const bad of ["#1234", "#12345", "#1234567"]) {
    assert.throws(() => normaliseColour(bad), HostError, bad);
  }
});

test("alphabetic colour syntaxes are refused", () => {
  for (const bad of ["rgb(1,2,3)", "hsl(0,0%,0%)", "#GGGGGG", "0x1B5E20"]) {
    assert.throws(() => normaliseColour(bad), HostError, bad);
  }
});

test("the refusal names the argument and says what the shape should have been", () => {
  try {
    normaliseColour("blue", "fill_colour");
    assert.fail("should have thrown");
  } catch (err) {
    assert.equal(err.code, CODES.INVALID);
    assert.match(err.message, /^fill_colour must be a colour like #1B5E20/);
    assert.match(err.message, /“blue” is not$/);
  }
});

test("a very long value is shortened in the refusal so it cannot flood the log", () => {
  const long = "z".repeat(200);
  try {
    normaliseColour(long, "colour");
    assert.fail("should have thrown");
  } catch (err) {
    assert.ok(err.message.length < 260, `message was ${err.message.length} characters`);
    assert.match(err.message, /…/);
  }
});

test("a list of colours is normalised in order", () => {
  assert.deepEqual(normaliseColours(["#fff", "000", "#1b5e20"]), ["#FFFFFF", "#000000", "#1B5E20"]);
});

test("no list is undefined, and an empty list is undefined too", () => {
  assert.equal(normaliseColours(undefined), undefined);
  assert.equal(normaliseColours(null), undefined);
  assert.equal(normaliseColours([]), undefined);
});

test("something that is not a list is refused with the shape it should have", () => {
  assert.throws(() => normaliseColours("#fff"), /is a list of colours/);
});

test("a bad entry in a list is named by its index", () => {
  try {
    normaliseColours(["#fff", "nope"], "series_colours");
    assert.fail("should have thrown");
  } catch (err) {
    assert.match(err.message, /^series_colours\[1\] must be a colour/);
  }
});

test("a colour is a HostError, so a tool result carries a code the model can read", () => {
  try {
    normaliseColour("blue");
    assert.fail("should have thrown");
  } catch (err) {
    assert.ok(err instanceof HostError);
    assert.equal(err.retryable, false);
  }
});
