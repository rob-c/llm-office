// YOLO expires, and says why.
//
// Auto-apply mode is the one mode that can change a document without asking, so it is
// bounded three ways: thirty minutes of inactivity, the session ending, and the document
// changing underneath it. All three are decisions about numbers passed in, so all three
// are tested without waiting — and every ending carries its reason, because a silent
// downgrade looks like a bug.

import assert from "node:assert/strict";
import test from "node:test";
import {
  YOLO_TTL_MS,
  YOLO_WARN_MS,
  armYolo,
  endedBecause,
  formatRemaining,
  tickYolo,
  yoloState,
} from "../src/core/yolo.js";

const MINUTE = 60 * 1000;

// ─────────────────────────────────────────────────────── the clock

test("the timer is thirty minutes", () => {
  assert.equal(YOLO_TTL_MS, 30 * MINUTE);
});

test("the warning starts one minute out", () => {
  assert.equal(YOLO_WARN_MS, MINUTE);
});

test("arming sets an expiry from the time it is given, not from the wall clock", () => {
  assert.deepEqual(armYolo({ now: 1000, ttlMs: 5000 }), { expiresAt: 6000, documentVersion: null, ttlMs: 5000 });
});

test("arming with no arguments still produces a live expiry", () => {
  const armed = armYolo();
  assert.ok(armed.expiresAt > Date.now());
});

// ─────────────────────────────────────────────────────── state

test("an unarmed yolo is inactive, not expired", () => {
  assert.deepEqual(yoloState({ armed: null }), {
    active: false,
    expired: false,
    remainingMs: 0,
    warn: false,
    reason: "not armed",
  });
});

test("an armed yolo counts down the time it has left", () => {
  const state = yoloState({ armed: { expiresAt: 10 * MINUTE }, now: 4 * MINUTE });
  assert.equal(state.active, true);
  assert.equal(state.remainingMs, 6 * MINUTE);
  assert.equal(state.reason, "armed");
});

test("the last minute is a warning", () => {
  const state = yoloState({ armed: { expiresAt: 10 * MINUTE }, now: 10 * MINUTE - YOLO_WARN_MS });
  assert.equal(state.warn, true);
  assert.equal(state.active, true);
});

test("one millisecond past the warning window is not a warning", () => {
  assert.equal(yoloState({ armed: { expiresAt: 10 * MINUTE }, now: 10 * MINUTE - YOLO_WARN_MS - 1 }).warn, false);
});

test("the clock running out expires yolo, and says how long it waited", () => {
  const state = yoloState({ armed: { expiresAt: 1000 }, now: 1000 });
  assert.equal(state.expired, true);
  assert.equal(state.reason, "no activity for 30 minutes");
});

test("a shorter timer is described with its own length, not the default", () => {
  const state = yoloState({ armed: { expiresAt: 1000 }, now: 5000, ttlMs: 5 * MINUTE });
  assert.equal(state.reason, "no activity for 5 minutes");
});

test("a document that moved under the session ends yolo at once", () => {
  const state = yoloState({ armed: { expiresAt: 10 * MINUTE, documentVersion: 1 }, now: 0, documentVersion: 2 });
  assert.deepEqual(state, { active: false, expired: true, remainingMs: 0, warn: false, reason: "the document changed" });
});

test("a version we cannot compare is not treated as a change", () => {
  const state = yoloState({ armed: { expiresAt: 10 * MINUTE, documentVersion: 1 }, now: 0, documentVersion: null });
  assert.equal(state.active, true);
});

// ─────────────────────────────────────────────────────── ticks

test("a tick past the expiry drops back to review and says why", () => {
  const tick = tickYolo({ armed: { expiresAt: 1000 }, now: 5000 });
  assert.equal(tick.mode, "review");
  assert.equal(tick.drop, true);
  assert.match(tick.notice, /^Auto mode ended \(no activity for 30 minutes\) — back to review mode\.$/);
});

test("a tick with nothing armed changes nothing at all", () => {
  assert.deepEqual(tickYolo({ armed: null }), { mode: null, drop: false, notice: null, remainingMs: 0 });
});

test("a live tick keeps yolo, and carries the countdown", () => {
  const tick = tickYolo({ armed: { expiresAt: 10 * MINUTE }, now: 0 });
  assert.equal(tick.mode, "yolo");
  assert.equal(tick.drop, false);
  assert.equal(tick.notice, null);
  assert.equal(tick.remainingMs, 10 * MINUTE);
});

test("a live tick in the last minute warns without dropping", () => {
  const tick = tickYolo({ armed: { expiresAt: 10 * MINUTE }, now: 10 * MINUTE - 1000 });
  assert.equal(tick.mode, "yolo");
  assert.equal(tick.notice, "Auto mode ends in under a minute.");
});

test("a document change drops yolo on the next tick", () => {
  const tick = tickYolo({ armed: { expiresAt: 10 * MINUTE, documentVersion: 1 }, now: 0, documentVersion: 7 });
  assert.equal(tick.drop, true);
  assert.match(tick.notice, /the document changed/);
});

// ─────────────────────────────────────────────────────── the pill

test("the countdown reads as minutes and seconds", () => {
  assert.equal(formatRemaining(0), "0:00");
  assert.equal(formatRemaining(9000), "0:09");
  assert.equal(formatRemaining(90_000), "1:30");
  assert.equal(formatRemaining(61123), "1:02");
  assert.equal(formatRemaining(YOLO_TTL_MS), "30:00");
});

test("a countdown never shows a negative time", () => {
  assert.equal(formatRemaining(-5000), "0:00");
});

test("a part-second counts up, so the pill never shows 0:00 while yolo is still on", () => {
  assert.equal(formatRemaining(1), "0:01");
});

test("the notice for an ending from outside the clock is one sentence", () => {
  assert.equal(endedBecause("the document changed"), "Auto mode ended (the document changed) — back to review mode.");
});
