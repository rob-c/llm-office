// One document, three views — and the rule that keeps them the same.
//
// Office owns the truth. The plugin holds a fingerprint of what it last saw, and the model
// holds a snapshot taken at the top of a turn. Ambiguity appears the moment those drift,
// so drift has to be detectable and describable: a model acting on a stale picture is the
// failure this module exists to prevent. Nothing here touches Office.js — the adapter
// supplies the facts, which is what makes the whole thing testable.

import assert from "node:assert/strict";
import test from "node:test";
import {
  createDocumentState,
  describeDelta,
  externalChangeNote,
  fingerprintOf,
  hashText,
  interruptionNote,
} from "../src/core/document-state.js";

/** A fake adapter: facts it returns, a version counter, and a record of bumps. */
function adapter(facts, version = 1) {
  let current = version;
  return {
    facts: async () => facts,
    version: () => current,
    bumpVersion: () => {
      current += 1;
    },
    setVersion: (n) => {
      current = n;
    },
  };
}

// ─────────────────────────────────────────────────────── hashing

test("hashText is stable across calls", () => {
  assert.equal(hashText("Sheet1!A1:D9"), hashText("Sheet1!A1:D9"));
});

test("hashText is eight hex characters", () => {
  assert.match(hashText("anything"), /^[0-9a-f]{8}$/);
  assert.match(hashText(""), /^[0-9a-f]{8}$/);
});

test("a different shape hashes differently", () => {
  assert.notEqual(hashText("p:10"), hashText("p:11"));
});

// ─────────────────────────────────────────────────────── fingerprints

test("a fingerprint is the same for the same shape", () => {
  const facts = { sheets: [{ name: "Sales", used: "A1:D9" }], paragraphs: 12 };
  assert.equal(fingerprintOf(facts), fingerprintOf({ ...facts }));
});

test("adding a sheet changes the fingerprint", () => {
  const before = fingerprintOf({ sheets: [{ name: "Sales", used: "A1:D9" }] });
  const after = fingerprintOf({ sheets: [{ name: "Sales", used: "A1:D9" }, { name: "Notes", used: "" }] });
  assert.notEqual(before, after);
});

test("a used range that grows changes the fingerprint", () => {
  assert.notEqual(
    fingerprintOf({ sheets: [{ name: "S", used: "A1:B2" }] }),
    fingerprintOf({ sheets: [{ name: "S", used: "A1:B9" }] }),
  );
});

test("a cell value changing inside the used range does not change it — that would cost a full read", () => {
  const before = fingerprintOf({ sheets: [{ name: "S", used: "A1:B2" }], values: [[1, 2]] });
  const after = fingerprintOf({ sheets: [{ name: "S", used: "A1:B2" }], values: [[9, 9]] });
  assert.equal(before, after);
});

test("a paragraph count, a slide count and the slide titles each count towards it", () => {
  const base = fingerprintOf({});
  assert.notEqual(fingerprintOf({ paragraphs: 3 }), base);
  assert.notEqual(fingerprintOf({ slides: 3 }), base);
  assert.notEqual(fingerprintOf({ slideTitles: ["One"] }), base);
});

test("a bare list of sheet names is enough to fingerprint with", () => {
  assert.equal(fingerprintOf({ sheets: ["Sales"] }), fingerprintOf({ sheetShapes: [{ name: "Sales", used: "" }] }));
});

test("no facts at all still produces a fingerprint", () => {
  assert.match(fingerprintOf(), /^[0-9a-f]{8}$/);
});

// ─────────────────────────────────────────────────────── describing the drift

test("a created sheet is named", () => {
  assert.equal(describeDelta({ sheets: [] }, { sheets: [{ name: "New" }] }), "sheet “New” was created");
});

test("a sheet that is gone is named", () => {
  assert.equal(describeDelta({ sheets: [{ name: "Old" }] }, { sheets: [] }), "sheet “Old” is gone");
});

test("a used range that moved is described with both ends", () => {
  const delta = describeDelta({ sheets: [{ name: "S", used: "A1:B2" }] }, { sheets: [{ name: "S", used: "A1:D40" }] });
  assert.equal(delta, "sheet “S” used range moved from A1:B2 to A1:D40");
});

test("a sheet that gained its first content says from empty", () => {
  const delta = describeDelta({ sheets: [{ name: "S", used: "" }] }, { sheets: [{ name: "S", used: "A1:B2" }] });
  assert.match(delta, /moved from empty to A1:B2/);
});

test("a paragraph count and a slide count are described as the change they are", () => {
  assert.equal(describeDelta({ paragraphs: 10 }, { paragraphs: 14 }), "the document went from 10 to 14 paragraphs");
  assert.equal(describeDelta({ slides: 4 }, { slides: 5 }), "the deck went from 4 to 5 slides");
});

test("changed slide titles are counted", () => {
  assert.equal(describeDelta({ slideTitles: ["A", "B"] }, { slideTitles: ["A", "C"] }), "1 slide title changed");
  assert.equal(describeDelta({ slideTitles: ["A", "B"] }, { slideTitles: ["X", "Y"] }), "2 slide titles changed");
});

test("several changes are joined into one sentence", () => {
  const delta = describeDelta({ paragraphs: 10, slides: 2 }, { paragraphs: 14, slides: 3 });
  assert.match(delta, /the document went from 10 to 14 paragraphs; the deck went from 2 to 3 slides/);
});

test("a change it cannot describe says so, rather than claiming nothing happened", () => {
  assert.equal(describeDelta({}, {}), "the document changed in a way the fingerprint detects but cannot describe");
});

// ─────────────────────────────────────────────────────── keeping the picture honest

test("the first sync is not a change: there was nothing to compare with", async () => {
  const state = createDocumentState({ adapter: adapter({ sheets: [{ name: "S", used: "A1" }] }) });
  const synced = await state.sync();
  assert.equal(synced.changed, false);
  assert.equal(synced.external, false);
  assert.equal(state.unknown, false);
});

test("before the first sync the picture is unknown", () => {
  const state = createDocumentState({ adapter: adapter({}) });
  assert.equal(state.unknown, true);
  assert.equal(state.facts, null);
});

test("an identical second sync is not a change", async () => {
  const state = createDocumentState({ adapter: adapter({ paragraphs: 3 }) });
  await state.sync();
  assert.equal((await state.sync()).changed, false);
});

test("a document that moved without us is an external change, and the version is bumped", async () => {
  const facts = { paragraphs: 3 };
  const doc = adapter(facts);
  const state = createDocumentState({ adapter: doc });
  await state.sync();
  facts.paragraphs = 9;
  const synced = await state.sync();
  assert.equal(synced.changed, true);
  assert.equal(synced.external, true);
  assert.equal(doc.version(), 2, "the counter is brought up to reality");
});

test("a document that moved because of us is a change but not an external one", async () => {
  const facts = { paragraphs: 3 };
  const doc = adapter(facts);
  const state = createDocumentState({ adapter: doc });
  await state.sync();
  facts.paragraphs = 4;
  doc.setVersion(2); // the adapter bumps on its own mutating execute
  const synced = await state.sync();
  assert.equal(synced.changed, true);
  assert.equal(synced.external, false);
});

test("a sync reports the delta that describes the drift", async () => {
  // Office hands back a fresh picture each time; the adapter below does the same, so the
  // change is visible as a difference and not as a mutation of what we already hold.
  let facts = { sheets: [{ name: "Sales", used: "A1:B2" }] };
  const doc = { facts: async () => facts, version: () => 1, bumpVersion: () => {} };
  const state = createDocumentState({ adapter: doc });
  await state.sync();
  facts = { sheets: [...facts.sheets, { name: "Notes", used: "" }] };
  assert.equal((await state.sync()).delta, "sheet “Notes” was created");
});

test("the state keeps the latest picture, fingerprint and timestamp", async () => {
  let clock = 1000;
  const state = createDocumentState({ adapter: adapter({ paragraphs: 2 }), now: () => clock });
  await state.sync();
  const first = state.observedAt;
  clock = 2000;
  await state.sync();
  assert.equal(first, 1000);
  assert.equal(state.observedAt, 2000);
  assert.deepEqual(state.facts, { paragraphs: 2 });
  assert.match(state.fingerprint, /^[0-9a-f]{8}$/);
});

test("marking a change as applied records the time but does not rewrite the picture", async () => {
  let clock = 500;
  const state = createDocumentState({ adapter: adapter({ paragraphs: 2 }), now: () => clock });
  await state.sync();
  const fingerprint = state.fingerprint;
  clock = 900;
  state.markApplied();
  assert.equal(state.observedAt, 900);
  assert.equal(state.fingerprint, fingerprint);
});

test("an adapter with no facts at all is treated as an empty document", async () => {
  const state = createDocumentState({ adapter: { version: () => 1 } });
  const synced = await state.sync();
  assert.deepEqual(synced.facts, {});
});

// ─────────────────────────────────────────────────────── the notes

test("the external-change note tells the model to re-read before relying on anything", () => {
  const note = externalChangeNote("sheet “Notes” was created");
  assert.equal(note.role, "system");
  assert.match(note.content, /^DOCUMENT CHANGED since you last looked: sheet “Notes” was created\./);
  assert.match(note.content, /previous snapshot is out of date/);
});

test("an interruption note says which stage it happened at, and what landed", () => {
  const note = interruptionNote({ applied: 2, queued: 1, pending: 3, stage: "apply" });
  assert.equal(note.role, "system");
  assert.match(note.content, /interrupted you at the apply stage/);
  assert.match(note.content, /2 changes had already been applied/);
  assert.match(note.content, /1 change were queued but not applied/);
  assert.match(note.content, /3 changes were still being prepared/);
});

test("an interruption before anything happened still tells the model not to assume", () => {
  const note = interruptionNote();
  assert.match(note.content, /at the unknown stage/);
  assert.match(note.content, /Do not assume your previous plan completed/);
  assert.doesNotMatch(note.content, /had already been applied/);
});
