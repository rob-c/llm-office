// The three plans a person never sees but always depends on: undo, rewind, and the re-check before
// Apply.
//
// Each takes a journal or a batch as it happens to be and returns a decision. The property that
// matters is the same in all three: nothing may be silently dropped. Every change after a restore
// point is either reversed or named as irreversible; every approved change is either reordered into
// the undo plan or reported as blocked; every change the pre-flight checks is either valid or stale.

import assert from "node:assert/strict";
import test from "node:test";
import "../src/core/catalogue.js";
import { preflight, describePreflight } from "../src/core/preflight.js";
import { describeRestore, makeRestorePoint, planRestore } from "../src/core/restore.js";
import {
  journalForStorage,
  markRedone,
  markReverted,
  planRedo,
  planUndo,
} from "../src/core/undo.js";

/** mulberry32: the same sequence every run. */
function seeded(seed) {
  let state = seed >>> 0;
  return () => {
    state = (state + 0x6d2b79f5) >>> 0;
    let t = state;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}
const random = seeded(0x9a1d0);
const pick = (list) => list[Math.floor(random() * list.length)];
const between = (lo, hi) => lo + Math.floor(random() * (hi - lo + 1));
const repeat = (n, make) => Array.from({ length: n }, (_, i) => make(i));

// ─────────────────────────────────────────────────────── the undo journal

function entry(index, over = {}) {
  return {
    changeId: `c${index}`,
    verb: pick(["excel.write_range", "excel.clear_range", "word.insert_paragraph"]),
    preview: `change ${index}`,
    risk: pick(["additive", "overwrite", "structural", "destructive"]),
    inverse: pick([null, { verb: "excel.write_range", args: { restore: index } }]),
    forward: { verb: "excel.write_range", args: { write: index } },
    at: `2026-01-0${(index % 9) + 1}T00:00:00.000Z`,
    reverted: false,
    ...over,
  };
}

const JOURNALS = repeat(20, () => repeat(between(1, 8), (i) => entry(i + 1)));

for (const [index, journal] of JOURNALS.entries()) {
  test(`undo plan #${index + 1} accounts for every live change, inverted or blocked`, () => {
    const live = journal.filter((e) => !e.reverted);
    const plan = planUndo({ journal, kind: "all" });
    if (!live.length) {
      assert.equal(plan.ok, false);
      return;
    }
    if (plan.ok) {
      assert.equal(plan.entries.length, live.length);
      assert.equal(plan.inverseChanges.length, live.length, "every change got an inverse");
      assert.equal(plan.blocked.length, 0);
    } else {
      // All or nothing: a refused plan will undo nothing (entries is empty) and names what it considered & blocked.
      assert.equal(plan.entries.length, 0, "refused plan lists no entries to undo");
      assert.equal(plan.considered.length, live.length, "considered still accounts for every live change");
      assert.equal(plan.inverseChanges.length, 0);
      assert.ok(plan.blocked.length >= 1);
    }
  });
}

for (const [index, journal] of JOURNALS.entries()) {
  test(`undo plan #${index + 1} reverses newest-first`, () => {
    const plan = planUndo({ journal, kind: "all" });
    if (!plan.ok) return;
    const newestFirst = [...plan.entries].sort((a, b) => (a.at < b.at ? 1 : a.at > b.at ? -1 : 0));
    // Only entries with distinct timestamps can be ordered this way; ties keep journal order.
    const distinct = new Set(plan.entries.map((e) => e.at)).size === plan.entries.length;
    if (distinct) assert.deepEqual(plan.entries.map((e) => e.changeId), newestFirst.map((e) => e.changeId));
    for (const inverse of plan.inverseChanges) assert.match(inverse.id, /^undo_/);
  });
}

for (const [index, journal] of JOURNALS.entries()) {
  test(`undo plan #${index + 1} refuses the whole plan when one change cannot be inverted`, () => {
    const plan = planUndo({ journal, kind: "all" });
    if (plan.ok) return;
    assert.equal(plan.inverseChanges.length, 0, "a partial undo is worse than none");
    assert.ok(plan.blocked.length > 0);
    assert.match(plan.reason, /cannot be undone/);
  });
}

for (const [index, journal] of JOURNALS.slice(0, 12).entries()) {
  test(`undo plan #${index + 1}: a reverted entry drops out of the live set`, () => {
    const target = pick(journal);
    const after = markReverted(journal, [target]);
    const plan = planUndo({ journal: after, kind: "all" });
    const inspected = plan.ok ? plan.entries : (plan.considered ?? []);
    if (!inspected.length) return;
    assert.equal(inspected.some((e) => e.changeId === target.changeId), false);
  });
}

for (const [index, journal] of JOURNALS.slice(0, 12).entries()) {
  test(`redo plan #${index + 1} redoes what was reverted, oldest-first`, () => {
    const reverted = journal.map((e) => ({ ...e, reverted: true })).filter((e) => e.forward?.verb);
    if (!reverted.length) return;
    const plan = planRedo({ journal: reverted, kind: "all" });
    assert.equal(plan.ok, true);
    assert.equal(plan.changes.length, reverted.length);
    const ids = plan.changes.map((c) => c.id);
    assert.equal(new Set(ids).size, ids.length);
    for (const change of plan.changes) {
      assert.match(change.id, /^redo_/);
      assert.equal(change.state, "approved");
    }
  });
}

for (const [index, journal] of JOURNALS.slice(0, 10).entries()) {
  test(`redo plan #${index + 1}: redone entries go back into the live set`, () => {
    const reverted = journal.map((e) => ({ ...e, reverted: true }));
    const back = markRedone(reverted, reverted);
    assert.equal(back.every((e) => e.reverted === false), true);
    assert.equal(back.length, journal.length);
  });
}

for (const [index, journal] of JOURNALS.entries()) {
  test(`the stored journal #${index + 1} never carries the forward grids, and keeps its shape`, () => {
    const stored = journalForStorage(journal, 5);
    assert.equal(stored.length, Math.min(5, journal.length));
    for (const entryOut of stored) {
      assert.equal("forward" in entryOut, false, "a grid would be stored");
      assert.equal(typeof entryOut.changeId, "string");
      assert.equal(typeof entryOut.reverted, "boolean");
    }
  });
}

// ─────────────────────────────────────────────────────── the rewind

const APPLIED = repeat(20, () =>
  repeat(between(1, 8), (i) => ({
    id: `c${i + 1}`,
    verb: pick(["excel.write_range", "excel.clear_range"]),
    preview: `change ${i + 1}`,
    risk: pick(["additive", "overwrite", "destructive"]),
    ...(random() < 0.7 ? { inverse: { verb: "excel.write_range", args: { back: i } } } : {}),
  })),
);

for (const [index, applied] of APPLIED.entries()) {
  test(`rewind #${index + 1} accounts for every change after the point`, () => {
    const point = { id: "rp", messageCount: 1, changeIds: applied.slice(0, 2).map((c) => c.id), documentVersion: 1 };
    const plan = planRestore({ messages: [{ role: "user" }, { role: "assistant" }], restorePoint: point, applied });
    const after = applied.filter((c) => !point.changeIds.includes(c.id));
    assert.equal(plan.undo.length + plan.irreversible.length, after.length);
  });
}

for (const [index, applied] of APPLIED.entries()) {
  test(`rewind #${index + 1} reverses in the order the changes were made, newest first, stopping at any irreversible barrier`, () => {
    const point = { id: "rp", messageCount: 1, changeIds: [], documentVersion: 1 };
    const plan = planRestore({ messages: [{ role: "user" }], restorePoint: point, applied });
    const expected = [];
    for (const c of [...applied].reverse()) {
      if (!c.inverse) break;
      expected.push(c.id);
    }
    assert.deepEqual(plan.undo.map((u) => u.args.back).map((i) => `c${i + 1}`), expected);
  });
}

for (const [index, applied] of APPLIED.slice(0, 10).entries()) {
  test(`rewind #${index + 1} truncates the transcript to the point and says nothing else`, () => {
    const messages = [{ role: "user" }, { role: "assistant" }, { role: "user" }, { role: "assistant" }];
    const point = { id: "rp", messageCount: 2, changeIds: [], documentVersion: 3 };
    const plan = planRestore({ messages, restorePoint: point, applied, currentVersion: 3 });
    assert.equal(plan.messages.length, 2);
    assert.equal(plan.stale, false);
    const sentence = describeRestore(plan);
    assert.match(sentence, /^This will |^Nothing has been applied/);
  });
}

for (const [index, applied] of APPLIED.slice(0, 10).entries()) {
  test(`rewind #${index + 1} is stale exactly when the document version moved`, () => {
    const point = { id: "rp", messageCount: 1, changeIds: [], documentVersion: 3 };
    assert.equal(planRestore({ messages: [], restorePoint: point, applied, currentVersion: 4 }).stale, true);
    assert.equal(planRestore({ messages: [], restorePoint: point, applied, currentVersion: 3 }).stale, false);
    assert.equal(planRestore({ messages: [], restorePoint: point, applied, currentVersion: null }).stale, false);
  });
}

test("a restore point taken now records the transcript length and the changes applied", () => {
  const applied = [{ id: "a" }, { id: "b" }];
  const point = makeRestorePoint({ messages: [{ role: "user" }, { role: "assistant" }], applied, documentVersion: 7, turnIndex: 3 });
  assert.equal(point.messageCount, 2);
  assert.deepEqual(point.changeIds, ["a", "b"]);
  assert.equal(point.documentVersion, 7);
  assert.equal(point.turnIndex, 3);
});

// ─────────────────────────────────────────────────────── the re-check

const WORKBOOK = ["Sheet1", "Sheet2"];
const CHANGES = repeat(20, () =>
  repeat(between(1, 8), (i) => ({
    id: `c${i}`,
    verb: pick(["excel.write_range", "excel.add_sheet", "word.replace_paragraph", "ppt.add_shape"]),
    args: pick([
      { sheet: "Sheet1", address: "A1" },
      { sheet: "Gone", address: "A1" },
      { name: "Sheet2" },
      { name: "New" },
      { index: between(0, 20) },
      { slide: between(0, 12) },
    ]),
    preview: `change ${i}`,
  })),
);

for (const [index, changes] of CHANGES.entries()) {
  test(`pre-flight #${index + 1} puts every change in exactly one pile`, () => {
    const result = preflight({ changes, facts: { sheets: WORKBOOK, paragraphs: 10, slides: 6 } });
    const ids = [...result.valid, ...result.stale].map((c) => c.id);
    assert.equal(ids.length, changes.length);
    assert.equal(new Set(ids).size, ids.length, "a change was judged twice");
  });
}

for (const [index, changes] of CHANGES.entries()) {
  test(`pre-flight #${index + 1} explains every stale change, and asks before the rest`, () => {
    const result = preflight({ changes, facts: { sheets: WORKBOOK, paragraphs: 10, slides: 6 } });
    for (const stale of result.stale) {
      assert.ok(stale.reason.length > 10, stale.reason);
      assert.equal(stale.verb, changes.find((c) => c.id === stale.id).verb);
    }
    const sentence = describePreflight(result);
    if (!result.stale.length) assert.equal(sentence, "");
    else if (result.valid.length) assert.match(sentence, /Apply the remaining \d+ change/);
    else assert.match(sentence, /Nothing can be applied/);
  });
}

for (const [index, changes] of CHANGES.entries()) {
  test(`pre-flight #${index + 1} with no facts available judges nothing stale`, () => {
    const result = preflight({ changes, facts: {} });
    assert.equal(result.stale.length, 0);
    assert.equal(result.valid.length, changes.length);
  });
}
