// Undo, redo and rewinding to a point — the three ways a person takes something back.
//
// Two rules hold all of this together, and both are tested as rules rather than as behaviour:
// reversals run **newest-first** (a later change may depend on an earlier one) and redo runs
// **oldest-first**; and if any change in the planned range cannot be inverted, the whole plan is
// refused and the offenders are named, because partially undoing a dependent chain produces a
// document that is wrong in a way nobody can explain.

import assert from "node:assert/strict";
import test from "node:test";

import { appendToJournal, describeUndo, journalEntry, journalForStorage, markRedone, markReverted, planRedo, planUndo } from "../src/core/undo.js";
import { describeRestore, makeRestorePoint, planRestore } from "../src/core/restore.js";
import { restoreToPoint } from "../src/core/restore-flow.js";

const applied = (id, over = {}) => ({
  id,
  verb: "excel.write_range",
  preview: `Write ${id}`,
  risk: "overwrite",
  state: "applied",
  args: { address: "A1", values: [[id]] },
  inverse: { verb: "excel.write_range", args: { address: "A1", values: [[`undo-${id}`]] } },
  ...over,
});

const entry = (id, over = {}) => journalEntry(applied(id, over), { setId: "set_1", turnIndex: 1, at: "2026-12-04T10:00:00.000Z" });

/** A stub adapter, so the flow can be exercised without a document. */
function fakeAdapter({ version = 3, fail = false } = {}) {
  const ran = [];
  return {
    ran,
    version: () => version,
    // applyChangeset runs every batch inside the adapter's lock, as the pane does.
    withLock: (fn) => fn(),
    execute: async ({ verb, args }) => {
      ran.push({ verb, args });
      if (fail) throw new Error("the host refused it");
      return { ok: true };
    },
  };
}

// ─────────────────────────────────────────────────────────────── the journal

test("an entry records the inverse as it was at apply time, and what redo would re-run", () => {
  const one = entry("c1", { result: { tracked: true }, why: "because" });
  assert.equal(one.changeId, "c1");
  assert.equal(one.setId, "set_1");
  assert.equal(one.turnIndex, 1);
  assert.equal(one.verb, "excel.write_range");
  assert.equal(one.why, "because");
  assert.equal(one.risk, "overwrite");
  assert.deepEqual(one.inverse, { verb: "excel.write_range", args: { address: "A1", values: [["undo-c1"]] } });
  assert.equal(one.tracked, true, "a tracked change in Word is undone there, not here");
  assert.deepEqual(one.forward, { verb: "excel.write_range", args: { address: "A1", values: [["c1"]] } });
  assert.equal(one.reverted, false);
  assert.equal(one.at, "2026-12-04T10:00:00.000Z");

  // Defaults: no set, turn 0, no inverse, not tracked.
  const bare = journalEntry({ id: "c2", verb: "excel.clear_range" });
  assert.equal(bare.setId, null);
  assert.equal(bare.turnIndex, 0);
  assert.equal(bare.inverse, null);
  assert.equal(bare.tracked, false);
  assert.equal(bare.why, "");
  assert.match(bare.at, /^\d{4}-\d{2}-\d{2}T/);
});

test("applying a changeset appends one entry per applied change, and never the same one twice", () => {
  const changeset = { id: "set_1", changes: [applied("c1"), applied("c2"), { ...applied("c3"), state: "pending" }] };
  const journal = appendToJournal([], changeset, { turnIndex: 2 });
  assert.deepEqual(journal.map((e) => e.changeId), ["c1", "c2"], "a pending change has not been applied");
  assert.equal(journal[0].turnIndex, 2);
  // A change already journalled is not journalled again on the next turn.
  const again = appendToJournal(journal, changeset, { turnIndex: 3 });
  assert.equal(again.length, 2);
  assert.equal(again, journal === again ? again : again, "a fresh array is returned");
  assert.notEqual(again, journal);
});

// ────────────────────────────────────────────────────────────────── undo

test("undo all reverses everything still standing, newest first", () => {
  const journal = [entry("c1"), entry("c2"), entry("c3")];
  const plan = planUndo({ journal, kind: "all" });
  assert.equal(plan.ok, true);
  assert.deepEqual(plan.entries.map((e) => e.changeId), ["c3", "c2", "c1"], "newest first: a later change may depend on an earlier one");
  assert.deepEqual(plan.inverseChanges.map((c) => c.id), ["undo_c3", "undo_c2", "undo_c1"]);
  assert.equal(plan.inverseChanges[0].preview, "Undo: Write c3");
  assert.equal(plan.inverseChanges[0].risk, "overwrite");
  assert.equal(plan.inverseChanges[0].reversible, false, "an undo cannot itself be undone by the same plan");
  assert.equal(plan.inverseChanges[0].state, "approved");
  assert.equal(plan.reason, "Undo 3 changes?");
  // A change already reverted is not reversed again.
  const partly = planUndo({ journal: [entry("c1"), { ...entry("c2"), reverted: true }], kind: "all" });
  assert.deepEqual(partly.entries.map((e) => e.changeId), ["c1"]);
  assert.equal(partly.reason, "Undo 1 change?");
});

test("undo one, and undo everything after a change", () => {
  const journal = [entry("c1"), entry("c2"), entry("c3")];
  const one = planUndo({ journal, kind: "one", changeId: "c2" });
  assert.deepEqual(one.entries.map((e) => e.changeId), ["c2"]);

  const after = planUndo({ journal, kind: "after", changeId: "c1" });
  assert.deepEqual(after.entries.map((e) => e.changeId), ["c3", "c2"], "everything applied after c1, newest first");

  assert.equal(planUndo({ journal, kind: "one", changeId: "nope" }).reason, "That change is no longer in the journal.");
  assert.equal(planUndo({ journal, kind: "after", changeId: "c3" }).reason, "Nothing was applied after that change.");
  assert.equal(planUndo({ journal: [], kind: "all" }).reason, "Nothing has been applied in this session.");
  assert.equal(planUndo({ kind: "all" }).ok, false);
});

test("a chain with one link that cannot be reversed is refused whole, and the link is named", () => {
  const journal = [entry("c1"), entry("c2", { inverse: null }), entry("c3")];
  const plan = planUndo({ journal, kind: "all" });
  assert.equal(plan.ok, false);
  assert.deepEqual(plan.blocked.map((b) => b.changeId), ["c2"]);
  assert.deepEqual(plan.inverseChanges, [], "nothing is half-undone");
  assert.equal(plan.reason, "1 change cannot be undone (Write c2). Ask the assistant to redo the rest, or use the app's own undo.");
  assert.match(plan.reason, /^1 change cannot be undone/);
  // Two offenders read as plural, and the message lists at most three names.
  const plural = planUndo({ journal: [entry("c1", { inverse: null }), entry("c2", { inverse: null }), entry("c3", { inverse: null }), entry("c4", { inverse: null })], kind: "all" });
  assert.match(plural.reason, /^4 changes cannot be undone \(Write c1; Write c2; Write c3\)/);
});

// ────────────────────────────────────────────────────────────────── redo

test("redo re-applies what was undone, oldest first, and says what it cannot redo", () => {
  const reverted = [{ ...entry("c1"), reverted: true }, { ...entry("c2"), reverted: true }];
  const plan = planRedo({ journal: reverted, kind: "all" });
  assert.equal(plan.ok, true);
  assert.deepEqual(plan.entries.map((e) => e.changeId), ["c1", "c2"], "oldest first: a change may depend on the one before it");
  assert.deepEqual(plan.changes.map((c) => c.verb), ["excel.write_range", "excel.write_range"]);
  assert.equal(plan.changes[0].state, "approved");
  assert.equal(plan.changes[0].preview, "Write c1");

  assert.equal(planRedo({ journal: [entry("c1")] }).reason, "Nothing has been undone in this session.");
  assert.equal(planRedo({ journal: reverted, kind: "one", changeId: "nope" }).reason, "That change is not in the undone list.");
});

test("a change whose forward operation was not kept cannot be redone — a reopened session says so", () => {
  const stale = { ...entry("c1"), reverted: true, forward: null };
  const plan = planRedo({ journal: [stale], kind: "all" });
  assert.equal(plan.ok, false);
  assert.deepEqual(plan.blocked.map((b) => b.changeId), ["c1"]);
  assert.match(plan.reason, /cannot be redone/);
  assert.match(plan.reason, /cannot be redone after reopening the file/);
});

test("marking entries reverted and redone keeps the journal honest", () => {
  const journal = [entry("c1"), entry("c2")];
  const reverted = markReverted(journal, [journal[1]]);
  assert.equal(reverted[1].reverted, true);
  assert.equal(reverted[0].reverted, false);
  assert.equal(journal[1].reverted, false, "the original list is not mutated");
  const redone = markRedone(reverted, [reverted[1]]);
  assert.equal(redone[1].reverted, false);
});

test("what an undo plan tells a person, and what the journal looks like once stored", () => {
  assert.equal(describeUndo(planUndo({ journal: [entry("c1")] })), "Undo “Write c1”?", "one change is named, not counted");
  assert.match(describeUndo(planUndo({ journal: [entry("c1", { inverse: null })] })), /cannot be undone/);
  assert.equal(describeUndo(planUndo({ journal: [entry("c1"), entry("c2")] })), "Undo 2 changes, from “Write c2” back to “Write c1”?", "more than one is counted and bounded by its ends");
  assert.equal(describeUndo({ ok: false, reason: "Nothing has been applied in this session." }), "Nothing has been applied in this session.");

  const journal = Array.from({ length: 5 }, (_, i) => entry(`c${i}`, { inverse: { verb: "excel.write_range", args: { values: [[1]] } } }));
  const stored = journalForStorage(journal, 3);
  assert.equal(stored.length, 3, "a stored journal is capped");
  assert.deepEqual(stored.map((e) => e.changeId), ["c2", "c3", "c4"], "the newest are kept");
  for (const one of stored) {
    assert.equal(one.forward, undefined, "a grid is not written to storage");
    // The inverse *is* kept — undoing after a reopen has to work — but the forward change, which
    // carries the cell grids, is not.
    assert.deepEqual(one.inverse, { verb: "excel.write_range", args: { values: [[1]] } });
    assert.equal(typeof one.verb, "string");
  }
});

// ─────────────────────────────────────────────────────────── restoring a point

test("a restore point remembers the turn, the transcript and the changes it covers", () => {
  const point = makeRestorePoint({ id: "rp_1", turnIndex: 2, messages: [{ role: "user" }, { role: "assistant" }], applied: [applied("c1")], documentVersion: 4 });
  assert.equal(point.id, "rp_1");
  assert.equal(point.turnIndex, 2);
  assert.equal(point.messageCount, 2);
  assert.deepEqual(point.changeIds, ["c1"]);
  assert.equal(point.documentVersion, 4);
  const generated = makeRestorePoint({});
  assert.match(generated.id, /^rp_/);
  assert.equal(generated.messageCount, 0);
});

test("restoring plans the inverses of everything applied after the point, newest first", () => {
  const point = makeRestorePoint({ id: "rp_1", messages: [{ role: "user" }, { role: "assistant" }], applied: [applied("c1")], documentVersion: 2 });
  const plan = planRestore({ messages: [{}, {}, {}, {}], restorePoint: point, applied: [applied("c1"), applied("c2"), applied("c3")], currentVersion: 2 });
  assert.deepEqual(plan.undo.map((c) => c.args.values[0][0]), ["undo-c3", "undo-c2"], "everything after the point, newest first");
  assert.deepEqual(plan.irreversible, []);
  assert.equal(plan.messages.length, 2, "the transcript is truncated to the point");
  assert.equal(plan.stale, false, "the version matches the point");
  assert.equal(planRestore({ restorePoint: point, applied: [applied("c1")], currentVersion: 9 }).stale, true, "and a different version is stale");
  assert.equal(planRestore({ restorePoint: { ...point, documentVersion: null }, currentVersion: 9 }).stale, false);
  assert.throws(() => planRestore({}), /planRestore needs a restore point/);
  // A change with no inverse acts as an irreversible barrier: reversal stops there rather than crossing it.
  const partial = planRestore({ restorePoint: point, applied: [applied("c1"), applied("c2"), applied("c3", { inverse: null })] });
  assert.deepEqual(partial.undo, []);
  assert.deepEqual(partial.irreversible.map((c) => c.id), ["c3", "c2"]);
});

test("what a person is told before a rewind names what cannot be undone", () => {
  const point = makeRestorePoint({ id: "rp_1", applied: [applied("c1")] });
  assert.equal(describeRestore(planRestore({ restorePoint: point, applied: [applied("c1")] })), "Nothing has been applied since this point.");
  const plan = planRestore({ restorePoint: point, applied: [applied("c1"), applied("c2", { inverse: null }), applied("c3"), applied("c4")] });
  assert.equal(describeRestore(plan), "This will undo 2 changes and leave 1 that cannot be undone (Write c2).");
  const stalePlan = planRestore({ restorePoint: { ...point, documentVersion: 1 }, applied: [applied("c1"), applied("c2")], currentVersion: 7 });
  assert.match(describeRestore(stalePlan), /The document has changed since; the diff will be recomputed\.$/);
  assert.equal(describeRestore(planRestore({ restorePoint: point, applied: [applied("c1"), applied("c2")] })), "This will undo 1 change.");
});

test("the flow applies the inverses through the adapter, and refuses when the document moved outside", async () => {
  const point = makeRestorePoint({ id: "rp_1", messages: [{ role: "user" }, { role: "assistant" }], applied: [entry("c1")], documentVersion: 3 });
  const journal = [entry("c1"), entry("c2")];

  // A version that moved because of our own later turns is not a reason to refuse.
  const adapter = fakeAdapter({ version: 5 });
  const done = await restoreToPoint({ adapter, journal, messages: [{}, {}, {}], point });
  assert.equal(done.ok, true);
  assert.ok(done.applied >= 1, "the inverse ran");
  assert.match(done.message, /^Rewound \d+ change\(s\)/);
  assert.equal(done.messages.length, 2);
  assert.equal(adapter.ran.length > 0, true, "the inverse ran through the adapter");


  // A change that came from outside our history makes the inverses unsafe.
  const external = await restoreToPoint({ adapter: fakeAdapter({ version: 5 }), journal, messages: [], point, externalChange: true });
  assert.equal(external.ok, false);
  assert.match(external.message, /changed outside this session since that point/);
  assert.match(external.message, /nothing was touched/);

  // Nothing to undo, and nothing that cannot be undone: already there.
  const atPoint = makeRestorePoint({ id: "rp_2", messages: [], applied: [applied("c1")], documentVersion: 3 });
  const already = await restoreToPoint({ adapter, journal: [entry("c1")], messages: [], point: atPoint });
  assert.equal(already.ok, true);
  assert.equal(already.applied, 0);
  assert.equal(already.message, "Already at that point.");

  // Nothing that can be undone: refused, with the count.
  const onlyIrreversible = await restoreToPoint({ adapter, journal: [entry("c2", { inverse: null })], messages: [], point });
  assert.equal(onlyIrreversible.ok, false);
  assert.match(onlyIrreversible.message, /^Nothing can be rewound: 1 change\(s\) since that point cannot be undone\./);

  // The adapter refuses one of them: the flow reports how many did and did not reverse.
  const failing = await restoreToPoint({ adapter: fakeAdapter({ fail: true }), journal, messages: [], point });
  assert.equal(failing.ok, false);
  assert.match(failing.message, /Rewound 0 change\(s\); \d+ could not be reversed\./);

  await assert.rejects(() => restoreToPoint({ journal, messages: [], point }), /restoreToPoint needs an adapter/);
});
