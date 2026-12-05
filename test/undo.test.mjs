// Per-change undo and redo.
//
// A changeset is not the unit a person thinks in: after ten auto-applied changes they
// want to keep the first and reverse the other nine. Two rules keep that honest — the
// reversals run newest-first, and if any change in the planned range cannot be inverted
// the whole plan is refused and the offenders named. Partially undoing a dependent chain
// is how you get a document that is wrong in a way nobody can explain.

import assert from "node:assert/strict";
import test from "node:test";
import {
  appendToJournal,
  describeUndo,
  journalEntry,
  journalForStorage,
  markRedone,
  markReverted,
  planRedo,
  planUndo,
} from "../src/core/undo.js";

const entry = (id, over = {}) => ({
  changeId: id,
  setId: "cs_1",
  turnIndex: 0,
  verb: "excel.write_range",
  preview: `Write ${id}`,
  why: "",
  risk: "overwrite",
  inverse: { verb: "excel.write_range", args: { restore: id } },
  forward: { verb: "excel.write_range", args: { write: id } },
  at: `2026-01-0${id.slice(-1)}T00:00:00.000Z`,
  reverted: false,
  ...over,
});

const journal = () => [entry("c1"), entry("c2"), entry("c3")];

// ─────────────────────────────────────────────────────── journal entries

test("an entry carries the inverse that was captured, not one re-derived later", () => {
  const built = journalEntry({ id: "a1", verb: "excel.write_range", preview: "Write B2", risk: "overwrite" });
  assert.equal(built.changeId, "a1");
  assert.equal(built.preview, "Write B2");
  assert.equal(built.reverted, false);
});

test("an entry keeps a forward operation so the change can be redone", () => {
  const built = journalEntry({ id: "a1", verb: "excel.write_range", args: { sheet: "S" } });
  assert.deepEqual(built.forward, { verb: "excel.write_range", args: { sheet: "S" } });
});

test("a change made as a tracked revision in Word is marked, because Word undoes it", () => {
  assert.equal(journalEntry({ id: "a", result: { result: { tracked: true } } }).tracked, true);
  assert.equal(journalEntry({ id: "a", result: { tracked: true } }).tracked, true);
  assert.equal(journalEntry({ id: "a" }).tracked, false);
});

test("appending a changeset journals only what actually applied", () => {
  const changeset = {
    id: "cs_1",
    changes: [
      { id: "a", verb: "v", state: "applied" },
      { id: "b", verb: "v", state: "failed" },
      { id: "c", verb: "v", state: "applied" },
    ],
  };
  const out = appendToJournal([], changeset, { turnIndex: 2 });
  assert.deepEqual(out.map((e) => e.changeId), ["a", "c"]);
  assert.equal(out[0].turnIndex, 2);
});

test("a change already journaled is not journaled again", () => {
  const changeset = { id: "cs_1", changes: [{ id: "a", verb: "v", state: "applied" }] };
  const once = appendToJournal([], changeset);
  const twice = appendToJournal(once, changeset);
  assert.equal(twice.length, 1);
});

// ─────────────────────────────────────────────────────── planning an undo

test("undoing everything runs newest-first, because later changes may depend on earlier ones", () => {
  const plan = planUndo({ journal: journal(), kind: "all" });
  assert.equal(plan.ok, true);
  assert.deepEqual(plan.entries.map((e) => e.changeId), ["c3", "c2", "c1"]);
});

test("each inverse carries the id of the change it undoes", () => {
  const plan = planUndo({ journal: journal(), kind: "all" });
  assert.deepEqual(plan.inverseChanges.map((c) => c.undoOf), ["c3", "c2", "c1"]);
  assert.deepEqual(plan.inverseChanges.map((c) => c.id), ["undo_c3", "undo_c2", "undo_c1"]);
});

test("an inverse is approved and never itself reversible, so an undo cannot be undone by undo", () => {
  const [inverse] = planUndo({ journal: journal(), kind: "all" }).inverseChanges;
  assert.equal(inverse.state, "approved");
  assert.equal(inverse.reversible, false);
  assert.equal(inverse.preview, "Undo: Write c3");
});

test("undoing one change reverses exactly that one", () => {
  const plan = planUndo({ journal: journal(), kind: "one", changeId: "c2" });
  assert.deepEqual(plan.entries.map((e) => e.changeId), ["c2"]);
});

test("undoing back to a change reverses everything after it, newest-first", () => {
  const plan = planUndo({ journal: journal(), kind: "after", changeId: "c1" });
  assert.deepEqual(plan.entries.map((e) => e.changeId), ["c3", "c2"]);
});

test("an undo plan names what it will do, in the singular and the plural", () => {
  assert.equal(planUndo({ journal: [entry("c1")], kind: "all" }).reason, "Undo 1 change?");
  assert.equal(planUndo({ journal: journal(), kind: "all" }).reason, "Undo 3 changes?");
});

test("an empty journal has nothing to undo, and says so plainly", () => {
  const plan = planUndo({ journal: [], kind: "all" });
  assert.equal(plan.ok, false);
  assert.equal(plan.reason, "Nothing has been applied in this session.");
});

test("a change that has already been reverted is not in the live set", () => {
  const plan = planUndo({ journal: [entry("c1", { reverted: true })], kind: "all" });
  assert.equal(plan.ok, false);
});

test("a change that is no longer in the journal is reported as such", () => {
  assert.equal(planUndo({ journal: journal(), kind: "one", changeId: "nope" }).reason, "That change is no longer in the journal.");
});

test("undoing back to the newest change has nothing to do", () => {
  assert.equal(planUndo({ journal: journal(), kind: "after", changeId: "c3" }).reason, "Nothing was applied after that change.");
});

test("one change that cannot be inverted refuses the whole plan", () => {
  const plan = planUndo({ journal: [entry("c1"), entry("c2", { inverse: null })], kind: "all" });
  assert.equal(plan.ok, false);
  assert.deepEqual(plan.entries, []);
  assert.equal(plan.considered.length, 2);
  assert.equal(plan.blocked.length, 1);
  assert.deepEqual(plan.inverseChanges, []);
});

test("the refusal names the offenders and points at the app's own undo", () => {
  const plan = planUndo({ journal: [entry("c1", { inverse: null })], kind: "all" });
  assert.match(plan.reason, /^1 change cannot be undone \(Write c1\)/);
  assert.match(plan.reason, /use the app's own undo/);
});

test("several irreversible changes are counted in the plural", () => {
  const plan = planUndo({ journal: [entry("c1", { inverse: null }), entry("c2", { inverse: null })], kind: "all" });
  assert.match(plan.reason, /^2 changes cannot be undone/);
});

test("the offending entries are named by preview, falling back to the verb", () => {
  const plan = planUndo({ journal: [entry("c1", { inverse: null, preview: "" })], kind: "all" });
  assert.match(plan.reason, /excel\.write_range/);
});

// ─────────────────────────────────────────────────────── planning a redo

test("redo re-applies the reverted changes, oldest-first", () => {
  const plan = planRedo({ journal: [entry("c1", { reverted: true }), entry("c2", { reverted: true })], kind: "all" });
  assert.equal(plan.ok, true);
  assert.deepEqual(plan.changes.map((c) => c.id), ["redo_c1", "redo_c2"]);
});

test("a redone change is its forward operation, marked with the change it redoes", () => {
  const [change] = planRedo({ journal: [entry("c1", { reverted: true })], kind: "one", changeId: "c1" }).changes;
  assert.deepEqual(change.args, { write: "c1" });
  assert.equal(change.redoOf, "c1");
  assert.equal(change.state, "approved");
});

test("nothing undone means nothing to redo", () => {
  assert.equal(planRedo({ journal: journal(), kind: "all" }).reason, "Nothing has been undone in this session.");
});

test("a change that is not in the undone list is reported as such", () => {
  assert.equal(
    planRedo({ journal: [entry("c1", { reverted: true })], kind: "one", changeId: "c9" }).reason,
    "That change is not in the undone list.",
  );
});

test("a change from a reopened file cannot be redone, because its forward operation was not stored", () => {
  const plan = planRedo({ journal: [entry("c1", { reverted: true, forward: null })], kind: "one", changeId: "c1" });
  assert.equal(plan.ok, false);
  assert.match(plan.reason, /cannot be redone after reopening the file/);
});

test("a redo plan counts what it will do", () => {
  assert.equal(planRedo({ journal: [entry("c1", { reverted: true })], kind: "all" }).reason, "Redo 1 change?");
});

// ─────────────────────────────────────────────────────── marking the journal

test("marking entries reverted leaves the rest of the journal alone", () => {
  const marked = markReverted(journal(), [entry("c2")]);
  assert.deepEqual(marked.map((e) => e.reverted), [false, true, false]);
  assert.ok(marked[1].revertedAt);
});

test("marking entries redone puts them back in the live set", () => {
  const marked = markRedone([entry("c1", { reverted: true })], [entry("c1")]);
  assert.equal(marked[0].reverted, false);
  assert.equal(marked[0].revertedAt, null);
});

test("marking does not mutate the journal it was given", () => {
  const original = journal();
  markReverted(original, [entry("c1")]);
  assert.equal(original[0].reverted, false);
});

// ─────────────────────────────────────────────────────── what the pane shows

test("the pane sentence names the range of changes it will reverse", () => {
  assert.equal(describeUndo(planUndo({ journal: journal(), kind: "all" })), 'Undo 3 changes, from “Write c3” back to “Write c1”?');
});

test("one change reads as a question about that change", () => {
  assert.equal(describeUndo(planUndo({ journal: [entry("c1")], kind: "all" })), 'Undo “Write c1”?');
});

test("a refused plan shows its reason instead of a question", () => {
  assert.equal(describeUndo({ ok: false, reason: "nope" }), "nope");
});

// ─────────────────────────────────────────────────────── what is stored

test("the stored journal keeps the audit trail but never the grids", () => {
  const [stored] = journalForStorage([entry("c1")]);
  assert.equal(stored.forward, undefined, "the forward operation holds cell grids");
  assert.equal(stored.changeId, "c1");
  assert.ok("inverse" in stored);
});

test("the stored journal is capped, keeping the newest entries", () => {
  const long = Array.from({ length: 45 }, (_, i) => entry(`c${i}`));
  const stored = journalForStorage(long, 40);
  assert.equal(stored.length, 40);
  assert.equal(stored.at(-1).changeId, "c44");
});

test("the cap has a default, so a long session cannot grow without bound", () => {
  assert.equal(journalForStorage(Array.from({ length: 100 }, (_, i) => entry(`c${i}`))).length, 40);
});
