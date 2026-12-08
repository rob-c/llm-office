// Rewinding a conversation and the document together.
//
// A restore point records the turn it belongs to and the ids of the changes applied up to
// that moment. Restoring truncates the transcript, then inverts every change applied after
// the point in reverse order — and tells the user exactly which ones cannot be undone
// rather than pretending the rewind was complete.

import assert from "node:assert/strict";
import test from "node:test";
import { describeRestore, makeRestorePoint, planRestore } from "../src/core/restore.js";

const messages = [{ role: "user", content: "one" }, { role: "assistant", content: "two" }, { role: "user", content: "three" }];
const point = { id: "rp_1", turnIndex: 1, messageCount: 2, changeIds: ["c1"], documentVersion: 3 };
const applied = [
  { id: "c1", verb: "excel.write_range", preview: "Write B2", inverse: { verb: "excel.write_range", args: { restore: 1 } } },
  { id: "c2", verb: "excel.clear_range", preview: "Clear D2", risk: "destructive" },
  { id: "c3", verb: "excel.write_range", preview: "Write C2", inverse: { verb: "excel.write_range", args: { restore: 2 } } },
];

test("a rewind needs a restore point, and says so", () => {
  assert.throws(() => planRestore({ messages }), /needs a restore point/);
});

test("the transcript is truncated to where the point was taken", () => {
  const plan = planRestore({ messages, restorePoint: point, applied });
  assert.equal(plan.messages.length, 2);
  assert.equal(plan.messages.at(-1).content, "two");
});

test("changes already in the point are not reversed", () => {
  const plan = planRestore({ messages, restorePoint: point, applied });
  assert.equal(plan.undo.some((u) => u.args?.restore === 1), false);
});

test("changes applied after the point are reversed, newest first", () => {
  const plan = planRestore({ messages, restorePoint: point, applied });
  assert.deepEqual(plan.undo.map((u) => u.args.restore), [2]);
});

test("a change with no inverse is reported as irreversible, not skipped silently", () => {
  const plan = planRestore({ messages, restorePoint: point, applied });
  assert.deepEqual(plan.irreversible.map((c) => c.id), ["c2"]);
});

test("an irreversible change keeps its preview and its risk for the sentence", () => {
  const [lost] = planRestore({ messages, restorePoint: point, applied }).irreversible;
  assert.equal(lost.preview, "Clear D2");
  assert.equal(lost.risk, "destructive");
});

test("a document version that does not match makes the plan stale", () => {
  assert.equal(planRestore({ messages, restorePoint: point, applied, currentVersion: 9 }).stale, true);
  assert.equal(planRestore({ messages, restorePoint: point, applied, currentVersion: 3 }).stale, false);
});

test("a version we cannot compare is not treated as a change", () => {
  assert.equal(planRestore({ messages, restorePoint: point, applied, currentVersion: null }).stale, false);
  assert.equal(planRestore({ messages, restorePoint: { ...point, documentVersion: null }, applied, currentVersion: 9 }).stale, false);
});

test("nothing applied since the point is an empty plan, not an error", () => {
  const plan = planRestore({ messages, restorePoint: { ...point, messageCount: null }, applied: applied.slice(0, 1) });
  assert.deepEqual(plan.undo, []);
  assert.deepEqual(plan.irreversible, []);
  assert.equal(plan.messages.length, messages.length, "a point with no count keeps the whole transcript");
});

test("a restore point records this conversation as it stands", () => {
  const made = makeRestorePoint({ messages, applied, documentVersion: 7, turnIndex: 4 });
  assert.equal(made.turnIndex, 4);
  assert.equal(made.messageCount, 3);
  assert.deepEqual(made.changeIds, ["c1", "c2", "c3"]);
  assert.equal(made.documentVersion, 7);
  assert.match(made.id, /^rp_/);
  assert.ok(made.at);
});

test("a restore point can be given an id", () => {
  assert.equal(makeRestorePoint({ id: "named" }).id, "named");
});

test("a point taken now can be planned against later without contradiction", () => {
  const made = makeRestorePoint({ messages, applied: applied.slice(0, 1), documentVersion: 3 });
  const plan = planRestore({ messages, restorePoint: made, applied, currentVersion: 3 });
  assert.equal(plan.stale, false);
  assert.equal(plan.undo.length, 1);
});

test("the sentence counts the changes that will be undone", () => {
  assert.equal(
    describeRestore(planRestore({ messages, restorePoint: point, applied: [applied[0], applied[2]] })),
    "This will undo 1 change.",
  );
});

test("the sentence names what cannot be undone, because silence there is a lie", () => {
  const sentence = describeRestore(planRestore({ messages, restorePoint: point, applied }));
  assert.match(sentence, /leave 1 that cannot be undone \(Clear D2\)/);
});

test("both halves are joined into one sentence", () => {
  const sentence = describeRestore(
    planRestore({
      messages,
      restorePoint: point,
      applied: [applied[0], { id: "c4", verb: "excel.clear_range", preview: "Clear E2" }, applied[2]],
    }),
  );
  assert.match(sentence, /^This will undo 1 change and leave 1 that cannot be undone \(Clear E2\)\.$/);
});

test("a stale plan warns that the diff will be recomputed", () => {
  const sentence = describeRestore(planRestore({ messages, restorePoint: point, applied, currentVersion: 9 }));
  assert.match(sentence, /The document has changed since; the diff will be recomputed\.$/);
});

test("a point with nothing after it says so, rather than offering a rewind", () => {
  assert.equal(describeRestore({ undo: [], irreversible: [], stale: false }), "Nothing has been applied since this point.");
});
