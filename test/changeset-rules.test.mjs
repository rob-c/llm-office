// The changeset: the gate between a model's proposal and the document.
//
// Four rules decide everything here, and each is a rule rather than a behaviour:
//   · a change's position in the queue is its phase — structural first, deletions last — but a
//     change may never overtake one on the *same* cells, or "clear B2 then write B2" becomes
//     "write then clear";
//   · a dependency is pulled ahead of its dependant, and a dependant whose dependency failed is
//     skipped rather than run against a document in an unknown state;
//   · a wrong document or a read-only one stops the whole set (a bad address does not);
//   · the audit trail records that a change was made and how big it was, never what was written.

import assert from "node:assert/strict";
import test from "node:test";

// The catalogue registers every host's verbs by a side effect of importing it: without this,
// VERBS is empty and the runner refuses every verb as unknown.
import "../src/core/catalogue.js";
import { Changeset, applyChangeset, cellCount, createActionRunner, executeOne, previewForModel, safeArgs } from "../src/core/changeset.js";
import { CODES, HostError } from "../src/core/errors.js";
import { RISK } from "../src/core/verbs.js";

/** An adapter whose every verb succeeds, recording what it was asked to do. */
function fakeAdapter({ version = 3, fail = null, inverse = null } = {}) {
  const ran = [];
  const captured = [];
  return {
    kind: "excel",
    ran,
    captured,
    version: () => version,
    withLock: (fn) => fn(),
    probeAdditive: async () => ({ empty: true }),
    captureInverse: async (change) => {
      captured.push(change.verb);
      return inverse;
    },
    // completeInverse is synchronous, as every adapter's is: executeOne takes its return value
    // as the inverse without awaiting it.
    completeInverse: (change) => inverse ?? undefined,
    execute: async ({ verb, args }) => {
      ran.push({ verb, args });
      const failure = fail?.(verb, args);
      if (failure) throw failure;
      return { ok: true, verb };
    },
  };
}

const change = (over = {}) => ({ verb: "excel.write_range", args: { address: "A1", values: [[1]] }, risk: RISK.OVERWRITE, state: "approved", ...over });

// ────────────────────────────────────────────────────────────── the changeset

test("a change is recorded with every field a review card needs, and sensible defaults", () => {
  const set = new Changeset({ sessionId: "s1", turnIndex: 2, documentVersion: 7 });
  assert.match(set.id, /^cs_/);
  assert.equal(set.sessionId, "s1");
  assert.equal(set.turnIndex, 2);
  assert.equal(set.documentVersion, 7);
  assert.equal(set.isEmpty(), true);
  assert.match(set.createdAt, /^\d{4}-\d{2}-\d{2}T/);

  const one = set.add({ verb: "excel.write_range", args: { address: "A1" }, why: "x".repeat(300), risk: RISK.OVERWRITE });
  assert.match(one.id, /^a_/);
  assert.deepEqual(one.args, { address: "A1" });
  assert.equal(one.why.length, 200, "the reason is cut to 200 characters");
  assert.equal(one.requires, null);
  assert.equal(one.reversible, false);
  assert.equal(one.state, "proposed", "a new change waits for a person");
  assert.deepEqual(one.dependsOn, []);
  assert.equal(one.inverse, null);
  assert.equal(one.result, null);
  assert.equal(one.error, null);
});

test("what is pending, reviewable, approved, applied and failed is what their names say", () => {
  const set = new Changeset();
  const a = set.add(change({ id: "a1", state: "proposed" }));
  const b = set.add(change({ id: "b1", state: "approved" }));
  const c = set.add(change({ id: "c1", state: "applied" }));
  const d = set.add(change({ id: "d1", state: "failed" }));
  assert.deepEqual(set.pending.map((x) => x.id), ["a1"]);
  assert.deepEqual(set.reviewable.map((x) => x.id).sort(), ["a1", "b1"]);
  assert.deepEqual(set.approved.map((x) => x.id), ["b1"]);
  assert.deepEqual(set.applied.map((x) => x.id), ["c1"]);
  assert.deepEqual(set.failed.map((x) => x.id), ["d1"]);
  assert.equal(set.isEmpty(), false);

  // Approving, and discarding, move only what is still waiting.
  set.approveAll();
  assert.deepEqual(set.approved.map((x) => x.id).sort(), ["a1", "b1"]);
  set.add(change({ id: "e1", state: "proposed" }));
  set.approve("e1");
  assert.equal(set.changes.find((x) => x.id === "e1").state, "approved");
  assert.equal(set.approve("nope"), undefined, "approving something that is not there is not an error");
  set.discard();
  assert.deepEqual([a, b, c, d].map((x) => x.state), ["approved", "approved", "applied", "failed"], "nothing approved or applied is discarded");
});

test("the preview is what the review card shows, with the reason when there is one", () => {
  const set = new Changeset();
  assert.equal(set.preview(), "No pending changes.");
  set.add(change({ id: "a1", preview: "Write A1", why: "because" }));
  set.add(change({ id: "b1", preview: "Clear B2" }));
  assert.equal(set.preview(), "1. Write A1 — because\n2. Clear B2");
  assert.deepEqual(set.previewItems()[0], {
    id: "a1",
    verb: "excel.write_range",
    title: "Write A1",
    why: "because",
    risk: RISK.OVERWRITE,
    reversible: false,
    state: "approved",
    anchor: null,
  });
  assert.deepEqual(previewForModel(null), { text: "No pending changes." });
  assert.deepEqual(previewForModel(new Changeset()), { text: "No pending changes." });
  const model = previewForModel(set);
  assert.equal(model.count, 2);
  assert.equal(model.pending, 0, "both were approved on the way in");
  assert.deepEqual(model.risks, [RISK.OVERWRITE, RISK.OVERWRITE]);
});

test("the inverse of a changeset reverses what can be reversed and reports what cannot", () => {
  const set = new Changeset();
  // add() starts every change with a null inverse: the adapter captures it at apply time.
  const a1 = set.add(change({ id: "a1", state: "applied" }));
  const b1 = set.add(change({ id: "b1", state: "applied" }));
  set.add(change({ id: "c1", state: "applied" }));
  a1.inverse = { verb: "excel.write_range", args: { address: "A1", values: [["old"]] } };
  b1.inverse = { verb: "excel.clear_range", args: { address: "B2" } };
  const { changes, irreversible } = set.inverse();
  assert.deepEqual(changes.map((c) => c.verb), ["excel.clear_range", "excel.write_range"], "newest first");
  assert.deepEqual(irreversible.map((c) => c.id), ["c1"]);
});

// ────────────────────────────────────────────────────────────────── ordering

test("structural changes go first, deletions last, and insertion order breaks ties", () => {
  const set = new Changeset();
  set.add(change({ id: "del", verb: "excel.delete_rows", args: { sheet: "S", address: "10:10" }, risk: RISK.DESTRUCTIVE }));
  set.add(change({ id: "write", verb: "excel.write_range", args: { sheet: "S", address: "B2" }, risk: RISK.OVERWRITE }));
  set.add(change({ id: "add", verb: "excel.add_sheet", args: { name: "New" }, risk: RISK.STRUCTURAL }));
  assert.deepEqual(set.ordered().map((c) => c.id), ["add", "write", "del"]);
});

test("a change may not overtake another on the same cells, or a clear wipes the write", () => {
  const set = new Changeset();
  // Both target S!A1: the clear is destructive (phase last) and the write is an overwrite, so
  // phase ordering alone would apply the write and then clear it.
  set.add(change({ id: "clear", verb: "excel.clear_range", args: { sheet: "S", address: "A1" }, risk: RISK.DESTRUCTIVE }));
  set.add(change({ id: "write", verb: "excel.write_range", args: { sheet: "S", address: "A1" }, risk: RISK.OVERWRITE }));
  assert.deepEqual(set.ordered().map((c) => c.id), ["clear", "write"], "the same anchor keeps insertion order");
});

test("a dependency is pulled ahead of the change that needs it", () => {
  const set = new Changeset();
  set.add(change({ id: "second", verb: "excel.write_range", args: { sheet: "S", address: "B2" }, dependsOn: ["first"] }));
  set.add(change({ id: "first", verb: "excel.add_sheet", args: { name: "S2" }, risk: RISK.STRUCTURAL }));
  const order = set.ordered().map((c) => c.id);
  assert.ok(order.indexOf("first") < order.indexOf("second"), `dependency first: ${order.join(",")}`);
  // A dependency that is not in the set is ignored rather than crashing.
  set.add(change({ id: "third", dependsOn: ["missing"], args: { sheet: "S", address: "C3" } }));
  assert.ok(set.ordered().some((c) => c.id === "third"));
  // Only approved changes are ordered: a proposed one is not in the queue at all.
  set.add(change({ id: "later", state: "proposed" }));
  assert.equal(set.ordered().some((c) => c.id === "later"), false);
});

// ────────────────────────────────────────────────────────── running a change

test("a change that runs captures its inverse first, and becomes applied", async () => {
  const adapter = fakeAdapter({ inverse: { verb: "excel.write_range", args: { values: [["old"]] } } });
  const events = [];
  const one = await executeOne(adapter, change({ reversible: true }), { onEvent: (event) => events.push(event.type) });
  assert.equal(one.state, "applied");
  assert.deepEqual(one.inverse, { verb: "excel.write_range", args: { values: [["old"]] } }, "the inverse the adapter captured");
  assert.ok(events.includes("applied"), `events: ${events.join(",")}`);
  assert.deepEqual(adapter.captured, ["excel.write_range"], "the before-state is captured, not re-derived");
});

test("a change that fails carries a code, and says whether trying again could help", async () => {
  const adapter = fakeAdapter({ fail: () => new HostError(CODES.BOUNDS, "past the end", { retryable: true }) });
  const events = [];
  const one = await executeOne(adapter, change(), { onEvent: (event) => events.push(event.type) });
  assert.equal(one.state, "failed");
  assert.deepEqual(one.error, { code: CODES.BOUNDS, message: "past the end", retryable: true });
  assert.deepEqual(events, ["failed"]);

  // Something that is not a HostError is wrapped, so the caller always gets a code.
  const odd = await executeOne(fakeAdapter({ fail: () => new Error("boom") }), change());
  assert.equal(odd.error.code, CODES.API);
});

test("a changeset is applied in order, and a failure is reported change by change", async () => {
  const adapter = fakeAdapter({ fail: (verb) => (verb === "excel.clear_range" ? new HostError(CODES.BOUNDS, "no") : null) });
  const set = new Changeset({ documentVersion: 3 });
  set.add(change({ id: "w", verb: "excel.write_range", args: { address: "A1" }, risk: RISK.OVERWRITE }));
  set.add(change({ id: "c", verb: "excel.clear_range", args: { address: "B2" }, risk: RISK.DESTRUCTIVE }));
  const result = await applyChangeset(adapter, set);
  assert.deepEqual(result.applied.map((x) => x.id), ["w"]);
  assert.deepEqual(result.failed.map((x) => x.id), ["c"]);
  assert.equal(result.stale, false);
  assert.deepEqual(adapter.ran.map((r) => r.verb), ["excel.write_range", "excel.clear_range"]);
});

test("a document that moved since the review is stale, and nothing is touched", async () => {
  const adapter = fakeAdapter({ version: 9 });
  const set = new Changeset({ documentVersion: 3 });
  set.add(change({ id: "w" }));
  const result = await applyChangeset(adapter, set);
  assert.equal(result.stale, true);
  assert.deepEqual(result.applied, []);
  assert.deepEqual(adapter.ran, [], "a stale review applies nothing at all");
});

test("a wrong or read-only document stops the set; a bad address does not", async () => {
  // MISMATCH halts: everything after it is skipped rather than run against the wrong document.
  const halting = fakeAdapter({ fail: (verb) => (verb === "excel.write_range" ? new HostError(CODES.MISMATCH, "wrong document") : null) });
  const set = new Changeset({ documentVersion: 3 });
  set.add(change({ id: "a", risk: RISK.OVERWRITE }));
  set.add(change({ id: "b", risk: RISK.OVERWRITE, args: { address: "B2" } }));
  const stopped = await applyChangeset(halting, set);
  assert.deepEqual(stopped.failed.map((x) => x.id), ["a"]);
  assert.deepEqual(stopped.skipped.map((x) => x.id), ["b"]);

  // A dependant whose dependency failed is skipped, and the one after it still runs.
  const partial = fakeAdapter({ fail: (verb, args) => (args.address === "A1" ? new HostError(CODES.BOUNDS, "no") : null) });
  const second = new Changeset({ documentVersion: 3 });
  second.add(change({ id: "a", risk: RISK.OVERWRITE, args: { address: "A1" } }));
  second.add(change({ id: "b", risk: RISK.OVERWRITE, args: { address: "B2" }, dependsOn: ["a"] }));
  second.add(change({ id: "c", risk: RISK.OVERWRITE, args: { address: "C3" } }));
  const outcome = await applyChangeset(partial, second);
  assert.deepEqual(outcome.failed.map((x) => x.id), ["a"]);
  assert.deepEqual(outcome.skipped.map((x) => x.id), ["b"], "a dependant of a failure is skipped");
  assert.deepEqual(outcome.applied.map((x) => x.id), ["c"]);
});

// ─────────────────────────────────────────────────── the audit trail's shapes

test("how big a write is, counted from whatever the model called the matrix", () => {
  assert.equal(cellCount({ values: [[1, 2], [3, 4]] }), 4);
  assert.equal(cellCount({ formulas: [["=A1"]] }), 1);
  assert.equal(cellCount({ cells: [[1], [2], [3]] }), 3);
  assert.equal(cellCount({ values: [1, 2] }), 2, "a flat row is cells too");
  assert.equal(cellCount({}), 0);
  assert.equal(cellCount(), 0);
});

test("the audit trail records that a change was made and how big, never what was written", () => {
  assert.deepEqual(safeArgs("excel.write_range", { sheet: "Sales", address: "A1", values: [[1, 2], [3, 4]] }), {
    sheet: "Sales",
    address: "A1",
    values: "[2 rows]",
  });
  assert.match(safeArgs("word.insert_text", { text: "a paragraph of somebody's draft" }).text, /^\[\d+ chars\]$/, "a body of text is recorded as its size");
  assert.deepEqual(safeArgs("excel.write_range", { values: [1, 2] }), { values: "[2 rows]" });
  assert.deepEqual(safeArgs("ppt.add_slide", { bullets: ["a", "b", "c"] }), { bullets: "[3 items]" });
  assert.deepEqual(safeArgs("excel.read_range", { address: "A1" }), { address: "A1" });
  // A long non-content argument is truncated rather than dropped.
  const long = safeArgs("excel.named_range", { name: "n".repeat(300) });
  assert.equal(long.name.length, 201);
  assert.match(long.name, /…$/);
  assert.deepEqual(safeArgs("x", {}), {});
  assert.deepEqual(safeArgs("x", undefined), {});
});

// ───────────────────────────────────────────────────────── the runner's gate

test("the runner refuses another host's verb, and an unknown one, before anything else", async () => {
  const runner = createActionRunner({ adapter: fakeAdapter(), changeset: new Changeset(), mode: "review" });
  await assert.rejects(() => runner.run("word.insert_text", { text: "x" }), (error) => {
    assert.equal(error.code, CODES.UNSUPPORTED);
    assert.match(error.message, /is not available in excel/);
    return true;
  });
  await assert.rejects(() => runner.run("nonsense.verb", {}), (error) => {
    assert.equal(error.code, CODES.UNSUPPORTED);
    assert.match(error.message, /unknown tool/);
    return true;
  });
  assert.throws(() => createActionRunner({ changeset: new Changeset() }), /needs an adapter/);
});

test("a write over the tenant's cell limit is refused whole, with the number", async () => {
  const adapter = fakeAdapter();
  const runner = createActionRunner({ adapter, changeset: new Changeset(), mode: "yolo", tenantPolicy: { maxCellsPerWrite: 2 } });
  await assert.rejects(() => runner.run("excel.write_range", { address: "A1", values: [[1, 2, 3]] }), (error) => {
    assert.equal(error.code, CODES.TOO_LARGE);
    assert.match(error.message, /would write 3 cells; the limit here is 2 per write/);
    return true;
  });
  assert.deepEqual(adapter.ran, [], "the whole write is refused rather than truncated");
});

test("a read runs at once, is audited, and a change waits in the changeset", async () => {
  const adapter = fakeAdapter();
  const set = new Changeset();
  const audit = [];
  const runner = createActionRunner({ adapter, changeset: set, mode: "review", audit: (entry) => audit.push(entry) });
  await runner.run("excel.read_range", { address: "A1" });
  assert.equal(set.isEmpty(), true, "a read is not a change");

  const write = await runner.run("excel.write_range", { address: "A1", values: [[1]] });
  assert.equal(set.pending.length, 1, "in review mode the write waits");
  assert.ok(write);
  assert.ok(audit.some((entry) => entry.kind === "policy" && entry.decision === "ask" && entry.approval === "pending-user"));
});
