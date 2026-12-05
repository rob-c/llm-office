// What the audit trail is allowed to remember.
//
// The log records that a change was made, how big it was, and who allowed it — never what was
// written. A paragraph of somebody's draft used to go into the log 200 characters at a time, so
// every argument whose value *is* document content is now described rather than copied. One test
// per argument name: a new content argument that forgets this is how it happened last time.

import assert from "node:assert/strict";
import test from "node:test";
import "../src/core/catalogue.js";
import { Changeset, MAX_SLIDES_PER_TURN, createActionRunner, previewForModel, safeArgs } from "../src/core/changeset.js";

// ─────────────────────────────────────────────────────── the content arguments

/** Every argument whose value is document content, with a value a person wrote. */
const CONTENT = {
  values: [["Region", "Sales"], ["North", 100]],
  formulas: [["=A1+1"]],
  cells: [["a", "b"]],
  code: "return 1;",
  text: "A sentence from somebody's draft.",
  paragraphs: ["one", "two"],
  items: ["a bullet"],
  bullets: ["a point"],
  header: "Confidential",
  footer: "Page 1",
  notes: "note text",
  base64: "iVBORw0KGgo=",
  ooxml: "<w:p><w:r><w:t>hi</w:t></w:r></w:p>",
  xml: "<x/>",
  replace: "the replacement words",
  query: "north",
  series: [{ name: "Sales", values: [1, 2] }],
  categories: ["Q1", "Q2"],
  per_section: ["intro", "body"],
  title: "A title a person typed",
};

for (const [key, value] of Object.entries(CONTENT)) {
  test(`the audit trail records that ${key} was sent, and not what it was`, () => {
    const logged = safeArgs("excel.write_range", { sheet: "S", [key]: value });
    const described = logged[key];
    assert.equal(typeof described, "string", `${key} should be described`);
    assert.match(described, /^\[.*\]$/, `${key} should be a bracketed size`);
    assert.equal(described.includes("draft"), false, key);
    assert.equal(described.includes("Confidential"), false, key);
    assert.equal(logged.sheet, "S", "the harmless arguments are kept as they were");
  });
}

test("a rows matrix is described in rows, because that is the number that matters", () => {
  assert.equal(safeArgs("excel.write_range", { values: [[1], [2], [3]] }).values, "[3 rows]");
});

test("a text argument is described in characters", () => {
  assert.equal(safeArgs("v", { text: "abcdef" }).text, "[6 chars]");
});

test("a paragraph list is described in items, not rows, because it is not a grid", () => {
  assert.equal(safeArgs("v", { paragraphs: ["a", "b"] }).paragraphs, "[2 items]");
});

// ─────────────────────────────────────────────────────── everything else

test("an argument that is not content is kept, unless it is absurdly long", () => {
  const logged = safeArgs("v", { address: "A1:B2", why: "totals", count: 3 });
  assert.equal(logged.address, "A1:B2");
  assert.equal(logged.why, "totals");
  assert.equal(logged.count, 3);
});

test("a long argument that is not content is clipped, with a mark", () => {
  const logged = safeArgs("v", { address: "x".repeat(300) });
  assert.equal(logged.address.length, 201);
  assert.match(logged.address, /…$/);
});

test("no arguments at all is an empty log entry, not a crash", () => {
  assert.deepEqual(safeArgs("v"), {});
  assert.deepEqual(safeArgs("v", null), {});
});

// ─────────────────────────────────────────────────────── the runner's own limits

test("a receiver of one turn may add a bounded number of slides, and a new turn starts again", async () => {
  const adapter = { kind: "powerpoint", version: () => 1, withLock: async (f) => f(), execute: async () => ({}), captureInverse: async () => null };
  const first = createActionRunner({ adapter, changeset: new Changeset(), mode: "yolo" });
  for (let i = 0; i < MAX_SLIDES_PER_TURN; i += 1) await first.run("ppt.add_slide", { layout: "Blank" });
  await assert.rejects(() => first.run("ppt.add_slide", { layout: "Blank" }), /most one turn may add/);

  // A runner lives for one turn: the next message gets its own allowance.
  const second = createActionRunner({ adapter, changeset: new Changeset(), mode: "yolo" });
  await assert.doesNotReject(() => second.run("ppt.add_slide", { layout: "Blank" }));
});

test("a queued change's preview is the catalogue's sentence, numbered on the card", async () => {
  const changeset = new Changeset();
  const adapter = { kind: "excel", version: () => 1, withLock: async (f) => f(), execute: async () => ({}), captureInverse: async () => null };
  const runner = createActionRunner({ adapter, changeset, mode: "review" });
  await runner.run("excel.write_range", { sheet: "S", address: "A1", values: [[1]], why: "totals" });
  await runner.run("excel.clear_range", { sheet: "S", address: "B2" });
  const card = changeset.preview();
  assert.match(card, /^1\. Write 1×1 to S!A1 — totals\n2\. Clear contents of S!B2$/);
});

test("the model reading the queue back gets the count and the risks, not just the text", async () => {
  const changeset = new Changeset();
  const adapter = { kind: "excel", version: () => 1, withLock: async (f) => f(), execute: async () => ({}), captureInverse: async () => null };
  const runner = createActionRunner({ adapter, changeset, mode: "review" });
  await runner.run("excel.write_range", { sheet: "S", address: "A1", values: [[1]] });
  const summary = previewForModel(changeset);
  assert.equal(summary.count, 1);
  assert.equal(summary.pending, 1);
  assert.deepEqual(summary.risks, ["overwrite"]);
});

test("a change that was applied is no longer pending, so the model cannot double-apply it", async () => {
  const changeset = new Changeset();
  const adapter = { kind: "excel", version: () => 3, withLock: async (f) => f(), execute: async () => ({}), captureInverse: async () => null };
  const runner = createActionRunner({ adapter, changeset, mode: "yolo" });
  await runner.run("excel.write_range", { sheet: "S", address: "A1", values: [[1]] });
  assert.equal(changeset.pending.length, 0);
  assert.equal(changeset.applied.length, 1);
});
