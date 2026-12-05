// Re-checking a review before it is applied.
//
// A changeset is a claim about a document state. If the state moved between the preview
// and the Apply, the honest response is not "start again": it is to check each change
// against the document as it is now, apply the ones that still make sense, and name the
// ones that do not. That decision is pure, and this file is its contract — including the
// batch case, where an earlier change in the same review creates what a later one uses.

import assert from "node:assert/strict";
import test from "node:test";
import { describePreflight, preflight } from "../src/core/preflight.js";

const change = (id, verb, args = {}, extra = {}) => ({ id, verb, args, preview: `${verb} ${id}`, ...extra });

// ─────────────────────────────────────────────────────── nothing to check against

test("with no facts at all, every change is valid — there is nothing to contradict", () => {
  const result = preflight({ changes: [change("a", "excel.write_range", { sheet: "Gone" })], facts: {} });
  assert.equal(result.valid.length, 1);
  assert.equal(result.stale.length, 0);
  assert.equal(result.reason, "");
});

test("no changes is no opinion", () => {
  assert.deepEqual(preflight({ changes: [], facts: { sheets: ["Sheet1"] } }), { valid: [], stale: [], reason: "" });
  assert.deepEqual(preflight(), { valid: [], stale: [], reason: "" });
});

test("a change the user already skipped is not checked at all", () => {
  const result = preflight({
    changes: [change("a", "excel.write_range", { sheet: "Gone" }, { state: "skipped" })],
    facts: { sheets: ["Sheet1"] },
  });
  assert.equal(result.stale.length, 0);
});

// ─────────────────────────────────────────────────────── Excel

test("a write to a sheet that is gone is stale, and says which sheet", () => {
  const result = preflight({ changes: [change("a", "excel.write_range", { sheet: "Gone" })], facts: { sheets: ["Sheet1"] } });
  assert.equal(result.stale.length, 1);
  assert.equal(result.stale[0].reason, "sheet “Gone” is gone");
});

test("a write with no sheet named is checked against nothing and stays valid", () => {
  const result = preflight({ changes: [change("a", "excel.write_range", { address: "A1" })], facts: { sheets: ["Sheet1"] } });
  assert.equal(result.valid.length, 1);
});

test("a destination sheet is checked as well as a source sheet", () => {
  const stale = preflight({ changes: [change("a", "excel.copy_range", { dest_sheet: "Gone" })], facts: { sheets: ["S"] } });
  assert.match(stale.stale[0].reason, /Gone/);
});

test("adding a sheet that now exists is stale", () => {
  const result = preflight({ changes: [change("a", "excel.add_sheet", { name: "Sheet1" })], facts: { sheets: ["Sheet1"] } });
  assert.equal(result.stale[0].reason, "a sheet called “Sheet1” already exists");
});

test("duplicating a sheet that is gone is stale", () => {
  const result = preflight({ changes: [change("a", "excel.duplicate_sheet", { sheet: "Gone", new_name: "Copy" })], facts: { sheets: ["S"] } });
  assert.equal(result.stale[0].reason, "sheet “Gone” is gone");
});

test("duplicating onto a name that now exists is stale", () => {
  const result = preflight({
    changes: [change("a", "excel.duplicate_sheet", { sheet: "S", new_name: "S2" })],
    facts: { sheets: ["S", "S2"] },
  });
  assert.equal(result.stale[0].reason, "a sheet called “S2” already exists");
});

test("a rename checks the sheet it renames, not the name it will have", () => {
  const result = preflight({ changes: [change("a", "excel.rename_sheet", { sheet: "Gone", new_name: "New" })], facts: { sheets: ["S"] } });
  assert.equal(result.stale[0].reason, "sheet “Gone” is gone");
});

// ─────────────────────────────────────────────────────── the batch, in order

test("a sheet added earlier in the same review satisfies a write later in it", () => {
  const changes = [
    change("a", "excel.add_sheet", { name: "New" }),
    change("b", "excel.write_range", { sheet: "New" }),
  ];
  const result = preflight({ changes, facts: { sheets: ["Sheet1"] } });
  assert.equal(result.valid.length, 2);
  assert.equal(result.stale.length, 0);
});

test("a sheet created and then renamed is found under its new name", () => {
  const changes = [
    change("a", "excel.add_sheet", { name: "Temp" }),
    change("b", "excel.rename_sheet", { sheet: "Temp", new_name: "Final" }),
    change("c", "excel.write_range", { sheet: "Final" }),
  ];
  assert.equal(preflight({ changes, facts: { sheets: ["S"] } }).valid.length, 3);
});

test("a sheet deleted earlier in the review makes a later write stale", () => {
  const changes = [
    change("a", "excel.delete_sheet", { sheet: "Old" }),
    change("b", "excel.write_range", { sheet: "Old" }),
  ];
  const result = preflight({ changes, facts: { sheets: ["Old", "New"] } });
  assert.equal(result.valid.length, 1);
  assert.equal(result.stale[0].id, "b");
});

// ─────────────────────────────────────────────────────── Word

test("a Word change aimed past the end of the document is stale", () => {
  const result = preflight({ changes: [change("a", "word.replace_paragraph", { index: 40 })], facts: { paragraphs: 20 } });
  assert.equal(result.stale[0].reason, "there is no paragraph 40 any more (20 paragraphs)");
});

test("a Word change inside the document is valid", () => {
  assert.equal(preflight({ changes: [change("a", "word.replace_paragraph", { index: 3 })], facts: { paragraphs: 20 } }).valid.length, 1);
});

test("paragraphs added earlier in the review count towards the document's length", () => {
  const changes = [
    change("a", "word.insert_paragraph", { text: "one" }),
    change("b", "word.insert_paragraph", { text: "two" }),
    change("c", "word.replace_paragraph", { index: 21 }),
  ];
  // 20 paragraphs plus the two inserted ones puts ¶21 inside the document.
  assert.equal(preflight({ changes, facts: { paragraphs: 20 } }).valid.length, 3);
});

// ─────────────────────────────────────────────────────── PowerPoint

test("a slide change past the end of the deck is stale", () => {
  const result = preflight({ changes: [change("a", "ppt.add_callout_card", { slide: 12 })], facts: { slides: 5 } });
  assert.equal(result.stale[0].reason, "there is no slide 13 any more (5 slides)");
});

test("a slide change inside the deck is valid", () => {
  assert.equal(preflight({ changes: [change("a", "ppt.add_callout_card", { slide: 2 })], facts: { slides: 5 } }).valid.length, 1);
});

test("moving a slide checks both ends", () => {
  assert.match(
    preflight({ changes: [change("a", "ppt.move_slide", { from: 9, to: 1 })], facts: { slides: 3 } }).stale[0].reason,
    /there is no slide 10/,
  );
  assert.match(
    preflight({ changes: [change("a", "ppt.move_slide", { from: 1, to: 9 })], facts: { slides: 3 } }).stale[0].reason,
    /there is no slide 10/,
  );
});

test("a slide added earlier in the review can be written to later in it", () => {
  const changes = [
    change("a", "ppt.add_slide", {}),
    change("b", "ppt.add_shape", { slide: 5 }),
  ];
  assert.equal(preflight({ changes, facts: { slides: 5 } }).valid.length, 2);
});

test("a deleted slide makes a later change to it stale", () => {
  const changes = [
    change("a", "ppt.delete_slide", { slide: 4 }),
    change("b", "ppt.add_shape", { slide: 4 }),
  ];
  assert.equal(preflight({ changes, facts: { slides: 5 } }).stale.length, 1);
});

// ─────────────────────────────────────────────────────── the sentence

test("one stale change is described in the singular", () => {
  const result = preflight({ changes: [change("a", "excel.write_range", { sheet: "Gone" })], facts: { sheets: ["S"] } });
  assert.match(result.reason, /^1 of 1 change no longer applies:/);
});

test("several stale changes are described in the plural, and capped at three", () => {
  const changes = Array.from({ length: 5 }, (_, i) => change(`c${i}`, "excel.write_range", { sheet: "Gone" }));
  const result = preflight({ changes, facts: { sheets: ["S"] } });
  assert.match(result.reason, /^5 of 5 changes no longer apply:/);
  assert.match(result.reason, /…$/);
});

test("nothing stale means nothing to describe", () => {
  assert.equal(describePreflight({ valid: [{}], stale: [], reason: "" }), "");
});

test("a review that cannot go ahead at all says so, and says what to do", () => {
  const result = preflight({ changes: [change("a", "excel.write_range", { sheet: "Gone" })], facts: { sheets: ["S"] } });
  assert.equal(describePreflight(result), `${result.reason} Nothing can be applied — ask again.`);
});

test("a partial review asks before applying what is left", () => {
  const changes = [
    change("a", "excel.write_range", { sheet: "Gone" }),
    change("b", "excel.write_range", { sheet: "S" }),
  ];
  const result = preflight({ changes, facts: { sheets: ["S"] } });
  assert.match(describePreflight(result), /Apply the remaining 1 change\?$/);
});

test("a stale change keeps its preview and its verb, for the card", () => {
  const result = preflight({ changes: [change("a", "excel.write_range", { sheet: "Gone" })], facts: { sheets: ["S"] } });
  assert.deepEqual(result.stale[0], {
    id: "a",
    preview: "excel.write_range a",
    verb: "excel.write_range",
    reason: "sheet “Gone” is gone",
  });
});
