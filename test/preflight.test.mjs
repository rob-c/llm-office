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

test("Word verbs whose index is not a paragraph index are never flagged against paragraph count", () => {
  const changes = [
    change("a", "word.accept_tracked_changes", { index: 5 }),
    change("b", "word.reject_tracked_changes", { index: 6 }),
    change("c", "word.add_table_row", { table: 0, index: 8 }),
    change("d", "word.delete_table_row", { table: 0, index: 9 }),
  ];
  const result = preflight({ changes, facts: { paragraphs: 2 } });
  assert.equal(result.valid.length, 4);
  assert.equal(result.stale.length, 0);
});

test("advanceVirtual tracks Word append_paragraphs, insert_list, insert_table, and delete_range", () => {
  const grew = preflight({
    changes: [
      change("a", "word.append_paragraphs", { paragraphs: ["p1", "p2", "p3"] }),
      change("a2", "word.append_paragraphs", {}),
      change("b", "word.insert_list", { items: ["i1", "i2"] }),
      change("b2", "word.insert_list", {}),
      change("c", "word.insert_table", { rows: 2, cols: 2 }),
      change("c2", "word.insert_table", {}),
      change("d", "word.replace_paragraph", { index: 11 }), // 2 + 3 + 2 + 4 + 1 = 12 paragraphs -> ¶11 valid
    ],
    facts: { paragraphs: 2 },
  });
  assert.equal(grew.valid.length, 7);
  assert.equal(grew.stale.length, 0);

  const shrunk = preflight({
    changes: [
      change("del_sel", "word.delete_range", { target: "selection" }),
      change("del_one", "word.delete_range", { target: "paragraph", index: 0 }),
      change("del_two", "word.delete_range", { target: "paragraph", index: 0, count: 2 }),
      change("oob", "word.replace_paragraph", { index: 2 }), // 5 - 1 - 2 = 2 paragraphs -> ¶2 stale
    ],
    facts: { paragraphs: 5 },
  });
  assert.equal(shrunk.valid.length, 3);
  assert.equal(shrunk.stale.length, 1);
  assert.equal(shrunk.stale[0].id, "oob");
});

test("Excel sheet existence checks and virtual updates are case-insensitive", () => {
  const result = preflight({
    changes: [
      change("w", "excel.write_range", { sheet: "sheet1", address: "A1" }),
      change("dup_add", "excel.add_sheet", { name: "SHEET1" }),
      change("dup_ok", "excel.duplicate_sheet", { sheet: "sheet1", new_name: "Copy" }),
      change("dup_clash", "excel.duplicate_sheet", { sheet: "sheet1", new_name: "copy" }),
      change("ren", "excel.rename_sheet", { sheet: "COPY", new_name: "Archive" }),
      change("w2", "excel.write_range", { sheet: "archive", address: "B2" }),
      change("del", "excel.delete_sheet", { sheet: "ARCHIVE" }),
      change("gone", "excel.write_range", { sheet: "Archive", address: "C3" }),
    ],
    facts: { sheets: ["Sheet1"] },
  });
  assert.deepEqual(result.valid.map((c) => c.id), ["w", "dup_ok", "ren", "w2", "del"]);
  assert.deepEqual(result.stale.map((c) => c.id), ["dup_add", "dup_clash", "gone"]);
});
