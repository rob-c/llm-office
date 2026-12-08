// The evidence a review card shows: what is there now, what would be written, and what
// would be lost. Both halves are pure, so the card can be tested without a document —
// which matters, because "Replaces 3 cells that already have content" is a claim about
// somebody's work and it has to be true.

import assert from "node:assert/strict";
import test from "node:test";
import { gridDiff, gridWarning, wordDiff } from "../src/core/diff.js";

// ─────────────────────────────────────────────────────── gridDiff: shape

test("a diff reports the size of the matrix it was given", () => {
  const diff = gridDiff(null, [[1, 2, 3], [4, 5, 6]]);
  assert.equal(diff.rows, 2);
  assert.equal(diff.cols, 3);
});

test("a ragged matrix is as wide as its widest row", () => {
  assert.equal(gridDiff(null, [[1], [1, 2, 3]]).cols, 3);
});

test("a scalar row is read as a one-cell row rather than exploding", () => {
  assert.equal(gridDiff(null, [1, 2, 3]).cols, 1);
  assert.equal(gridDiff(null, [1, 2, 3]).rows, 3);
});

test("nothing at all is an empty diff, not a crash", () => {
  const diff = gridDiff(null, []);
  assert.equal(diff.rows, 0);
  assert.equal(diff.changed, 0);
  assert.deepEqual(diff.cells, []);
});

test("the shown cells are capped, and the count is not", () => {
  const after = Array.from({ length: 30 }, () => Array.from({ length: 20 }, () => "x"));
  const diff = gridDiff(null, after);
  assert.equal(diff.rows, 30);
  assert.equal(diff.shownRows, 20);
  assert.equal(diff.shownCols, 12);
  assert.equal(diff.cells.length, 20);
  assert.equal(diff.cells[0].length, 12);
  assert.equal(diff.changed, 600, "every cell is still counted");
});

test("the caps are the caller's to set", () => {
  const diff = gridDiff(null, [[1, 2], [3, 4]], { maxRows: 1, maxCols: 1 });
  assert.equal(diff.cells.length, 1);
  assert.equal(diff.cells[0].length, 1);
});

// ─────────────────────────────────────────────────────── gridDiff: unknown side

test("an unknown before side means nothing is claimed about what is lost", () => {
  const diff = gridDiff(null, [[1, 2]]);
  assert.equal(diff.known, false);
  assert.equal(diff.overwritten, 0);
  assert.equal(diff.changed, 2);
});

test("with no before side, an empty proposed cell is not a change", () => {
  assert.equal(gridDiff(null, [[1, null, ""]]).changed, 1);
});

// ─────────────────────────────────────────────────────── gridDiff: comparison

test("a cell that keeps its value is not a change", () => {
  const diff = gridDiff([["a", "b"]], [["a", "b"]]);
  assert.equal(diff.changed, 0);
  assert.equal(diff.overwritten, 0);
});

test("a cell that changes is counted once", () => {
  const diff = gridDiff([["a", "b"]], [["a", "c"]]);
  assert.equal(diff.changed, 1);
});

test("numbers and text strings are distinct types, so 1 and a string 1 count as a change", () => {
  assert.equal(gridDiff([[1]], [["1"]]).changed, 1);
});

test("null and undefined both mean 'no content'", () => {
  assert.equal(gridDiff([[null]], [[undefined]]).changed, 0);
  assert.equal(gridDiff([[undefined]], [[null]]).changed, 0);
});

test("proposing an empty string over content is a change — it clears the cell", () => {
  assert.equal(gridDiff([["a"]], [[""]]).changed, 1);
});

test("writing over content is an overwrite, and is counted separately", () => {
  const diff = gridDiff([["a", "b", "c"]], [["z", "b", "y"]]);
  assert.equal(diff.changed, 2);
  assert.equal(diff.overwritten, 2);
});

test("writing into an empty cell is a change but not an overwrite", () => {
  const diff = gridDiff([[null, "b"]], [["new", "b"]]);
  assert.equal(diff.changed, 1);
  assert.equal(diff.overwritten, 0);
});

test("a formula that would be destroyed is counted on its own", () => {
  const diff = gridDiff([["=SUM(B1:B9)", "=A1*2"]], [[1, 2]]);
  assert.equal(diff.overwritten, 2);
  assert.equal(diff.formulasOverwritten, 2);
});

test("a cell flags itself as a formula, and as one that was a formula", () => {
  const diff = gridDiff([["=A1"]], [["=B2"]]);
  assert.equal(diff.cells[0][0].formula, true);
  assert.equal(diff.cells[0][0].wasFormula, true);
});

test("a written cell keeps both sides, so the card can show them", () => {
  const cell = gridDiff([["old"]], [["new"]]).cells[0][0];
  assert.deepEqual(cell, { value: "new", was: "old", changed: true, formula: false, wasFormula: false });
});

// ─────────────────────────────────────────────────────── gridWarning

test("filling empty cells loses nothing, so nothing is said", () => {
  assert.equal(gridWarning(gridDiff([[null, null]], [[1, 2]])), "");
});

test("an unknown before side never produces a warning", () => {
  assert.equal(gridWarning(gridDiff(null, [[1, 2]])), "");
});

test("one overwritten cell is singular", () => {
  assert.equal(gridWarning(gridDiff([["a"]], [["b"]])), "Replaces 1 cell that already has content.");
});

test("several overwritten cells are plural", () => {
  assert.equal(
    gridWarning(gridDiff([["a", "b"]], [["c", "d"]])),
    "Replaces 2 cells that already have content.",
  );
});

test("a mixed overwrite names both the cells and the formulas", () => {
  assert.equal(
    gridWarning(gridDiff([["=A1", "text"]], [[1, 2]])),
    "Replaces 2 cells that already have content, including 1 formula.",
  );
});

test("nothing but formulas is said plainly", () => {
  assert.equal(gridWarning(gridDiff([["=A1"]], [[1]])), "Replaces 1 formula.");
});

// ─────────────────────────────────────────────────────── wordDiff

test("an unchanged text has one shared run and nothing else", () => {
  assert.deepEqual(wordDiff("the cat sat", "the cat sat"), [{ op: "same", text: "the cat sat" }]);
});

test("one replaced word is a deletion followed by an insertion", () => {
  assert.deepEqual(wordDiff("the cat sat", "the dog sat"), [
    { op: "same", text: "the " },
    { op: "del", text: "cat" },
    { op: "ins", text: "dog" },
    { op: "same", text: " sat" },
  ]);
});

test("joining the shared and inserted pieces gives back the new text, exactly", () => {
  const before = "Sales rose by 4% in the north, and fell by 2% in the south.";
  const after = "Revenue rose by 6% in the north, while the south was flat.";
  const join = (parts) => parts.map((p) => p.text).join("");
  const kept = (op) => wordDiff(before, after).filter((p) => p.op === "same" || p.op === op);
  assert.equal(join(kept("ins")), after);
  assert.equal(join(kept("del")), before);
});

test("an insertion with no deletion is one ins run", () => {
  assert.deepEqual(wordDiff("a b", "a x b"), [
    { op: "same", text: "a " },
    { op: "ins", text: "x " },
    { op: "same", text: "b" },
  ]);
});

test("a deletion with no insertion is one del run", () => {
  assert.deepEqual(wordDiff("a x b", "a b"), [
    { op: "same", text: "a " },
    { op: "del", text: "x " },
    { op: "same", text: "b" },
  ]);
});

test("writing into an empty paragraph is all insertion", () => {
  assert.deepEqual(wordDiff("", "hello there"), [{ op: "ins", text: "hello there" }]);
});

test("emptying a paragraph is all deletion", () => {
  assert.deepEqual(wordDiff("hello there", ""), [{ op: "del", text: "hello there" }]);
});

test("two empty texts have no diff at all", () => {
  assert.deepEqual(wordDiff("", ""), []);
  assert.deepEqual(wordDiff(null, undefined), []);
});

test("a contiguous run of deletions is one run, not one per word", () => {
  assert.deepEqual(wordDiff("a b c d e", "a e"), [
    { op: "same", text: "a " },
    { op: "del", text: "b c d " },
    { op: "same", text: "e" },
  ]);
});

test("a word-for-word substitution is one deletion and one insertion per word", () => {
  const parts = wordDiff("a b c d", "a x y z");
  assert.equal(parts.filter((p) => p.op === "del").length, 3);
  assert.equal(parts.filter((p) => p.op === "ins").length, 3);
});

test("a text too long to compare word by word is replaced whole, and says which side", () => {
  const long = Array.from({ length: 30 }, (_, i) => `w${i}`).join(" ");
  const parts = wordDiff(long, "short text", { maxWords: 10 });
  assert.deepEqual(parts.map((p) => p.op), ["del", "ins"]);
  assert.equal(parts[0].text, long);
});

test("a cap on one side is enough to switch to the whole-text diff", () => {
  const parts = wordDiff("short", Array.from({ length: 30 }, (_, i) => `w${i}`).join(" "), { maxWords: 10 });
  assert.deepEqual(parts.map((p) => p.op), ["del", "ins"]);
});
