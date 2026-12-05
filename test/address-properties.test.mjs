// The address layer, under generated input.
//
// `test/a1-notation.test.mjs` checks the cases a person thinks of. This file checks the property
// behind them: whatever address is written, the layer agrees with itself. Addresses arrive from a
// model, so the input space is every string a language model might emit, and the failure to fear is
// not "wrong answer for `B2`" — it is `NaN` in a row number, or a round trip that drifts.
//
// The generator is seeded, so a failure names an input you can paste back.

import assert from "node:assert/strict";
import test from "node:test";
import {
  bounds,
  cellCount,
  columnToNumber,
  formatCell,
  formatRange,
  formulaReferences,
  fromBounds,
  looksLikeFormula,
  numberToColumn,
  parseCell,
  parseRange,
  qualifyFormula,
  quoteSheet,
} from "../src/core/a1.js";

/** mulberry32: 32 bits of state, same sequence every run. */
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

const random = seeded(0x5eed);
const pick = (list) => list[Math.floor(random() * list.length)];
const between = (lo, hi) => lo + Math.floor(random() * (hi - lo + 1));

/** A column letter run of length 1..3, upper case. */
const randomColumn = () => numberToColumn(between(1, 500));
const randomCell = () => `${randomColumn()}${between(1, 5000)}`;
const randomRangeText = () => {
  const shape = pick(["cell", "range", "column", "row", "sheetCell", "sheetRange", "quoted"]);
  switch (shape) {
    case "cell":
      return randomCell();
    case "range":
      return `${randomCell()}:${randomCell()}`;
    case "column":
      return `${randomColumn()}:${randomColumn()}`;
    case "row":
      return `${between(1, 5000)}:${between(1, 5000)}`;
    case "sheetCell":
      return `Sheet${between(1, 9)}!${randomCell()}`;
    case "sheetRange":
      return `Sheet${between(1, 9)}!${randomCell()}:${randomCell()}`;
    default:
      return `'Q${between(1, 4)} Sales'!${randomCell()}`;
  }
};

// ─────────────────────────────────────────────────────── columns are a bijection

const COLUMN_SAMPLE = Array.from({ length: 60 }, () => between(1, 16384));

for (const n of COLUMN_SAMPLE) {
  test(`column ${n} survives letters → number → letters`, () => {
    const letters = numberToColumn(n);
    assert.match(letters, /^[A-Z]{1,3}$/);
    assert.equal(columnToNumber(letters), n);
  });
}

test("a column number has no leading zeros and never an empty letter run", () => {
  for (let n = 1; n <= 800; n += 7) {
    const letters = numberToColumn(n);
    assert.match(letters, /^[A-Z][A-Z]?[A-Z]?$/);
    assert.notEqual(letters, "");
  }
});

// ─────────────────────────────────────────────────────── cells round-trip

const CELL_SAMPLE = Array.from({ length: 40 }, () => ({ row: between(1, 100000), col: between(1, 16384) }));

for (const cell of CELL_SAMPLE) {
  test(`cell ${formatCell(cell)} parses back to the row and column it was written from`, () => {
    const text = formatCell(cell);
    const parsed = parseCell(text);
    assert.deepEqual(parsed, cell);
    assert.equal(formatCell(parsed), text);
  });
}

test("an absolute reference parses to the same cell as the relative one", () => {
  for (const cell of CELL_SAMPLE.slice(0, 20)) {
    const relative = formatCell(cell);
    const absolute = `$${numberToColumn(cell.col)}$${cell.row}`;
    assert.deepEqual(parseCell(absolute), parseCell(relative));
  }
});

// ─────────────────────────────────────────────────────── ranges round-trip

const RANGE_SAMPLE = Array.from({ length: 40 }, () => randomRangeText());

for (const text of RANGE_SAMPLE) {
  test(`range ${JSON.stringify(text)} survives parse → format → parse`, () => {
    const first = parseRange(text);
    // formatRange writes the corners; the sheet is the caller's to put back.
    const written = first.entireColumn || first.entireRow ? text.split("!").pop() : formatRange(first);
    const second = parseRange(written);
    assert.deepEqual({ start: second.start, end: second.end }, { start: first.start, end: first.end }, `${text} → ${written}`);
    assert.equal(Boolean(second.entireColumn), Boolean(first.entireColumn), written);
  });
}

test("a parsed range is always the right way round", () => {
  for (let i = 0; i < 60; i += 1) {
    const range = parseRange(randomRangeText());
    assert.ok(range.start.row <= range.end.row, `${range.start.row}..${range.end.row}`);
    assert.ok(range.start.col <= range.end.col, `${range.start.col}..${range.end.col}`);
  }
});

test("the cell count of a parsed range agrees with the corners it came from", () => {
  for (let i = 0; i < 60; i += 1) {
    const range = parseRange(`${randomCell()}:${randomCell()}`);
    const rows = range.end.row - range.start.row + 1;
    const cols = range.end.col - range.start.col + 1;
    assert.equal(cellCount(range), rows * cols);
  }
});

test("bounds and fromBounds are inverses for every generated range", () => {
  for (let i = 0; i < 60; i += 1) {
    const range = parseRange(`${randomCell()}:${randomCell()}`);
    assert.deepEqual(fromBounds(bounds(range)), range);
  }
});

test("a whole column or row range has an infinite cell count, never a big number", () => {
  for (let i = 0; i < 20; i += 1) {
    assert.equal(cellCount(parseRange(`${randomColumn()}:${randomColumn()}`)), Infinity);
    assert.equal(cellCount(parseRange(`${between(1, 500)}:${between(1, 500)}`)), Infinity);
  }
});

// ─────────────────────────────────────────────────────── qualifying a formula

const FORMULA_SAMPLE = Array.from({ length: 30 }, () => {
  const parts = Array.from({ length: between(1, 3) }, () => randomCell());
  return `=${pick(["SUM", "AVERAGE", "MAX"])}(${parts.join(":")})${pick(["", `+${randomCell()}`, `*2`])}`;
});

for (const formula of FORMULA_SAMPLE) {
  test(`qualifying ${JSON.stringify(formula)} gives every reference the sheet, and stays qualified`, () => {
    const once = qualifyFormula(formula, "Sales");
    assert.ok(once.includes("'Sales'!"), once);
    const twice = qualifyFormula(once, "Sales");
    assert.equal(twice, once, "qualifying twice should change nothing");
  });
}

test("a qualified formula's references all name the sheet it was qualified with", () => {
  for (const formula of FORMULA_SAMPLE) {
    for (const ref of formulaReferences(qualifyFormula(formula, "Sales"), "Sales")) {
      assert.equal(ref.sheet, "Sales", `${formula} produced ${JSON.stringify(ref)}`);
    }
  }
});

test("qualifying with no sheet is the identity, for every generated formula", () => {
  for (const formula of FORMULA_SAMPLE) assert.equal(qualifyFormula(formula, ""), formula);
});

test("a quoted sheet name is always parseable back to the name it was made from", () => {
  for (const name of ["Sales", "Q1 Sales", "It's", "2026", "a b c"]) {
    const quoted = quoteSheet(name);
    assert.equal(quoted.slice(1, -1).replace(/''/g, "'"), name);
  }
});

// ─────────────────────────────────────────────────────── formula or text?

test("looksLikeFormula never throws, whatever it is handed", () => {
  const inputs = [
    "=",
    "=A1",
    "=(",
    "=)",
    "=\"unclosed",
    "=SUM(",
    "=SUM)",
    "=A1:",
    "=1+",
    "=%",
    "=A1&",
    "",
    "   ",
    null,
    undefined,
    0,
    1.5,
    {},
    [],
    "==",
    "=A1==B1",
    "=SUM(A1,B1",
    "=SUM(A1),B1)",
    ...FORMULA_SAMPLE,
  ];
  for (const input of inputs) assert.equal(typeof looksLikeFormula(input), "boolean", JSON.stringify(input));
});

test("an unclosed bracket is never read as a formula", () => {
  for (const input of ["=SUM(A1:B9", "=IF(A1>0,1", "=MAX((A1,B1)"]) {
    assert.equal(looksLikeFormula(input), false, input);
  }
});

test("a formula is a formula however much space surrounds it", () => {
  for (const input of ["=SUM(A1:A9)", "  =SUM(A1:A9)  ", "\t=SUM(A1:A9)\n"]) {
    assert.equal(looksLikeFormula(input), true, JSON.stringify(input));
  }
});
