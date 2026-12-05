// A1 notation, exhaustively: every address, range, formula reference and
// formula-or-text decision the grid hosts depend on.
//
// core/a1.js says "nothing else in the codebase parses an address", so this file is
// the whole of the address layer's contract. Each table below is a claim about what a
// model is allowed to write and what the pane must understand from it.

import assert from "node:assert/strict";
import test from "node:test";
import {
  addressWithSheet,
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

// ─────────────────────────────────────────────────────── columns ↔ numbers

const COLUMN_CASES = [
  ["A", 1],
  ["B", 2],
  ["I", 9],
  ["Z", 26],
  ["AA", 27],
  ["AB", 28],
  ["AZ", 52],
  ["BA", 53],
  ["ZZ", 702],
  ["AAA", 703],
  ["XFD", 16384], // Excel's last column
  ["a", 1], // lower case is the same column
  ["zz", 702],
  ["IV", 256],
];
for (const [letters, expected] of COLUMN_CASES) {
  test(`columnToNumber("${letters}") is ${expected}`, () => {
    assert.equal(columnToNumber(letters), expected);
  });
}

const NUMBER_CASES = [
  [1, "A"],
  [2, "B"],
  [26, "Z"],
  [27, "AA"],
  [52, "AZ"],
  [53, "BA"],
  [702, "ZZ"],
  [703, "AAA"],
  [16384, "XFD"],
  [0, ""],
  [-1, ""],
];
for (const [n, expected] of NUMBER_CASES) {
  test(`numberToColumn(${n}) is "${expected}"`, () => {
    assert.equal(numberToColumn(n), expected);
  });
}

test("every column from A to XFD survives a round trip", () => {
  for (let n = 1; n <= 16384; n++) {
    assert.equal(columnToNumber(numberToColumn(n)), n, `column ${n}`);
  }
});

// ─────────────────────────────────────────────────────── one cell

test('parseCell("B2") is row 2, column 2', () => {
  assert.deepEqual(parseCell("B2"), { row: 2, col: 2 });
});

test('parseCell accepts absolute markers and surrounding space', () => {
  assert.deepEqual(parseCell("  $B$2 "), { row: 2, col: 2 });
  assert.deepEqual(parseCell("$AA12"), { row: 12, col: 27 });
});

test("parseCell refuses a range, an empty string, a bare column and a bare row", () => {
  for (const bad of ["A1:B2", "", "B", "2", "Sheet1!B2", "AAAA1", "A12345678"]) {
    assert.throws(() => parseCell(bad), /is not a cell address/, `should refuse "${bad}"`);
  }
});

test("formatCell is the inverse of parseCell for a sample of cells", () => {
  for (const text of ["A1", "B2", "Z26", "AA27", "XFD1048576"]) {
    assert.equal(formatCell(parseCell(text)), text);
  }
});

test("formatCell writes a column number back as letters", () => {
  assert.equal(formatCell({ row: 9, col: 703 }), "AAA9");
});

// ─────────────────────────────────────────────────────── ranges

test('parseRange("B2:D20") keeps the corners as written', () => {
  assert.deepEqual(parseRange("B2:D20"), {
    start: { row: 2, col: 2 },
    end: { row: 20, col: 4 },
  });
});

test("parseRange normalises a range written bottom-right first", () => {
  assert.deepEqual(parseRange("D20:B2"), {
    start: { row: 2, col: 2 },
    end: { row: 20, col: 4 },
  });
});

test("parseRange of one cell is a one-cell range, not an error", () => {
  assert.deepEqual(parseRange("C7"), {
    start: { row: 7, col: 3 },
    end: { row: 7, col: 3 },
  });
});

test("parseRange carries the sheet name through, quoted or not", () => {
  assert.equal(parseRange("Sheet1!B2:D20").sheet, "Sheet1");
  assert.equal(parseRange("'Q1 Sales'!B2:D20").sheet, "Q1 Sales");
  assert.equal(parseRange("B2:D20").sheet, undefined);
});

test("parseRange accepts dollars on both corners", () => {
  assert.deepEqual(parseRange("$B$2:$D$20"), {
    start: { row: 2, col: 2 },
    end: { row: 20, col: 4 },
  });
});

test("parseRange marks a whole column, in either order", () => {
  for (const text of ["A:A", "$A:$A", "A:C", "C:A"]) {
    const range = parseRange(text);
    assert.equal(range.entireColumn, true, text);
    assert.equal(range.start.row, 1);
    assert.equal(range.end.row, 1);
  }
  assert.deepEqual(parseRange("C:A").start, { row: 1, col: 1 });
  assert.deepEqual(parseRange("C:A").end, { row: 1, col: 3 });
});

test("parseRange marks a whole row, in either order", () => {
  assert.equal(parseRange("1:1").entireRow, true);
  assert.deepEqual(parseRange("5:2"), {
    entireRow: true,
    start: { row: 2, col: 1 },
    end: { row: 5, col: 1 },
  });
});

test("parseRange refuses three corners", () => {
  assert.throws(() => parseRange("A1:B2:C3"), /is not a range/);
});

test("formatRange writes back what parseRange read, for plain ranges and singletons", () => {
  for (const text of ["A1", "B2:D20", "Z1:AA2", "A:C", "1:5"]) {
    assert.equal(formatRange(parseRange(text)), text);
  }
});

test("formatRange normalises a reversed range on the way out", () => {
  assert.equal(formatRange(parseRange("D20:B2")), "B2:D20");
});

// ─────────────────────────────────────────────────────── zero-based bounds

test("bounds turns a range into the four zero-based indexes an adapter needs", () => {
  assert.deepEqual(bounds(parseRange("B2:D20")), {
    r1: 1,
    c1: 1,
    r2: 19,
    c2: 3,
    rows: 19,
    cols: 3,
  });
});

test("fromBounds is the inverse of bounds", () => {
  const range = parseRange("C3:F9");
  const b = bounds(range);
  assert.deepEqual(fromBounds(b), range);
});

test("cellCount counts a rectangle of cells", () => {
  assert.equal(cellCount(parseRange("A1")), 1);
  assert.equal(cellCount(parseRange("A1:B2")), 4);
  assert.equal(cellCount(parseRange("B2:D20")), 57);
});

test("cellCount refuses to pretend a whole column is a small number", () => {
  assert.equal(cellCount(parseRange("A:A")), Infinity);
  assert.equal(cellCount(parseRange("1:1")), Infinity);
});

test('addressWithSheet prefixes only when there is a sheet', () => {
  assert.equal(addressWithSheet("Sheet1", "B2:D20"), "Sheet1!B2:D20");
  assert.equal(addressWithSheet(null, "B2:D20"), "B2:D20");
  assert.equal(addressWithSheet("", "B2"), "B2");
});

test("quoteSheet doubles an apostrophe, so the name survives a formula", () => {
  assert.equal(quoteSheet("Sales"), "'Sales'");
  assert.equal(quoteSheet("Q1 Sales"), "'Q1 Sales'");
  assert.equal(quoteSheet("It's"), "'It''s'");
});

// ─────────────────────────────────────────────────────── qualifying a formula

test("qualifyFormula gives every bare reference the sheet it lives on", () => {
  assert.equal(
    qualifyFormula('=SUMIF(B2:B33,"North",F2:F33)', "Sales"),
    "=SUMIF('Sales'!B2:B33,\"North\",'Sales'!F2:F33)",
  );
});

test("qualifyFormula leaves text in double quotes alone", () => {
  assert.equal(qualifyFormula('=IF(A1,"B2",C3)', "S"), "=IF('S'!A1,\"B2\",'S'!C3)");
});

test("qualifyFormula does not touch a reference that already names a sheet", () => {
  assert.equal(qualifyFormula("=Sheet1!A1+A2", "S"), "=Sheet1!A1+'S'!A2");
  assert.equal(qualifyFormula("='Other'!B2", "S"), "='Other'!B2");
});

test("qualifyFormula does not mistake a function name for a cell", () => {
  assert.equal(qualifyFormula("=LOG10(B2)", "S"), "=LOG10('S'!B2)");
  assert.equal(qualifyFormula("=SUM(B2:B9)", "S"), "=SUM('S'!B2:B9)");
});

test("qualifyFormula qualifies whole columns and whole rows", () => {
  assert.equal(qualifyFormula("=SUM(B:B)", "S"), "=SUM('S'!B:B)");
  assert.equal(qualifyFormula("=SUM(2:5)", "S"), "=SUM('S'!2:5)");
});

test("qualifyFormula quotes a sheet name that needs quoting", () => {
  assert.equal(qualifyFormula("=SUM(B2:B9)", "Q1 Sales"), "=SUM('Q1 Sales'!B2:B9)");
});

test("qualifyFormula returns the text untouched when there is no sheet", () => {
  assert.equal(qualifyFormula("=SUM(A1)", ""), "=SUM(A1)");
  assert.equal(qualifyFormula("=SUM(A1)", null), "=SUM(A1)");
});

test("qualifyFormula tolerates nothing at all", () => {
  assert.equal(qualifyFormula(null, "S"), "");
  assert.equal(qualifyFormula(undefined, "S"), "");
});

// ─────────────────────────────────────────────────────── precedents

test("formulaReferences names the cells a formula reads, sheet first", () => {
  assert.deepEqual(formulaReferences("=SUM(B2:B9)/Targets!$C$1", "Sales"), [
    { sheet: "Sales", address: "B2:B9" },
    { sheet: "Targets", address: "C1" },
  ]);
});

test("formulaReferences de-duplicates, keeping the first mention", () => {
  assert.deepEqual(formulaReferences("=A1+A1+a1"), [{ sheet: null, address: "A1" }]);
});

test("formulaReferences skips text quoted inside the formula", () => {
  assert.deepEqual(formulaReferences('=IF(A1>0,"B2 is big",C3)'), [
    { sheet: null, address: "A1" },
    { sheet: null, address: "C3" },
  ]);
});

test("formulaReferences does not read a name that ends in a cell-like tail", () => {
  assert.deepEqual(formulaReferences("=Rate2024*A1", "S"), [{ sheet: "S", address: "A1" }]);
});

test("formulaReferences decodes a quoted sheet name, apostrophes included", () => {
  assert.deepEqual(formulaReferences("=SUM('My Sheet'!A1:A3,'It''s'!B2)"), [
    { sheet: "My Sheet", address: "A1:A3" },
    { sheet: "It's", address: "B2" },
  ]);
});

test("formulaReferences is empty for a formula that reads nothing", () => {
  assert.deepEqual(formulaReferences('=CONCAT("hello","world")'), []);
  assert.deepEqual(formulaReferences(""), []);
  assert.deepEqual(formulaReferences(null), []);
});

// ─────────────────────────────────────────────────────── formula or text?

const FORMULAS = [
  "=SUM(B3:B10)",
  "=AVERAGE(B2:B9)",
  "=B14-B4",
  "=-B4",
  "=+2",
  "=2*(B3+B4)",
  "= A1",
  "=A1",
  "=SUM(B2:B9)/Targets!$C$1",
  "=IF(A1>0,1,0)",
  "=ROUND(B2*1.2,2)",
  "='Sales'!B4",
  "=2",
  "=50%",
  "=A1&\" of \"&B1",
  "=IFERROR(B2/C2,0)",
  "=(B2+C2)/2",
  "=VLOOKUP(A1,Sheet2!A:C,3,FALSE)",
];
for (const text of FORMULAS) {
  test(`looksLikeFormula reads ${JSON.stringify(text)} as a formula`, () => {
    assert.equal(looksLikeFormula(text), true);
  });
}

const NOT_FORMULAS = [
  "= not applicable",
  "=see note",
  "= TBC",
  "=",
  "=B2:C3", // a range is not an operand
  "=SUM(B2:B9", // an unclosed bracket
  "%",
  "1234",
  "SUM(B2:B9)",
];
for (const text of NOT_FORMULAS) {
  test(`looksLikeFormula reads ${JSON.stringify(text)} as text`, () => {
    assert.equal(looksLikeFormula(text), false);
  });
}

test("looksLikeFormula refuses anything that is not a string", () => {
  for (const value of [null, undefined, 42, {}, [], true]) {
    assert.equal(looksLikeFormula(value), false, String(value));
  }
});

test("looksLikeFormula ignores leading and trailing space", () => {
  assert.equal(looksLikeFormula("   =SUM(A1:A3)  "), true);
});
