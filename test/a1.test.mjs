// A1 notation, in JavaScript rather than in Excel.
//
// Every host that uses a grid addresses cells through this module, so it is the one place a
// range is read and written. What matters here: a range means what Excel means by it (whole
// columns are not a million cells), a formula's references can be found and qualified from the
// text alone, and the "is this a formula or is it text that starts with =" question is answered
// by shape rather than by the first character.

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

// ──────────────────────────────────────────────────────────────── cells

test("a column is a number and a number is a column, both ways round", () => {
  assert.equal(columnToNumber("A"), 1);
  assert.equal(columnToNumber("Z"), 26);
  assert.equal(columnToNumber("AA"), 27);
  assert.equal(columnToNumber("xz"), 650, "case does not matter");
  assert.equal(numberToColumn(1), "A");
  assert.equal(numberToColumn(26), "Z");
  assert.equal(numberToColumn(27), "AA");
  assert.equal(numberToColumn(702), "ZZ");
  assert.equal(numberToColumn(0), "", "there is no column zero");
  for (const letters of ["A", "B", "Z", "AA", "DX", "XFD"]) {
    assert.equal(numberToColumn(columnToNumber(letters)), letters, `${letters} survives the round trip`);
  }
});

test("a cell address is read with or without its dollars, and nonsense is refused", () => {
  assert.deepEqual(parseCell("B2"), { row: 2, col: 2 });
  assert.deepEqual(parseCell(" $B$2 "), { row: 2, col: 2 });
  assert.deepEqual(parseCell("AA10"), { row: 10, col: 27 });
  assert.equal(formatCell({ row: 2, col: 2 }), "B2");
  for (const bad of ["", "2", "B", "B2C", "1B", "B2:D4", "A12345678"]) {
    assert.throws(() => parseCell(bad), /is not a cell address like B2/, JSON.stringify(bad));
  }
});

// ─────────────────────────────────────────────────────────────── ranges

test("a range is a rectangle, whatever corners it was given", () => {
  assert.deepEqual(parseRange("B2:D20"), { start: { row: 2, col: 2 }, end: { row: 20, col: 4 } });
  // Corners in the other order are the same rectangle.
  assert.deepEqual(parseRange("D20:B2"), { start: { row: 2, col: 2 }, end: { row: 20, col: 4 } });
  // One cell is a range of one.
  assert.deepEqual(parseRange("B2"), { start: { row: 2, col: 2 }, end: { row: 2, col: 2 } });
  // A sheet in front, quoted or not.
  assert.deepEqual(parseRange("Sheet1!B2:D4").sheet, "Sheet1");
  assert.deepEqual(parseRange("'My Sheet'!B2:D4").sheet, "My Sheet");
  assert.equal(parseRange("B2:D4").sheet, undefined, "a range with no sheet says so by having none");
  assert.throws(() => parseRange("A1:B2:C3"), /is not a range/);
  assert.throws(() => parseRange("nonsense"), /is not a cell address/);
});

test("a whole column or a whole row is a range with a flag, not a million cells", () => {
  const column = parseRange("A:A");
  assert.deepEqual(column, { entireColumn: true, start: { row: 1, col: 1 }, end: { row: 1, col: 1 } });
  assert.equal(cellCount(column), Infinity, "the caller resolves it against the used range");
  assert.deepEqual(parseRange("C:A"), { entireColumn: true, start: { row: 1, col: 1 }, end: { row: 1, col: 3 } });
  assert.deepEqual(parseRange("$A:$C").end.col, 3, "dollars are not part of a column");
  assert.deepEqual(parseRange("1:1"), { entireRow: true, start: { row: 1, col: 1 }, end: { row: 1, col: 1 } });
  assert.deepEqual(parseRange("5:2"), { entireRow: true, start: { row: 2, col: 1 }, end: { row: 5, col: 1 } });
  assert.deepEqual(parseRange("'Sales 2024'!B:B").sheet, "Sales 2024");
  assert.deepEqual(parseRange("'Sheet2'!1:2").sheet, "Sheet2", "a whole row can name its sheet too");
  // A single letter or a single number is the whole column or row on its own.
  assert.deepEqual(parseRange("A"), { entireColumn: true, start: { row: 1, col: 1 }, end: { row: 1, col: 1 } });
  assert.deepEqual(parseRange("B").end.col, 2);
  assert.deepEqual(parseRange("7"), { entireRow: true, start: { row: 7, col: 1 }, end: { row: 7, col: 1 } });
  assert.equal(cellCount(parseRange("2:3")), Infinity);
  assert.equal(cellCount(parseRange("A1:C3")), 9);
});

test("a parsed range writes back as the range it came from", () => {
  for (const text of ["B2:D20", "A1", "A:C", "2:5"]) {
    assert.equal(formatRange(parseRange(text)), text);
  }
  assert.equal(formatRange({ start: { row: 1, col: 1 }, end: { row: 1, col: 1 } }), "A1", "one cell is not a range of one");
});

test("bounds are zero-based, as the host APIs want them, and come back again", () => {
  const range = parseRange("B2:D5");
  assert.deepEqual(bounds(range), { r1: 1, c1: 1, r2: 4, c2: 3, rows: 4, cols: 3 });
  assert.deepEqual(fromBounds(bounds(range)), range);
  assert.equal(addressWithSheet("Sheet1", "B2"), "Sheet1!B2");
  assert.equal(addressWithSheet("", "B2"), "B2");
  assert.equal(quoteSheet("My Sheet"), "'My Sheet'");
  assert.equal(quoteSheet("O'Brien"), "'O''Brien'", "an apostrophe inside a sheet name is doubled, as Excel writes it");
});

// ────────────────────────────────────────────────────────────── formulas

test("every sheet-less reference in a formula is given the sheet, and quoted text is left alone", () => {
  assert.equal(qualifyFormula("=SUMIF(B2:B33,\"North\",F2:F33)", "Sales"), "=SUMIF('Sales'!B2:B33,\"North\",'Sales'!F2:F33)");
  assert.equal(qualifyFormula("=$B$2+1", "Sales"), "='Sales'!$B$2+1");
  assert.equal(qualifyFormula("=SUM(A:A)", "Sales"), "=SUM('Sales'!A:A)");
  assert.equal(qualifyFormula("=SUM(2:5)", "Sales"), "=SUM('Sales'!2:5)");
  // A reference that already names a sheet is left as it is.
  assert.equal(qualifyFormula("=Targets!B2+B2", "Sales"), "=Targets!B2+'Sales'!B2");
  // A function name is not a reference, and neither is a number or a quoted string.
  assert.equal(qualifyFormula("=LOG10(A1)", "Sales"), "=LOG10('Sales'!A1)");
  assert.equal(qualifyFormula('="B2 is a cell"', "Sales"), '="B2 is a cell"', "text in double quotes is not a reference");
  assert.equal(qualifyFormula("=1+2", "Sales"), "=1+2");
  assert.equal(qualifyFormula("=SUM(A1:B2)", ""), "=SUM(A1:B2)", "no sheet means nothing to qualify");
  assert.equal(qualifyFormula(null, "Sales"), "");
});

test("the cells a formula reads are listed in the order it names them, without repeats", () => {
  assert.deepEqual(formulaReferences("=SUM(B2:B9)/Targets!$C$1", "Sales"), [
    { sheet: "Sales", address: "B2:B9" },
    { sheet: "Targets", address: "C1" },
  ]);
  assert.deepEqual(formulaReferences("=B1+B1", "Sales"), [{ sheet: "Sales", address: "B1" }], "a cell named twice is one precedent");
  // Whole-column and whole-row references (bare or cross-sheet) are returned as precedents
  // so dependency_map tracks lookup sheets; bracketed structured table refs are ignored.
  assert.deepEqual(formulaReferences("=SUM(B:B)", "Sales"), [{ sheet: "Sales", address: "B:B" }]);
  assert.deepEqual(formulaReferences("=VLOOKUP(A2,Lookup!A:C,3,FALSE)", "Sales"), [
    { sheet: "Sales", address: "A2" },
    { sheet: "Lookup", address: "A:C" },
  ]);
  assert.deepEqual(formulaReferences("=INDEX('Ref ''26'!$1:$5,2,3)", "Sales"), [{ sheet: "Ref '26", address: "1:5" }]);
  assert.deepEqual(formulaReferences("=SUM(Sales[Q1])+B2", "Dashboard"), [{ sheet: "Dashboard", address: "B2" }]);
  // A name that merely ends in something cell-shaped is not a reference.
  assert.deepEqual(formulaReferences("=Rate2024*2", "Sales"), []);
  assert.deepEqual(formulaReferences("=A1&B2", "Sales"), [
    { sheet: "Sales", address: "A1" },
    { sheet: "Sales", address: "B2" },
  ]);
  // Text is not read, and a quoted sheet name is unquoted.
  assert.deepEqual(formulaReferences('=IF(A1="see B2","yes","no")', "Sales"), [{ sheet: "Sales", address: "A1" }]);
  assert.deepEqual(formulaReferences("='My Sheet'!B4", "Sales"), [{ sheet: "My Sheet", address: "B4" }]);
  assert.deepEqual(formulaReferences("='O''Brien'!B4", "Sales"), [{ sheet: "O'Brien", address: "B4" }]);
  assert.deepEqual(formulaReferences("", "Sales"), []);
  assert.deepEqual(formulaReferences(null), []);
  assert.deepEqual(formulaReferences("=LOG10(A1)", "Sales"), [{ sheet: "Sales", address: "A1" }], "a call is not a reference but its argument is");
});

test("a string that starts with = is a formula only when it is shaped like one", () => {
  for (const formula of ["=SUM(B3:B10)", "=AVERAGE(B2:B9)", "=B14-B4", "=+2", "=-B4", "=2*(B3+B4)", '=A1&" of "&B1', "=(B4-B2)/B2", "=Sales!B4", "=IFERROR(A1/B1,0)"]) {
    assert.equal(looksLikeFormula(formula), true, `${formula} is a formula`);
  }
  for (const text of ["= not applicable", "=see note", "=  ", "=", "B4-B2", "=B14-", "=SUM(", "=SUM(A1", "=1 2", "=SUM A1", '=A1&"unclosed', "=-", "=SUM(A1))", '="a" "b"', "=(A1))", '=SUM("unclosed', "=(B4-B2", "=(1 2)"]) {
    assert.equal(looksLikeFormula(text), false, `${JSON.stringify(text)} is text`);
  }
  assert.equal(looksLikeFormula(42), false, "only a string can be a formula");
  assert.equal(looksLikeFormula(null), false);
  assert.equal(looksLikeFormula("  =SUM(A1)  "), true, "surrounding space does not stop it being a formula");
  // A call whose string argument is half-written is text: nothing can be counted after it.
  assert.equal(looksLikeFormula('=SUM("unclosed)'), false);
  assert.equal(looksLikeFormula('=SUM("a(b")+1'), true, "a pair of quotes does not hide the bracket count");
  // A percentage, a decimal without a leading zero, and a quoted string are operands.
  assert.equal(looksLikeFormula("=50%"), true);
  assert.equal(looksLikeFormula("=.5*2"), true);
  assert.equal(looksLikeFormula('="a"&"b"'), true);
  assert.equal(looksLikeFormula("=-.5"), true);
  // A bare range is not an operand in this grammar — "=B1:B4" is text, and the sheet shows it.
  assert.equal(looksLikeFormula("=B1:B4"), false);
});

test("parseRange unescapes doubled apostrophes in quoted sheet names", () => {
  assert.deepEqual(parseRange("'Q1 ''26 Revenue'!A1:D10"), {
    sheet: "Q1 '26 Revenue",
    start: { row: 1, col: 1 },
    end: { row: 10, col: 4 },
  });
  assert.equal(parseRange("'O''Brien'!B:B").sheet, "O'Brien");
});

test("qualifyFormula leaves bracketed structured table references untouched", () => {
  assert.equal(qualifyFormula("=SUM(Sales[Q1])", "Dashboard"), "=SUM(Sales[Q1])");
  assert.equal(qualifyFormula("=SUM(Sales[[#Data],[M12]])+B2", "Dashboard"), "=SUM(Sales[[#Data],[M12]])+'Dashboard'!B2");
  assert.equal(qualifyFormula("=[@Price]*[@Qty]+C1", "Orders"), "=[@Price]*[@Qty]+'Orders'!C1");
  assert.equal(qualifyFormula("=INDEX(Sales[Y1],MATCH(A2,Sales[ID],0))", "Summary"), "=INDEX(Sales[Y1],MATCH('Summary'!A2,Sales[ID],0))");
});

test("looksLikeFormula accepts comparisons, unary operators, spill refs, scientific notation, escaped quotes, named ranges, and table refs", () => {
  for (const formula of [
    "=A1>=10",
    "=A1<=B1",
    '=A1<>""',
    "=A1*-1",
    "=A1/+2",
    "=@A1",
    "=A1+@B1",
    "=A1*--B1",
    "=A2#*1.1",
    "=Sales!A2#",
    "=1e6",
    "=1.5e-3*A1",
    "=2.5E+10+B1",
    '="Say ""hi"""',
    '=IF(A1="","a""b","c")',
    '=SUM("a""b")+1',
    "=B2*TaxRate",
    "=TaxRate*1.05",
    "=-(TaxRate)",
    "=TRUE",
    "=FALSE",
    "=A1=TRUE",
    "=[@Price]*[@Qty]",
    "=Table1[@Rev]",
    "=Table1[[#Totals],[Rev]]",
    "=Table1[Net-Gross]+1",
  ]) {
    assert.equal(looksLikeFormula(formula), true, `${formula} should be a formula`);
  }
  for (const text of [
    "= TBC",
    "=foo@bar",
    "=@",
    "=A1*-",
    "=A1==B1",
    '="a""',
    "=Table1[@Rev",
    "=Table1[@Rev]]",
    "=[TBD]",
    "=[]",
  ]) {
    assert.equal(looksLikeFormula(text), false, `${JSON.stringify(text)} should be text`);
  }
});
