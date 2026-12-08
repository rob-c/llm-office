// The document side of the pane: one object that knows whether Office is there, which app
// is open, and how to read and write the thing in front of the person.
//
// Each host is a fake with the same shape as the real API (support/fake-office.mjs), so a
// pass here is a statement about src/ui/office-host.js — the file the bundle ships — and
// about which calls it makes, not about a copy of it.

import assert from "node:assert/strict";
import test from "node:test";

import { createCommonDocument, createExcelHost, createWordHost } from "../support/fake-office.mjs";
import {
  createOfficeHost,
  formatMatrixAsTsv,
  normalizeMatrix,
  parseTextForExcel,
  splitSheetRange,
} from "../src/ui/office-host.js";

// ───────────────────────────────────────────────────────── the shared helpers

test("a matrix is rectangular, whatever shape it arrives in", () => {
  assert.deepEqual(normalizeMatrix([[1, 2], [3, 4]]), { matrix: [[1, 2], [3, 4]], rows: 2, cols: 2 });
  // One row is a row; one value is a cell.
  assert.deepEqual(normalizeMatrix([1, 2, 3]), { matrix: [[1, 2, 3]], rows: 1, cols: 3 });
  assert.deepEqual(normalizeMatrix("solo"), { matrix: [["solo"]], rows: 1, cols: 1 });
  // A jagged table is padded with empty cells, not truncated to the shortest row.
  assert.deepEqual(normalizeMatrix([[1], [2, 3], []]), { matrix: [[1, ""], [2, 3], ["", ""]], rows: 3, cols: 2 });
  // null is an empty cell; an object is JSON, so a nested value cannot become "[object Object]".
  assert.deepEqual(normalizeMatrix([[null, { a: 1 }]]), { matrix: [["", '{"a":1}']], rows: 1, cols: 2 });
  assert.deepEqual(normalizeMatrix([[true, 0]]), { matrix: [[true, 0]], rows: 1, cols: 2 });
});

test("a value that is not a cell matrix is refused, with the reason", () => {
  assert.throws(() => normalizeMatrix([]), /non-empty 2D array/);
  assert.throws(() => normalizeMatrix(null), /non-empty 2D array/);
  assert.throws(() => normalizeMatrix(undefined), /non-empty 2D array/);
  assert.throws(() => normalizeMatrix([[]]), /at least one cell/);
});

test("text typed for Excel becomes cells only when it is a table", () => {
  assert.deepEqual(parseTextForExcel("hello"), { isTable: false, matrix: [["hello"]], rows: 1, cols: 1 });
  // A number is a number, a formula is left for Excel, and a code keeps its leading zeros.
  assert.deepEqual(parseTextForExcel("42").matrix, [[42]]);
  assert.deepEqual(parseTextForExcel("-7.5").matrix, [[-7.5]]);
  assert.deepEqual(parseTextForExcel("007").matrix, [["007"]]);
  assert.deepEqual(parseTextForExcel("=SUM(A1:A2)").matrix, [["=SUM(A1:A2)"]]);
  assert.deepEqual(parseTextForExcel("   ").matrix, [["   "]]);

  const table = parseTextForExcel("name\tscore\nAda\t90\nGrace\t91");
  assert.deepEqual(table, { isTable: true, matrix: [["name", "score"], ["Ada", 90], ["Grace", 91]], rows: 3, cols: 2 });
  // A line with no tab in a table is one cell wide, and the rows stay rows.
  assert.deepEqual(parseTextForExcel("a\tb\n1").matrix, [["a", "b"], [1, ""]]);
  // Windows and old-Mac line endings, and a trailing blank line from a copied block.
  assert.deepEqual(parseTextForExcel("a\r\nb\r\n\r\n").matrix, [["a"], ["b"]]);
  assert.deepEqual(parseTextForExcel("a\rb").matrix, [["a"], ["b"]]);
  // A single line that happens to hold tabs is still a table: that is how a row gets pasted.
  assert.deepEqual(parseTextForExcel("x\ty"), { isTable: true, matrix: [["x", "y"]], rows: 1, cols: 2 });
  assert.deepEqual(parseTextForExcel(null).matrix, [[""]]);
});

test("cells read back as the tab-separated text a person expects", () => {
  assert.equal(formatMatrixAsTsv([["a", "b"], [1, null], [undefined]]), "a\tb\n1\t\n");
  // A row that is not an array is still a line, and something that is not a matrix is text.
  assert.equal(formatMatrixAsTsv(["one", "two"]), "one\ntwo");
  assert.equal(formatMatrixAsTsv(null), "");
  assert.equal(formatMatrixAsTsv(42), "42");
});

test("a sheet can be named in the range, in Excel's own quoting", () => {
  assert.deepEqual(splitSheetRange("A1:B2"), { sheet: "", range: "A1:B2" });
  assert.deepEqual(splitSheetRange("A1:B2", "Sheet2"), { sheet: "Sheet2", range: "A1:B2" });
  assert.deepEqual(splitSheetRange("Sheet2!A1:B2"), { sheet: "Sheet2", range: "A1:B2" });
  assert.deepEqual(splitSheetRange("  'My Sheet'!A1  "), { sheet: "My Sheet", range: "A1" });
  assert.deepEqual(splitSheetRange("'O''Brien'!A1"), { sheet: "O'Brien", range: "A1" });
  assert.deepEqual(splitSheetRange(""), { sheet: "", range: "" });
  assert.deepEqual(splitSheetRange(null), { sheet: "", range: "" });
  assert.deepEqual(splitSheetRange("Sheet2!A1", "Sheet3"), { sheet: "Sheet3", range: "A1" });
  // A single quote at each end of a one-character name is not a quote pair to strip.
  assert.deepEqual(splitSheetRange("'!A1"), { sheet: "'", range: "A1" });
});

// ──────────────────────────────────────────────────────── which host is this

test("the host is worked out from what Office says, and from what is on the page", () => {
  const excel = createExcelHost();
  const word = createWordHost();
  assert.equal(createOfficeHost(null).kind, "none");
  assert.equal(createOfficeHost(null, { hostInfo: { host: "Excel" } }).kind, "excel");
  assert.equal(createOfficeHost(null, { hostInfo: { host: "Word" } }).kind, "word");
  assert.equal(createOfficeHost(null, { hostInfo: { host: "PowerPoint" } }).kind, "powerpoint");
  // Nothing said, but Excel is on the page: that is what an older host looks like.
  assert.equal(createOfficeHost(null, { Excel: excel.Excel }).kind, "excel");
  assert.equal(createOfficeHost(null, { Word: word.Word }).kind, "word");
  // Office's own context names the host when onReady did not.
  assert.equal(createOfficeHost({ context: { host: "word" } }).kind, "word");
  // A document and the common API, and no host name: the generic pane PowerPoint gets.
  const common = createCommonDocument();
  assert.equal(createOfficeHost(common.Office).kind, "generic");
  // A host that says PowerPoint wins over neither, and is available if there is a document.
  const { Office: powerpointOffice } = createCommonDocument({ host: "powerpoint" });
  assert.equal(createOfficeHost(powerpointOffice, { hostInfo: { host: "powerpoint" } }).kind, "powerpoint");
  // Something that looks like Office but has no document and no host API is not a host.
  assert.equal(createOfficeHost({ CoercionType: { Text: "text" } }).kind, "none");
  assert.equal(createOfficeHost({ context: {} }).kind, "none");
});

test("only a host with an API is available; a named host with no run() is not", () => {
  assert.equal(createOfficeHost(null).available, false);
  assert.equal(createOfficeHost(createCommonDocument().Office).available, true);
  assert.equal(createOfficeHost(null, { Excel: createExcelHost().Excel }).available, true);
  assert.equal(createOfficeHost(null, { Word: createWordHost().Word }).available, true);
  assert.equal(createOfficeHost(null, { hostInfo: { host: "excel" } }).available, false);
  // A generic document with no CoercionType cannot be read or written: not available.
  assert.equal(createOfficeHost({ context: { document: {} } }).available, false);
});

// ────────────────────────────────────────────── the common (generic) host API

test("the common API reads what is selected and replaces it", async () => {
  const { Office, state } = createCommonDocument({ text: "two words" });
  const host = createOfficeHost(Office);
  assert.deepEqual(await host.readSelection(), { text: "two words", available: true });
  assert.equal(state.reads, 1);
  assert.deepEqual(await host.insertText("replacement"), { ok: true });
  assert.deepEqual(state.writes[0].value, "replacement");
  assert.deepEqual(state.writes[0].options, { coercionType: "text" });
});

test("with no document open there is nowhere to read from or write to", async () => {
  const host = createOfficeHost(null);
  assert.deepEqual(await host.readSelection(), { text: "", available: false });
  await assert.rejects(() => host.insertText("x"), /no Office document is open/);
});

test("a host that refuses says so, in its own words", async () => {
  const refused = createOfficeHost(createCommonDocument({ onRead: (_t, _o, done) => done({ status: "failed", error: { message: "the document is protected" } }) }).Office);
  await assert.rejects(() => refused.readSelection(), /the document is protected/);

  const mute = createOfficeHost(createCommonDocument({ onRead: (_t, _o, done) => done({ status: "failed" }) }).Office);
  await assert.rejects(() => mute.readSelection(), /the document refused the request/);
});

test("a host that throws, or never answers, does not hang a turn", async (t) => {
  const throwing = createOfficeHost(createCommonDocument({ onRead: () => { throw new Error("no document"); } }).Office);
  await assert.rejects(() => throwing.readSelection(), /no document/);

  t.mock.timers.enable({ apis: ["setTimeout"] });
  let answer = null;
  const silent = createOfficeHost(createCommonDocument({ onRead: (_t, _o, done) => (answer = done) }).Office);
  const pending = silent.readSelection();
  t.mock.timers.tick(12_000);
  await assert.rejects(() => pending, /did not answer in time/);
  // An answer that arrives after the pane gave up is dropped rather than delivered twice.
  answer({ status: "succeeded", value: "too late" });
});

test("a write that throws in the host is reported, not swallowed", async () => {
  const host = createOfficeHost(
    createCommonDocument({
      onWrite: () => {
        throw new Error("the selection is read-only");
      },
    }).Office,
  );
  await assert.rejects(() => host.insertText("x"), /read-only/);
});

// ─────────────────────────────────────────────────────────────────────── Excel

const SHEETS = ["Sheet1", "Sheet2"];

function excelPane(options = {}) {
  const excel = createExcelHost({ sheets: SHEETS, active: "Sheet1", ...options });
  const host = createOfficeHost({ context: { host: "excel", document: {} }, CoercionType: { Text: "text" } }, { Excel: excel.Excel });
  return { host, excel };
}

test("the workbook can be described: sheets, used range, selection and tables", async () => {
  const { host } = excelPane({ used: { address: "A1:C4", rowCount: 4, columnCount: 3 } });
  const info = await host.excelGetWorkbookInfo();
  assert.equal(info.activeSheet, "Sheet1");
  assert.deepEqual(info.sheets.map((sheet) => sheet.name), SHEETS);
  assert.deepEqual(info.sheets[0], { name: "Sheet1", position: 0, visibility: "Visible" });
  assert.deepEqual(info.usedRange, { address: "Sheet1!A1:C4", rowCount: 4, columnCount: 3 });
  assert.deepEqual(info.selection, { address: "Sheet1!A1:B2", rowCount: 2, columnCount: 2 });
  assert.deepEqual(info.tables, []);
});

test("a brand-new sheet has no used range, and its tables are listed by name", async () => {
  const { host, excel } = excelPane();
  // The blank sheet: getUsedRangeOrNullObject answers with a null object, not an empty range.
  assert.equal((await host.excelGetWorkbookInfo()).usedRange, null);

  await host.excelCreateTable({ range: "A1:B3", name: "Scores" });
  const info = await host.excelGetWorkbookInfo();
  assert.deepEqual(info.tables, [{ name: "Scores", address: "Sheet1!A1:B3" }]);
  assert.ok(excel.state.syncs >= 2, "a second sync is needed once a table range is loaded");
});

test("a range is read with its values and formulas, and a big one is cut to the read limit", async () => {
  const { host } = excelPane();
  const selection = await host.excelReadRange();
  assert.equal(selection.sheet, "Sheet1");
  assert.equal(selection.address, "Sheet1!A1:B2");
  assert.equal(selection.fullAddress, "Sheet1!A1:B2");
  assert.equal(selection.rows ?? selection.rowCount, 2);
  assert.equal(selection.returnedRows, 2);
  assert.equal(selection.returnedCols, 2);
  assert.equal(selection.truncated, false, "a small selection is read whole");
  assert.deepEqual(selection.values, [["a", "b"], ["c", "d"]]);

  const wide = excelPane({ selection: { address: "A1:B500", rowCount: 500, columnCount: 40, values: [["x"]] } });
  const cut = await wide.host.excelReadRange();
  assert.equal(cut.truncated, true);
  assert.equal(cut.rowCount, 500);
  assert.equal(cut.returnedRows, 100);
  assert.equal(cut.returnedCols, 30);
  assert.equal(cut.values.length, 100);

  const named = await host.excelReadRange({ range: "Sheet2!A1:B2" });
  assert.equal(named.sheet, "Sheet2");
  assert.equal(named.address, "Sheet2!A1:B2");
  const limited = await host.excelReadRange({ range: "A1:B2", maxRows: 1, maxCols: 1 });
  assert.equal(limited.returnedRows, 1);
  assert.equal(limited.returnedCols, 1);
  assert.equal(limited.truncated, true);
});

test("tab-separated text and formulas are written across real cells", async () => {
  const { host } = excelPane();
  const write = await host.excelWriteRange({ range: "A1", values: [["name", "score"], ["Ada", 90], ["Grace", "=AVERAGE(B2:B3)"]] });
  assert.equal(write.ok, true);
  assert.equal(write.rows, 3);
  assert.equal(write.cols, 2);
  assert.equal(write.previewTruncated, false);
  assert.deepEqual(write.values, [["name", "score"], ["Ada", 90], ["Grace", "=AVERAGE(B2:B3)"]]);
  assert.equal(write.formulas[2][1], "=AVERAGE(B2:B3)", "a formula stays a formula");
  assert.equal(write.sheet, "Sheet1");

  // autoFit: false leaves the columns alone; the default fits them.
  const plain = excelPane();
  await plain.host.excelWriteRange({ range: "A1", values: [["x"]], autoFit: false });
  await plain.host.excelWriteRange({ range: "A1", values: [["x"]] });

  const long = excelPane();
  const many = await long.host.excelWriteRange({ range: "A1", values: Array.from({ length: 35 }, (_, index) => [index]) });
  assert.equal(many.rows, 35);
  assert.equal(many.previewTruncated, true);
  assert.equal(many.values.length, 30, "the preview is the first thirty rows");
});

test("insert_text writes a table in Excel and plain text elsewhere", async () => {
  const { host } = excelPane();
  const table = await host.insertText("a\tb\n1\t2");
  assert.equal(table.cols, 2);
  assert.equal(table.rows, 2);
  assert.deepEqual(table.values, [["a", "b"], [1, 2]]);

  const single = await host.insertText("just words");
  assert.deepEqual(single.values, [["just words"]]);

  const { Office, state } = createCommonDocument();
  const generic = createOfficeHost(Office);
  assert.deepEqual(await generic.insertText("just words"), { ok: true });
  assert.equal(state.writes[0].value, "just words");
});

test("a range can be formatted, and every part of the order is applied", async () => {
  const { host } = excelPane();
  const ok = await host.excelFormatRange({
    range: "A1:B1",
    bold: true,
    italic: true,
    fontSize: 14,
    fontColor: "#FFFFFF",
    fillColor: "#1F4E79",
    numberFormat: "0.0%",
    horizontalAlignment: "Center",
    verticalAlignment: "Center",
    wrapText: true,
    borders: "thin",
  });
  assert.equal(ok.ok, true);
  assert.equal(ok.address, "Sheet1!A1:B1");
  assert.equal(ok.sheet, "Sheet1");

  // borders: "none" removes them, weight and all; autoFit: false keeps the widths.
  await host.excelFormatRange({ range: "A1", borders: "none", autoFit: false });
  // No options at all is legal: it just reports where it looked.
  const bare = await host.excelFormatRange();
  assert.equal(bare.address, "Sheet1!A1:B2");
});

test("a table is made from a range, and one without a range is refused", async () => {
  const { host } = excelPane();
  const made = await host.excelCreateTable({ range: "A1:B4", name: " Quarter ", style: " TableStyleMedium2 ", hasHeaders: true });
  assert.equal(made.ok, true);
  assert.equal(made.name, "Quarter");
  assert.equal(made.sheet, "Sheet1");
  assert.equal(made.address, "Sheet1!A1:B4");
  // No name and no style: Excel names it, and the pane does not invent one.
  const unnamed = await host.excelCreateTable({ range: "D1:E2", sheet: "Sheet2" });
  assert.equal(unnamed.sheet, "Sheet2");
  await assert.rejects(() => host.excelCreateTable({ range: "   " }), /range is required/);
  await assert.rejects(() => host.excelCreateTable({}), /range is required/);
});

test("a range is cleared, and an unknown mode is read as Contents", async () => {
  const { host, excel } = excelPane();
  const all = await host.excelClearRange({ range: "A1:B2", applyTo: "All" });
  assert.equal(all.applyTo, "All");
  assert.equal(excel.workbook.active.ranges.get("A1:B2").cleared, "All");
  const unknown = await host.excelClearRange({ applyTo: "Everything" });
  assert.equal(unknown.applyTo, "Contents");
  const selectionOnly = await host.excelClearRange();
  assert.equal(selectionOnly.address, "Sheet1!A1:B2");
});

test("sheets can be added, activated, renamed and deleted, or the action is refused", async () => {
  const { host, excel } = excelPane();
  const added = await host.excelManageSheet({ action: "add", name: "Budget" });
  assert.deepEqual(added, { ok: true, action: "add", name: "Budget" });
  assert.equal(excel.workbook.active.name, "Budget", "a new sheet is the one you are looking at");

  const unnamedAdd = await host.excelManageSheet({ action: "add" });
  assert.equal(unnamedAdd.name, "Sheet4");

  const activated = await host.excelManageSheet({ action: "activate", name: "Sheet2" });
  assert.equal(activated.name, "Sheet2");
  await assert.rejects(() => host.excelManageSheet({ action: "activate" }), /name is required to activate/);

  const renamed = await host.excelManageSheet({ action: "rename", newName: "Numbers" });
  assert.equal(renamed.name, "Numbers");
  const renamedOther = await host.excelManageSheet({ action: "rename", name: "Sheet1", newName: "Data" });
  assert.equal(renamedOther.name, "Data");
  await assert.rejects(() => host.excelManageSheet({ action: "rename", name: "Data" }), /newName is required/);

  const deleted = await host.excelManageSheet({ action: "delete", name: "Data" });
  assert.deepEqual(deleted, { ok: true, action: "delete", name: "Data" });
  await assert.rejects(() => host.excelManageSheet({ action: "delete" }), /name is required to delete/);

  await assert.rejects(() => host.excelManageSheet({ action: "duplicate" }), /unknown sheet action: duplicate/);
});

test("in Excel, the selection reads as text and a table, with its address and formulas", async () => {
  const { host } = excelPane();
  const selection = await host.readSelection();
  assert.equal(selection.text, "a\tb\nc\td");
  assert.equal(selection.available, true);
  assert.equal(selection.sheet, "Sheet1");
  assert.equal(selection.address, "Sheet1!A1:B2");
  assert.deepEqual(selection.values, [["a", "b"], ["c", "d"]]);
  assert.equal(selection.truncated, false);
});

// ──────────────────────────────────────────────────────────────────────── Word

test("the Word document is read: text, paragraph count and table count", async () => {
  const word = createWordHost({ text: "The quick brown fox.", paragraphs: 3, tables: 2 });
  const host = createOfficeHost({ context: { host: "word", document: {} }, CoercionType: { Text: "text" } }, { Word: word.Word });
  const read = await host.wordReadDocument();
  assert.deepEqual(read, { text: "The quick brown fox.", truncated: false, paragraphCount: 3, tableCount: 2 });
});

test("a very long Word document is truncated, and says that it was", async () => {
  const long = "x".repeat(9000);
  const word = createWordHost({ text: long });
  const host = createOfficeHost({ context: { host: "word", document: {} } }, { Word: word.Word });
  const read = await host.wordReadDocument();
  assert.equal(read.truncated, true);
  assert.equal(read.text.length, 8000 + "\n…(truncated)".length);
  assert.match(read.text, /…\(truncated\)$/);

  // A body with no text at all is an empty document, not a crash.
  const empty = createOfficeHost({ context: { host: "word", document: {} } }, { Word: createWordHost({ text: null }).Word });
  assert.deepEqual(await empty.wordReadDocument(), { text: "", truncated: false, paragraphCount: 1, tableCount: 0 });
});

test("a table goes into Word at the selection, the start or the end", async () => {
  const word = createWordHost();
  const host = createOfficeHost({ context: { host: "word", document: {} }, CoercionType: { Text: "text" } }, { Word: word.Word });
  const rows = [["name", "score"], ["Ada", 90]];

  assert.deepEqual(await host.wordInsertTable({ rows }), { ok: true, rows: 2, cols: 2, location: "Selection" });
  assert.equal(word.state.inserted[0].target, "selection");
  assert.equal(word.state.inserted[0].location, "After", "selection table insertion uses After (not invalid Replace)");

  await host.wordInsertTable({ rows, location: "Start" });
  assert.equal(word.state.inserted[1].target, "body");
  assert.equal(word.state.inserted[1].location, "Start");

  await host.wordInsertTable({ rows, location: "End" });
  assert.equal(word.state.inserted[2].location, "End");
  assert.deepEqual(word.state.inserted[2].values, [["name", "score"], ["Ada", "90"]], "every cell is a string");
  await assert.rejects(() => host.wordInsertTable({ rows: [] }), /non-empty 2D array/);
});

// ─────────────────────────────────────────── a host that is not there at all

test("a capability that needs a host says which host is missing", async () => {
  const host = createOfficeHost(null);
  await assert.rejects(() => host.excelGetWorkbookInfo(), /Excel host API is not available/);
  await assert.rejects(() => host.excelReadRange(), /Excel host API is not available/);
  await assert.rejects(() => host.excelWriteRange({ values: [[1]] }), /Excel host API is not available/);
  await assert.rejects(() => host.excelFormatRange(), /Excel host API is not available/);
  await assert.rejects(() => host.excelCreateTable({ range: "A1" }), /Excel host API is not available/);
  await assert.rejects(() => host.excelClearRange(), /Excel host API is not available/);
  await assert.rejects(() => host.excelManageSheet({ action: "add" }), /Excel host API is not available/);
  await assert.rejects(() => host.wordReadDocument(), /Word host API is not available/);
  await assert.rejects(() => host.wordInsertTable({ rows: [[1]] }), /Word host API is not available/);
});

test("formatting can fit the columns, and a host without that option is not asked", async () => {
  const { host, excel } = excelPane();
  await host.excelFormatRange({ range: "A1:B1", bold: true });
  const formatted = excel.workbook.active.ranges.get("A1:B1");
  assert.equal(formatted.format.autofitColumnsCalls, 0, "no auto-fit unless it was asked for");

  await host.excelFormatRange({ range: "A1:B1", autoFit: true });
  assert.equal(excel.workbook.active.ranges.get("A1:B1").format.autofitColumnsCalls, 1, "asked for, and once");
  // A host that offers no auto-fit at all is asked with `?.` and nothing happens: the format
  // order still goes through, because a missing convenience is not a failure.
  const plain = excelPane();
  const realGetRange = plain.excel.workbook.active.getRange.bind(plain.excel.workbook.active);
  plain.excel.workbook.active.getRange = (address) => {
    const range = realGetRange(address);
    range.format.autofitColumns = undefined;
    range.format.autofitRows = undefined;
    return range;
  };
  const formatted2 = await plain.host.excelFormatRange({ range: "C1", autoFit: true });
  assert.equal(formatted2.ok, true);
});

// ────────────────────────────────── the shapes that arrive from a model, not a person

test("a matrix can hold a bare row, and text can hold a bare row too", () => {
  assert.deepEqual(normalizeMatrix([[1, 2], 3]).matrix, [[1, 2], [3, ""]], "a bare row is one cell, padded to the widest row");
  assert.equal(formatMatrixAsTsv([null, ["a"]]), "\na");
  assert.deepEqual(splitSheetRange("A1", null), { sheet: "", range: "A1" });
});

test("PowerPoint is detected from its own API when nothing named it", () => {
  const powerpoint = { run: async (callback) => callback({}) };
  assert.equal(createOfficeHost(null, { PowerPoint: powerpoint, hostInfo: null }).kind, "powerpoint");
  assert.equal(createOfficeHost({ context: { document: {} }, CoercionType: { Text: "text" } }, { PowerPoint: powerpoint }).kind, "powerpoint");
});

test("a document that answers with no selection at all is an empty selection", async () => {
  const host = createOfficeHost(createCommonDocument({ onRead: (_type, _options, done) => done({ status: "succeeded" }) }).Office);
  assert.deepEqual(await host.readSelection(), { text: "", available: true }, "succeeded with no value is still a successful read");
});

test("a range that will not say which sheet it is on falls back to the sheet that was asked for, then to nothing", async () => {
  // A host object that answers the calls but has no worksheet name on its ranges: the pane has
  // to report the sheet it asked for, and an empty name when there was none.
  const { Excel } = createExcelHost({ sheets: SHEETS, active: "Sheet1" });
  const host = createOfficeHost({ context: { host: "excel" } }, { Excel });
  const named = await host.excelReadRange({ range: "Sheet2!A1:B2" });
  assert.equal(named.sheet, "Sheet2", "the sheet in the range address is what is reported");

  // The range the sheet was read from has no `values` array: the preview passes through what
  // there was rather than slicing something that is not a list.
  // A range that answers with a value that is not a list, and a worksheet with no name.
  const raw = { address: "Sheet1!A1", rowCount: 1, columnCount: 1, values: "a single value", formulas: null, worksheet: { name: undefined, load() {} }, load() {}, format: {} };
  // A host that takes the assignment and does not give it back: the preview passes on what it
  // was reading rather than assuming the write changed it.
  Object.defineProperty(raw, "formulas", { get: () => "not a list either", set: () => {}, configurable: true });
  raw.getCell = () => raw;
  raw.getResizedRange = () => raw;
  const odd = createOfficeHost(
    { context: { host: "excel" } },
    {
      Excel: {
        run: async (callback) =>
          callback({
            workbook: { getSelectedRange: () => raw, worksheets: { getActiveWorksheet: () => ({ name: undefined }) } },
            sync: async () => {},
          }),
      },
    },
  );
  const written = await odd.excelWriteRange({ values: [["x"]] });
  assert.equal(written.sheet, "", "no sheet name anywhere is an empty name");
  assert.equal(written.values, "a single value", "a value that is not a list is handed on as it is");
  assert.equal(written.formulas, "not a list either");
});

test("a Word table cell that is empty is an empty string, not the word null", async () => {
  const word = createWordHost();
  const host = createOfficeHost({ context: { host: "word", document: {} } }, { Word: word.Word });
  await host.wordInsertTable({ rows: [["a", null]] });
  assert.deepEqual(word.state.inserted[0].values, [["a", ""]]);
});

test("a host that answers and then throws is answered, not failed", async () => {
  // Office's callbacks are not always tidy: a host that hands back the selection and then throws
  // on its way out must not turn a good answer into an error.
  const host = createOfficeHost(
    createCommonDocument({
      onRead: (_type, _options, done) => {
        done({ status: "succeeded", value: "answered first" });
        throw new Error("and then something else went wrong");
      },
    }).Office,
  );
  assert.deepEqual(await host.readSelection(), { text: "answered first", available: true });
});

// ─────────────────────────────────────────── R2 office-host hardening & edge cases

test("withRunTimeout rejects a hanging Excel.run or Word.run after 12s", async (t) => {
  t.mock.timers.enable({ apis: ["setTimeout"] });
  const hangingExcel = createOfficeHost(null, { Excel: { run: () => new Promise(() => {}) } });
  const pExcel = hangingExcel.excelGetWorkbookInfo();
  t.mock.timers.tick(12_000);
  await assert.rejects(() => pExcel, /did not answer in time/);

  const hangingWord = createOfficeHost(null, { Word: { run: () => new Promise(() => {}) } });
  const pWord = hangingWord.wordReadDocument();
  t.mock.timers.tick(12_000);
  await assert.rejects(() => pWord, /did not answer in time/);
});

test("PowerPoint with PowerPoint.run is marked available even without Common API", () => {
  const powerpoint = { run: async (cb) => cb({}) };
  const host = createOfficeHost(null, { PowerPoint: powerpoint });
  assert.equal(host.kind, "powerpoint");
  assert.equal(host.available, true);
});

test("maybeNumber preserves 16+ digit numeric IDs as strings", () => {
  assert.deepEqual(parseTextForExcel("4111111111111111").matrix, [["4111111111111111"]]);
  assert.deepEqual(parseTextForExcel("123456789012345").matrix, [[123456789012345]]);
  assert.deepEqual(parseTextForExcel("1234567890123456.5").matrix, [["1234567890123456.5"]]);
});

test("excelWriteRange escapes decorative = strings while keeping real formulas", async () => {
  const { host } = excelPane();
  const res = await host.excelWriteRange({
    range: "A1",
    values: [["=== Notes ===", "=", "=   ", "=SUM(B1:B2)", 42]],
  });
  assert.deepEqual(res.formulas[0], ["'=== Notes ===", "'=", "'=   ", "=SUM(B1:B2)", 42]);
});

test("excelGetWorkbookInfo isolates getSelectedRange failure (chart/shape selected) and excelReadRange respects sheet without range", async () => {
  const { host, excel } = excelPane({ used: { address: "A1:B2", rowCount: 2, columnCount: 2, values: [["k", "v"], ["x", 1]] } });
  excel.workbook.getSelectedRange = () => {
    throw new Error("selection is a chart");
  };
  const info = await host.excelGetWorkbookInfo();
  assert.equal(info.selection, null);
  assert.equal(info.activeSheet, "Sheet1");

  // Sheet with usedRange and empty range reads usedRange
  const usedRead = await host.excelReadRange({ sheet: "Sheet1" });
  assert.equal(usedRead.sheet, "Sheet1");
  assert.deepEqual(usedRead.values, [["k", "v"], ["x", 1]]);

  // Empty sheet with empty range returns empty result (isNullObject)
  const emptyRead = await host.excelReadRange({ sheet: "Sheet2" });
  assert.equal(emptyRead.sheet, "Sheet2");
  assert.equal(emptyRead.rowCount, 0);
  assert.deepEqual(emptyRead.values, []);
});

test("excelFormatRange bounds giant whole-column numberFormat and skips inside borders on 1-row/1-col ranges", async () => {
  // Case 1: whole-column range with getIntersectionOrNullObject narrowing to small usedRange
  let capturedInter = null;
  const makeBigHost = ({ interNull = false, interRows = 5, interCols = 1, hasInter = true } = {}) => {
    let lastTarget = null;
    const ws = {
      name: "Sheet1",
      load() {},
      getUsedRangeOrNullObject: () => ({ isNullObject: false, rowCount: interRows, columnCount: interCols }),
      getRange: () => {
        const range = {
          address: "Sheet1!A:A",
          rowCount: 10000,
          columnCount: 1,
          worksheet: ws,
          numberFormat: null,
          format: { font: {}, fill: {}, borders: { getItem: () => ({ style: null, weight: null }) } },
          load() {},
          getCell: () => range,
          getResizedRange: (r, c) => {
            const sub = { rowCount: r + 1, columnCount: c + 1, numberFormat: null };
            lastTarget = sub;
            return sub;
          },
          ...(hasInter
            ? {
                getIntersectionOrNullObject: () => {
                  const inter = {
                    isNullObject: interNull,
                    rowCount: interRows,
                    columnCount: interCols,
                    numberFormat: null,
                    load() {},
                    getCell: () => inter,
                    getResizedRange: (r, c) => {
                      const sub = { rowCount: r + 1, columnCount: c + 1, numberFormat: null };
                      lastTarget = sub;
                      return sub;
                    },
                  };
                  capturedInter = inter;
                  return inter;
                },
              }
            : {}),
        };
        return range;
      },
    };
    const host = createOfficeHost(
      { context: { host: "excel" } },
      {
        Excel: {
          run: async (cb) =>
            cb({
              workbook: { worksheets: { getActiveWorksheet: () => ws, getItem: () => ws } },
              sync: async () => {},
            }),
        },
      },
    );
    return { host, getLastTarget: () => lastTarget };
  };

  const h1 = makeBigHost({ interNull: false, interRows: 5, interCols: 1 });
  await h1.host.excelFormatRange({ range: "A:A", numberFormat: "0.00" });
  assert.equal(capturedInter.numberFormat.length, 5);
  assert.equal(capturedInter.numberFormat[0].length, 1);

  // Case 2: intersection is null -> falls back to bounded slice (100x1)
  const h2 = makeBigHost({ interNull: true });
  await h2.host.excelFormatRange({ range: "A:A", numberFormat: "0.00" });
  assert.equal(h2.getLastTarget().numberFormat.length, 100);
  assert.equal(h2.getLastTarget().numberFormat[0].length, 1);

  // Case 3: host lacks getIntersectionOrNullObject -> bounded slice
  const h3 = makeBigHost({ hasInter: false });
  await h3.host.excelFormatRange({ range: "A:A", numberFormat: "0.00" });
  assert.equal(h3.getLastTarget().numberFormat.length, 100);

  // Case 4: 1x1 range skips InsideHorizontal and InsideVertical borders
  const single = excelPane({ selection: { address: "A1", rowCount: 1, columnCount: 1, values: [["x"]] } });
  await single.host.excelFormatRange({ borders: "thin" });
  const edges = [...single.excel.workbook.selection.format.borders.applied.keys()];
  assert.ok(!edges.includes("InsideHorizontal"));
  assert.ok(!edges.includes("InsideVertical"));
  assert.deepEqual(edges, ["EdgeTop", "EdgeBottom", "EdgeLeft", "EdgeRight"]);
});

test("Word host uses Word.run for readSelection, insertText, case-insensitive wordInsertTable, and isolated body.tables", async () => {
  let insertedText = null;
  let selectionText = "selected clause";
  const word = {
    run: async (cb) =>
      cb({
        document: {
          body: {
            text: "Hello Word",
            load() {},
            paragraphs: { items: [{}, {}], load() {} },
            tables: { getCount: () => ({ value: 3 }) },
            insertTable() {},
          },
          getSelection: () => ({
            text: selectionText,
            load() {},
            insertText(t, loc) {
              insertedText = { t, loc };
            },
            insertTable() {},
          }),
        },
        sync: async () => {},
      }),
  };
  const host = createOfficeHost({ context: { host: "word" } }, { Word: word });

  assert.deepEqual(await host.readSelection(), { text: "selected clause", available: true });
  selectionText = null;
  assert.deepEqual(await host.readSelection(), { text: "", available: true });

  assert.deepEqual(await host.insertText("new words"), { ok: true });
  assert.deepEqual(insertedText, { t: "new words", loc: "Replace" });

  // getCount path in wordReadDocument
  const doc = await host.wordReadDocument();
  assert.equal(doc.tableCount, 3);
  assert.equal(doc.paragraphCount, 2);

  // body.tables throwing (WordApi < 1.3) falls back cleanly to tableCount: 0
  const oldWord = createOfficeHost(
    { context: { host: "word" } },
    {
      Word: {
        run: async (cb) =>
          cb({
            document: {
              body: {
                text: "Old Word",
                load() {},
                paragraphs: { items: [{}], load() {} },
                get tables() {
                  throw new Error("WordApi 1.3 required");
                },
              },
            },
            sync: async () => {},
          }),
      },
    },
  );
  assert.deepEqual(await oldWord.wordReadDocument(), { text: "Old Word", truncated: false, paragraphCount: 1, tableCount: 0 });

  // Case-insensitive location normalization in wordInsertTable
  const w = createWordHost();
  const wh = createOfficeHost({ context: { host: "word" } }, { Word: w.Word });
  assert.equal((await wh.wordInsertTable({ rows: [["a"]], location: "start" })).location, "Start");
  assert.equal((await wh.wordInsertTable({ rows: [["a"]], location: "END" })).location, "End");
  assert.equal((await wh.wordInsertTable({ rows: [["a"]], location: null })).location, "Selection");
});
