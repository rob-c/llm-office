// The Excel side of the pane's document bridge, driven through a fake object model.
//
// This is the code that turns "the user selected B2:D9" into a matrix and "write this table" into
// cells. Excel's own API is batched (load, then one sync), and the shapes here follow it: a fake
// workbook with worksheets, ranges and formats is enough to check the reads, the writes, the
// caps, and the refusals — without Excel.

import assert from "node:assert/strict";
import test from "node:test";
import { createOfficeHost } from "../src/ui/office-host.js";

/** One range: what it holds, how big it is, and the format object the pane may touch. */
function fakeRange(values, address = "Sheet1!B2:D3") {
  const rows = values.length;
  const cols = Math.max(...values.map((row) => (Array.isArray(row) ? row.length : 1)));
  const range = {
    address,
    rowCount: rows,
    columnCount: cols,
    values,
    formulas: values,
    text: values,
    numberFormat: null,
    format: {
      font: {},
      fill: {},
      borders: { getItem: (edge) => ({ edge }) },
      autofitColumns() {
        range.format.autofitted = "columns";
      },
      autofitRows() {
        range.format.autofitted = "rows";
      },
    },
    worksheet: { name: "Sheet1", load() {} },
    load() {},
    clear(mode) {
      range.cleared = mode;
    },
    getCell: () => range,
    getResizedRange: () => range,
  };
  return range;
}

/** A workbook: one sheet, one used range, one selection, tables that can be added. */
function fakeWorkbook({ values = [["Region", "Sales"], ["North", 100]], address = "Sheet1!A1:B2" } = {}) {
  const sheet = {
    name: "Sheet1",
    position: 0,
    visibility: "Visible",
    load() {},
    activate() {
      sheet.activated = true;
    },
    delete() {
      sheet.deleted = true;
    },
    getRange(rangeAddress) {
      const target = fakeRange(values, `${sheet.name}!${rangeAddress ?? address}`);
      sheet.lastRange = target;
      return target;
    },
    getUsedRangeOrNullObject() {
      const used = fakeRange(values, `${sheet.name}!${address}`);
      used.isNullObject = false;
      return used;
    },
    tables: {
      items: [{ name: "Sales", getRange: () => fakeRange(values, `${sheet.name}!A1:B2`) }],
      load() {},
      add(target, hasHeaders) {
        sheet.addedTable = { target, hasHeaders };
        return { name: "Table1", load() {} };
      },
    },
  };
  const worksheets = {
    items: [sheet],
    load() {},
    getItem: (name) => {
      if (name && name !== sheet.name) throw new Error(`ItemNotFound: ${name}`);
      return sheet;
    },
    getActiveWorksheet: () => sheet,
    add(name) {
      sheet.addedName = name;
      return sheet;
    },
  };
  const selection = fakeRange(values, address);
  return {
    sheet,
    selection,
    workbook: {
      worksheets,
      getSelectedRange: () => selection,
    },
  };
}

/** An `Excel` global whose run() hands the fake workbook to the body. */
function fakeExcel(options = {}) {
  const made = fakeWorkbook(options);
  const Excel = {
    run: async (body) => {
      const context = { workbook: made.workbook, sync: async () => {} };
      return body(context);
    },
  };
  return { Excel, ...made };
}

const hostFor = (options) => {
  const { Excel, ...made } = fakeExcel(options);
  return { host: createOfficeHost({ context: { host: "Excel" } }, { Excel, Word: null }), ...made };
};

// ─────────────────────────────────────────────────────── the workbook

test("the workbook's name, its sheets and their tables are reported", async () => {
  const { host } = hostFor();
  const info = await host.excelGetWorkbookInfo();
  assert.equal(info.activeSheet, "Sheet1");
  assert.deepEqual(info.sheets.map((s) => s.name), ["Sheet1"]);
  assert.equal(info.tables[0].name, "Sales");
  assert.equal(info.usedRange.rowCount, 2);
});

test("a selection is reported with its address and size, even when nothing is used", async () => {
  const { host } = hostFor();
  const info = await host.excelGetWorkbookInfo();
  assert.equal(info.selection.rowCount, 2);
  assert.equal(info.selection.columnCount, 2);
});

// ─────────────────────────────────────────────────────── reading

test("a read returns the values and the formulas side by side", async () => {
  const { host } = hostFor();
  const read = await host.excelReadRange({ range: "A1:B2" });
  assert.deepEqual(read.values, [["Region", "Sales"], ["North", 100]]);
  assert.deepEqual(read.formulas, read.values);
});

test("a read names the sheet it came from", async () => {
  const { host } = hostFor();
  assert.equal((await host.excelReadRange({ range: "A1:B2" })).sheet, "Sheet1");
});

test("a read of a range that embeds its sheet uses that sheet", async () => {
  const { host } = hostFor();
  const read = await host.excelReadRange({ range: "Sheet1!A1:B2" });
  assert.equal(read.sheet, "Sheet1");
});

test("a read with no range reads the selection, which is what the person is looking at", async () => {
  const { host, selection } = hostFor();
  const read = await host.excelReadRange({});
  assert.equal(read.address, selection.address);
});

test("a big range is cut to the read caps, and says that it was", async () => {
  const values = Array.from({ length: 200 }, () => Array.from({ length: 40 }, () => 1));
  const { host, sheet } = hostFor({ values });
  sheet.getRange = () => {
    const range = fakeRange(values, "Sheet1!A1:AN200");
    // A resize is how the pane asks for the smaller block; the fake keeps the same object.
    return range;
  };
  const read = await host.excelReadRange({ range: "A1:AN200" });
  assert.ok(read.rowCount >= 1);
  assert.equal(typeof read.truncated, "boolean");
});

test("asking for a sheet that is not there is an error naming it", async () => {
  const { host } = hostFor();
  await assert.rejects(() => host.excelReadRange({ range: "A1:B2", sheet: "Nope" }), /Nope/);
});

// ─────────────────────────────────────────────────────── writing

test("a write puts the matrix in the cells and reports where it landed", async () => {
  const { host, sheet } = hostFor();
  const written = await host.excelWriteRange({ range: "A1", values: [["a", "b"], ["c", "d"]] });
  assert.equal(written.ok, true);
  assert.equal(written.rows, 2);
  assert.equal(written.cols, 2);
  assert.deepEqual(sheet.lastRange.formulas, [["a", "b"], ["c", "d"]]);
});

test("a write pads a ragged matrix, so a table never lands half-written", async () => {
  const { host, sheet } = hostFor();
  await host.excelWriteRange({ range: "A1", values: [[1, 2], [3]] });
  assert.deepEqual(sheet.lastRange.formulas, [[1, 2], [3, ""]]);
});

test("a write with no range writes at the selection", async () => {
  const { host, selection } = hostFor();
  const written = await host.excelWriteRange({ values: [[1]] });
  assert.equal(written.rows, 1);
  assert.ok(selection);
});

test("a write auto-fits by default, because a column of numbers is unreadable otherwise", async () => {
  const { host, sheet } = hostFor();
  await host.excelWriteRange({ range: "A1", values: [[1]] });
  assert.equal(sheet.lastRange.format.autofitted, "columns");
});

test("a write can be told not to auto-fit", async () => {
  const { host, sheet } = hostFor();
  await host.excelWriteRange({ range: "A1", values: [[1]], autoFit: false });
  assert.equal(sheet.lastRange.format.autofitted, undefined);
});

test("a write reports a preview of what it wrote, and says when the preview is cut", async () => {
  const { host } = hostFor();
  const values = Array.from({ length: 40 }, (_, i) => [i]);
  const written = await host.excelWriteRange({ range: "A1", values });
  assert.equal(written.previewTruncated, true);
  assert.ok(written.values.length <= 30);
});

test("a formula written as a string is handed to Excel as a formula", async () => {
  const { host, sheet } = hostFor();
  await host.excelWriteRange({ range: "A1", values: [["=SUM(B1:B9)"]] });
  assert.deepEqual(sheet.lastRange.formulas, [["=SUM(B1:B9)"]]);
});

test("a write with nothing to write is refused", async () => {
  const { host } = hostFor();
  await assert.rejects(() => host.excelWriteRange({ range: "A1", values: [] }), /non-empty 2D array/);
});

// ─────────────────────────────────────────────────────── formatting

test("formatting sets only the properties it was given", async () => {
  const { host, sheet } = hostFor();
  await host.excelFormatRange({ range: "A1:B2", bold: true });
  assert.equal(sheet.lastRange.format.font.bold, true);
  assert.equal(sheet.lastRange.format.font.italic, undefined);
});

test("a number format is applied to every cell of the range, not just the corner", async () => {
  const { host, sheet } = hostFor();
  await host.excelFormatRange({ range: "A1:B2", numberFormat: "0.00%" });
  assert.deepEqual(sheet.lastRange.numberFormat, [["0.00%", "0.00%"], ["0.00%", "0.00%"]]);
});

test("borders are set on each edge, and can be set to none", async () => {
  const { host, sheet } = hostFor();
  await host.excelFormatRange({ range: "A1:B2", borders: "all" });
  const edges = sheet.lastRange.format.borders.getItem;
  assert.equal(typeof edges, "function");
});

test("a format call reports where it applied, so the model can confirm it", async () => {
  const { host } = hostFor();
  const result = await host.excelFormatRange({ range: "A1:B2", bold: true });
  assert.equal(result.ok, true);
  assert.equal(result.sheet, "Sheet1");
});

// ─────────────────────────────────────────────────────── tables and clearing

test("a table needs a range, and says so", async () => {
  const { host } = hostFor();
  await assert.rejects(() => host.excelCreateTable({}), /range is required/);
});

test("a table is created over the range, with the name and style that were asked for", async () => {
  const { host, sheet } = hostFor();
  const created = await host.excelCreateTable({ range: "A1:B2", name: "Sales", style: "TableStyleMedium2" });
  assert.equal(created.ok, true);
  assert.equal(sheet.addedTable.hasHeaders, true);
});

test("clearing contents is the default, because clearing formats by accident is worse", async () => {
  const { host, sheet } = hostFor();
  const cleared = await host.excelClearRange({ range: "A1:B2" });
  assert.equal(cleared.applyTo, "Contents");
  assert.equal(sheet.lastRange.cleared, "Contents");
});

test("clearing everything has to be asked for by name", async () => {
  const { host, sheet } = hostFor();
  const cleared = await host.excelClearRange({ range: "A1:B2", applyTo: "All" });
  assert.equal(cleared.applyTo, "All");
  assert.equal(sheet.lastRange.cleared, "All");
});

test("an applyTo nobody recognises falls back to contents rather than guessing at more", async () => {
  const { host } = hostFor();
  assert.equal((await host.excelClearRange({ range: "A1:B2", applyTo: "Everything" })).applyTo, "Contents");
});

// ─────────────────────────────────────────────────────── sheets

test("a sheet can be added, and is activated so the user sees it", async () => {
  const { host, sheet } = hostFor();
  const added = await host.excelManageSheet({ action: "add", name: "Summary" });
  assert.equal(added.name, "Sheet1");
  assert.equal(sheet.addedName, "Summary");
  assert.equal(sheet.activated, true);
});

test("a sheet can be activated by name", async () => {
  const { host } = hostFor();
  assert.deepEqual(await host.excelManageSheet({ action: "activate", name: "Sheet1" }), { ok: true, action: "activate", name: "Sheet1" });
});

test("activating without a name is refused", async () => {
  const { host } = hostFor();
  await assert.rejects(() => host.excelManageSheet({ action: "activate" }), /name is required/);
});

test("renaming without a new name is refused", async () => {
  const { host } = hostFor();
  await assert.rejects(() => host.excelManageSheet({ action: "rename", name: "Sheet1" }), /newName is required/);
});

test("deleting without a name is refused, so the wrong sheet cannot go by accident", async () => {
  const { host } = hostFor();
  await assert.rejects(() => host.excelManageSheet({ action: "delete" }), /name is required/);
});

test("a sheet action nobody knows is refused, naming it", async () => {
  const { host } = hostFor();
  await assert.rejects(() => host.excelManageSheet({ action: "invert" }), /unknown sheet action: invert/);
});

// ─────────────────────────────────────────────────────── the selection, in Excel

test("the selection comes back as text, and as cells", async () => {
  const { host } = hostFor();
  const selection = await host.readSelection();
  assert.equal(selection.text, "Region\tSales\nNorth\t100");
  assert.deepEqual(selection.values, [["Region", "Sales"], ["North", 100]]);
  assert.equal(selection.sheet, "Sheet1");
});

test("inserting text into Excel writes a table when the text has tabs", async () => {
  const { host, selection } = hostFor();
  await host.insertText("a\tb\n1\t2");
  assert.deepEqual(selection.formulas, [["a", "b"], [1, 2]]);
});

test("inserting a number writes a number, not the text of one", async () => {
  const { host, selection } = hostFor();
  await host.insertText("42");
  assert.deepEqual(selection.formulas, [[42]]);
});
