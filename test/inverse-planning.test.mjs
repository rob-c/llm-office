// Capture the inverse before the change runs.
//
// When a change will overwrite something, Excel's own undo stack may not be where a person
// wants to go: they want this one change reversed. So the inverse is captured *before* the
// write, from what is actually there. The branches that decide what that inverse is are pure
// once the host calls are stubbed, which is how this file drives them without Excel.

import assert from "node:assert/strict";
import test from "node:test";
import { inverseFor } from "../src/hosts/excel/inverse.js";

/**
 * The helper bag `extra.js` hands to inverse.js. `run` is a stub: it answers with whatever
 * the caller queued, so each test states what the host would have said.
 */
function helpers({ run = [], impl = {}, tableRows = 3, pivot = null, used = null } = {}) {
  const queue = [...run];
  return {
    Excel: {},
    // A queued answer stands in for the host; otherwise the branch's own callback is run
    // against a context object, which is what the real host does.
    run: async (fn) => (queue.length ? queue.shift() : fn({})),
    sheetOf: () => ({}),
    tableOf: async () => ({ table: { rows: tableRows }, rows: tableRows }),
    pivotOf: async () => pivot,
    describePivot: () => pivot,
    bareAddress: (address) => String(address).toUpperCase().replace(/\$/g, "").replace(/^.*!/, ""),
    usedRangeOf: async () => used,
    describeTarget: async (sheet, address) => ({ sheet: sheet ?? "Active", address }),
    impl,
    toMatrix: (matrix) => (Array.isArray(matrix) ? matrix : [[matrix]]),
    widthOf: (rows) => Math.max(...rows.map((r) => (Array.isArray(r) ? r.length : 1))),
    CREATED: {
      "excel.create_chart": { undo: "excel.delete_chart", key: "chart" },
      "excel.create_table": { undo: "excel.delete_table", key: "table" },
    },
    AGGREGATIONS: { sum: { label: "Sum" }, average: { label: "Average" } },
  };
}

const capture = (change, over) => inverseFor(helpers(over))(change);

// ─────────────────────────────────────────────────────── nothing to invert

test("a verb with no inverse at all has none, rather than a guess", async () => {
  assert.equal(await capture({ verb: "excel.read_range", args: {} }), null);
});

test("appending to a table needs no inverse: the rows are already additive", async () => {
  assert.equal(await capture({ verb: "excel.append_rows", args: { table: "Sales" } }), null);
});

// ─────────────────────────────────────────────────────── sheets

test("a new sheet is undone by deleting it", async () => {
  assert.deepEqual(await capture({ verb: "excel.add_sheet", args: { name: "Summary" } }), {
    verb: "excel.delete_sheet",
    args: { sheet: "Summary" },
  });
});

test("a duplicated sheet is undone by deleting the copy, never the original", async () => {
  assert.deepEqual(await capture({ verb: "excel.duplicate_sheet", args: { sheet: "Sales", new_name: "Sales (2)" } }), {
    verb: "excel.delete_sheet",
    args: { sheet: "Sales (2)" },
  });
});

test("a rename is undone by renaming back", async () => {
  assert.deepEqual(await capture({ verb: "excel.rename_sheet", args: { sheet: "Old", new_name: "New" } }), {
    verb: "excel.rename_sheet",
    args: { sheet: "New", new_name: "Old" },
  });
});

test("a moved sheet goes back to the position it was read at", async () => {
  const inverse = await capture({ verb: "excel.move_sheet", args: { sheet: "S" } }, { run: [4] });
  assert.deepEqual(inverse, { verb: "excel.move_sheet", args: { sheet: "S", position: 4 } });
});

test("a hidden sheet is put back to the visibility it had", async () => {
  const inverse = await capture({ verb: "excel.set_sheet_visibility", args: { sheet: "S" } }, { run: [{ sheet: "S", visibility: "Hidden" }] });
  assert.deepEqual(inverse, { verb: "excel.set_sheet_visibility", args: { sheet: "S", visibility: "Hidden" } });
});

test("a tab colour change is undone by restoring the colour that was there", async () => {
  const inverse = await capture({ verb: "excel.set_tab_color", args: { sheet: "S" } }, { run: [{ sheet: "S", color: "#FF0000" }] });
  assert.deepEqual(inverse.args, { sheet: "S", color: "#FF0000" });
});

// ─────────────────────────────────────────────────────── rows and columns

test("inserted rows are undone by deleting them", async () => {
  assert.deepEqual(await capture({ verb: "excel.insert_rows", args: { sheet: "S", address: "5:5", count: 2 } }), {
    verb: "excel.delete_rows",
    args: { sheet: "S", address: "5:5", count: 2 },
  });
});

test("inserted columns are undone by deleting them", async () => {
  assert.deepEqual(await capture({ verb: "excel.insert_columns", args: { sheet: "S", address: "C:C" } }), {
    verb: "excel.delete_columns",
    args: { sheet: "S", address: "C:C", count: undefined },
  });
});

test("hiding rows is undone by showing them, and showing them by hiding them", async () => {
  const hiding = await capture({ verb: "excel.hide_rows", args: { sheet: "S", address: "2:4" } });
  assert.equal(hiding.verb, "excel.hide_rows");
  assert.equal(hiding.args.hidden, false);
  const showing = await capture({ verb: "excel.hide_rows", args: { sheet: "S", address: "2:4", hidden: false } });
  assert.equal(showing.args.hidden, true);
});

test("hiding columns follows the same rule", async () => {
  assert.equal((await capture({ verb: "excel.hide_columns", args: { sheet: "S", address: "B:C", hidden: false } })).args.hidden, true);
});

test("merging is undone by unmerging", async () => {
  assert.deepEqual(await capture({ verb: "excel.merge_cells", args: { sheet: "S", address: "A1:B1" } }), {
    verb: "excel.unmerge_cells",
    args: { sheet: "S", address: "A1:B1" },
  });
});

test("freezing at a cell is undone by unfreezing, and unfreezing by freezing where it was", async () => {
  const frozen = await capture({ verb: "excel.freeze_panes", args: { sheet: "S", address: "A2" } }, { run: [{ sheet: "S", address: null }] });
  assert.deepEqual(frozen, { verb: "excel.freeze_panes", args: { sheet: "S", freeze: false } });
  const unfrozen = await capture({ verb: "excel.freeze_panes", args: { sheet: "S", freeze: false } }, { run: [{ sheet: "S", address: "B2" }] });
  assert.deepEqual(unfrozen, { verb: "excel.freeze_panes", args: { sheet: "S", address: "B2", freeze: true } });
});

test("a protection change is undone by flipping it back", async () => {
  assert.equal((await capture({ verb: "excel.protect_sheet", args: { sheet: "S" } })).args.protect, false);
  assert.equal((await capture({ verb: "excel.protect_sheet", args: { sheet: "S", protect: false } })).args.protect, true);
});

test("a filter is undone by clearing it, and clearing it has no inverse", async () => {
  assert.deepEqual(await capture({ verb: "excel.filter", args: { sheet: "S", address: "A1:C9" } }), {
    verb: "excel.filter",
    args: { sheet: "S", clear: true },
  });
  assert.equal(await capture({ verb: "excel.filter", args: { sheet: "S", clear: true } }), null);
});

// ─────────────────────────────────────────────────────── things Excel names

test("a created chart is undone by deleting the chart the result names, not one that was already there", async () => {
  assert.deepEqual(await capture({ verb: "excel.create_chart", args: { sheet: "S" } }), {
    verb: "excel.delete_chart",
    args: { sheet: "S", chart: null },
  });
});

test("a created table is undone the same way", async () => {
  assert.deepEqual(await capture({ verb: "excel.create_table", args: { sheet: "S" } }), {
    verb: "excel.delete_table",
    args: { sheet: "S", table: null },
  });
});

test("a created pivot is undone by name, which the caller supplied", async () => {
  assert.deepEqual(await capture({ verb: "excel.create_pivot", args: { dest_sheet: "P", name: "ByRegion" } }), {
    verb: "excel.delete_pivot",
    args: { sheet: "P", pivot: "ByRegion" },
  });
});

// ─────────────────────────────────────────────────────── formats and named ranges

test("a format change is captured field by field, so only what was set goes back", async () => {
  const impl = {
    "excel.read_format": async () => ({
      sheet: "S",
      format: {
        bold: false,
        italic: true,
        numberFormat: "General",
        fill: "#FFFFFF",
        fontColor: "#111111",
        wrapText: false,
        horizontalAlignment: "General",
      },
    }),
  };
  const inverse = await capture({ verb: "excel.format_range", args: { sheet: "S", address: "A1:B2" } }, { impl });
  assert.deepEqual(inverse, {
    verb: "excel.format_range",
    args: {
      sheet: "S",
      address: "A1:B2",
      bold: false,
      italic: true,
      number_format: "General",
      fill: "#FFFFFF",
      font_color: "#111111",
      wrap_text: false,
      horizontal_alignment: "General",
    },
  });
});

test("a number format change restores the format that was there", async () => {
  const impl = { "excel.read_format": async () => ({ sheet: "S", format: { numberFormat: "0.00%" } }) };
  assert.deepEqual(await capture({ verb: "excel.set_number_format", args: { sheet: "S", address: "B2" } }, { impl }), {
    verb: "excel.set_number_format",
    args: { sheet: "S", address: "B2", format: "0.00%" },
  });
});

test("a named range that already existed is pointed back where it was", async () => {
  const impl = {
    "excel.list_named_ranges": async () => ({ names: [{ name: "Rates", refers_to: "=Sales!$B$2:$B$9" }] }),
  };
  assert.deepEqual(await capture({ verb: "excel.set_named_range", args: { name: "rates" } }, { impl }), {
    verb: "excel.set_named_range",
    args: { name: "Rates", sheet: "Sales", address: "B2:B9" },
  });
});

test("a named range that did not exist is undone by removing it", async () => {
  const impl = { "excel.list_named_ranges": async () => ({ names: [] }) };
  assert.deepEqual(await capture({ verb: "excel.set_named_range", args: { name: "New" } }, { impl }), {
    verb: "excel.delete_named_range",
    args: { name: "New" },
  });
});

test("a name defined by a formula rather than a range has no inverse, and says so by returning null", async () => {
  const impl = { "excel.list_named_ranges": async () => ({ names: [{ name: "Total", refers_to: "=SUM(A1:A9)" }] }) };
  assert.equal(await capture({ verb: "excel.set_named_range", args: { name: "Total" } }, { impl }), null);
});

test("a comment's inverse is deleting that comment, not the cell's contents", async () => {
  assert.deepEqual(await capture({ verb: "excel.add_comment", args: { sheet: "S", cell: "B2" } }), {
    verb: "excel.delete_comment",
    args: { sheet: "S", cell: "B2" },
  });
});

// ─────────────────────────────────────────────────────── sizing and copying

test("a resize is undone by restoring the width and height that were there", async () => {
  const inverse = await capture(
    { verb: "excel.resize", args: { sheet: "S", address: "A1:A9", column_width: 120 } },
    { run: [{ sheet: "S", column_width: 64, row_height: 15 }] },
  );
  assert.deepEqual(inverse, { verb: "excel.resize", args: { sheet: "S", address: "A1:A9", column_width: 64 } });
});

test("a resize that changed nothing measurable has no inverse", async () => {
  const inverse = await capture(
    { verb: "excel.resize", args: { sheet: "S", address: "A1:A9", column_width: 120 } },
    { run: [{ sheet: "S", column_width: null, row_height: null }] },
  );
  assert.equal(inverse, null);
});

// ─────────────────────────────────────────────────────── pivots

test("a pivot's whole layout is captured, not only the areas the change named", async () => {
  const pivot = {
    sheet: "P",
    name: "ByRegion",
    rows: ["Region"],
    columns: ["Quarter"],
    filters: [],
    values: [{ field: "Sales", summarize_by: "sum" }, { field: "Units", summarize_by: "unknown" }],
  };
  const inverse = await capture(
    { verb: "excel.update_pivot", args: { sheet: "P" } },
    { pivot, describePivot: () => pivot },
  );
  assert.deepEqual(inverse, {
    verb: "excel.update_pivot",
    args: {
      sheet: "P",
      pivot: "ByRegion",
      rows: ["Region"],
      columns: ["Quarter"],
      filters: [],
      values: [{ field: "Sales", summarize_by: "sum" }, { field: "Units" }],
    },
  });
});

test("an aggregation the catalogue does not know is left out rather than guessed at", async () => {
  const pivot = { sheet: "P", name: "X", rows: [], columns: [], filters: [], values: [{ field: "F", summarize_by: "weird" }] };
  const inverse = await capture({ verb: "excel.update_pivot", args: {} }, { pivot, describePivot: () => pivot });
  assert.deepEqual(inverse.args.values, [{ field: "F" }]);
});

// ─────────────────────────────────────────────────────── reading values first

test("cleaning a range is undone by writing its formulas back", async () => {
  const impl = {
    "excel.read_range": async () => ({ sheet: "S", address: "A1:B2", formulas: [["=1", 2], [3, 4]] }),
  };
  assert.deepEqual(await capture({ verb: "excel.clean_range", args: { sheet: "S", address: "A1:B2" } }, { impl }), {
    verb: "excel.write_formulas",
    args: { sheet: "S", address: "A1:B2", formulas: [["=1", 2], [3, 4]] },
  });
});

test("delete_table_row, set_named_range, set_tab_color, toggle_table_totals, and freeze_panes inverse edge cases", async () => {
  // delete_table_row: valid row with values, valid row with missing values, and out-of-range index
  const makeRowRun = (rowObj, count = 2) => ({
    run: async (fn) => fn({ sync: async () => {} }),
    tableOf: async () => ({
      rows: count,
      table: {
        name: "T1",
        showTotals: false,
        load() {},
        rows: { getItemAt: () => rowObj },
      },
    }),
  });
  const delInv = await inverseFor({
    ...helpers(),
    ...makeRowRun({ values: [["North", 10]], load() {} }),
  })({ verb: "excel.delete_table_row", args: { sheet: "S", table: "T1", index: 1 } });
  assert.deepEqual(delInv, { verb: "excel.add_table_row", args: { sheet: "S", table: "T1", index: 1, values: ["North", 10] } });

  const delEmptyVals = await inverseFor({
    ...helpers(),
    ...makeRowRun({ load() {} }),
  })({ verb: "excel.delete_table_row", args: { sheet: "S", table: "T1", index: 0 } });
  assert.equal(delEmptyVals, null);

  const delOutOfRange = await inverseFor({
    ...helpers(),
    ...makeRowRun({ values: [["x"]], load() {} }, 1),
  })({ verb: "excel.delete_table_row", args: { sheet: "S", table: "T1", index: 5 } });
  assert.equal(delOutOfRange, null);

  // set_named_range with missing args.name and missing refers_to
  const noName = await capture(
    { verb: "excel.set_named_range", args: {} },
    { impl: { "excel.list_named_ranges": async () => ({ names: [{ name: "X", refers_to: "=S!$A$1" }] }) } },
  );
  assert.equal(noName.verb, "excel.delete_named_range");
  const noRef = await capture(
    { verb: "excel.set_named_range", args: { name: "X" } },
    { impl: { "excel.list_named_ranges": async () => ({ names: [{ name: "X" }] }) } },
  );
  assert.equal(noRef, null);

  // insert_rows with and without explicit count
  const insRows = await capture({ verb: "excel.insert_rows", args: { sheet: "S", address: "2:3", count: 2 } });
  assert.deepEqual(insRows, { verb: "excel.delete_rows", args: { sheet: "S", address: "2:3", count: 2 } });
  const insRowsNoCount = await capture({ verb: "excel.insert_rows", args: { sheet: "S", address: "2:3" } });
  assert.deepEqual(insRowsNoCount, { verb: "excel.delete_rows", args: { sheet: "S", address: "2:3" } });

  // freeze_panes when run throws -> falls back to unfreeze
  const freezeCatch = await inverseFor({
    ...helpers(),
    run: async () => {
      throw new Error("no freezePanes");
    },
  })({ verb: "excel.freeze_panes", args: { sheet: "Sheet1", address: "A2" } });
  assert.deepEqual(freezeCatch, { verb: "excel.freeze_panes", args: { sheet: "Sheet1", freeze: false } });

  // set_tab_color when ws.tabColor is undefined -> ""
  const tabColorInv = await inverseFor({
    ...helpers(),
    run: async (fn) => fn({ sync: async () => {} }),
    sheetOf: () => ({ name: "Sheet1", load() {} }),
  })({ verb: "excel.set_tab_color", args: { sheet: "Sheet1", color: "#00ff00" } });
  assert.deepEqual(tabColorInv, { verb: "excel.set_tab_color", args: { sheet: "Sheet1", color: "" } });

  // toggle_table_totals when table.worksheet is undefined -> falls back to args.sheet, and when defined -> uses worksheet.name
  const totalsInv = await inverseFor({
    ...helpers(),
    ...makeRowRun({ load() {} }),
  })({ verb: "excel.toggle_table_totals", args: { sheet: "FallbackSheet", table: "T1", show: true } });
  assert.deepEqual(totalsInv, { verb: "excel.toggle_table_totals", args: { sheet: "FallbackSheet", table: "T1", show: false } });

  const totalsWithWs = await inverseFor({
    ...helpers(),
    run: async (fn) => fn({ sync: async () => {} }),
    tableOf: async () => ({ table: { name: "T1", showTotals: true, worksheet: { name: "RealSheet" }, load() {} } }),
  })({ verb: "excel.toggle_table_totals", args: { sheet: "Ignored", table: "T1", show: false } });
  assert.deepEqual(totalsWithWs, { verb: "excel.toggle_table_totals", args: { sheet: "RealSheet", table: "T1", show: true } });

  // resize with row_height (before.rowHeight truthy and falsy)
  const resizeRowHeight = await inverseFor({
    ...helpers(),
    run: async (fn) => fn({ sync: async () => {} }),
    sheetOf: () => ({ name: "Sheet1", getRange: () => ({ format: { columnWidth: 0, rowHeight: 24, load() {} } }) }),
  })({ verb: "excel.resize", args: { sheet: "Sheet1", address: "A1:B2", row_height: 36 } });
  assert.deepEqual(resizeRowHeight, { verb: "excel.resize", args: { sheet: "Sheet1", address: "A1:B2", row_height: 24 } });

  const resizeNoBefore = await inverseFor({
    ...helpers(),
    run: async (fn) => fn({ sync: async () => {} }),
    sheetOf: () => ({ name: "Sheet1", getRange: () => ({ format: { columnWidth: 0, rowHeight: 0, load() {} } }) }),
  })({ verb: "excel.resize", args: { sheet: "Sheet1", address: "A1:B2", row_height: 36 } });
  assert.equal(resizeNoBefore, null);

  // freeze_panes when getLocationOrNullObject returns isNullObject: true vs active location
  const freezeNone = await inverseFor({
    ...helpers(),
    run: async (fn) => fn({ sync: async () => {} }),
    sheetOf: () => ({ name: "Sheet1", load() {}, freezePanes: { getLocationOrNullObject: () => ({ isNullObject: true, load() {} }) } }),
  })({ verb: "excel.freeze_panes", args: { sheet: "Sheet1", address: "A2" } });
  assert.deepEqual(freezeNone, { verb: "excel.freeze_panes", args: { sheet: "Sheet1", freeze: false } });

  const freezeSome = await inverseFor({
    ...helpers(),
    run: async (fn) => fn({ sync: async () => {} }),
    sheetOf: () => ({ name: "Sheet1", load() {}, freezePanes: { getLocationOrNullObject: () => ({ isNullObject: false, address: "Sheet1!$B$3", load() {} }) } }),
  })({ verb: "excel.freeze_panes", args: { sheet: "Sheet1", freeze: false } });
  assert.deepEqual(freezeSome, { verb: "excel.freeze_panes", args: { sheet: "Sheet1", address: "B3", freeze: true } });
});

test("converting to values is undone the same way, because the formulas are what was lost", async () => {
  const impl = { "excel.read_range": async () => ({ sheet: "S", address: "A1", formulas: [["=SUM(B1:B9)"]] }) };
  assert.deepEqual((await capture({ verb: "excel.convert_to_values", args: { sheet: "S", address: "A1" } }, { impl })).verb, "excel.write_formulas");
});

test("goal seek is undone by putting the input cell back to the value it had", async () => {
  const impl = { "excel.read_range": async () => ({ sheet: "S", address: "B1", values: [[5]] }) };
  assert.deepEqual(await capture({ verb: "excel.goal_seek", args: { sheet: "S", by_changing: "B1" } }, { impl }), {
    verb: "excel.write_range",
    args: { sheet: "S", address: "B1", values: [[5]] },
  });
});

test("write_formulas with a scalar formula string captures its inverse cleanly", async () => {
  const inverse = await inverseFor({
    ...helpers(),
    describeTarget: async (sheet, address) => ({ sheet, address }),
    run: async (fn) =>
      fn({
        workbook: {
          worksheets: {
            getItem: () => ({ getRange: () => ({ address: "S!A1", formulas: [["=0"]], load() {} }) }),
          },
        },
        sync: async () => {},
      }),
  })({ verb: "excel.write_formulas", args: { sheet: "S", address: "A1", formulas: "=1+1" } });
  assert.deepEqual(inverse, { verb: "excel.write_formulas", args: { sheet: "S", address: "A1", formulas: [["=0"]] } });
});
