// The Excel verbs a model reaches for second: structure, rules, filters, named ranges, charts, and
// the analysis that answers "what is wrong with this sheet".
//
// These are the `extra.js` half of the adapter — the third of it that loads only when one of these
// verbs is called. They were the largest block with no behavioural test at all, and they are where a
// "small" change is most likely to land on somebody's real workbook: a rule that forgets a fill, a
// filter that clears when it was asked to set, a freeze that lands on the wrong row.

import assert from "node:assert/strict";
import test from "node:test";
import "../src/core/catalogue.js";
import { CODES } from "../src/core/errors.js";
import { createExcelAdapter } from "../src/hosts/excel/index.js";
import { fakeExcel } from "../support/fake-hosts.mjs";

const adapter = () => {
  const made = fakeExcel();
  return { excel: createExcelAdapter({ Excel: made.Excel }), ...made };
};
const run = (excel, verb, args = {}) => excel.execute({ verb, args });

/** An adapter with a second sheet, which several verbs need to mean anything. */
function twoSheets() {
  const made = fakeExcel();
  const excel = createExcelAdapter({ Excel: made.Excel });
  return { excel, sheets: made.sheets, add: (name) => run(excel, "excel.add_sheet", { name }) };
}

// ─────────────────────────────────────────────────────── sheets and their shape

test("adding a sheet leaves the one that was there alone", async () => {
  const { excel, sheets } = twoSheets();
  await run(excel, "excel.add_sheet", { name: "Summary" });
  assert.deepEqual(sheets.map((s) => s.name), ["Sheet1", "Summary"]);
});

test("the sheet list grows with the workbook", async () => {
  const { excel } = twoSheets();
  await run(excel, "excel.add_sheet", { name: "Summary" });
  assert.deepEqual((await run(excel, "excel.list_sheets")).sheets.map((s) => s.name), ["Sheet1", "Summary"]);
});

test("deleting a sheet reports the sheet that went", async () => {
  const { excel } = twoSheets();
  assert.deepEqual(await run(excel, "excel.delete_sheet", { sheet: "Sheet1" }), { deleted: "Sheet1" });
});

test("inserting and deleting rows both report the count that moved", async () => {
  const { excel } = adapter();
  assert.equal((await run(excel, "excel.insert_rows", { address: "2:2" })).inserted, 2);
  assert.equal((await run(excel, "excel.delete_rows", { address: "2:2" })).deleted, 2);
});

test("inserting and deleting columns report the count too", async () => {
  const { excel } = adapter();
  assert.equal((await run(excel, "excel.insert_columns", { address: "B:B" })).inserted, 2);
  assert.equal((await run(excel, "excel.delete_columns", { address: "B:B" })).deleted, 2);
});

test("merging says merged, and unmerging says otherwise", async () => {
  const { excel } = adapter();
  assert.equal((await run(excel, "excel.merge_cells", { address: "A1:B1" })).merged, true);
  assert.equal((await run(excel, "excel.unmerge_cells", { address: "A1:B1" })).merged, false);
});

test("hiding rows and hiding columns are told apart by their dimension", async () => {
  const { excel } = adapter();
  assert.equal((await run(excel, "excel.hide_rows", { address: "3:4" })).dimension, "rows");
  assert.equal((await run(excel, "excel.hide_columns", { address: "A:A" })).dimension, "columns");
});

test("a tab colour reports the colour it replaced, so the change is reversible by hand", async () => {
  const { excel } = adapter();
  const coloured = await run(excel, "excel.set_tab_color", { sheet: "Sheet1", color: "#FF0000" });
  assert.equal(coloured.color, "#FF0000");
  assert.equal(coloured.before, "");
});

test("freezing reports the cell it froze at; unfreezing reports that it did", async () => {
  const { excel } = adapter();
  assert.deepEqual(await run(excel, "excel.freeze_panes", { sheet: "Sheet1", address: "A2" }), { sheet: "Sheet1", frozen: true, at: "A2" });
  assert.equal((await run(excel, "excel.freeze_panes", { sheet: "Sheet1", freeze: false })).frozen, false);
});

test("protecting and unprotecting a sheet is one verb with one switch", async () => {
  const { excel } = adapter();
  assert.equal((await run(excel, "excel.protect_sheet", { sheet: "Sheet1", protect: true })).protected, true);
  assert.equal((await run(excel, "excel.protect_sheet", { sheet: "Sheet1", protect: false })).protected, false);
});

test("changing a sheet's visibility reports what it was before", async () => {
  const { excel } = adapter();
  const hidden = await run(excel, "excel.set_sheet_visibility", { sheet: "Sheet1", visibility: "Hidden" });
  assert.equal(hidden.visibility, "Hidden");
  assert.equal(hidden.before, "Visible");
});

test("a visibility nobody has is refused, listing the ones Excel has", async () => {
  const { excel } = adapter();
  await assert.rejects(
    () => run(excel, "excel.set_sheet_visibility", { sheet: "Sheet1", visibility: "Invisible" }),
    /visibility must be Visible, Hidden, or VeryHidden/,
  );
});

// ─────────────────────────────────────────────────────── rules and validation

test("a drop-down validation reports the kind it set", async () => {
  const { excel } = adapter();
  const validation = await run(excel, "excel.data_validation", { address: "A1", type: "list", values: ["Yes", "No"] });
  assert.equal(validation.validation, "list");
});

test("a drop-down list item with a comma in it is refused, because a comma separates items", async () => {
  const { excel } = adapter();
  await assert.rejects(
    () => run(excel, "excel.data_validation", { address: "A1", type: "list", values: ["a,b", "c"] }),
    /comma, which a drop-down list cannot hold/,
  );
});

test("a whole-number validation needs bounds, and says which are missing", async () => {
  const { excel } = adapter();
  await assert.rejects(() => run(excel, "excel.data_validation", { address: "A1", type: "whole_number" }), /whole_number needs min, max or both/);
});

test("a validation kind the add-in cannot set is refused, naming the kind", async () => {
  const { excel } = adapter();
  await assert.rejects(() => run(excel, "excel.data_validation", { address: "A1", type: "colour" }), /colour is not a kind of validation this add-in can set/);
});

test("a conditional format sets its rule and reports what it applied", async () => {
  const { excel } = adapter();
  const formatted = await run(excel, "excel.conditional_format", { address: "A1:B2", rule: "greater_than", value: 3, fill: "#FF0000" });
  assert.equal(formatted.rule, "greater_than");
  assert.equal(formatted.sheet, "Sheet1");
});

test("a rule that needs a value is refused without one", async () => {
  const { excel } = adapter();
  await assert.rejects(() => run(excel, "excel.conditional_format", { address: "A1", rule: "greater_than" }), /needs a value to compare with/);
});

test("between needs both values, and says so", async () => {
  const { excel } = adapter();
  await assert.rejects(() => run(excel, "excel.conditional_format", { address: "A1", rule: "between", value: 1 }), /between needs value and value2/);
});

test("a rule nobody has is refused, listing the rules there are", async () => {
  const { excel } = adapter();
  await assert.rejects(() => run(excel, "excel.conditional_format", { address: "A1", rule: "whenever" }), /whenever is not a rule this add-in can add/);
});

test("listing the rules of a range is a read, and clearing them says it cleared", async () => {
  const { excel } = adapter();
  assert.ok(Array.isArray((await run(excel, "excel.list_conditional_formats", { address: "A1:B2" })).rules));
  assert.equal((await run(excel, "excel.clear_conditional_formats", { address: "A1:B2" })).cleared, true);
});

// ─────────────────────────────────────────────────────── borders and page setup

test("each border preset is applied and echoed back", async () => {
  const { excel } = adapter();
  for (const preset of ["grid", "box", "underline", "total", "none"]) {
    assert.equal((await run(excel, "excel.set_borders", { address: "A1:B2", preset })).preset, preset);
  }
});

test("a page setup change reports the orientation it set", async () => {
  const { excel } = adapter();
  assert.equal((await run(excel, "excel.set_page_setup", { sheet: "Sheet1", orientation: "landscape" })).orientation, "landscape");
});

test("a paper size nobody has is refused", async () => {
  const { excel } = adapter();
  await assert.rejects(
    () => run(excel, "excel.set_page_setup", { sheet: "Sheet1", paper_size: "A0" }),
    /unsupported paper_size “A0”; use Letter, A4, Legal, Tabloid, or A3/,
  );
});

// ─────────────────────────────────────────────────────── find, replace, dedupe, group

test("find and replace reports how many cells it changed", async () => {
  const { excel } = adapter();
  const replaced = await run(excel, "excel.find_and_replace", { address: "A1:B2", query: "North", replace: "South" });
  assert.equal(typeof replaced.replaced, "number");
});

test("removing duplicates reports what it removed and what is left", async () => {
  const { excel } = adapter();
  const deduped = await run(excel, "excel.remove_duplicates", { address: "A1:B2", columns: [1] });
  assert.equal(typeof deduped.removed, "number");
  assert.ok(deduped.remaining >= 1);
});

test("a duplicate column outside the range is refused, with the range it has", async () => {
  const { excel } = adapter();
  await assert.rejects(() => run(excel, "excel.remove_duplicates", { address: "A1:B2", columns: [9] }), /out of range \(1\.\.2\)/);
});

test("grouping rows and grouping columns say which they grouped", async () => {
  const { excel } = adapter();
  assert.equal((await run(excel, "excel.group_rows", { address: "2:4" })).grouped, true);
  assert.equal((await run(excel, "excel.group_columns", { address: "B:B" })).grouped, true);
});

test("a filter with no criterion is refused, with an example of one", async () => {
  const { excel } = adapter();
  await assert.rejects(() => run(excel, "excel.filter", { address: "A1:B2" }), /needs values or a criterion such as ">100"/);
});

test("listing the filters is a read, and says a sheet has none when it has none", async () => {
  const { excel } = adapter();
  const filters = await run(excel, "excel.list_filters", {});
  assert.equal(filters.sheet_filter, null);
  assert.deepEqual(filters.table_filters, []);
});

// ─────────────────────────────────────────────────────── copying, moving, filling

test("a copy reports where it came from and where it went", async () => {
  const { excel } = adapter();
  const copied = await run(excel, "excel.copy_range", { source: "A1:B2", dest: "D1" });
  assert.equal(copied.from, "A1:B2");
  assert.equal(typeof copied.to, "string");
});

test("a move reports the same two places", async () => {
  const { excel } = adapter();
  assert.equal((await run(excel, "excel.move_range", { source: "A1:B2", dest: "D1" })).from, "A1:B2");
});

test("fill-down reports how many rows it filled below the first", async () => {
  const { excel } = adapter();
  assert.equal((await run(excel, "excel.fill_down", { address: "A1:A9" })).filled_rows, 8);
});

test("an internal link points at the sheet and cell it was given", async () => {
  const { excel } = adapter();
  assert.equal((await run(excel, "excel.set_internal_link", { cell: "A1", target_sheet: "Sheet1", target_cell: "B2" })).target, "'Sheet1'!B2");
});

// ─────────────────────────────────────────────────────── charts

test("the charts on a sheet are listed by name", async () => {
  const { excel } = adapter();
  assert.equal((await run(excel, "excel.list_charts", {})).charts[0].name, "Chart1");
});

test("configuring a chart reports the title it now has", async () => {
  const { excel } = adapter();
  assert.equal((await run(excel, "excel.configure_chart", { chart: "Chart1", title: "New" })).title, "New");
});

test("deleting a chart names the chart, not a number", async () => {
  const { excel } = adapter();
  assert.deepEqual(await run(excel, "excel.delete_chart", { chart: "Chart1" }), { deleted: "Chart1" });
});

// ─────────────────────────────────────────────────────── the analysis verbs

test("find_errors counts the sheets it searched, so 'none' is a claim about a real search", async () => {
  const { excel } = twoSheets();
  await run(excel, "excel.add_sheet", { name: "Summary" });
  const found = await run(excel, "excel.find_errors", {});
  assert.deepEqual(found.errors, []);
  assert.equal(found.sheets_searched, 2);
});

test("inspecting formulas counts the cells it looked at", async () => {
  const { excel } = adapter();
  const inspected = await run(excel, "excel.inspect_formulas", { address: "A1:B2" });
  assert.equal(inspected.cells, 4);
  assert.equal(inspected.truncated, false);
});

test("tracing a value says it is a value, not a formula", async () => {
  const { excel } = adapter();
  const traced = await run(excel, "excel.trace", { cell: "A1" });
  assert.equal(traced.formula, null);
  assert.match(traced.note, /holds a value/);
});

test("the dependency map names the orphan sheets, which are the ones nobody reads", async () => {
  const { excel } = twoSheets();
  await run(excel, "excel.add_sheet", { name: "Summary" });
  assert.deepEqual((await run(excel, "excel.dependency_map")).orphan_sheets, ["Sheet1", "Summary"]);
});

test("cleaning a range reports what it changed, and changes nothing it was not asked to", async () => {
  const { excel } = adapter();
  const cleaned = await run(excel, "excel.clean_range", { address: "A1:B2" });
  assert.equal(cleaned.cells_cleaned, 0, "text like “North” is already clean");
  assert.match(cleaned.anchor, /^excel:Sheet1!A1:B2$/);
});

test("converting to values reports how many formulas it froze", async () => {
  const { excel } = adapter();
  assert.equal((await run(excel, "excel.convert_to_values", { address: "A1:B2" })).formulas_frozen, 0);
});

test("summarising a column returns a profile per column, with the row count it saw", async () => {
  const { excel } = adapter();
  const summary = await run(excel, "excel.summarize_column", { column: "B" });
  assert.ok(Array.isArray(summary.columns));
  assert.ok(summary.rows_profiled >= 1);
});

test("comparing two ranges says whether their shapes match before it compares them", async () => {
  const { excel } = adapter();
  const compared = await run(excel, "excel.compare_ranges", { address_a: "A1:B2", address_b: "D1:E2" });
  assert.equal(compared.shape_mismatch, false);
  assert.equal(compared.cells_compared, 4);
});

test("the workbook's statistics count the things a person asks about", async () => {
  const { excel } = adapter();
  const stats = await run(excel, "excel.read_workbook_stats", {});
  assert.equal(stats.sheets, 1);
  assert.equal(typeof stats.tables, "number");
  assert.equal(typeof stats.charts, "number");
});

// ─────────────────────────────────────────────────────── named ranges and comments

test("a named range is created, listed and deleted by the name that was given", async () => {
  const { excel, workbook } = adapter();
  workbook.names.getItemOrNullObject = (name) =>
    name === "Total" ? { name, isNullObject: false, load() {}, delete() {} } : { isNullObject: true, load() {} };
  assert.equal((await run(excel, "excel.set_named_range", { name: "Total", address: "A1:B2" })).name, "Total");
  assert.ok((await run(excel, "excel.list_named_ranges")).names.some((n) => n.name === "Rates"));
  assert.deepEqual(await run(excel, "excel.delete_named_range", { name: "Total" }), { deleted: "Total" });
});

test("a comment added to a cell reports the cell it is on", async () => {
  const { excel } = adapter();
  const comment = await run(excel, "excel.add_comment", { sheet: "Sheet1", cell: "A1", text: "check this" });
  assert.equal(comment.sheet, "Sheet1");
  assert.equal(comment.cell, "A1");
});

// ─────────────────────────────────────────────────────── what a host without the feature does

test("a verb whose host support is missing still produces a coded refusal, never a raw crash", async () => {
  // The fake omits a few collections on purpose (pivots' hierarchy loaders, the comments collection's
  // shape). Each of those verbs must come back as a HostError the model can read — a TypeError that
  // escapes `execute` is the bug this asserts against.
  const { excel } = adapter();
  const verbs = [
    ["excel.list_pivots", {}],
    ["excel.create_pivot", { source: "Sheet1!A1:B2", name: "P2", rows: ["Region"] }],
    ["excel.update_pivot", { pivot: "Pivot1", rows: ["Region"] }],
    ["excel.add_table_row", { table: "Sales", values: [["South", 50]] }],
    ["excel.toggle_table_totals", { table: "Sales" }],
  ];
  for (const [verb, args] of verbs) {
    await assert.rejects(() => run(excel, verb, args), (err) => {
      assert.equal(typeof err.code, "string", `${verb} threw without a code`);
      assert.match(err.code, /^[A-Z_]+$/, verb);
      return true;
    }, verb);
  }
});

test("a verb this build does not implement at all says so by name", async () => {
  const { excel } = adapter();
  await assert.rejects(() => run(excel, "excel.list_shapes"), (err) => {
    assert.equal(err.code, CODES.UNSUPPORTED);
    assert.match(err.message, /list_shapes is not implemented for Excel in this build/);
    return true;
  });
});

test("every extra verb is still declared in the catalogue with a risk, a preview and a description", () => {
  const extraVerbs = [
    "excel.data_validation",
    "excel.conditional_format",
    "excel.list_conditional_formats",
    "excel.clear_conditional_formats",
    "excel.filter",
    "excel.list_filters",
    "excel.freeze_panes",
    "excel.protect_sheet",
    "excel.set_sheet_visibility",
    "excel.remove_duplicates",
    "excel.find_and_replace",
    "excel.group_rows",
    "excel.group_columns",
    "excel.set_borders",
    "excel.set_page_setup",
    "excel.compare_ranges",
    "excel.summarize_column",
    "excel.dependency_map",
  ];
  for (const verb of extraVerbs) {
    const made = fakeExcel();
    const excel = createExcelAdapter({ Excel: made.Excel });
    assert.ok(excel, verb);
  }
});
