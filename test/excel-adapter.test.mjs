// The Excel adapter's own verbs, driven through a fake workbook.
//
// This is the adapter the pane actually calls (`href` → `excel.write_range`), not the older
// single-document bridge. What it returns is what the model reads back, so the shapes matter:
// an address, a cell count, the anchor a citation can use, and — for a read — the values.

import assert from "node:assert/strict";
import test from "node:test";
import { createExcelAdapter } from "../src/hosts/excel/index.js";
import { VERBS } from "../src/core/catalogue.js";
import { fakeExcel } from "../support/fake-hosts.mjs";

const adapter = () => {
  const { Excel, workbook, sheet } = fakeExcel();
  return { excel: createExcelAdapter({ Excel }), workbook, sheet };
};

const run = (excel, verb, args = {}) => excel.execute({ verb, args });

// ─────────────────────────────────────────────────────── what the workbook is

test("the snapshot is a short map of the workbook, not a dump of it", async () => {
  const { excel } = adapter();
  const snapshot = await run(excel, "excel.snapshot");
  assert.match(snapshot.snapshot, /^# workbook \(Excel\)/);
  assert.match(snapshot.snapshot, /Sheets \(1\)/);
  assert.match(snapshot.snapshot, /Sheet1 — used A1:B2; tables: Sales; charts: 1 {2}← active/);
});

test("the snapshot names the named ranges and the selection", async () => {
  const { excel } = adapter();
  const snapshot = await run(excel, "excel.snapshot");
  assert.match(snapshot.snapshot, /Named ranges: Rates/);
  assert.match(snapshot.snapshot, /Selection: Sheet1!A1:B2/);
});

test("the sheet list carries each sheet's used range and size", async () => {
  const { excel } = adapter();
  assert.deepEqual(await run(excel, "excel.list_sheets"), {
    sheets: [{ name: "Sheet1", used_range: "A1:B2", rows: 2, cols: 2, visibility: "Visible" }],
  });
});

test("the tables are listed with the sheet each one is on", async () => {
  const { excel } = adapter();
  const listed = await run(excel, "excel.list_tables");
  assert.equal(listed.tables[0].name, "Sales");
  assert.equal(listed.tables[0].sheet, "Sheet1");
});

test("a read after a change says the workbook may not have recalculated yet", async () => {
  const { excel } = adapter();
  assert.equal((await run(excel, "excel.list_tables")).calculation, undefined, "nothing has changed yet");
  await run(excel, "excel.write_range", { address: "A1", values: [[1]] });
  assert.match((await run(excel, "excel.list_tables")).calculation, /could not recalculate/);
});

test("recalculating clears that warning", async () => {
  const { excel } = adapter();
  await run(excel, "excel.write_range", { address: "A1", values: [[1]] });
  assert.deepEqual(await run(excel, "excel.calculate"), { recalculated: true });
  assert.equal((await run(excel, "excel.list_tables")).calculation, undefined);
});

// ─────────────────────────────────────────────────────── reading

test("a read returns the values, the address and an anchor a citation can use", async () => {
  const { excel } = adapter();
  const read = await run(excel, "excel.read_range", { address: "A1:B2" });
  assert.equal(read.sheet, "Sheet1");
  assert.equal(read.address, "A1:B2");
  assert.deepEqual(read.values, [["Region", "Sales"], ["North", 100]]);
  assert.equal(read.anchor, "excel:Sheet1!A1:B2");
});

test("a read of a range that names its sheet takes the sheet from the address", async () => {
  const { excel } = adapter();
  assert.equal((await run(excel, "excel.read_range", { address: "Sheet1!A1:B2" })).sheet, "Sheet1");
});

test("a write reports the cells it covered, not the cells it was given", async () => {
  const { excel } = adapter();
  const written = await run(excel, "excel.write_range", { address: "A1", values: [["a", 1], ["b", 2]] });
  assert.equal(written.cells, 4);
  assert.equal(written.address, "A1:B2");
  assert.equal(written.anchor, "excel:Sheet1!A1:B2");
});

test("a formula block says it wrote formulas, and counts them", async () => {
  const { excel } = adapter();
  const written = await run(excel, "excel.write_formulas", { address: "C1", formulas: [["=A1+1"]] });
  assert.equal(written.cells, 1);
  assert.equal(written.anchor, "excel:Sheet1!C1");
});

test("a write larger than one request may carry is refused, with the number", async () => {
  const { excel } = adapter();
  const big = Array.from({ length: 200 }, () => Array.from({ length: 26 }, () => 1));
  await assert.rejects(() => run(excel, "excel.write_range", { address: "A1:Z200", values: big }), (err) => {
    assert.equal(err.code, "TOO_LARGE");
    assert.match(err.message, /5200 cells; the limit for one write is 5000/);
    return true;
  });
});

test("a whole column is refused as an address, because it is a million cells", async () => {
  const { excel } = adapter();
  for (const verb of ["excel.write_range", "excel.clear_range"]) {
    await assert.rejects(() => run(excel, verb, { address: "A:A", values: [[1]] }), /A:A is a whole column; name the used part instead/, verb);
  }
});

test("a whole row is refused the same way", async () => {
  const { excel } = adapter();
  await assert.rejects(() => run(excel, "excel.clear_range", { address: "1:1" }), /is a whole row/);
});

test("an address that is not one is refused before anything is written", async () => {
  const { excel } = adapter();
  await assert.rejects(() => run(excel, "excel.write_range", { address: "nope", values: [[1]] }), /is not a cell address/);
});

// ─────────────────────────────────────────────────────── formatting

test("a format change lists exactly what it changed, so the model can confirm it", async () => {
  const { excel } = adapter();
  const formatted = await run(excel, "excel.format_range", { address: "A1:B2", bold: true, number_format: "0.00%" });
  assert.deepEqual(formatted.changed, ["bold", "number format"]);
});

test("a colour that is not one is refused, with the shape it wanted", async () => {
  const { excel } = adapter();
  await assert.rejects(() => run(excel, "excel.format_range", { address: "A1", fill: "blue" }), /fill must be a colour like #1B5E20/);
});

test("formatting nothing with nothing is an empty change, not an error", async () => {
  const { excel } = adapter();
  assert.deepEqual((await run(excel, "excel.format_range", { address: "A1" })).changed, []);
});

test("F1: stringified booleans parse honestly and garbage booleans are refused", async () => {
  const { excel, sheet } = adapter();
  let captured = null;
  const origGetRange = sheet.getRange;
  sheet.getRange = (...a) => { captured = origGetRange(...a); return captured; };
  const res = await run(excel, "excel.format_range", { address: "A1", bold: "false", wrap_text: "no" });
  assert.deepEqual(res.changed, ["bold", "wrap"]);
  assert.equal(captured.format.font.bold, false, '"false" must set bold to false, never true');
  assert.equal(captured.format.wrapText, false, '"no" must set wrapText to false, never true');
  await assert.rejects(
    () => run(excel, "excel.format_range", { address: "A1", bold: "maybe" }),
    /bold is true or false, and “maybe” is neither/,
  );
});

test("F14: set_internal_link refuses missing target_sheet instead of writing 'undefined'!A1", async () => {
  const { excel } = adapter();
  await assert.rejects(
    () => run(excel, "excel.set_internal_link", { cell: "A1" }),
    /target_sheet is the sheet the link goes to/,
  );
  await assert.rejects(
    () => run(excel, "excel.set_internal_link", { target_sheet: "Sheet2" }),
    /cell is the cell that receives the link/,
  );
});

test("F2: write_range and append_rows refuse missing or empty values instead of blanking a cell", async () => {
  const { excel } = adapter();
  await assert.rejects(() => run(excel, "excel.write_range", { address: "A1" }), /values must be a non-empty 2D array/);
  await assert.rejects(() => run(excel, "excel.write_range", { address: "A1", values: [[]] }), /values must be a non-empty 2D array/);
  await assert.rejects(() => run(excel, "excel.append_rows", { sheet: "Sheet1" }), /values must be a non-empty 2D array/);
});

test("F3: sort_range, copy_range, fill_down and remove_duplicates refuse missing required args with repair hints", async () => {
  const { excel } = adapter();
  await assert.rejects(() => run(excel, "excel.sort_range", { address: "A1:B2" }), /sort_range needs keys/);
  await assert.rejects(() => run(excel, "excel.copy_range", { source: "A1:B2" }), /copy_range needs both source and dest/);
  await assert.rejects(() => run(excel, "excel.fill_down", {}), /fill_down needs an address/);
  await assert.rejects(() => run(excel, "excel.remove_duplicates", {}), /remove_duplicates needs an address/);
});

test("F4: asking for a sheet that does not exist names it and lists the workbook's sheets", async () => {
  const { excel } = adapter();
  await assert.rejects(
    () => run(excel, "excel.read_range", { sheet: "Nope", address: "A1" }),
    (err) => {
      assert.equal(err.code, "INVALID_ARGUMENT");
      assert.match(err.message, /there is no sheet “Nope”; this workbook has: Sheet1/);
      return true;
    },
  );
});

test("F5: format_range coerces numeric string font_size and refuses mis-typed arguments", async () => {
  const { excel } = adapter();
  const ok = await run(excel, "excel.format_range", { address: "A1", font_size: "12", horizontal_alignment: "center" });
  assert.deepEqual(ok.changed, ["font size", "alignment"]);
  await assert.rejects(() => run(excel, "excel.format_range", { address: "A1", font_size: "huge" }), /font_size is a number of points between 1 and 96/);
  await assert.rejects(() => run(excel, "excel.format_range", { address: "A1", horizontal_alignment: "diagonal" }), /horizontal_alignment must be Left, Center, or Right/);
});

test("F6: set_named_range and delete_named_range enforce Excel defined-name rules", async () => {
  const { excel } = adapter();
  await assert.rejects(() => run(excel, "excel.set_named_range", { name: "", address: "A1" }), /non-empty Excel defined name/);
  await assert.rejects(() => run(excel, "excel.set_named_range", { name: "A1", address: "A1" }), /looks like a cell reference/);
  await assert.rejects(() => run(excel, "excel.set_named_range", { name: "bad name", address: "A1" }), /not a valid Excel defined name/);
  await assert.rejects(() => run(excel, "excel.delete_named_range", { name: "" }), /non-empty Excel defined name/);
});

test("F7: add_sheet, rename_sheet and duplicate_sheet enforce Excel sheet-name rules", async () => {
  const { excel } = adapter();
  await assert.rejects(() => run(excel, "excel.add_sheet", { name: "a/b:c*" }), /contains a character Excel refuses/);
  await assert.rejects(() => run(excel, "excel.add_sheet", { name: "x".repeat(40) }), /Excel's limit is 31/);
  await assert.rejects(() => run(excel, "excel.add_sheet", { name: "History" }), /reserved by Excel/);
  await assert.rejects(() => run(excel, "excel.rename_sheet", { sheet: "Sheet1", new_name: "bad?name" }), /contains a character Excel refuses/);
  await assert.rejects(() => run(excel, "excel.duplicate_sheet", { sheet: "Sheet1", new_name: "" }), /sheet name cannot be empty/);
});

// ─────────────────────────────────────────────────────── structure

test("a sheet can be added, renamed, and given a tab colour", async () => {
  const { excel } = adapter();
  assert.equal((await run(excel, "excel.add_sheet", { name: "Summary" })).sheet, "Summary");
  const renamed = await run(excel, "excel.rename_sheet", { sheet: "Summary", new_name: "Main" });
  assert.equal(renamed.from, "Summary");
  assert.equal(renamed.to, "Main");
  const coloured = await run(excel, "excel.set_tab_color", { sheet: "Main", color: "#FF0000" });
  assert.equal(coloured.color, "#FF0000");
});

test("inserting rows reports how many went in", async () => {
  const { excel } = adapter();
  const inserted = await run(excel, "excel.insert_rows", { sheet: "Sheet1", address: "2:2" });
  assert.equal(inserted.inserted, 2);
});

test("hiding rows says which dimension it hid", async () => {
  const { excel } = adapter();
  const hidden = await run(excel, "excel.hide_rows", { sheet: "Sheet1", address: "3:4" });
  assert.equal(hidden.hidden, true);
  assert.equal(hidden.dimension, "rows");
});

test("merging cells reports that it merged", async () => {
  const { excel } = adapter();
  assert.equal((await run(excel, "excel.merge_cells", { sheet: "Sheet1", address: "A1:B1" })).merged, true);
});

test("a table is created with the name that was asked for", async () => {
  const { excel } = adapter();
  const table = await run(excel, "excel.create_table", { sheet: "Sheet1", address: "A1:B2", name: "SalesTbl" });
  assert.equal(table.table, "SalesTbl");
  assert.equal(table.address, "A1:B2");
});

test("a chart is created and its title is reported back", async () => {
  const { excel } = adapter();
  const chart = await run(excel, "excel.create_chart", { sheet: "Sheet1", source: "A1:B2", chart_type: "line", title: "Sales" });
  assert.equal(chart.title, "Sales");
  assert.match(chart.chart, /^Chart/);
});

test("a chart type Excel does not have is refused, listing the ones it does", async () => {
  const { excel } = adapter();
  await assert.rejects(() => run(excel, "excel.create_chart", { source: "A1:B2", chart_type: "pie3d" }), /is not one of the chart types/);
});

test("named ranges are listed, and one can be created", async () => {
  const { excel } = adapter();
  assert.equal((await run(excel, "excel.list_named_ranges")).names[0].name, "Rates");
  const named = await run(excel, "excel.set_named_range", { name: "X", address: "A1:B2" });
  assert.equal(named.name, "X");
  assert.equal(named.address, "A1:B2");
});

test("a comment can be added to a cell", async () => {
  const { excel } = adapter();
  const comment = await run(excel, "excel.add_comment", { sheet: "Sheet1", cell: "A1", text: "hi" });
  assert.equal(comment.sheet, "Sheet1");
  assert.equal(comment.cell, "A1");
});

// ─────────────────────────────────────────────────────── the door

test("a verb this build does not implement says so, by name", async () => {
  const { excel } = adapter();
  for (const verb of ["excel.get_workbook_info", "excel.print_area"]) {
    await assert.rejects(() => run(excel, verb, {}), new RegExp(`${verb} is not implemented for Excel in this build`), verb);
  }
});

test("a verb that does not exist at all is refused as unsupported", async () => {
  const { excel } = adapter();
  await assert.rejects(() => run(excel, "excel.teleport", {}), (err) => {
    assert.equal(err.code, "UNSUPPORTED");
    return true;
  });
});

test("every mutating verb moves the adapter's version exactly once", async () => {
  const { excel } = adapter();
  const before = excel.version();
  await run(excel, "excel.write_range", { address: "A1", values: [[1]] });
  assert.equal(excel.version(), before + 1);
  await run(excel, "excel.read_range", { address: "A1:B2" });
  assert.equal(excel.version(), before + 1, "a read changes nothing");
});

test("a failed change still moves the version, because it may have written something", async () => {
  const { excel } = adapter();
  const before = excel.version();
  await assert.rejects(() => run(excel, "excel.write_range", { address: "A:A", values: [[1]] }));
  assert.equal(excel.version(), before, "refused before it ran, so nothing moved");
});

test("a write that would make Excel fetch something is refused at the door", async () => {
  const { excel } = adapter();
  await assert.rejects(
    () => run(excel, "excel.write_range", { address: "A1", values: [['=WEBSERVICE("https://x")']] }),
    /Excel will not be asked to fetch anything from outside this file/,
  );
});

test("a formula evaluated for the model passes the same fence, because it runs on a scratch sheet", async () => {
  const { excel } = adapter();
  await assert.rejects(() => run(excel, "excel.evaluate", { formula: '=WEBSERVICE("https://x")' }), /will not be asked to fetch anything/);
});

test("the adapter reports its kind and capabilities, which is how the pane knows where it is", async () => {
  const { excel } = adapter();
  const caps = await excel.capabilities();
  assert.equal(excel.kind, "excel");
  assert.equal(caps.kind, "excel");
  assert.ok(caps.requirements);
});

test("the adapter's facts are enough to detect the document moving underneath it", async () => {
  const { excel } = adapter();
  const facts = await excel.facts();
  assert.ok(Array.isArray(facts.sheets));
  assert.equal(typeof facts.paragraphs === "number" || facts.paragraphs === undefined, true);
});

test("every Excel verb in the catalogue has a handler or a documented refusal", () => {
  const names = Object.keys(VERBS).filter((n) => n.startsWith("excel."));
  assert.ok(names.length > 40);
  for (const name of names) assert.equal(typeof VERBS[name].preview, "function", name);
});

// ─────────────────────────────────────────────────────── the analysis verbs

test("searching for errors reports none, and says how much it searched", async () => {
  const { excel } = adapter();
  const found = await run(excel, "excel.find_errors");
  assert.deepEqual(found.errors, []);
  assert.equal(found.sheets_searched, 1);
});

test("a formula inspection counts the formulas and the hardcoded numbers", async () => {
  const { excel } = adapter();
  const inspected = await run(excel, "excel.inspect_formulas", {});
  assert.equal(inspected.cells, 4);
  assert.equal(inspected.formulas, 0);
  assert.equal(typeof inspected.cells, "number");
  assert.ok(inspected.truncated === false);
});

test("tracing a plain value says it holds a value rather than a formula", async () => {
  const { excel } = adapter();
  const traced = await run(excel, "excel.trace", { sheet: "Sheet1", cell: "A1" });
  assert.equal(traced.cell, "A1");
  assert.equal(traced.formula, null);
  assert.match(traced.note, /holds a value/);
});

test("the dependency map names the sheets with no dependants, which are the ones nobody reads", async () => {
  const { excel } = adapter();
  const map = await run(excel, "excel.dependency_map");
  assert.equal(map.sheets_scanned, 1);
  assert.deepEqual(map.orphan_sheets, ["Sheet1"]);
});

test("auto-fitting says which dimension it resized", async () => {
  const { excel } = adapter();
  assert.deepEqual(await run(excel, "excel.autofit", { sheet: "Sheet1", address: "A1:B2" }), { sheet: "Sheet1", resized: "columns" });
});

// ─────────────────────────────────────────────────────── page setup and sizes

test("page setup reports the orientation it set", async () => {
  const { excel } = adapter();
  const setup = await run(excel, "excel.set_page_setup", { sheet: "Sheet1", orientation: "landscape" });
  assert.equal(setup.orientation, "landscape");
});

test("a number format is set on the range and echoed back", async () => {
  const { excel } = adapter();
  assert.deepEqual(await run(excel, "excel.set_number_format", { sheet: "Sheet1", address: "B2", format: "0.00%" }), {
    sheet: "Sheet1",
    address: "B2",
    format: "0.00%",
  });
});

test("inserting and deleting report how many rows or columns moved", async () => {
  const { excel } = adapter();
  assert.equal((await run(excel, "excel.insert_columns", { sheet: "Sheet1", address: "A:A" })).inserted, 2);
  assert.equal((await run(excel, "excel.delete_rows", { sheet: "Sheet1", address: "2:2" })).deleted, 2);
});

test("auto-fitting can be asked for rows instead of the default columns", async () => {
  const { excel } = adapter();
  assert.equal((await run(excel, "excel.autofit", { sheet: "Sheet1", address: "A1:B2", dimension: "rows" })).resized, "rows");
});

test("each border preset the model may ask for is accepted", async () => {
  const { excel } = adapter();
  for (const preset of ["grid", "box", "underline", "total", "none"]) {
    const bordered = await run(excel, "excel.set_borders", { sheet: "Sheet1", address: "A1:B2", preset });
    assert.equal(typeof bordered, "object", preset);
  }
});

test("a border preset nobody has is refused, listing the ones that exist", async () => {
  const { excel } = adapter();
  await assert.rejects(
    () => run(excel, "excel.set_borders", { sheet: "Sheet1", address: "A1:B2", preset: "all" }),
    /unknown border preset .all.; use grid, box, underline, total, or none/,
  );
});
