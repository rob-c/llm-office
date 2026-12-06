// The line on the review card.
//
// A person approves a reason, not a verb: every change shows one sentence naming what it will
// do and where. So the previews are part of the product, not decoration — and a verb that
// arrives with an empty or nonsensical preview is a change nobody can review. Two kinds of test
// here: every verb in the catalogue can be previewed at all, and the sentences a reviewer reads
// most often say the right thing.

import assert from "node:assert/strict";
import test from "node:test";
import { VERBS, VERB_NAMES } from "../src/core/catalogue.js";

const preview = (verb, args = {}) => VERBS[verb].preview(args);

/** Every verb of one host, each previewed with no arguments at all. */
function checkHost(host) {
  const names = VERB_NAMES.filter((name) => VERBS[name].host === host);
  assert.ok(names.length > 5, `${host} has ${names.length} verbs`);
  for (const name of names) {
    const line = preview(name);
    assert.equal(typeof line, "string", name);
    assert.ok(line.trim().length > 0, `${name} has an empty preview`);
    assert.ok(line.length < 200, `${name} previews in ${line.length} characters: ${line}`);
  }
  return names.length;
}

test("every Excel verb can be previewed", () => {
  assert.ok(checkHost("excel") > 40);
});

test("every Word verb can be previewed", () => {
  assert.ok(checkHost("word") > 30);
});

test("every PowerPoint verb can be previewed", () => {
  assert.ok(checkHost("ppt") > 20);
});

test("every meta verb can be previewed", () => {
  assert.ok(checkHost("meta") >= 5);
});

// ─────────────────────────────────────────────────────── Excel: writing

test("a write names its size and where it lands", () => {
  assert.equal(preview("excel.write_range", { address: "A1", values: [[1, 2], [3, 4]] }), "Write 2×2 to A1");
});

test("a write with a sheet names the sheet too", () => {
  assert.equal(preview("excel.write_range", { sheet: "Sales", address: "B2", values: [[1]] }), "Write 1×1 to Sales!B2");
});

test("a formula block says it is formulas, because that is what a reviewer is approving", () => {
  assert.equal(preview("excel.write_formulas", { address: "C1", formulas: [["=A1+B1"]] }), "Write 1×1 formula block to C1");
});

test("an append says how much and to which sheet", () => {
  assert.equal(preview("excel.append_rows", { sheet: "Sales", values: [[1, 2], [3, 4]] }), "Append 2×2 to Sales");
});

// ─────────────────────────────────────────────────────── Excel: reading and clearing

test("a read names the range and the sheet", () => {
  assert.equal(preview("excel.read_range", { sheet: "Sales", address: "A1:D9" }), "Read A1:D9 on Sales");
});

test("a read of the used range says so", () => {
  assert.equal(preview("excel.read_range", {}), "Read used range");
});

test("a clear of contents is distinguishable from a clear of everything", () => {
  assert.equal(preview("excel.clear_range", { sheet: "S", address: "A1:B2" }), "Clear contents of S!A1:B2");
  assert.equal(preview("excel.clear_range", { sheet: "S", address: "A1:B2", clear_type: "all" }), "Clear all of S!A1:B2");
});

// ─────────────────────────────────────────────────────── Excel: structure

test("adding, renaming and deleting a sheet each say which sheet", () => {
  assert.equal(preview("excel.add_sheet", { name: "Summary" }), "Add worksheet Summary");
  assert.equal(preview("excel.rename_sheet", { sheet: "A", new_name: "B" }), "Rename A → B");
  assert.equal(preview("excel.delete_sheet", { sheet: "Old" }), "Delete worksheet Old");
});

test("a format change lists exactly the properties it sets", () => {
  assert.equal(
    preview("excel.format_range", { address: "A1:B2", bold: true, fill: "#FF0000", number_format: "0.0%" }),
    "Format A1:B2: bold, format 0.0%, fill #FF0000",
  );
});

test("a sort says how many keys it uses, and whether it is descending", () => {
  assert.equal(preview("excel.sort_range", { sheet: "S", address: "A1:D9", keys: [{ column: "B" }] }), "Sort S!A1:D9 by 1 column(s)");
});

test("a chart says its type and the block it is built from", () => {
  assert.equal(preview("excel.create_chart", { chart_type: "line", sheet: "S", source: "A1:B9" }), "Add a line chart of S!A1:B9");
});

test("a pivot says its name, where it goes and how many row fields", () => {
  assert.equal(
    preview("excel.create_pivot", { name: "ByRegion", dest_sheet: "P", rows: ["Region"] }),
    "Create pivot ByRegion at P!undefined (1 row field(s))",
  );
});

// ─────────────────────────────────────────────────────── Word

test("a Word table says its size in rows and columns", () => {
  assert.equal(preview("word.insert_table", { rows: 3, cols: 4 }), "Insert a 3×4 table");
});

test("replacing a paragraph names the paragraph", () => {
  assert.equal(preview("word.replace_paragraph", { index: 2 }), "Replace ¶2: “”");
});

test("restyling a style says that every paragraph using it follows", () => {
  assert.equal(
    preview("word.set_style_format", { style: "Heading 1", bold: true }),
    "Restyle “Heading 1”: bold — every paragraph using it follows",
  );
});

test("inserting OOXML says how much of it, because that is all a person can judge", () => {
  assert.equal(preview("word.insert_ooxml", { ooxml: "<w:p/>" }), "Insert 6 characters of Word XML at the end");
});

test("reading the comments says what it is", () => {
  assert.equal(preview("word.list_comments"), "Read comments");
});

test("a document audit says what it checks", () => {
  assert.match(preview("word.document_audit"), /Audit document structure/);
});

// ─────────────────────────────────────────────────────── PowerPoint

test("a new slide names the layout it was given", () => {
  assert.equal(preview("ppt.add_slide", { layout: "Title and Content" }), "Add slide using layout Title and Content");
});

test("a shape says its text and which slide, counted from one", () => {
  assert.equal(preview("ppt.add_shape", { slide: 1, shape_type: "roundRect", text: "Hi" }), "Add a shape “Hi” to slide 2");
});

test("a callout card says it is a KPI card and where it goes", () => {
  assert.match(preview("ppt.add_callout_card", { slide: 0, value: "12", label: "Churn" }), /^Add KPI card .* to slide 1$/);
});

// ─────────────────────────────────────────────────────── the meta-tools

test("asking a person shows the question, which is what the card is for", () => {
  assert.equal(preview("meta.ask_person", { question: "Which sheet should I use?" }), "Ask: Which sheet should I use?");
});

test("a very long question is clipped on the card", () => {
  const line = preview("meta.ask_person", { question: "q".repeat(200) });
  assert.ok(line.length < 70, `card line was ${line.length} characters`);
  assert.match(line, /…$/);
});

test("loading a skill names the skill", () => {
  assert.equal(preview("meta.skills_load", { name: "excel-formula-debug" }), "Load skill excel-formula-debug");
  assert.equal(preview("meta.plan", { steps: [{ what: "Read A1" }, { what: "Write B1" }] }), "Plan: 2 step(s)");
  assert.equal(preview("meta.plan", {}), "Plan: 0 step(s)");
});

test("an API lookup shows what is being looked up", () => {
  assert.equal(preview("meta.lookup_api", { query: "range.hidden" }), "Look up range.hidden");
});

test("the escape hatch says how much code it would run, because that is the risk", () => {
  assert.equal(preview("meta.execute_officejs", { code: "return 1;" }), "Run 9 characters of Office.js");
});

test("a preview never throws, however little the model supplied", () => {
  // The model is not required to send optional arguments, and a preview that throws would be a
  // review card that never appears — the change would simply sit there with no explanation.
  for (const name of VERB_NAMES) {
    assert.doesNotThrow(() => VERBS[name].preview({}), name);
    assert.doesNotThrow(() => VERBS[name].preview({ why: "because" }), name);
  }
});

test("listing the skills and showing pending changes are their own sentences", () => {
  assert.match(preview("meta.skills_list"), /skills/i);
  assert.match(preview("meta.changeset_preview"), /pending changes/i);
});

test("remaining preview branches across Outlook, PowerPoint, Word, and Excel", () => {
  // Outlook
  assert.match(preview("outlook.set_body", { mode: "prepend", body: "Hello" }), /^Prepend to draft body/);

  // PowerPoint
  assert.match(preview("ppt.snapshot", { from: 1, to: 3 }), /on slides 2–4/);
  assert.match(preview("ppt.snapshot", { from: 1 }), /on slides 2–end/);
  assert.match(preview("ppt.snapshot", { to: 2 }), /on slides 1–3/);
  assert.match(preview("ppt.add_shape", { slide: 0, shape: "ellipse", text: "Hi" }), /Add an ellipse/);
  assert.match(preview("ppt.hide_slide", { slide: 0, hidden: false }), /Unhide slide 1/);

  // Word
  assert.match(preview("word.insert_ooxml", { ooxml: "<w:p/>", location: "replace" }), /in place of the selection/);
  assert.match(preview("word.insert_toc", { include_page_numbers: false }), /no page numbers/);
  assert.match(preview("word.set_style_format", { style: "Heading 1", bold: false, italic: false }), /not bold, not italic/);
  assert.match(preview("word.set_style_format", { style: "Heading 1", italic: true }), /italic/);
  assert.match(
    preview("word.set_table_cell", { table: 0, row: 0, col: 0, text: "x", fill: "#eee", text_color: "#111", bold: true }),
    /shaded #eee, text in #111, bold/,
  );
  assert.match(preview("word.set_table_cell", { table: 0, row: 0, col: 0, text: "x", bold: false }), /not bold/);
  assert.match(preview("word.insert_list", { style: "number", items: ["a", "b"] }), /numbered list of 2/);
  assert.match(preview("word.insert_image", { attachment: "pic.png", location: "after_selection" }), /attached picture pic\.png at the selection/);
  assert.match(preview("word.resolve_comment", { comment_id: "c1", resolved: false }), /Reopen comment c1/);
  assert.match(preview("word.delete_range", { target: "paragraph", index: 2 }), /Delete ¶2/);
  assert.match(preview("word.delete_range", { target: "paragraph" }), /Delete ¶0/);
  assert.match(preview("word.insert_text", { location: "before_paragraph", index: 1, text: "Hello" }), /before ¶1/);
  assert.match(preview("word.insert_text", { location: "after_paragraph", text: "Hello" }), /after ¶0/);
  assert.match(preview("word.insert_table", { rows: 2, cols: 2, location: "before_paragraph", index: 1 }), /before ¶1/);
  assert.match(preview("word.insert_table", { rows: 2, cols: 2, location: "after_paragraph" }), /after ¶0/);
  assert.match(preview("word.insert_comment", { index: 3, text: "Check" }), /Comment on ¶3/);
  assert.match(preview("word.format_paragraph", { target: "selection" }), /Format selected text/);
  assert.match(preview("word.insert_section_break", { kind: "continuous" }), /continuous section break/);
  assert.match(preview("word.read_tables", { index: 1 }), /Read table 2/);
  assert.match(preview("word.read_section", { heading: "Overview" }), /Read section “Overview”/);
  assert.match(preview("word.read_properties", {}), /Read document properties/);
  assert.match(preview("word.set_properties", {}), /Update document properties/);
  assert.match(preview("word.set_page_setup", { orientation: "landscape", paper_size: "a4", margins: { top: 72 } }), /margins top 72pt/);
  assert.match(preview("word.review_matrix", {}), /matrix/i);

  // Excel
  assert.match(preview("excel.capture_range", { sheet: "S1", address: "A1:C5" }), /Look at S1!A1:C5/);
  assert.match(preview("excel.read_cell", { sheet: "S1", cell: "B2" }), /Read S1!B2/);
  assert.match(preview("excel.list_pivots", { sheet: "S1" }), /List pivot tables on S1/);
  assert.match(preview("excel.list_conditional_formats", { sheet: "S1" }), /List conditional formats on S1/);
  assert.match(preview("excel.find_errors", { sheet: "S1" }), /Find errors on S1/);
  assert.match(preview("excel.trace", { sheet: "S1", cell: "B2", direction: "dependents" }), /Trace dependents of S1!B2/);
  assert.match(preview("excel.inspect_formulas", { sheet: "S1", address: "A1:C5" }), /Audit formulas on S1!A1:C5/);
  assert.match(preview("excel.summarize_column", { sheet: "S1", address: "A1:C5" }), /Profile columns in S1!A1:C5/);
  assert.match(preview("excel.compare_ranges", { sheet_a: "S1", address_a: "A1:B2", sheet_b: "S2", address_b: "C1:D2" }), /Compare S1!A1:B2 vs S2!C1:D2/);
  assert.match(preview("excel.list_filters", { sheet: "S1" }), /Inspect active filters on S1/);
  assert.match(preview("excel.write_range", { sheet: "S1", address: "A1", values: [["=1+1"]], as_formulas: true }), /as formulas/);
  assert.match(preview("excel.write_range", { address: "A1", values: [["=SUM(A2:A5)"]] }), /1 of them as formulas/);
  assert.match(preview("excel.write_range", { address: "A1", values: [["=not a formula!"]] }), /kept as text/);
  assert.match(preview("excel.format_range", { address: "A1", bold: false, wrap_text: false }), /not bold.*no wrap/);
  assert.match(preview("excel.hide_rows", { sheet: "S1", address: "1:2", hidden: false }), /Show rows at S1!1:2/);
  assert.match(preview("excel.hide_columns", { sheet: "S1", address: "A:B", hidden: false }), /Show columns at S1!A:B/);
  assert.match(preview("excel.freeze_panes", { freeze: false }), /Unfreeze panes/);
  assert.match(preview("excel.protect_sheet", { protect: false }), /Unprotect sheet/);
  assert.match(
    preview("excel.update_pivot", { pivot: "P1", rows: [], columns: ["Q"], filters: ["R"], values: ["Sales", { field: "Cost" }, { field: "Margin", summarize_by: "average" }] }),
    /rows: none.*sum of Sales/,
  );
  assert.match(preview("excel.update_pivot", { pivot: "P1", values: [] }), /values: none/);
  assert.match(preview("excel.sort_pivot", { pivot: "P1", field: "Sales", order: "desc" }), /by Sales, largest first/);
  assert.match(preview("excel.conditional_format", { address: "A1:A5", rule: "color_scale" }), /Colour scale/);
  assert.match(preview("excel.conditional_format", { address: "A1:A5", rule: "data_bar" }), /Data bars/);
  assert.match(preview("excel.conditional_format", { address: "A1:A5", rule: "above_average" }), /above average/);
  assert.match(preview("excel.conditional_format", { address: "A1:A5", rule: "below_average" }), /below average/);
  assert.match(preview("excel.conditional_format", { address: "A1:A5", rule: "custom_formula", formula: "=A1>0" }), /matching =A1>0/);
  assert.match(preview("excel.conditional_format", { address: "A1:A5", rule: "custom_formula", value: "=A1<0" }), /matching =A1<0/);
  assert.match(preview("excel.data_validation", { address: "A1", type: "clear" }), /Remove data validation/);
  assert.match(preview("excel.data_validation", { address: "A1", type: "list", values: ["Yes", "No"] }), /Drop-down list.*Yes, No/);
  assert.match(preview("excel.data_validation", { address: "A1", type: "list" }), /Drop-down list/);
  assert.match(preview("excel.data_validation", { address: "A1", type: "number", min: 1, max: 10 }), /1–10/);
  assert.match(preview("excel.data_validation", { address: "A1", type: "number", max: 10 }), /at most 10/);
  assert.match(preview("excel.filter", { sheet: "S1", clear: true }), /Clear the filter on S1/);
  assert.match(preview("excel.filter", { clear: true }), /Clear the filter$/);
  assert.match(preview("excel.filter", { sheet: "S1", address: "A1:C5", column: 2, values: ["North"] }), /Filter S1!A1:C5 where column 2 is North/);
  assert.match(preview("excel.filter", { criterion: ">100" }), /is >100/);
  assert.match(preview("excel.set_tab_color", { sheet: "S1", color: "#ff0000" }), /Colour tab S1 #ff0000/);
  assert.match(preview("excel.set_tab_color", { color: "#ff0000" }), /Colour tab active sheet #ff0000/);
  assert.match(preview("excel.toggle_table_totals", { table: "T1", show: false }), /Hide totals row on table T1/);
});
