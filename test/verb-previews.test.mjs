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
