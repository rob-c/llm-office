// What the pane offers next, and why.
//
// The chips under a reply are derived from the tools that just ran, so a turn that wrote a table
// offers a chart and a turn that audited formulas offers the repair. Every case below is one
// branch of that decision, and each is a sentence a person will read at the moment they are
// deciding what to do with the document.

import assert from "node:assert/strict";
import test from "node:test";
import { completeQuery, suggestNextQueries } from "../src/core/next-query.js";

const labels = (host, actions, extra = {}) =>
  suggestNextQueries({ host, actions, ...extra }).map((s) => s.label);
const prompts = (host, actions, extra = {}) =>
  suggestNextQueries({ host, actions, ...extra }).map((s) => s.prompt);

// ─────────────────────────────────────────────────────── Excel: what follows what

test("after a write: a chart, the formatting, and an audit — in that order", () => {
  assert.deepEqual(labels("excel", [{ name: "excel.write_range", args: { sheet: "S", address: "A1:C9" } }]), [
    "Add chart",
    "Format & borders",
    "Audit formulas",
  ]);
});

test("the chart suggestion names the block that was just written", () => {
  const [first] = prompts("excel", [{ name: "excel.write_range", args: { sheet: "Sales", address: "A1:C9" } }]);
  assert.equal(first, "Create a clean chart visualizing Sales!A1:C9 on Sales");
});

test("after a chart: make it a dashboard rather than another chart", () => {
  assert.deepEqual(labels("excel", [{ name: "excel.create_chart", args: { sheet: "S" } }]), [
    "Expand dashboard",
    "Prep for print",
    "Audit formulas",
  ]);
});

test("after a table: totals, a pivot, a chart — the three things a table is for", () => {
  assert.deepEqual(labels("excel", [{ name: "excel.create_table", args: { table: "Sales" } }]), [
    "Add totals row",
    "Create pivot table",
    "Add chart",
  ]);
});

test("after a pivot: a slicer, a chart of it, and print setup", () => {
  assert.deepEqual(labels("excel", [{ name: "excel.create_pivot", args: {} }]), ["Add slicer", "Chart pivot", "Prep for print"]);
});

test("after profiling a column: outliers, a KPI summary, an audit", () => {
  assert.deepEqual(labels("excel", [{ name: "excel.summarize_column", args: { sheet: "S" } }]), [
    "Flag outliers",
    "Build KPI summary",
    "Audit formulas",
  ]);
});

test("after finding errors: fix them, colour-code the inputs, profile the data", () => {
  assert.deepEqual(labels("excel", [{ name: "excel.find_errors", args: { sheet: "S" } }]), [
    "Fix flagged errors",
    "Color-code inputs",
    "Profile data",
  ]);
});

test("after a read, the follow-up names the range that was read", () => {
  const [first] = prompts("excel", [{ name: "excel.read_range", args: { sheet: "S", address: "A1:D9" } }]);
  assert.match(first, /^Profile every column in S!A1:D9 /);
});

test("a selection the user made is used when no action names one", () => {
  const [first] = prompts("excel", [], { selection: { label: "B2:D9" } });
  assert.match(first, /Profile the selected range B2:D9 and highlight anomalies/);
});

test("the newest action wins, since it is what the person just watched happen", () => {
  const actions = [
    { name: "excel.write_range", args: {} },
    { name: "excel.find_errors", args: {} },
  ];
  assert.equal(labels("excel", actions)[0], "Fix flagged errors");
});

// ─────────────────────────────────────────────────────── Word

test("after a document audit: tighten the prose, add a summary, polish the headings", () => {
  assert.deepEqual(labels("word", [{ name: "word.document_audit", args: {} }]), [
    "Tighten prose",
    "Executive summary",
    "Polish headings",
  ]);
});

test("after a table: style it, add takeaways, run the audit", () => {
  assert.deepEqual(labels("word", [{ name: "word.insert_table", args: {} }]), ["Style table", "Add takeaways", "Audit document"]);
});

test("after reading comments and changes: summarise them, then draft replies", () => {
  assert.deepEqual(labels("word", [{ name: "word.list_comments", args: {} }]), ["Summarize review", "Draft replies"]);
});

test("after an edit: audit it, redline it, summarise it", () => {
  assert.deepEqual(labels("word", [{ name: "word.insert_paragraph", args: {} }]), ["Audit document", "Redline copy-edit", "Add summary"]);
});

// ─────────────────────────────────────────────────────── PowerPoint

test("after a deck audit: fix the layout, write the notes, polish the type", () => {
  assert.deepEqual(labels("powerpoint", [{ name: "ppt.deck_audit", args: {} }]), [
    "Fix layout issues",
    "Add speaker notes",
    "Polish typography",
  ]);
});

test("after building a slide: audit the deck, align it, write its notes", () => {
  assert.deepEqual(labels("powerpoint", [{ name: "ppt.add_slide", args: {} }]), ["Audit deck", "Align shapes", "Add speaker notes"]);
});

// ─────────────────────────────────────────────────────── the shape of the list

test("a chip carries a short label and a full prompt", () => {
  const [chip] = suggestNextQueries({ host: "excel", actions: [{ name: "excel.write_range", args: {} }] });
  assert.equal(chip.label, "Add chart");
  assert.ok(chip.prompt.length > chip.label.length);
  assert.equal(chip.source, "workflow");
});

test("at most three are offered, which is what fits under a reply", () => {
  assert.equal(suggestNextQueries({ host: "excel", actions: [{ name: "excel.write_range", args: {} }] }).length, 3);
});

test("the limit is the caller's to set", () => {
  assert.equal(suggestNextQueries({ host: "excel", limit: 1 }).length, 1);
});

test("the model's own suggestions come first, because they are about this conversation", () => {
  const chips = suggestNextQueries({ host: "excel", modelSuggestions: [{ prompt: "Explain the variance in column D" }] });
  assert.equal(chips[0].source, "model");
  assert.equal(chips[0].prompt, "Explain the variance in column D");
});

test("a duplicated follow-up is only offered once", () => {
  const chips = suggestNextQueries({
    host: "excel",
    modelSuggestions: [{ prompt: "Profile every column on the active sheet with key statistics" }],
  });
  assert.equal(chips.filter((c) => c.prompt.startsWith("Profile every column on the active sheet")).length, 1);
});

test("the question just asked is not offered back", () => {
  const asked = "Create a clean chart visualizing Sales!A1:C9 on Sales";
  const chips = suggestNextQueries({
    host: "excel",
    actions: [{ name: "excel.write_range", args: { sheet: "Sales", address: "A1:C9" } }],
    lastUserPrompt: asked,
  });
  assert.equal(chips.some((c) => c.prompt === asked), false);
});

test("with a review waiting, explaining it is offered before anything else", () => {
  assert.equal(labels("excel", [], { pendingCount: 2 })[0], "Explain queued diff");
});

test("no pending changes means no explanation chip", () => {
  assert.equal(labels("excel", []).includes("Explain queued diff"), false);
});

test("the fallback for a host with no playbooks offers two plain things", () => {
  assert.deepEqual(labels("visio", []), ["Summarize", "Next steps"]);
});

// ─────────────────────────────────────────────────────── and what completion offers

test("ghost text completes from the chips it has", () => {
  const chips = suggestNextQueries({ host: "excel", actions: [{ name: "excel.write_range", args: {} }] });
  const ghost = completeQuery({ draft: "Create a clean", suggestions: chips });
  assert.equal(ghost.full.startsWith("Create a clean"), true);
});

test("with the composer empty and no chips, nothing is offered", () => {
  assert.equal(completeQuery({ draft: "", suggestions: [], turnCount: 0 }), null);
});
