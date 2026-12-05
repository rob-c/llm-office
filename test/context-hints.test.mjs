// What the user is pointing at before the model is involved.
//
// "@Sales" in a message means a particular sheet, table, heading or slide, and the pane
// resolves it itself rather than hoping the model guesses. And on opening, a look at the
// document for things a person would want raised — cells showing errors, open comments,
// slides with no title — each with the prompt that deals with it.

import assert from "node:assert/strict";
import test from "node:test";
import {
  filterTargets,
  findMentions,
  insightsFor,
  instructionPrompt,
  mentionAtCaret,
  mentionContext,
  mentionTargets,
  mentionToken,
} from "../src/core/context-hints.js";

// ─────────────────────────────────────────────────────── how a name is written

test("a simple name is written bare", () => {
  assert.equal(mentionToken("Sales"), "@Sales");
  assert.equal(mentionToken("Sheet_2"), "@Sheet_2");
});

test("a name with a space goes in brackets, so the token ends where the name does", () => {
  assert.equal(mentionToken("Q1 Sales"), "@[Q1 Sales]");
});

test("a bracket in a name is dropped rather than breaking the token", () => {
  assert.equal(mentionToken("a]b c"), "@[ab c]");
});

test("nothing at all is an empty mention, not a crash", () => {
  assert.equal(mentionToken(null), "@[]");
});

// ─────────────────────────────────────────────────────── what can be mentioned

const EXCEL_PARTS = {
  sheets: [{ name: "Sales", used_range: "A1:D9" }, { name: "Blank" }],
  tables: [{ name: "T1", sheet: "Sales", address: "A1:B2" }],
  names: [{ name: "Rates", refers_to: "=Sales!$B$2" }],
};

test("an Excel sheet mentions its own used range", () => {
  const [sales] = mentionTargets("excel", EXCEL_PARTS);
  assert.equal(sales.kind, "sheet");
  assert.equal(sales.detail, "used A1:D9");
  assert.match(sales.means, /whose used range is Sales!A1:D9/);
});

test("an empty sheet says it is empty rather than showing no range", () => {
  const blank = mentionTargets("excel", EXCEL_PARTS).find((t) => t.name === "Blank");
  assert.equal(blank.detail, "empty");
  assert.match(blank.means, /which is empty/);
});

test("a table mention says which sheet it is on and how to read it", () => {
  const table = mentionTargets("excel", EXCEL_PARTS).find((t) => t.kind === "table");
  assert.equal(table.token, "@T1");
  assert.match(table.means, /read it with excel\.read_table/);
});

test("a named range mention says what it refers to, without the equals sign", () => {
  const named = mentionTargets("excel", EXCEL_PARTS).find((t) => t.kind === "name");
  assert.equal(named.detail, "Sales!$B$2");
});

test("a Word heading mentions the paragraph to cite", () => {
  const [heading] = mentionTargets("word", { headings: [{ index: 3, text: "Introduction", level: 1 }] });
  assert.equal(heading.token, "@Introduction");
  assert.match(heading.means, /starts at paragraph 3 \(cite it as \[¶3\]\)/);
});

test("a slide mention counts from one for the reader and says the index the tools use", () => {
  const [slide] = mentionTargets("powerpoint", { slides: [{ index: 0, title: "Welcome" }] });
  assert.equal(slide.token, "@[slide 1]");
  assert.match(slide.means, /slide 1 \(“Welcome”\), which is index 0 for the tools/);
});

test("an untitled slide is mentioned without a fake title", () => {
  const [slide] = mentionTargets("ppt", { slides: [{ index: 1, title: "(untitled)" }] });
  assert.match(slide.means, /^slide 2, which is index 1/);
  assert.equal(slide.detail, "no title");
});

test("a nameless part is skipped, not mentioned as a blank", () => {
  assert.deepEqual(mentionTargets("excel", { sheets: [{ name: "   " }] }), []);
});

test("a host with no parts has nothing to mention", () => {
  assert.deepEqual(mentionTargets("excel", {}), []);
  assert.deepEqual(mentionTargets("visio", { sheets: [{ name: "S" }] }), []);
});

// ─────────────────────────────────────────────────────── completing one

const TARGETS = mentionTargets("excel", { sheets: [{ name: "Sales" }, { name: "Salesforce" }, { name: "Archive" }] });

test("a partial name offers the ones that start with it, in order", () => {
  assert.deepEqual(filterTargets(TARGETS, "sale").map((t) => t.name), ["Sales", "Salesforce"]);
});

test("matching is case-insensitive", () => {
  assert.deepEqual(filterTargets(TARGETS, "SALE").map((t) => t.name), ["Sales", "Salesforce"]);
});

test("a name that only appears in the detail is offered after the ones that start with the query", () => {
  const found = filterTargets(
    [{ name: "Zeta", detail: "used Sales!A1" }, { name: "Sales", detail: "empty" }],
    "sales",
  );
  assert.deepEqual(found.map((t) => t.name), ["Sales", "Zeta"]);
});

test("no query offers the first few, which is what an empty palette shows", () => {
  assert.deepEqual(filterTargets(TARGETS, "", 2).map((t) => t.name), ["Sales", "Salesforce"]);
});

test("a query that matches nothing offers nothing", () => {
  assert.deepEqual(filterTargets(TARGETS, "zzz"), []);
});

test("the mention being typed is found from the caret backwards", () => {
  assert.deepEqual(mentionAtCaret("sum up @Sal", 11), { start: 7, query: "Sal" });
});

test("a bracketed mention is being typed while the bracket is open", () => {
  assert.deepEqual(mentionAtCaret("look at @[Q1 S", 14), { start: 8, query: "Q1 S" });
});

test("a caret in the middle of a word is still inside the mention", () => {
  assert.deepEqual(mentionAtCaret("ask @Sales first", 7), { start: 4, query: "Sa" });
});

test("an at-sign with a space after it, or a caret before it, is not a mention", () => {
  assert.equal(mentionAtCaret("ask @ Sales", 9), null);
  assert.equal(mentionAtCaret("ask @Sales", 3), null);
});

test("no at-sign at all is no mention", () => {
  assert.equal(mentionAtCaret("just a question", 15), null);
  assert.equal(mentionAtCaret(null, 0), null);
});

// ─────────────────────────────────────────────────────── reading a message

test("a mention in a message is resolved to the part it names", () => {
  assert.deepEqual(findMentions("chart @Sales please", TARGETS).map((t) => t.name), ["Sales"]);
});

test("a full stop after a mention does not stop it being a mention", () => {
  assert.deepEqual(findMentions("look at @Sales.", TARGETS).map((t) => t.name), ["Sales"]);
});

test("each part is mentioned once, however often it is written", () => {
  assert.equal(findMentions("@Sales and again @Sales", TARGETS).length, 1);
});

test("a mention of something that is not in the document resolves to nothing", () => {
  assert.deepEqual(findMentions("@Nothing", TARGETS), []);
});

test("the model is told what each mention means, and not to guess", () => {
  const context = mentionContext(findMentions("@Sales", TARGETS));
  assert.match(context, /THE USER'S @MENTIONS/);
  assert.match(context, /- @Sales is the sheet “Sales”, which is empty\./);
});

test("no mentions means no block at all", () => {
  assert.equal(mentionContext([]), "");
});

// ─────────────────────────────────────────────────────── insights

test("cells showing errors are raised first, with the cell traced by name", () => {
  const [insight] = insightsFor("excel", { errors: [{ sheet: "Sales", cell: "B2", error: "#N/A" }] });
  assert.equal(insight.tone, "warn");
  assert.equal(insight.text, "1 cell shows an error on Sales");
  assert.match(insight.prompt, /Why does Sales!B2 show #N\/A\?/);
});

test("errors across several sheets are described by count, not by listing them all", () => {
  const [insight] = insightsFor("excel", {
    errors: [{ sheet: "A", cell: "B2", error: "#N/A" }, { sheet: "B", cell: "C3", error: "#REF!" }],
  });
  assert.equal(insight.text, "2 cells show an error across 2 sheets");
});

test("a formula in the selection is an invitation to explain it", () => {
  const insights = insightsFor("excel", { selection: { sheet: "S", address: "A1", formula: "=1+1" } });
  assert.equal(insights[0].text, "Explain the formula in A1");
});

test("a plain selection is not worth raising", () => {
  assert.deepEqual(insightsFor("excel", { selection: { sheet: "S", address: "A1" } }), []);
});

test("open Word comments are counted, resolved ones are not", () => {
  const insights = insightsFor("word", { comments: [{ resolved: false }, { resolved: true }] });
  assert.equal(insights[0].text, "1 open comment");
});

test("tracked changes are raised as something to review", () => {
  const insights = insightsFor("word", { revisions: 3 });
  assert.equal(insights[0].text, "3 tracked changes to review");
});

test("slides with no title are listed by number, counted from one", () => {
  const [insight] = insightsFor("powerpoint", { slides: [{ index: 0 }, { index: 2, title: "Real" }] });
  assert.equal(insight.text, "1 slide has no title");
  assert.match(insight.prompt, /^Slide 1 has no title/);
});

test("nothing to raise is nothing to show", () => {
  assert.deepEqual(insightsFor("excel", {}), []);
  assert.deepEqual(insightsFor("word", {}), []);
  assert.deepEqual(insightsFor("ppt", { slides: [{ index: 0, title: "Fine" }] }), []);
});

test("insights are a nudge, so they are capped at two unless asked for more", () => {
  const facts = { errors: [{ sheet: "S", cell: "B2", error: "#N/A" }], selection: { sheet: "S", address: "A1", formula: "=1" } };
  assert.equal(insightsFor("excel", facts).length, 2);
  assert.equal(insightsFor("excel", facts, { limit: 1 }).length, 1);
});

// ─────────────────────────────────────────────────────── standing instructions

test("standing instructions are labelled as the user's own words", () => {
  const block = instructionPrompt({ personal: "be terse" });
  assert.match(block, /^STANDING INSTRUCTIONS FROM THE USER/);
  assert.match(block, /In every file:\nbe terse/);
});

test("a file-specific instruction is kept apart from the general one", () => {
  const block = instructionPrompt({ personal: "be terse", file: "use GBP" });
  assert.match(block, /In every file:\nbe terse\n\nIn this file:\nuse GBP/);
});

test("a file instruction on its own is still a block", () => {
  assert.match(instructionPrompt({ file: "use GBP" }), /In this file:\nuse GBP/);
});

test("no instructions means no block, rather than an empty heading", () => {
  assert.equal(instructionPrompt({}), "");
  assert.equal(instructionPrompt({ personal: "   ", file: "\n" }), "");
});
