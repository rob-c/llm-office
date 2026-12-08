// What the pane decides before the model or the document is touched: is a review still
// applicable, how a batch of changes should be shown, what the user is pointing at with an
// @mention, and what is worth raising when the pane opens.
//
// All four are pure — facts in, decisions out — so they are tested here rather than through a
// host. Each one encodes a rule the product would be worse without: a stale review is reported
// change by change, not thrown away; thirty-four changes are not thirty-four cards; @Sales means
// a particular sheet, resolved here rather than guessed by the model.

import assert from "node:assert/strict";
import test from "node:test";

import { describePreflight, preflight } from "../src/core/preflight.js";
import { GROUP_MAX, INDIVIDUAL_MAX, presentChanges, riskSummary, targetOf } from "../src/core/present.js";
import { filterTargets, findMentions, insightsFor, instructionPrompt, mentionAtCaret, mentionContext, mentionTargets, mentionToken } from "../src/core/context-hints.js";

const change = (over = {}) => ({ id: "c1", verb: "excel.write_range", args: { sheet: "Sheet1", address: "A1" }, preview: "Write A1", risk: "overwrite", state: "pending", ...over });

// ───────────────────────────────────────────────────────────── preflight

test("a review that still applies is applied whole, with nothing to say", () => {
  const result = preflight({ changes: [change(), change({ id: "c2" })], facts: { sheets: ["Sheet1"] } });
  assert.equal(result.valid.length, 2);
  assert.deepEqual(result.stale, []);
  assert.equal(result.reason, "");
  assert.equal(describePreflight(result), "");
});

test("a change whose sheet has gone is named, and the rest still apply", () => {
  const result = preflight({ changes: [change(), change({ id: "c2", args: { sheet: "Deleted" } })], facts: { sheets: ["Sheet1"] } });
  assert.deepEqual(result.valid.map((c) => c.id), ["c1"]);
  assert.deepEqual(result.stale.map((c) => c.id), ["c2"]);
  assert.equal(result.stale[0].reason, "sheet “Deleted” is gone");
  assert.match(result.reason, /^1 of 2 changes no longer applies: Write A1 \(sheet “Deleted” is gone\)$/);
  assert.match(describePreflight(result), /Apply the remaining 1 change\?$/);
});

test("a sheet created while the review was open is a collision, whichever verb made it", () => {
  const add = preflight({ changes: [change({ verb: "excel.add_sheet", args: { name: "Budget" } })], facts: { sheets: ["Budget"] } });
  assert.equal(add.stale[0].reason, "a sheet called “Budget” already exists");
  const duplicate = preflight({ changes: [change({ verb: "excel.duplicate_sheet", args: { new_name: "Copy" } })], facts: { sheets: ["Copy"] } });
  assert.equal(duplicate.stale[0].reason, "a sheet called “Copy” already exists");
  // A name that does not collide is fine, and so is a create with no name at all.
  assert.equal(preflight({ changes: [change({ verb: "excel.add_sheet", args: { name: "New" } })], facts: { sheets: ["Sheet1"] } }).stale.length, 0);
  assert.equal(preflight({ changes: [change({ verb: "excel.add_sheet", args: {} })], facts: { sheets: ["Sheet1"] } }).stale.length, 0);
});

test("a target sheet counts as named too, and skipped changes are not checked", () => {
  const moved = preflight({ changes: [change({ args: { dest_sheet: "Gone" } })], facts: { sheets: ["Sheet1"] } });
  assert.equal(moved.stale[0].reason, "sheet “Gone” is gone");
  const skipped = preflight({ changes: [change({ state: "skipped", args: { sheet: "Gone" } })], facts: { sheets: ["Sheet1"] } });
  assert.deepEqual(skipped, { valid: [], stale: [], reason: "" });
  // A change that is not a change at all is dropped rather than crashing the check.
  assert.deepEqual(preflight({ changes: [null, undefined], facts: { sheets: ["Sheet1"] } }).valid, []);
});

test("with no facts to check against, every change is taken as it stands", () => {
  assert.equal(preflight({ changes: [change({ args: { sheet: "Gone" } })], facts: {} }).stale.length, 0);
  assert.equal(preflight({ changes: [change({ args: { sheet: "Gone" } })], facts: { sheets: [] } }).stale.length, 0);
  assert.equal(preflight({}).valid.length, 0);
  assert.equal(preflight().reason, "");
});

test("Word paragraphs and PowerPoint slides are checked against their own counts", () => {
  const word = preflight({ changes: [change({ verb: "word.insert_paragraph", args: { index: 9 } })], facts: { paragraphs: 5 } });
  assert.equal(word.stale[0].reason, "there is no paragraph 9 any more (5 paragraphs)");
  assert.equal(preflight({ changes: [change({ verb: "word.insert_paragraph", args: { index: 2 } })], facts: { paragraphs: 5 } }).stale.length, 0);
  assert.equal(preflight({ changes: [change({ verb: "word.insert_paragraph", args: { text: "x" } })], facts: { paragraphs: 5 } }).stale.length, 0, "a change with no index is not a claim about one");
  assert.equal(preflight({ changes: [change({ verb: "word.insert_paragraph", args: { index: 9 } })], facts: {} }).stale.length, 0);

  const slide = preflight({ changes: [change({ verb: "ppt.update_slide", args: { slide: 4 } })], facts: { slides: 3 } });
  assert.equal(slide.stale[0].reason, "there is no slide 5 any more (3 slides)", "a person counts slides from one");
  const indexed = preflight({ changes: [change({ verb: "ppt.update_slide", args: { index: 2 } })], facts: { slides: 2 } });
  assert.equal(indexed.stale[0].reason, "there is no slide 3 any more (2 slides)");
  assert.equal(preflight({ changes: [change({ verb: "ppt.update_slide", args: {} })], facts: { slides: 2 } }).stale.length, 0, "a change naming no slide is not a claim about one");

  // A host this module does not know is not checked at all.
  assert.equal(preflight({ changes: [change({ verb: "outlook.send" })], facts: { sheets: ["Sheet1"] } }).stale.length, 0);
});

test("a review that is entirely stale says so, and asks for nothing", () => {
  const result = preflight({ changes: [change({ args: { sheet: "Gone" } })], facts: { sheets: ["Sheet1"] } });
  assert.equal(result.valid.length, 0);
  assert.match(describePreflight(result), /Nothing can be applied — ask again\.$/);
  // More than three stale changes are summarised rather than listed.
  const many = preflight({
    changes: Array.from({ length: 5 }, (_, i) => change({ id: `c${i}`, args: { sheet: "Gone" }, preview: `change ${i}` })),
    facts: { sheets: ["Sheet1"] },
  });
  assert.equal(many.stale.length, 5);
  assert.match(many.reason, /…$/);
  assert.match(many.reason, /^5 of 5 changes no longer apply:/);
});

// ─────────────────────────────────────────────────────────── how a batch looks

test("one change is shown as itself, and a few are individual cards", () => {
  const one = presentChanges([change()]);
  assert.equal(one.mode, "individual");
  assert.equal(one.count, 1);
  assert.equal(one.summary, "1 change to review");
  assert.deepEqual(one.groups, [{ key: "c1", label: "Write A1", changes: [change()] }], "each card is its own group, labelled by its preview");

  const few = presentChanges(Array.from({ length: INDIVIDUAL_MAX }, (_, i) => change({ id: `c${i}` })));
  assert.equal(few.mode, "individual");
  assert.equal(few.summary, "5 changes to review");
});

test("more than a handful are grouped by where they land, and a crowd is one review", () => {
  const grouped = presentChanges(Array.from({ length: 8 }, (_, i) => change({ id: `c${i}`, args: { sheet: i < 5 ? "Sheet1" : "Sheet2" } })));
  assert.equal(grouped.mode, "grouped");
  assert.equal(grouped.groups.length, 2);
  assert.deepEqual(grouped.groups.map((group) => group.label), ["Sheet1", "Sheet2"]);
  assert.match(grouped.summary, /^8 changes in 2 places/);

  const bulk = presentChanges(Array.from({ length: GROUP_MAX + 1 }, (_, i) => change({ id: `c${i}`, args: { sheet: `S${i}` } })));
  assert.equal(bulk.mode, "bulk");
  assert.match(bulk.summary, /^Review 21 changes/);
  assert.equal(bulk.groups.length, GROUP_MAX + 1);

  assert.equal(presentChanges([]).mode, "empty");
  assert.equal(presentChanges([]).summary, "No changes.");
  assert.equal(presentChanges([change({ state: "skipped" })]).mode, "empty", "a skipped change is not one to review");
  // The thresholds are parameters, because a narrow pane wants fewer cards.
  assert.equal(presentChanges([change(), change()], { individualMax: 1 }).mode, "grouped");
  assert.equal(presentChanges([change(), change()], { individualMax: 1, groupMax: 1 }).mode, "bulk");
  assert.equal(presentChanges([change()], { individualMax: 0 }).mode, "grouped", "no individuals at all still leaves a group");
});

test("a change is grouped by what it targets, per host", () => {
  assert.deepEqual(targetOf(change()), { key: "excel:sheet1", label: "Sheet1" });
  assert.deepEqual(targetOf(change({ args: {} })), { key: "excel:active sheet", label: "active sheet" });
  assert.deepEqual(targetOf(change({ verb: "ppt.add_slide", args: { slide: 0 } })), { key: "ppt:0", label: "Slide 1" });
  assert.deepEqual(targetOf(change({ verb: "ppt.add_slide", args: { index: 2 } })), { key: "ppt:2", label: "Slide 3" });
  assert.deepEqual(targetOf(change({ verb: "ppt.add_slide", args: {} })), { key: "ppt:deck", label: "Deck" });
  assert.deepEqual(targetOf(change({ verb: "word.insert_paragraph", args: { index: 4 } })), { key: "word:4", label: "¶4" });
  assert.deepEqual(targetOf(change({ verb: "word.insert_paragraph", args: {} })), { key: "word:document", label: "Document" });
  assert.deepEqual(targetOf(change({ verb: "meta.ask_person" })), { key: "other", label: "Other" });
  assert.deepEqual(targetOf(undefined), { key: "other", label: "Other" });
});

test("what a review would destroy is counted in the summary, most serious first", () => {
  const changes = [
    change({ risk: "destructive" }),
    change({ risk: "structural" }),
    change({ risk: "structural" }),
    change({ risk: "overwrite" }),
    change({ risk: "additive" }),
    change({ risk: "unknown" }),
  ];
  assert.equal(riskSummary(changes), " · 1 deletion · 2 structural · 1 overwrite");
  // "1 additive" is only worth saying when there is nothing else to say.
  assert.equal(riskSummary([change({ risk: "additive" })]), " · 1 additive");
  assert.equal(riskSummary([]), "");
  assert.equal(riskSummary([change({ risk: "unknown" })]), "");
  // The individual summary names the count; the risk suffix belongs to the grouped and bulk ones.
  assert.equal(presentChanges([change({ risk: "destructive" })]).summary, "1 change to review");
  assert.match(presentChanges(Array.from({ length: 8 }, (_, i) => change({ id: `c${i}`, risk: "destructive", args: { sheet: `S${i % 2}` } }))).summary, /8 changes in 2 places · 8 deletions$/);
});

// ───────────────────────────────────────────────────────────── @mentions

test("a name is written bare when it can be, and in brackets when it cannot", () => {
  assert.equal(mentionToken("Sales"), "@Sales");
  assert.equal(mentionToken("Q1_Sales.x"), "@Q1_Sales.x");
  assert.equal(mentionToken("Q1 Sales"), "@[Q1 Sales]");
  assert.equal(mentionToken("odd]bracket"), "@[oddbracket]", "a bracket in the name would end the mention early");
  assert.equal(mentionToken(null), "@[]");
});

test("everything in a document that can be mentioned, with the sentence the model is given", () => {
  const excel = mentionTargets("excel", {
    sheets: [{ name: "Sales", used_range: "A1:C9" }, { name: "Notes" }, { name: "" }],
    tables: [{ name: "Deals", sheet: "Sales", address: "A1:C9" }, { name: "Plain", sheet: "Sales" }],
    names: [{ name: "Targets", refers_to: "=Sales!$C$1" }],
  });
  assert.deepEqual(excel.map((t) => t.token), ["@Sales", "@Notes", "@Deals", "@Plain", "@Targets"], "a nameless part is not a target");
  assert.equal(excel[0].means, "the sheet “Sales”, whose used range is Sales!A1:C9");
  assert.equal(excel[1].means, "the sheet “Notes”, which is empty");
  assert.equal(excel[2].means, "the table “Deals” on sheet “Sales” at A1:C9 (read it with excel.read_table)");
  assert.equal(excel[4].means, "the named range “Targets”, which refers to Sales!$C$1", "the leading = is dropped: it is an address, not a formula");

  const word = mentionTargets("word", { headings: [{ index: 4, text: "Method", level: 1 }] });
  assert.equal(word[0].means, "the section headed “Method”, which starts at paragraph 4 (cite it as [¶4])");

  const ppt = mentionTargets("ppt", { slides: [{ index: 0, title: "Intro" }, { index: 1, title: "(untitled)" }] });
  assert.equal(ppt[0].token, "@[slide 1]");
  assert.equal(ppt[0].means, "slide 1 (“Intro”), which is index 0 for the tools");
  assert.equal(ppt[1].means, "slide 2, which is index 1 for the tools", "an untitled slide is not called “(untitled)”");

  assert.deepEqual(mentionTargets("unknown", {}), []);
  assert.deepEqual(mentionTargets("excel"), []);
});

test("a half-typed mention offers the best matches first", () => {
  const targets = mentionTargets("excel", { sheets: [{ name: "Sales" }, { name: "Prepaid Sales" }, { name: "Notes" }] });
  assert.deepEqual(filterTargets(targets, "sal").map((t) => t.name), ["Sales", "Prepaid Sales"], "a name that starts with the query comes before one that only contains it");
  assert.deepEqual(filterTargets(targets, "prepaid").map((t) => t.name), ["Prepaid Sales"]);
  assert.deepEqual(filterTargets(targets, "ales").map((t) => t.name), ["Sales", "Prepaid Sales"]);
  assert.deepEqual(filterTargets(targets, "").map((t) => t.name), ["Sales", "Prepaid Sales", "Notes"], "an empty query lists what there is");
  assert.deepEqual(filterTargets(targets, "zzz"), []);
  assert.equal(filterTargets(targets, "", 2).length, 2, "the limit is honoured");
  // A match on the detail counts too: "@A1:C9" finds the sheet whose used range that is.
  assert.deepEqual(filterTargets(targets, "used").length, 0);
  assert.deepEqual(filterTargets([{ name: "Sales", detail: "used A1:C9" }], "a1:c9").length, 1);
  assert.deepEqual(filterTargets(), []);
});

test("the mention being typed at the caret, if there is one", () => {
  assert.deepEqual(mentionAtCaret("look at @Sal", 12), { start: 8, query: "Sal" });
  assert.deepEqual(mentionAtCaret("look at @[Q1 Sa", 15), { start: 8, query: "Q1 Sa" });
  assert.equal(mentionAtCaret("look at @Sal now", 17), null, "a space ends the mention");
  assert.equal(mentionAtCaret("an email someone@example.com", 27), null, "an @ in a word is not a mention");
  assert.equal(mentionAtCaret("nothing here", 12), null);
  assert.deepEqual(mentionAtCaret("(@Sal", 5), { start: 1, query: "Sal" }, "a bracket before it is fine");
  assert.equal(mentionAtCaret(null, 0), null);
  assert.equal(mentionAtCaret("", 0), null);
  assert.deepEqual(mentionAtCaret("@", 1), { start: 0, query: "" }, "a bare @ offers everything");
});

test("which known targets a message mentions, once each, in the order they appear", () => {
  const targets = mentionTargets("excel", { sheets: [{ name: "Sales" }, { name: "Notes" }] });
  assert.deepEqual(findMentions("@Sales and @Notes, then @Sales again", targets).map((t) => t.name), ["Sales", "Notes"]);
  assert.deepEqual(findMentions("@Sales.", targets).map((t) => t.name), ["Sales"], "a full stop at the end of a sentence is not part of the name");
  assert.deepEqual(findMentions("@[Q1 Sales]", mentionTargets("excel", { sheets: [{ name: "Q1 Sales" }] })).map((t) => t.name), ["Q1 Sales"]);
  assert.deepEqual(findMentions("@Unknown", targets), [], "a name nobody has is not a mention of anything");
  assert.deepEqual(findMentions("no mentions here", targets), []);
  assert.deepEqual(findMentions(null, targets), []);
  assert.deepEqual(findMentions("@Sales"), []);
});

test("what the model is told about the mentions, and nothing when there are none", () => {
  const [sales] = mentionTargets("excel", { sheets: [{ name: "Sales" }] });
  const text = mentionContext([sales]);
  assert.match(text, /^THE USER'S @MENTIONS \(they name exact parts of this file — use these, do not guess\)/);
  assert.match(text, /- @Sales is the sheet “Sales”, which is empty\.$/);
  assert.equal(mentionContext([]), "");
  assert.equal(mentionContext(), "");
});

// ───────────────────────────────────────────────────────────── insights

test("errors on a sheet are the first thing worth raising, with the prompt that deals with them", () => {
  const one = insightsFor("excel", { errors: [{ sheet: "Sales", cell: "B4", error: "#DIV/0!" }] });
  assert.equal(one[0].tone, "warn");
  assert.equal(one[0].text, "1 cell shows an error on Sales");
  assert.equal(one[0].prompt, "Why does Sales!B4 show #DIV/0!? Trace it to its cause and propose a fix.");

  const many = insightsFor("excel", { errors: [{ sheet: "Sales", cell: "B4", error: "#N/A" }, { sheet: "Sales", cell: "C1", error: "#REF!" }, { sheet: "Costs", cell: "A1", error: "#VALUE!" }] });
  assert.equal(many[0].text, "3 cells show an error across 2 sheets");
  assert.match(many[0].prompt, /Find the cells showing errors across 2 sheets, trace each to its cause/);
});

test("a formula under the cursor is worth explaining, and there is a limit on nudges", () => {
  const formula = insightsFor("excel", { selection: { sheet: "Sales", address: "D2", formula: "=SUM(B2:C2)" } });
  assert.equal(formula[0].tone, "info");
  assert.equal(formula[0].text, "Explain the formula in D2");
  assert.match(formula[0].prompt, /Explain what the formula in Sales!D2 does/);

  const both = insightsFor("excel", { errors: [{ sheet: "Sales", cell: "B4", error: "#N/A" }], selection: { sheet: "Sales", address: "D2", formula: "=SUM(B2:C2)" } });
  assert.equal(both.length, 2);
  assert.equal(insightsFor("excel", { errors: [{ sheet: "S", cell: "A1", error: "x" }], selection: { formula: "=1" } }, { limit: 1 }).length, 1, "at most `limit`: this is a nudge, not a report");
  assert.deepEqual(insightsFor("excel", {}), []);
  assert.deepEqual(insightsFor("excel"), []);
});

test("open comments and tracked changes are raised in Word, untitled slides in PowerPoint", () => {
  const word = insightsFor("word", { comments: [{ resolved: false }, { resolved: true }, { resolved: false }], revisions: 1 });
  assert.equal(word[0].text, "2 open comments");
  assert.match(word[0].prompt, /Work through the 2 open comments/);
  assert.equal(word[1].text, "1 tracked change to review");
  const single = insightsFor("word", { comments: [{ resolved: false }] });
  assert.equal(single[0].prompt, "Work through the open comment: for each, propose the edit it asks for and a reply.");
  assert.deepEqual(insightsFor("word", { comments: [{ resolved: true }], revisions: 0 }), []);

  const ppt = insightsFor("ppt", { slides: [{ index: 0, title: "Intro" }, { index: 2 }, { index: 5, title: "(untitled)" }] });
  assert.equal(ppt[0].text, "2 slides have no title");
  assert.match(ppt[0].prompt, /^Slides 3, 6 have no title\./);
  const oneUntitled = insightsFor("powerpoint", { slides: [{ index: 0 }] });
  assert.equal(oneUntitled[0].text, "1 slide has no title");
  assert.match(oneUntitled[0].prompt, /^Slide 1 has no title\./);
  assert.deepEqual(insightsFor("unknown", {}), []);
});

test("standing instructions are the user's own words, labelled as such, and empty when there are none", () => {
  const text = instructionPrompt({ personal: "Answer in British English.", file: "This is the Q3 board pack." });
  assert.match(text, /^STANDING INSTRUCTIONS FROM THE USER \(written by them earlier; follow them unless this conversation says otherwise\)/);
  assert.match(text, /In every file:\nAnswer in British English\./);
  assert.match(text, /In this file:\nThis is the Q3 board pack\./);
  assert.equal(instructionPrompt({ personal: "Only this one." }), "STANDING INSTRUCTIONS FROM THE USER (written by them earlier; follow them unless this conversation says otherwise)\nIn every file:\nOnly this one.");
  assert.equal(instructionPrompt({}), "");
  assert.equal(instructionPrompt(), "");
  assert.equal(instructionPrompt({ personal: "   ", file: "\n" }), "", "whitespace is not an instruction");
});
