// Turn-n follow-ups, ghost-text completion, and the `/` palette.
//
// All of this runs locally with no extra API call: when a model appends an optional
// `<next_steps>` block we strip it from the visible reply and merge those follow-ups ahead
// of the deterministic workflow transitions derived from the tools that just ran. The
// rules are pure, which is why they can be pinned exactly — including the ones about what
// the reader never sees flicker on screen while a reply streams.

import assert from "node:assert/strict";
import test from "node:test";
import {
  completeQuery,
  filterSlashCommands,
  nextWordOf,
  parseNextSteps,
  slashAtCaret,
  slashCommandsFor,
  stripStreamingNextSteps,
  suggestNextQueries,
} from "../src/core/next-query.js";

const SKILLS = [
  { name: "excel-formula-debug", description: "Trace formula errors" },
  { name: "ppt-speaker-notes", description: "Write presenter notes" },
];

// ─────────────────────────────────────────────────────── while streaming

test("a finished next-steps block is hidden from the visible reply", () => {
  assert.equal(stripStreamingNextSteps('hello <next_steps>["a b c"]</next_steps>'), "hello");
});

test("an unfinished opening tag is hidden too, so it never flickers into the bubble", () => {
  assert.equal(stripStreamingNextSteps("hello <next_st"), "hello ");
  assert.equal(stripStreamingNextSteps("hello <next_s"), "hello ");
});

test("a reply with no block is untouched", () => {
  assert.equal(stripStreamingNextSteps("hello"), "hello");
});

test("a lone angle bracket is not mistaken for a tag", () => {
  assert.equal(stripStreamingNextSteps("5 < 6"), "5 < 6");
});

// ─────────────────────────────────────────────────────── parsing the block

test("a JSON array of steps is read, and its sentences become prompts", () => {
  const { cleanText, suggestions } = parseNextSteps('done\n<next_steps>["Profile the sheet in detail"]</next_steps>');
  assert.equal(cleanText, "done");
  assert.equal(suggestions[0].prompt, "Profile the sheet in detail");
  assert.equal(suggestions[0].source, "model");
});

test("a bulleted list of steps is read just as well", () => {
  const { suggestions } = parseNextSteps("done\n<next_steps>\n- Audit formulas on the sheet\n- Build a chart from this data\n</next_steps>");
  assert.deepEqual(suggestions.map((s) => s.prompt), ["Audit formulas on the sheet", "Build a chart from this data"]);
});

test("a label is a short version of the prompt, for the chip", () => {
  const { suggestions } = parseNextSteps('x <next_steps>["Build a chart from this table"]</next_steps>');
  assert.equal(suggestions[0].label, "Build a chart from this table");
});

test("long labels never end on a dangling preposition or article", () => {
  const { suggestions } = parseNextSteps(
    'x <next_steps>["Add a title to every single untitled presentation slide right now", "Populate the summary table on the very next blank worksheet immediately", "Audit all quarterly metrics across regional divisions"]</next_steps>',
  );
  assert.ok(!/\b(to|on|in|for|of|with|from|the|a|an)$/i.test(suggestions[0].label), suggestions[0].label);
  assert.ok(!/\b(to|on|in|for|of|with|from|the|a|an)$/i.test(suggestions[1].label), suggestions[1].label);
  assert.equal(suggestions[1].label, "Populate the summary table");
  assert.ok(suggestions[2].label.length <= 32, suggestions[2].label);

  const more = parseNextSteps(
    'x <next_steps>["Build a chart showing departmental profit across regions", "Unprotect Q1_Archive to make further edits to the sheet", "Review and apply the pending changes to the document"]</next_steps>',
  ).suggestions;
  assert.equal(more[0].label, "Build a chart");
  assert.equal(more[1].label, "Unprotect Q1_Archive");
  assert.equal(more[2].label, "Review and apply");

  const participles = parseNextSteps(
    'x <next_steps>["Show all categories by clearing the filter on PivotView", "Add conditional formatting for the entire data range", "Auto-fit columns to optimize readability across all sheets", "Add more policy paragraphs under the compliance section"]</next_steps>',
  ).suggestions;
  assert.equal(participles[0].label, "Show all categories");
  assert.equal(participles[1].label, "Add conditional formatting");
  assert.equal(participles[2].label, "Auto-fit columns");

  const underOnly = parseNextSteps('x <next_steps>["Add more policy paragraphs under the compliance section"]</next_steps>').suggestions;
  assert.equal(underOnly[0].label, "Add more policy paragraphs");

  // Stale "review/apply pending" model chips are dropped once pendingCount === 0.
  const noPending = suggestNextQueries({
    host: "excel",
    pendingCount: 0,
    modelSuggestions: [
      { label: "Review and apply the pending row", prompt: "Review and apply the pending row deletion" },
      { label: "Check layout", prompt: "Check the updated Sheet1 layout" },
    ],
  });
  assert.ok(!noPending.some((s) => /pending/i.test(s.label + s.prompt)), JSON.stringify(noPending));
  assert.ok(noPending.some((s) => s.label === "Check layout"));

  // When pendingCount > 0, model pending-review suggestions remain allowed.
  const hasPending = suggestNextQueries({
    host: "excel",
    pendingCount: 1,
    modelSuggestions: [{ label: "Apply pending edit", prompt: "Apply pending row deletion" }],
  });
  assert.ok(hasPending.some((s) => s.label === "Apply pending edit"));

  const brokenJsonQuoted = parseNextSteps('x <next_steps>["Apply the pending overwrite", "Audit formulas"</next_steps>').suggestions;
  assert.deepEqual(brokenJsonQuoted.map((s) => s.prompt), ["Apply the pending overwrite", "Audit formulas"]);
  const brokenJsonUnclosed = parseNextSteps('x <next_steps>["Apply the pending overwrite</next_steps>').suggestions;
  assert.deepEqual(brokenJsonUnclosed.map((s) => s.prompt), ["Apply the pending overwrite"]);

  // Malformed/fenced/bulleted/double-encoded JSON array fragments never leak raw `["`
  // prefixes into chip labels, and 2-word labels still trim a dangling preposition ("to").
  const bulletedJson = parseNextSteps(
    'x <next_steps>\n- ["Run word.document_audit to check structure"]\n- ["word.list_comments to verify all open comments"]\n</next_steps>',
  ).suggestions;
  assert.deepEqual(
    bulletedJson.map((s) => s.label),
    ["Run word.document_audit", "word.list_comments"],
  );
  assert.ok(bulletedJson.every((s) => !s.label.includes('["') && !s.prompt.includes('["')));

  const fencedJson = parseNextSteps(
    'x <next_steps>\n```json\n["Run word.document_audit to check structure", "word.list_comments to consolidate unresolved threads"]\n```\n</next_steps>',
  ).suggestions;
  assert.deepEqual(
    fencedJson.map((s) => s.label),
    ["Run word.document_audit", "word.list_comments"],
  );

  const doubleEncoded = parseNextSteps(
    'x <next_steps>["[\\"Run word.document_audit to check structure\\"]"]</next_steps>',
  ).suggestions;
  assert.equal(doubleEncoded[0].prompt, "Run word.document_audit to check structure");
  assert.equal(doubleEncoded[0].label, "Run word.document_audit");
});

test("a short label is kept whole when it fits", () => {
  const { suggestions } = parseNextSteps('x <next_steps>["Profile the sheet"]</next_steps>');
  assert.equal(suggestions[0].label, "Profile the sheet");
});

test("steps too short to be a question are dropped", () => {
  assert.deepEqual(parseNextSteps('x <next_steps>["ab","abc","abcd"]</next_steps>').suggestions, []);
});

test("at most three steps are offered: this is a nudge, not a menu", () => {
  const steps = ["First real suggestion", "Second real suggestion", "Third real suggestion", "Fourth real suggestion"];
  assert.equal(parseNextSteps(`x\n<next_steps>${JSON.stringify(steps)}</next_steps>`).suggestions.length, 3);
});

test("a repeated step is offered once", () => {
  const { suggestions } = parseNextSteps('x <next_steps>["Profile the sheet","Profile the sheet"]</next_steps>');
  assert.equal(suggestions.length, 1);
});

test("an unparseable block is removed from the text rather than shown raw", () => {
  assert.equal(parseNextSteps('unterminated <next_steps> ["x"]').cleanText, "unterminated");
});

test("no block means the text is returned as it was, with no suggestions", () => {
  assert.deepEqual(parseNextSteps("just an answer"), { cleanText: "just an answer", suggestions: [] });
});

test("objects in the array are read by their prompt or their text", () => {
  const { suggestions } = parseNextSteps('x <next_steps>[{"prompt":"A prompt from an object"}]</next_steps>');
  assert.equal(suggestions[0].prompt, "A prompt from an object");
});

// ─────────────────────────────────────────────────────── workflow transitions

test("a read on an Excel sheet offers work that follows from it", () => {
  const labels = suggestNextQueries({
    host: "excel",
    actions: [{ name: "excel.read_range", args: { sheet: "Sales", address: "A1:D9" } }],
  }).map((s) => s.prompt);
  assert.ok(labels.some((p) => /Profile every column in Sales!A1:D9/.test(p)));
});

test("a formula audit offers the repair, not another audit", () => {
  const labels = suggestNextQueries({ host: "excel", actions: [{ name: "excel.inspect_formulas", args: { sheet: "S" } }] }).map(
    (s) => s.prompt,
  );
  assert.match(labels[0], /Fix the formula errors and issues just found/);
});

test("a pivot offers a slicer and a chart", () => {
  const labels = suggestNextQueries({ host: "excel", actions: [{ name: "excel.create_pivot", args: {} }] }).map((s) => s.label);
  assert.deepEqual(labels.slice(0, 2), ["Add slicer", "Chart pivot"]);
});

test("with nothing done yet, an Excel pane offers starters", () => {
  const suggestions = suggestNextQueries({ host: "excel" });
  assert.equal(suggestions.length, 3);
  assert.ok(suggestions.every((s) => s.source === "starter"));
});

test("with nothing done yet, a Word pane offers a document audit first", () => {
  assert.equal(suggestNextQueries({ host: "word" })[0].label, "Audit document");
});

test("with nothing done yet, a PowerPoint pane offers a deck audit first", () => {
  assert.equal(suggestNextQueries({ host: "powerpoint" })[0].label, "Audit deck");
});

test("an unknown host still offers two things a model can do", () => {
  assert.deepEqual(suggestNextQueries({}).map((s) => s.label), ["Summarize", "Next steps"]);
});

test("a selection is named when the suggestion is built from it", () => {
  const suggestions = suggestNextQueries({ host: "excel", selection: { label: "B2:D9" } });
  assert.match(suggestions[0].prompt, /Profile the selected range B2:D9/);
});

test("a queued diff is explained before anything else, because it is waiting on the user", () => {
  const suggestions = suggestNextQueries({ host: "excel", pendingCount: 2 });
  assert.equal(suggestions[0].label, "Explain queued diff");
});

test("the model's own follow-ups come before the workflow ones", () => {
  const suggestions = suggestNextQueries({ host: "excel", modelSuggestions: [{ prompt: "A model suggestion" }] });
  assert.equal(suggestions[0].source, "model");
  assert.equal(suggestions[0].prompt, "A model suggestion");
});

test("the question just asked is not offered back as the next one", () => {
  const asked = "Profile every column on the active sheet with key statistics";
  assert.ok(suggestNextQueries({ host: "excel", lastUserPrompt: asked }).every((s) => s.prompt !== asked));
});

test("no more than the limit is ever offered", () => {
  assert.equal(suggestNextQueries({ host: "excel", limit: 2 }).length, 2);
});

// ─────────────────────────────────────────────────────── the slash palette

test("bundled skills become short slash commands", () => {
  assert.deepEqual(slashCommandsFor("excel", SKILLS).map((c) => c.command), ["/debug", "/notes"]);
});

test("each command carries the prompt that loads the skill", () => {
  const [command] = slashCommandsFor("excel", SKILLS);
  assert.match(command.prompt, /^Load and follow the excel-formula-debug skill/);
});

test("Word gets a built-in document audit at the top of the palette", () => {
  assert.equal(slashCommandsFor("word", [])[0].command, "/doc-audit");
});

test("PowerPoint gets a built-in deck audit at the top of the palette", () => {
  assert.equal(slashCommandsFor("powerpoint", [])[0].command, "/deck-audit");
});

test("a duplicate slug is only offered once", () => {
  const commands = slashCommandsFor("excel", [SKILLS[0], SKILLS[0]]);
  assert.equal(commands.length, 1);
});

test("a slash at the start of the composer is the command being typed", () => {
  assert.deepEqual(slashAtCaret("/aud", 4), { start: 0, end: 4, query: "aud" });
  assert.deepEqual(slashAtCaret("/aud", 2), { start: 0, end: 2, query: "a" });
});

test("a slash anywhere else in the composer is just a slash", () => {
  assert.equal(slashAtCaret("hello /aud", 5), null);
});

test("a command name with a space after it is no longer being typed", () => {
  assert.deepEqual(slashAtCaret("/aud it", 4), { start: 0, end: 4, query: "aud" });
  assert.equal(slashAtCaret("/aud it", 8), null);
});

test("filtering prefers a command whose name starts with the query", () => {
  assert.deepEqual(filterSlashCommands(slashCommandsFor("excel", SKILLS), "deb").map((c) => c.command), ["/debug"]);
});

test("an empty query shows the first few commands", () => {
  assert.equal(filterSlashCommands(slashCommandsFor("excel", SKILLS), "", 1).length, 1);
});

test("a query that matches nothing shows nothing", () => {
  assert.deepEqual(filterSlashCommands(slashCommandsFor("excel", SKILLS), "zzz"), []);
});

// ─────────────────────────────────────────────────────── ghost text

test("an empty composer after a turn offers the top follow-up as ghost text", () => {
  const ghost = completeQuery({ draft: "", suggestions: [{ prompt: "Profile every column", source: "workflow" }], turnCount: 2 });
  assert.deepEqual(ghost, { full: "Profile every column", suffix: "Profile every column", source: "workflow" });
});

test("an empty composer on the first turn offers nothing", () => {
  assert.equal(completeQuery({ draft: "", suggestions: [{ prompt: "x" }], turnCount: 0 }), null);
});

test("typing a half command completes the command name", () => {
  const ghost = completeQuery({ draft: "/deb", slashCommands: slashCommandsFor("excel", SKILLS) });
  assert.equal(ghost.command, "/debug");
  assert.equal(ghost.suffix, "ug");
});

test("typing words completes from the follow-ups, then history, then skills", () => {
  const ghost = completeQuery({ draft: "Prof", suggestions: [{ prompt: "Profile every column" }] });
  assert.equal(ghost.full, "Profile every column");
  assert.equal(ghost.suffix, "ile every column");
});

test("history is used when no suggestion matches", () => {
  const ghost = completeQuery({ draft: "Summ", history: ["Summarise the key points"] });
  assert.equal(ghost.source, "history");
  assert.equal(ghost.full, "Summarise the key points");
});

test("one character is too little to guess from", () => {
  assert.equal(completeQuery({ draft: "P", suggestions: [{ prompt: "Profile every column" }] }), null);
});

test("a multi-line draft is left alone: a person writing a paragraph is not completing a command", () => {
  assert.equal(completeQuery({ draft: "one\ntwo", suggestions: [{ prompt: "one two" }] }), null);
});

test("nothing to complete is nothing offered", () => {
  assert.equal(completeQuery({ draft: "zzz", suggestions: [{ prompt: "Profile" }] }), null);
});

test("one word of a ghost suffix is taken at a time, for the right arrow key", () => {
  assert.equal(nextWordOf(" rest of the words"), " rest ");
  assert.equal(nextWordOf(""), "");
});

test("shortLabel preserves formulas, ranges, and dotted verb names without mid-token splits", () => {
  const { suggestions } = parseNextSteps(
    'x <next_steps>["Test =SUM(B2;B5) now", "Check Sheet1!A1:B5", "Review slide 4 (duplicated from slide 1) for layout"]</next_steps>',
  );
  assert.equal(suggestions[0].label, "Test =SUM(B2;B5) now");
  assert.equal(suggestions[1].label, "Check Sheet1!A1:B5");
  assert.equal(suggestions[2].label, "Review slide 4");
});

test("PowerPoint suggestions omit speaker notes when ppt.set_notes is unavailable on the host", () => {
  const noNotes = ["ppt.snapshot", "ppt.deck_audit", "ppt.add_slide"];
  const starter = suggestNextQueries({ host: "powerpoint", supportedVerbs: noNotes });
  assert.ok(!starter.some((s) => /speaker notes/i.test(s.label + s.prompt)), JSON.stringify(starter));
  assert.ok(starter.some((s) => /Check theme/i.test(s.label)));

  const postBuild = suggestNextQueries({ host: "powerpoint", actions: [{ name: "ppt.add_slide" }], turnCount: 1, supportedVerbs: noNotes });
  assert.ok(!postBuild.some((s) => /speaker notes/i.test(s.label + s.prompt)), JSON.stringify(postBuild));

  const postAudit = suggestNextQueries({ host: "powerpoint", actions: [{ name: "ppt.deck_audit" }], turnCount: 1, supportedVerbs: noNotes });
  assert.ok(!postAudit.some((s) => /speaker notes/i.test(s.label + s.prompt)), JSON.stringify(postAudit));

  // Model-emitted speaker notes suggestions are filtered too when ppt.set_notes is unavailable.
  const modelFiltered = suggestNextQueries({
    host: "powerpoint",
    supportedVerbs: noNotes,
    modelSuggestions: [
      { label: "Add speaker notes", prompt: "Add speaker notes with Q4 talking points" },
      { prompt: "Write speaker notes for slide 1" },
      { label: "Add speaker notes" },
      { label: "Brighten chart", prompt: "Brighten the chart column colors" },
    ],
  });
  assert.ok(!modelFiltered.some((s) => /speaker notes/i.test(s.label + s.prompt)), JSON.stringify(modelFiltered));
  assert.ok(modelFiltered.some((s) => s.label === "Brighten chart"));

  // When ppt.set_notes IS supported, speaker notes remain offered.
  const withNotes = suggestNextQueries({ host: "powerpoint", supportedVerbs: [...noNotes, "ppt.set_notes"] });
  assert.ok(withNotes.some((s) => /speaker notes/i.test(s.label)));
});
