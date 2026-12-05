// Snapshots: the small, token-budgeted map of the open file that goes with every turn.
//
// Not a dump of the document — a map of it, fitted to a budget in a fixed order, so the
// model is told what is there without the pane quietly spending the whole context window
// on section 1 of 400. The trimming order is the interesting part, and it is pure.

import assert from "node:assert/strict";
import test from "node:test";
import {
  clip,
  estimateTokens,
  excelSnapshotText,
  fitToBudget,
  pptSnapshotText,
  snapshotText,
  wordSnapshotText,
} from "../src/core/snapshot.js";

// ─────────────────────────────────────────────────────── the budget

test("a token is estimated at four characters, rounded up", () => {
  assert.equal(estimateTokens(""), 1);
  assert.equal(estimateTokens("abcd"), 1);
  assert.equal(estimateTokens("abcde"), 2);
  assert.equal(estimateTokens("a".repeat(400)), 100);
});

test("clip leaves short text alone and marks long text", () => {
  assert.equal(clip("abc", 5), "abc");
  assert.equal(clip("abcdef", 3), "abc…");
  assert.equal(clip(null, 3), "");
});

test("a snapshot inside the budget is returned as it was given", () => {
  const data = { outline: [{ name: "Sheet1" }] };
  const fitted = fitToBudget(data, { budgetTokens: 1000, render: () => "small" });
  assert.equal(fitted.data, data);
  assert.equal(fitted.text, "small");
  assert.equal(fitted.tokens, 2);
});

test("trimming happens in a fixed order: outline first, then the selection", () => {
  const outline = Array.from({ length: 60 }, (_, i) => ({ name: `s${i}` }));
  const data = { outline, selection: { text: "sel" }, tables: [1], charts: [2] };
  const seen = [];
  const fitted = fitToBudget(data, {
    budgetTokens: 1,
    render: (d) => {
      seen.push(d.trimmed ?? "whole");
      return "x".repeat(1000);
    },
  });
  assert.deepEqual(seen, ["whole", "outline", "outline", "selection", "minimal"]);
  assert.equal(fitted.data.trimmed, "minimal");
});

test("the outline is cut to 40, then 20, then 10, then 5 before anything else goes", () => {
  const outline = Array.from({ length: 60 }, (_, i) => ({ name: `s${i}` }));
  const lengths = [];
  const renders = [10_000, 9000, 8000, 7000, 0];
  let call = 0;
  fitToBudget(
    { outline, selection: { text: "sel" }, tables: [1], charts: [2] },
    { budgetTokens: 1, render: (d) => "x".repeat(renders[call++]) },
  );
  // Read the attempts back through a second run that records each candidate.
  const candidates = [];
  call = 0;
  fitToBudget(
    { outline, selection: { text: "sel" }, tables: [1], charts: [2] },
    {
      budgetTokens: 1,
      render: (d) => {
        candidates.push(d);
        return "x".repeat(10_000);
      },
    },
  );
  for (const candidate of candidates) lengths.push(candidate.outline.length);
  assert.deepEqual(lengths, [60, 40, 20, 10, 5]);
});

test("the last resort drops the selection, the tables and the charts, in that order", () => {
  const candidates = [];
  fitToBudget(
    { outline: Array.from({ length: 60 }, (_, i) => ({ n: i })), selection: { s: 1 }, tables: [1], charts: [2] },
    {
      budgetTokens: 1,
      render: (d) => {
        candidates.push(d);
        return "x".repeat(10_000);
      },
    },
  );
  const minimal = candidates.at(-1);
  assert.deepEqual(minimal.selection, null);
  assert.deepEqual(minimal.tables, []);
  assert.deepEqual(minimal.charts, []);
});

test("when even the smallest attempt is too big, the smallest is returned", () => {
  const fitted = fitToBudget({ outline: [1, 2, 3] }, { budgetTokens: 0, render: () => "x".repeat(100) });
  assert.equal(fitted.data.trimmed, "minimal");
  assert.equal(fitted.tokens, 25);
});

// ─────────────────────────────────────────────────────── Excel

test("an empty Excel snapshot still says which host it came from", () => {
  assert.equal(excelSnapshotText({}), "# workbook (Excel)\nSheets (0):");
});

test("a sheet line carries its used range, its tables, its charts, and which one is active", () => {
  const text = excelSnapshotText({
    outline: [{ name: "Sales", used: "A1:D40", tables: ["T1", "T2"], charts: 3, active: true }],
  });
  assert.match(text, /- Sales — used A1:D40; tables: T1, T2; charts: 3 {2}← active/);
});

test("a sheet with nothing in it says empty rather than nothing", () => {
  assert.match(excelSnapshotText({ outline: [{ name: "Blank", used: null }] }), /- Blank — used empty/);
});

test("named ranges and the selection are listed when they exist", () => {
  const text = excelSnapshotText({
    namedRanges: ["Rates", "Targets"],
    selection: { sheet: "Sales", address: "B2:C4", values: true },
  });
  assert.match(text, /Named ranges: Rates, Targets/);
  assert.match(text, /Selection: Sales!B2:C4 with values/);
});

test("manual calculation is explained, because stale values are a trap", () => {
  const text = excelSnapshotText({ calculation: "manual" });
  assert.match(text, /Calculation: manual/);
  assert.match(text, /excel\.calculate brings them up to date/);
});

test("a non-English locale gets the paragraph about JSON numbers and English syntax", () => {
  const text = excelSnapshotText({ locale: { name: "German", group: ".", decimal: "," } });
  assert.match(text, /Locale: German/);
  assert.match(text, /1\.234,5/);
  assert.match(text, /numbers are JSON numbers \(1234\.5\)/);
});

test("a trimmed Excel outline says it was trimmed", () => {
  assert.match(excelSnapshotText({ trimmed: "outline" }), /\(outline trimmed to fit the context budget\)/);
});

// ─────────────────────────────────────────────────────── Word

test("an empty Word snapshot is still a document with no paragraphs", () => {
  assert.equal(wordSnapshotText({}), "# document (Word)\n0 paragraphs\nOutline (0 headings):");
});

test("a Word selection carries its style and its paragraph", () => {
  const text = wordSnapshotText({ selection: { style: "Heading 1", paragraphIndex: 4 } });
  assert.match(text, /Selection: style “Heading 1” at ¶4/);
});

test("selected text is clipped, so a long selection cannot fill the window", () => {
  const text = wordSnapshotText({ selection: { style: "Normal", paragraphIndex: 1, text: "y".repeat(1000) } });
  assert.match(text, /Selected text: y{400}…/);
});

test("each heading is listed with its paragraph index and its style", () => {
  const text = wordSnapshotText({ outline: [{ index: 2, text: "Introduction", style: "Heading 1" }] });
  assert.match(text, /- ¶2 “Introduction” — Heading 1/);
});

test("a long heading is clipped in the outline", () => {
  const text = wordSnapshotText({ outline: [{ index: 1, text: "h".repeat(300), style: "Heading 2" }] });
  assert.match(text, /h{100}…/);
});

// ─────────────────────────────────────────────────────── PowerPoint

test("an empty deck snapshot is still a presentation", () => {
  assert.match(pptSnapshotText({}), /^# presentation \(PowerPoint\)\n0 slides\nSlides:$/);
});

test("a slide line counts from one and says how many shapes it holds", () => {
  assert.match(pptSnapshotText({ outline: [{ index: 0, title: "Welcome", shapes: 4 }] }), /- 1\. “Welcome” — 4 shapes/);
});

test("the current slide is named, counted from one", () => {
  assert.match(pptSnapshotText({ current: 2 }), /Current slide: 3/);
});

test("a partially listed deck says where the rest can be found", () => {
  const text = pptSnapshotText({ size: { value: 40 }, outline: [{ index: 0, title: "A", shapes: 1 }] });
  assert.match(text, /\(slides 1–1 of 40 are listed; ppt\.snapshot with from and to lists any others\)/);
});

test("a trimmed deck says trimmed rather than pointing at slides that are all there", () => {
  const text = pptSnapshotText({ size: { value: 1 }, outline: [{ index: 0, title: "A", shapes: 1 }], trimmed: "outline" });
  assert.match(text, /\(outline trimmed to fit the context budget\)/);
});

test("a warning about a large deck rides along as its own line", () => {
  assert.match(pptSnapshotText({ large: "This deck is large." }), /\nThis deck is large\.$/);
});

// ─────────────────────────────────────────────────────── dispatch

test("snapshotText routes each host to its own renderer", () => {
  assert.match(snapshotText("excel", null), /\(Excel\)/);
  assert.match(snapshotText("word", null), /\(Word\)/);
  assert.match(snapshotText("powerpoint", null), /\(PowerPoint\)/);
  assert.match(snapshotText("ppt", null), /\(PowerPoint\)/);
});

test("an unknown host gets the JSON, rather than nothing", () => {
  assert.equal(snapshotText("visio", { a: 1 }), '{"a":1}');
});

test("no snapshot yet is rendered as an empty one, not as a crash", () => {
  assert.equal(snapshotText("word", null), "# document (Word)\n0 paragraphs\nOutline (0 headings):");
  assert.equal(snapshotText("excel", undefined), "# workbook (Excel)\nSheets (0):");
});
