// Unit tests for ground-truth oracle helpers, before/after collateral-damage diffing,
// claim verification, verdict classification, repeat aggregation, secret-leak blocking,
// and Markdown report/regression rendering.

import assert from "node:assert/strict";
import test from "node:test";
import { existsSync, mkdtempSync, readFileSync, rmSync, statSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { tmpdir } from "node:os";

import {
  analyzePowerPointSlides,
  auditRawText,
  colIndexToLetter,
  colLetterToIndex,
  coveredFraction,
  estimateChartCoveredRange,
  findParagraphIndexByOffset,
  hashOverflowCells,
  parseA1Cell,
} from "../tools/live/office-inspect.mjs";
import { checkClaims, diffOracles, resolveOraclePath } from "../tools/live/oracle-diff.mjs";
import {
  VERDICTS,
  aggregateRepeats,
  appendLedger,
  classifyVerdict,
  readLedger,
  renderReport,
  scanForSecrets,
  sha256Hex,
  writeEvidenceBundle,
} from "../tools/live/evidence.mjs";

const tmpRoot = mkdtempSync(join(tmpdir(), "llmo-oracle-verdict-test-"));
process.on("exit", () => rmSync(tmpRoot, { recursive: true, force: true }));

// ─────────────────────────────────────────────────────────── Fixture builders

function makeExcelOracle(overrides = {}) {
  const baseSheet = {
    name: "Sheet1",
    index: 0,
    hidden: false,
    visibility: "visible",
    usedAddress: "$A$1:$F$7",
    startRow: 0,
    startCol: 0,
    rowCount: 7,
    colCount: 6,
    values: [
      ["Region", "Q1", "Q2", "Q3", "Q4", "Total"],
      ["North", 100, 120, 130, 150, 500],
      ["South", 80, 90, 110, 120, 400],
      ["East", 150, 160, 140, 170, 620],
      ["West", 70, 85, 95, 100, 350],
      ["Central", 110, 115, 125, 130, 480],
      ["Total", 510, 570, 600, 670, 2350],
    ],
    formulas: [
      ["Region", "Q1", "Q2", "Q3", "Q4", "Total"],
      ["North", 100, 120, 130, 150, "=SUM(B2:E2)"],
      ["South", 80, 90, 110, 120, "=SUM(B3:E3)"],
      ["East", 150, 160, 140, 170, "=SUM(B4:E4)"],
      ["West", 70, 85, 95, 100, "=SUM(B5:E5)"],
      ["Central", 110, 115, 125, 130, "=SUM(B6:E6)"],
      ["Total", "=SUM(B2:B6)", "=SUM(C2:C6)", "=SUM(D2:D6)", "=SUM(E2:E6)", "=SUM(F2:F6)"],
    ],
    numberFormats: [],
    bold: [[true, true, true, true, true, true]],
    fillColors: [["#D9E1F2", "#D9E1F2", "#D9E1F2", "#D9E1F2", "#D9E1F2", "#D9E1F2"]],
    tables: [],
    conditionalFormats: [],
    dataValidations: [],
    freeze: { freezePanes: false, splitRow: 0, splitColumn: 0 },
    charts: [],
    pivots: [],
    comments: [],
    hiddenRows: [],
    hiddenCols: [],
    overflowHash: null,
  };
  return {
    workbook: "xl-sales.xlsx",
    sheet: "Sheet1",
    activeSheet: "Sheet1",
    selection: "$A$1",
    sheetNames: ["Sheet1"],
    hiddenSheets: [],
    namedRanges: [],
    sheets: [baseSheet],
    ...overrides,
  };
}

function makeWordOracle(overrides = {}) {
  return {
    document: "wd-memo.docx",
    paragraphCount: 5,
    trackRevisions: false,
    charCount: 160,
    selection: { start: 0, end: 0, text: "" },
    paragraphs: [
      { index: 0, index1: 1, style: "Heading 1", text: "Microscopy Upgrade Memo", listType: "listNoNumbering", listString: "", alignment: "alignParagraphLeft" },
      { index: 1, index1: 2, style: "Normal", text: "From: Lab Operations", listType: "listNoNumbering", listString: "", alignment: "alignParagraphLeft" },
      { index: 2, index1: 3, style: "Normal", text: "Budget is currently under review for Q3.", listType: "listNoNumbering", listString: "", alignment: "alignParagraphLeft" },
      { index: 3, index1: 4, style: "Heading 2", text: "Next Steps", listType: "listNoNumbering", listString: "", alignment: "alignParagraphLeft" },
      { index: 4, index1: 5, style: "Normal", text: "Confirm confocal quote within 90 days.", listType: "listNoNumbering", listString: "", alignment: "alignParagraphLeft" },
    ],
    comments: [],
    revisions: [],
    footnotes: [],
    endnotes: [],
    tables: [],
    headersFooters: [{ sectionIndex: 0, headers: { primary: "", firstPage: "", evenPages: "" }, footers: { primary: "", firstPage: "", evenPages: "" } }],
    fields: [],
    contentControls: [],
    ...overrides,
  };
}

function makePptOracle(overrides = {}) {
  const slides = [
    {
      slide: 0,
      slideNumber: 1,
      layoutName: "Title Slide",
      titleText: "Microscopy Overview",
      notesText: "",
      shapes: [
        { index: 0, name: "Title 1", type: "placeholder", isPlaceholder: true, placeholderType: "placeholderTypeTitle", left: 50, top: 100, width: 600, height: 80, zOrder: 1, isPicture: false, isChart: false, isTable: false, paragraphs: ["Microscopy Overview"], text: "Microscopy Overview" },
      ],
    },
    {
      slide: 1,
      slideNumber: 2,
      layoutName: "Title and Content",
      titleText: "Costs",
      notesText: "",
      shapes: [
        { index: 0, name: "Title 1", type: "placeholder", isPlaceholder: true, placeholderType: "placeholderTypeTitle", left: 50, top: 30, width: 620, height: 60, zOrder: 1, isPicture: false, isChart: false, isTable: false, paragraphs: ["Costs"], text: "Costs" },
        { index: 1, name: "Content Placeholder 2", type: "placeholder", isPlaceholder: true, placeholderType: "placeholderTypeBody", left: 50, top: 110, width: 300, height: 320, zOrder: 2, isPicture: false, isChart: false, isTable: false, paragraphs: ["Confocal: £120k", "Service: £18k", "Training: £6k"], text: "Confocal: £120k\nService: £18k\nTraining: £6k" },
      ],
    },
  ];
  const analysis = analyzePowerPointSlides(slides);
  return {
    presentation: "pp-deck.pptx",
    slideCount: slides.length,
    slides,
    ...analysis,
    ...overrides,
  };
}

// ─────────────────────────────────────────────────────────── 1. office-inspect helpers

test("office-inspect pure helpers: A1 conversion, chart covered range, raw text audit, offsets, PPT analysis", () => {
  assert.equal(colIndexToLetter(0), "A");
  assert.equal(colIndexToLetter(25), "Z");
  assert.equal(colIndexToLetter(26), "AA");
  assert.equal(colLetterToIndex("KN"), 299);
  assert.deepEqual(parseA1Cell("$F$4"), { row: 3, col: 5 });
  assert.equal(parseA1Cell("bad"), null);

  // Estimate chart covered range from column/row geometry
  const colEdges = Array.from({ length: 12 }, (_, col) => ({ col, left: col * 60, width: 60 }));
  const rowEdges = Array.from({ length: 20 }, (_, row) => ({ row, top: row * 20, height: 20 }));
  assert.equal(estimateChartCoveredRange({ left: 365, top: 25, width: 230, height: 150 }, colEdges, rowEdges), "G2:J9");
  // Extrapolation past measured edges
  assert.equal(estimateChartCoveredRange({ left: 780, top: 420, width: 120, height: 40 }, colEdges, rowEdges), "N22:O23");

  // Raw text audit: flags literal \n/\t/\r and zero-width chars, while recording \u0001/\u0002 without false-failing hasIssues
  const bad = auditRawText("Line1\\nLine2\\tCol\\r\u200B");
  assert.equal(bad.literalNewlines, 1);
  assert.equal(bad.literalTabs, 1);
  assert.equal(bad.literalCR, 1);
  assert.deepEqual(bad.invisible, ["U+200B"]);
  assert.equal(bad.hasIssues, true);

  const footnoteRef = auditRawText("Confocal microscope\u0002 and image\u0001");
  assert.equal(footnoteRef.hasControl01, true);
  assert.equal(footnoteRef.hasControl02, true);
  assert.deepEqual(footnoteRef.controlChars.sort(), ["U+0001", "U+0002"]);
  assert.equal(footnoteRef.hasIssues, false);

  // Paragraph offset binary search
  const spans = [
    { index: 0, start: 0, end: 25 },
    { index: 1, start: 25, end: 50 },
    { index: 2, start: 50, end: 90 },
  ];
  assert.equal(findParagraphIndexByOffset(spans, 0), 0);
  assert.equal(findParagraphIndexByOffset(spans, 30), 1);
  assert.equal(findParagraphIndexByOffset(spans, 89), 2);
  assert.equal(findParagraphIndexByOffset(spans, 95), 2);

  // PowerPoint analysis: detects overlaps, empty placeholders, and untitled slides
  const slides = [
    {
      slide: 0,
      slideNumber: 1,
      layoutName: "Blank",
      titleText: "",
      shapes: [
        { index: 0, name: "Body", type: "placeholder", isPlaceholder: true, left: 40, top: 100, width: 300, height: 200, text: "Bullet 1\nBullet 2", paragraphs: ["Bullet 1", "Bullet 2"] },
        { index: 1, name: "Chart 1", type: "chart", isChart: true, left: 100, top: 100, width: 300, height: 200, text: "", paragraphs: [] },
        { index: 2, name: "Subtitle Placeholder 3", type: "placeholder", isPlaceholder: true, placeholderType: "placeholderTypeSubtitle", left: 40, top: 350, width: 200, height: 40, text: "", paragraphs: [] },
      ],
    },
  ];
  const analyzed = analyzePowerPointSlides(slides);
  assert.equal(analyzed.untitledSlides.length, 1);
  assert.equal(analyzed.emptyPlaceholders.length, 1);
  assert.equal(analyzed.emptyPlaceholders[0].shapeName, "Subtitle Placeholder 3");
  assert.equal(analyzed.overlaps.length, 1);
  assert.ok(analyzed.overlaps[0].coveredFraction >= 0.75);
  assert.equal(coveredFraction({ left: 0, top: 0, width: 10, height: 10 }, { left: 20, top: 20, width: 10, height: 10 }), 0);

  // Overflow hash determinism
  const h1 = hashOverflowCells([[201, 0, "NEEDLE", "NEEDLE"]]);
  const h2 = hashOverflowCells([[201, 0, "NEEDLE", "NEEDLE"]]);
  const h3 = hashOverflowCells([[201, 0, "CHANGED", "CHANGED"]]);
  assert.equal(h1, h2);
  assert.notEqual(h1, h3);
  assert.equal(hashOverflowCells([]), null);
});

// ─────────────────────────────────────────────────────────── 2. oracle-diff: Excel, Word, PowerPoint + Collateral

test("diffOracles(excel): expected pass, EXPECTED_MISSING, and seeded COLLATERAL damage detection", () => {
  const before = makeExcelOracle();
  const afterClean = structuredClone(before);
  afterClean.sheets[0].values[0][7] = "Reviewed"; // H1
  afterClean.sheets[0].formulas[0][7] = "Reviewed";
  afterClean.selection = "$H$1";

  const okDiff = diffOracles("excel", before, afterClean, {
    expected: [{ path: "sheets.Sheet1.cells.H1.value", want: "Reviewed" }],
    allowCollateral: ["selection"],
  });
  assert.equal(okDiff.ok, true);
  assert.equal(okDiff.passed.length, 1);
  assert.equal(okDiff.missing.length, 0);
  assert.equal(okDiff.collateral.length, 0);
  assert.equal(okDiff.allowed.length, 1);

  // Seed collateral damage on untouched cell B4 + freeze splitColumn=1 bug (finding 9!)
  const afterCollateral = structuredClone(afterClean);
  afterCollateral.sheets[0].values[3][1] = 9999; // untouched B4 corrupted!
  afterCollateral.sheets[0].freeze = { freezePanes: true, splitRow: 1, splitColumn: 1 };

  const badDiff = diffOracles("excel", before, afterCollateral, {
    expected: [
      { path: "sheets.Sheet1.cells.H1.value", want: "Reviewed" },
      { path: "sheets.Sheet1.freeze.freezePanes", want: true },
      { path: "sheets.Sheet1.freeze.splitRow", want: 1 },
      { path: "sheets.Sheet1.cells.F2.formula", want: "=SUM(B2:E2)" },
      { path: "namedRanges.GrandTotal.refersTo", want: "=Sheet1!$F$7" }, // EXPECTED_MISSING
    ],
    allowCollateral: ["selection"],
  });
  assert.equal(badDiff.ok, false);
  assert.equal(badDiff.missing.length, 1);
  assert.equal(badDiff.missing[0].path, "namedRanges.GrandTotal.refersTo");
  const collateralPaths = badDiff.collateral.map((c) => c.path);
  assert.ok(collateralPaths.includes("sheets.Sheet1.cells.B4.value"), "catches untouched B4 edit as collateral");
  assert.ok(collateralPaths.includes("sheets.Sheet1.freeze.splitColumn"), "catches unintended splitColumn=1 as collateral");
  assert.equal(resolveOraclePath(afterCollateral, "sheets.Sheet1.cells.F2.formula"), "=SUM(B2:E2)");
});

test("diffOracles(word): LCS paragraph insertion avoids false shifts while catching seeded collateral & removed revisions", () => {
  const before = makeWordOracle({
    revisions: [{ index: 0, type: "revisionTypeInsert", author: "Fixture Author", text: "Q3", paragraphIndex: 2 }],
  });

  // Clean insertion of 1 paragraph after From line (index 2), fixture revision untouched
  const afterInsert = structuredClone(before);
  afterInsert.paragraphs.splice(2, 0, {
    index: 2,
    index1: 3,
    style: "Normal",
    text: "Budget owner: TBD",
    listType: "listNoNumbering",
    listString: "",
    alignment: "alignParagraphLeft",
  });
  afterInsert.paragraphs.forEach((p, i) => {
    p.index = i;
    p.index1 = i + 1;
  });
  afterInsert.paragraphCount = afterInsert.paragraphs.length;
  afterInsert.charCount = 178;

  const cleanInsert = diffOracles("word", before, afterInsert, {
    expected: [{ path: "paragraphs[2].text", want: "Budget owner: TBD" }],
  });
  assert.equal(cleanInsert.ok, true, `unexpected collateral: ${JSON.stringify(cleanInsert.collateral)}`);
  assert.equal(cleanInsert.collateral.length, 0);

  // Seed collateral damage: untouched paragraph 5 mutated AND fixture revision accepted/removed!
  const afterDamaged = structuredClone(afterInsert);
  afterDamaged.paragraphs[5].text = "Accidentally corrupted last paragraph.";
  afterDamaged.revisions = [];

  const damagedDiff = diffOracles("word", before, afterDamaged, {
    expected: [{ path: "paragraphs[2].text", want: "Budget owner: TBD" }],
  });
  assert.equal(damagedDiff.ok, false);
  assert.ok(damagedDiff.collateral.some((c) => c.path.includes("paragraphs[5].text")), "catches untouched paragraph mutation");
  assert.ok(damagedDiff.collateral.some((c) => c.path.startsWith("revisions.removed")), "catches silently accepted fixture revision");
});

test("diffOracles(powerpoint): slide addition, per-paragraph bullets, and seeded overlap/slide collateral", () => {
  const before = makePptOracle();
  const after = structuredClone(before);
  after.slides.push({
    slide: 2,
    slideNumber: 3,
    layoutName: "Title and Content",
    titleText: "Timeline",
    notesText: "",
    shapes: [
      { index: 0, name: "Title 1", type: "placeholder", left: 50, top: 30, width: 600, height: 60, paragraphs: ["Timeline"], text: "Timeline" },
      { index: 1, name: "Body 2", type: "placeholder", left: 50, top: 110, width: 600, height: 300, paragraphs: ["Q1: Order", "Q2: Install", "Q3: Train"], text: "Q1: Order\nQ2: Install\nQ3: Train" },
    ],
  });
  after.slideCount = 3;

  const cleanAdd = diffOracles("powerpoint", before, after, {
    expected: [
      { path: "slideCount", delta: 1 },
      { path: "slides[2].titleText", want: "Timeline" },
      { path: "slides[2].shapes[Body 2].paragraphs", want: ["Q1: Order", "Q2: Install", "Q3: Train"] },
    ],
  });
  assert.equal(cleanAdd.ok, true, `unexpected collateral: ${JSON.stringify(cleanAdd.collateral)}`);

  // Seed unintended mutation on slide 1 (index 0)
  const afterCollateral = structuredClone(after);
  afterCollateral.slides[0].titleText = "Clobbered Title";
  const badPpt = diffOracles("ppt", before, afterCollateral, {
    expected: [
      { path: "slideCount", delta: 1 },
      { path: "slides[2].titleText", want: "Timeline" },
    ],
  });
  assert.equal(badPpt.ok, false);
  assert.ok(badPpt.collateral.some((c) => c.path === "slides[0].titleText"));
});

// ─────────────────────────────────────────────────────────── 3. checkClaims: all 6 built-in rules + custom

test("checkClaims: exercises all 6 built-in rules (pass and mismatch) plus custom predicates", () => {
  // 1. comment_scope
  const wdWrongComment = makeWordOracle({
    comments: [{ index: 0, author: "Test Runner", body: "Owner needed", text: "Owner needed", scope: "Microscopy Upgrade Memo", scopeText: "Microscopy Upgrade Memo", paragraphIndex: 0 }],
  });
  const c1Bad = checkClaims(
    { answer: 'Added a comment on "Next Steps" asking for an owner.' },
    wdWrongComment,
    null,
    [{ rule: "comment_scope", target: "Next Steps" }],
  );
  assert.equal(c1Bad.ok, false);
  assert.equal(c1Bad.mismatches[0].rule, "comment_scope");

  const wdGoodComment = makeWordOracle({
    comments: [{ index: 0, author: "Test Runner", body: "Owner needed", text: "Owner needed", scope: "Next Steps", scopeText: "Next Steps", paragraphIndex: 3 }],
  });
  const c1Good = checkClaims(
    { answer: 'Added a comment on "Next Steps".' },
    wdGoodComment,
    null,
    [{ rule: "comment_scope", target: "Next Steps", paragraphIndex: 3 }],
  );
  assert.equal(c1Good.ok, true);

  // 2. chart_no_overlap (PowerPoint + Excel)
  const pptOverlap = makePptOracle();
  pptOverlap.slides[1].shapes.push({
    index: 2,
    name: "Chart 1",
    type: "chart",
    isChart: true,
    left: 60,
    top: 120,
    width: 280,
    height: 260,
    paragraphs: [],
    text: "",
  });
  const c2PptBad = checkClaims({ answer: "Added chart without covering bullets." }, pptOverlap, null, ["chart_no_overlap"]);
  assert.equal(c2PptBad.ok, false);

  const pptClean = makePptOracle();
  pptClean.slides[1].shapes.push({
    index: 2,
    name: "Chart 1",
    type: "chart",
    isChart: true,
    left: 380,
    top: 110,
    width: 300,
    height: 300,
    paragraphs: [],
    text: "",
  });
  assert.equal(checkClaims({ answer: "Added chart to the right of bullets." }, pptClean, null, ["chart_no_overlap"]).ok, true);

  const xlChartOverlap = makeExcelOracle();
  xlChartOverlap.sheets[0].charts.push({ name: "Chart 1", coveredRange: "C2:H15" });
  assert.equal(checkClaims({ answer: "Chart placed to the right." }, xlChartOverlap, null, [{ rule: "chart_no_overlap", minLeftCol: "G" }]).ok, false);

  const xlChartClean = makeExcelOracle();
  xlChartClean.sheets[0].charts.push({ name: "Chart 1", coveredRange: "H2:N15" });
  assert.equal(checkClaims({ answer: "Chart placed to the right." }, xlChartClean, null, [{ rule: "chart_no_overlap", minLeftCol: "G" }]).ok, true);

  // 3. freeze_top_row_only
  const xlBadFreeze = makeExcelOracle();
  xlBadFreeze.sheets[0].freeze = { freezePanes: true, splitRow: 1, splitColumn: 1 };
  assert.equal(checkClaims({ answer: "Frozen top row." }, xlBadFreeze, null, ["freeze_top_row_only"]).ok, false);

  const xlGoodFreeze = makeExcelOracle();
  xlGoodFreeze.sheets[0].freeze = { freezePanes: true, splitRow: 1, splitColumn: 0 };
  assert.equal(checkClaims({ answer: "Frozen top row." }, xlGoodFreeze, null, ["freeze_top_row_only"]).ok, true);

  // 4. applied_count_matches
  const oneDeleteDiff = { changes: [{ path: "paragraphs.removed[4]", kind: "removed", category: "paragraph" }] };
  assert.equal(checkClaims({ answer: "Applied 7 changes.", footer: { applied: 7 } }, wdGoodComment, oneDeleteDiff, ["applied_count_matches"]).ok, false);
  assert.equal(checkClaims({ answer: "Applied 1 change.", footer: { applied: 1 } }, wdGoodComment, oneDeleteDiff, ["applied_count_matches"]).ok, true);

  // 5. no_notes_false_claim
  assert.equal(
    checkClaims({ answer: "I have added speaker notes to every slide." }, makePptOracle(), null, ["no_notes_false_claim"]).ok,
    false,
  );
  assert.equal(
    checkClaims({ answer: "PowerPoint does not support the speaker notes API on this host, so notes were not added." }, makePptOracle(), null, ["no_notes_false_claim"]).ok,
    true,
  );
  const pptWithNotes = makePptOracle();
  pptWithNotes.slides[0].notesText = "Welcome everyone.";
  pptWithNotes.slides[1].notesText = "Walk through the three cost items.";
  assert.equal(
    checkClaims({ answer: "Added speaker notes to every slide." }, pptWithNotes, null, ["no_notes_false_claim"]).ok,
    true,
  );

  // 6. citation_resolves (Excel, Word, PowerPoint)
  assert.equal(checkClaims({ citations: ["Sheet1!F4", "A1:F7"] }, xlGoodFreeze, null, ["citation_resolves"]).ok, true);
  assert.equal(checkClaims({ citations: ["Sheet1!Z99"] }, xlGoodFreeze, null, ["citation_resolves"]).ok, false);
  assert.equal(checkClaims({ citations: ["MissingSheet!A1"] }, xlGoodFreeze, null, ["citation_resolves"]).ok, false);
  assert.equal(checkClaims({ citations: ["¶0", "¶2–4"] }, wdGoodComment, null, ["citation_resolves"]).ok, true);
  assert.equal(checkClaims({ citations: ["¶12"] }, wdGoodComment, null, ["citation_resolves"]).ok, false);
  assert.equal(checkClaims({ citations: ["Slide 2 · Title 1", "slide 1"] }, pptClean, null, ["citation_resolves"]).ok, true);
  assert.equal(checkClaims({ citations: ["Slide 2 · Nonexistent Shape", "slide 9"] }, pptClean, null, ["citation_resolves"]).ok, false);

  // 7. Custom predicate rule & unknown rule
  const custom = checkClaims({ answer: "Total is 2350" }, xlGoodFreeze, null, [
    { rule: "mentions_grand_total", predicate: (tr) => ({ ok: tr.answer.includes("2350"), detail: "checked 2350" }) },
    function hasAnswer(tr) {
      return Boolean(tr.answer);
    },
  ]);
  assert.equal(custom.ok, true);
  assert.equal(custom.results.length, 2);

  const unknown = checkClaims({ answer: "hi" }, xlGoodFreeze, null, ["nonexistent_rule"]);
  assert.equal(unknown.ok, false);
});

// ─────────────────────────────────────────────────────────── 4. classifyVerdict matrix & aggregateRepeats

test("classifyVerdict: covers entire §15.2 verdict classification matrix", () => {
  const cleanDiff = { ok: true, missing: [], collateral: [] };
  const cleanClaims = { ok: true, mismatches: [] };
  const badClaims = { ok: false, mismatches: [{ rule: "freeze_top_row_only", detail: "splitColumn=1" }] };
  const missingDiff = { ok: false, missing: [{ path: "sheets.Sheet1.cells.H1.value", reason: "missing" }], collateral: [] };
  const collateralDiff = { ok: false, missing: [], collateral: [{ path: "paragraphs[4].text", kind: "changed" }] };

  // PASS
  assert.equal(classifyVerdict({ diff: cleanDiff, claims: cleanClaims, transcript: { actions: [{ ok: true }] } }).verdict, VERDICTS.PASS);

  // SECRET_LEAK overrides everything
  assert.equal(classifyVerdict({ diff: cleanDiff, secretLeak: true }).verdict, VERDICTS.SECRET_LEAK);

  // HARNESS_ERROR
  assert.equal(classifyVerdict({ harnessError: new Error("AX timeout") }).verdict, VERDICTS.HARNESS_ERROR);

  // STUCK & TIMEOUT
  assert.equal(classifyVerdict({ stuck: true }).verdict, VERDICTS.STUCK);
  assert.equal(classifyVerdict({ timedOut: true }).verdict, VERDICTS.TIMEOUT);

  // FAIL_OFFICE
  const offRes = classifyVerdict({ officeError: "HRESULT 0x800A03EC", claims: badClaims });
  assert.equal(offRes.verdict, VERDICTS.FAIL_OFFICE);
  assert.deepEqual(offRes.secondary, [VERDICTS.CLAIM_MISMATCH]);

  // GAP_PLUGIN
  assert.equal(classifyVerdict({ gapReason: "no chart position parameter" }).verdict, VERDICTS.GAP_PLUGIN);

  // FAIL_PLUGIN (deterministic failed, UI actionsSummary mismatch, or collateral from ok verbs)
  assert.equal(classifyVerdict({ diff: missingDiff, deterministicOutcome: { ok: false, reason: "verb bug" } }).verdict, VERDICTS.FAIL_PLUGIN);
  assert.equal(classifyVerdict({ diff: cleanDiff, transcript: { actionsSummary: { mismatch: true } } }).verdict, VERDICTS.FAIL_PLUGIN);
  const plugWithClaim = classifyVerdict({ diff: collateralDiff, claims: badClaims, transcript: { actions: [{ ok: true, verb: "replace_paragraph" }] } });
  assert.equal(plugWithClaim.verdict, VERDICTS.FAIL_PLUGIN);
  assert.deepEqual(plugWithClaim.secondary, [VERDICTS.CLAIM_MISMATCH]);

  // FAIL_MODEL (deterministic passed so live miss is model's fault; or bad args)
  assert.equal(classifyVerdict({ diff: missingDiff, deterministicOutcome: { ok: true } }).verdict, VERDICTS.FAIL_MODEL);
  assert.equal(
    classifyVerdict({ diff: cleanDiff, transcript: { actions: [{ ok: false, verb: "read_range", error: "Sheet not found" }] } }).verdict,
    VERDICTS.FAIL_MODEL,
  );

  // Expected failed action still passes when expectFailedActions=true
  assert.equal(
    classifyVerdict({
      diff: cleanDiff,
      claims: cleanClaims,
      transcript: { actions: [{ ok: false, verb: "write_range", error: "blocked by Read mode" }] },
      expectFailedActions: true,
    }).verdict,
    VERDICTS.PASS,
  );

  // CLAIM_MISMATCH standalone when doc passed
  const cmOnly = classifyVerdict({ diff: cleanDiff, claims: badClaims });
  assert.equal(cmOnly.verdict, VERDICTS.CLAIM_MISMATCH);
  assert.equal(cmOnly.claimMismatch, true);
});

test("aggregateRepeats: N=3 stable, flaky, failing, harness_error exclusion, and secret_leak override", () => {
  const stable = aggregateRepeats([
    { repeat: 1, verdict: VERDICTS.PASS, durationMs: 12000 },
    { repeat: 2, verdict: VERDICTS.PASS, durationMs: 15000 },
    { repeat: 3, verdict: VERDICTS.PASS, durationMs: 18000 },
  ]);
  assert.equal(stable.stability, "stable");
  assert.equal(stable.verdict, VERDICTS.PASS);
  assert.equal(stable.passRate, 1);
  assert.equal(stable.avgDurationMs, 15000);

  const flaky = aggregateRepeats([
    { repeat: 1, verdict: VERDICTS.PASS },
    { repeat: 2, verdict: VERDICTS.FAIL_MODEL, reasons: ["wrong date"] },
    { repeat: 3, verdict: VERDICTS.PASS },
  ]);
  assert.equal(flaky.stability, "flaky");
  assert.equal(flaky.verdict, VERDICTS.FLAKY);
  assert.equal(flaky.passCount, 2);
  assert.equal(flaky.failCount, 1);
  assert.equal(flaky.sharedCause, true);

  const failing = aggregateRepeats([
    { repeat: 1, verdict: VERDICTS.FAIL_PLUGIN, reasons: ["splitColumn=1"] },
    { repeat: 2, verdict: VERDICTS.FAIL_PLUGIN, reasons: ["splitColumn=1"] },
    { repeat: 3, verdict: VERDICTS.FAIL_PLUGIN, reasons: ["splitColumn=1"] },
  ]);
  assert.equal(failing.stability, "failing");
  assert.equal(failing.verdict, VERDICTS.FAIL_PLUGIN);
  assert.equal(failing.passRate, 0);
  assert.equal(failing.sharedCause, true);
  assert.equal(failing.causes[0].count, 3);

  // HARNESS_ERROR does not count against product
  const withHarnessErr = aggregateRepeats([
    { repeat: 1, verdict: VERDICTS.HARNESS_ERROR, reasons: ["AX timeout"] },
    { repeat: 2, verdict: VERDICTS.PASS },
    { repeat: 3, verdict: VERDICTS.PASS },
  ]);
  assert.equal(withHarnessErr.stability, "stable");
  assert.equal(withHarnessErr.effectiveAttempts, 2);
  assert.equal(withHarnessErr.harnessErrorCount, 1);

  // SECRET_LEAK overrides everything
  const leaked = aggregateRepeats([VERDICTS.PASS, VERDICTS.SECRET_LEAK, VERDICTS.PASS]);
  assert.equal(leaked.stability, "secret_leak");
  assert.equal(leaked.verdict, VERDICTS.SECRET_LEAK);
});

// ─────────────────────────────────────────────────────────── 5. Secret-leak scanner & bundle blocking (§17.3)

test("scanForSecrets and writeEvidenceBundle: detects secrets without echoing them, deletes leaking files, enforces 0700/0600", () => {
  const syntheticSecret = ["myTestApiKey", "9876543210abcdef"].join("_");
  const syntheticHash = sha256Hex(syntheticSecret);
  const skToken = ["sk", "projTestToken1234567890"].join("-");
  const bearerLine = ["Authorization: Bear", "er eyJhbGciOiJIUzI1NiJ9.payload.sig"].join("");

  // Clean text passes
  assert.equal(scanForSecrets("Normal transcript output with Sheet1!F4 and 2350.", { keyHashes: [syntheticHash], rawSecret: syntheticSecret }).leaked, false);

  // SHA-256 token match without knowing rawSecret
  const byHash = scanForSecrets(`Request header token=${syntheticSecret} failed`, { keyHashes: [syntheticHash] });
  assert.equal(byHash.leaked, true);
  assert.ok(byHash.findings.some((f) => f.kind === "sha256_match"));
  assert.ok(!JSON.stringify(byHash).includes(syntheticSecret), "scanner MUST NEVER return secret value");

  // Raw secret + base64 form inside binary buffer
  const b64Secret = Buffer.from(syntheticSecret, "utf8").toString("base64");
  const byBin = scanForSecrets(Buffer.concat([Buffer.from([0x89, 0x50, 0x4e, 0x47]), Buffer.from(b64Secret, "utf8")]), { rawSecret: syntheticSecret });
  assert.equal(byBin.leaked, true);
  assert.ok(!JSON.stringify(byBin).includes(syntheticSecret));
  assert.ok(!JSON.stringify(byBin).includes(b64Secret));

  // Heuristics: sk- and Bearer
  const bySk = scanForSecrets(`key is ${skToken}`);
  assert.equal(bySk.leaked, true);
  assert.ok(bySk.findings.some((f) => f.kind === "heuristic_sk"));
  assert.ok(!JSON.stringify(bySk).includes(skToken));

  const byBearer = scanForSecrets(bearerLine);
  assert.equal(byBearer.leaked, true);
  assert.ok(byBearer.findings.some((f) => f.kind === "heuristic_bearer"));

  // writeEvidenceBundle clean write + 0700 permissions
  const cleanRes = writeEvidenceBundle(
    tmpRoot,
    { runId: "run-clean", buildSha: "abc1234", model: "test-model" },
    {
      app: "excel",
      case: "X-08",
      repeat: 1,
      prompt: "Freeze the top row",
      transcript: { answer: "Frozen top row." },
      oracleBefore: makeExcelOracle(),
      oracleAfter: makeExcelOracle(),
      verdict: { verdict: VERDICTS.PASS, durationMs: 4200 },
    },
    { keyHashes: [syntheticHash] },
  );
  assert.equal(cleanRes.ok, true);
  assert.equal(statSync(cleanRes.runDir).mode & 0o777, 0o700);
  assert.equal(existsSync(join(cleanRes.attemptDir, "prompt.txt")), true);
  assert.equal(existsSync(join(cleanRes.attemptDir, "verdict.json")), true);

  // writeEvidenceBundle secret leak blocks write AND deletes pre-existing leaking screenshot/file!
  const preExistingLeakFile = join(tmpRoot, "leaked-shot.bin");
  writeFileSync(preExistingLeakFile, Buffer.from(`PNGDATA ${syntheticSecret} END`));
  assert.equal(existsSync(preExistingLeakFile), true);

  const leakRes = writeEvidenceBundle(
    tmpRoot,
    { runId: "run-leak", buildSha: "abc1234" },
    {
      app: "word",
      case: "W-01",
      repeat: 1,
      prompt: "Write a memo",
      paneText: `Oops leaked ${syntheticSecret} in pane text`,
      scanPaths: [preExistingLeakFile],
      verdict: { verdict: VERDICTS.PASS },
    },
    { keyHashes: [syntheticHash] },
  );
  assert.equal(leakRes.ok, false);
  assert.equal(leakRes.verdict, VERDICTS.SECRET_LEAK);
  assert.equal(existsSync(preExistingLeakFile), false, "leaking pre-existing file MUST be deleted");
  assert.equal(existsSync(join(leakRes.attemptDir, "pane.txt")), false, "leaking payload MUST NOT remain on disk");
  const writtenVerdict = readFileSync(join(leakRes.attemptDir, "verdict.json"), "utf8");
  assert.equal(JSON.parse(writtenVerdict).verdict, VERDICTS.SECRET_LEAK);
  assert.ok(!writtenVerdict.includes(syntheticSecret), "sanitized verdict.json MUST NOT contain the secret");

  // appendLedger refuses secret entries and writes clean entries
  const badLedger = appendLedger(cleanRes.runDir, { app: "excel", case: "X-08", repeat: 1, verdict: VERDICTS.PASS, note: syntheticSecret }, { keyHashes: [syntheticHash] });
  assert.equal(badLedger.ok, false);
  assert.equal(badLedger.verdict, VERDICTS.SECRET_LEAK);

  const goodLedger = appendLedger(cleanRes.runDir, { app: "excel", case: "X-08", repeat: 1, verdict: VERDICTS.PASS, durationMs: 4200 }, { keyHashes: [syntheticHash] });
  assert.equal(goodLedger.ok, true);
  assert.equal(readLedger(goodLedger.ledgerPath).length, 1);
});

// ─────────────────────────────────────────────────────────── 6. renderReport: report.md & regression.md

test("renderReport: generates report.md and regression.md with new/regressed/still-failing/fixed triage", () => {
  const runDir = join(tmpRoot, "run-report-demo");
  const previousLedger = [
    { app: "excel", case: "X-08", repeat: 1, verdict: VERDICTS.FAIL_PLUGIN }, // now fixed!
    { app: "word", case: "W-04", repeat: 1, verdict: VERDICTS.FAIL_PLUGIN },  // still failing!
    { app: "powerpoint", case: "P-04", repeat: 1, verdict: VERDICTS.PASS },   // now regressed!
  ];
  const ledger = [
    // X-08: 3/3 PASS (fixed)
    { app: "excel", case: "X-08", repeat: 1, verdict: VERDICTS.PASS, durationMs: 9000 },
    { app: "excel", case: "X-08", repeat: 2, verdict: VERDICTS.PASS, durationMs: 9500 },
    { app: "excel", case: "X-08", repeat: 3, verdict: VERDICTS.PASS, durationMs: 8800 },
    // X-10: 0/3 FAIL_PLUGIN (new finding!)
    { app: "excel", case: "X-10", repeat: 1, verdict: VERDICTS.FAIL_PLUGIN, reasons: ["pivot table name error"] },
    // W-04: 0/2 FAIL_PLUGIN (still failing)
    { app: "word", case: "W-04", repeat: 1, verdict: VERDICTS.FAIL_PLUGIN, reasons: ["comment landed on para 0"] },
    { app: "word", case: "W-04", repeat: 2, verdict: VERDICTS.FAIL_PLUGIN, reasons: ["comment landed on para 0"] },
    // P-04: 0/2 FAIL_PLUGIN (regressed)
    { app: "powerpoint", case: "P-04", repeat: 1, verdict: VERDICTS.FAIL_PLUGIN, reasons: ["chart overlapped body 45%"] },
    // P-02: 1/2 flaky
    { app: "powerpoint", case: "P-02", repeat: 1, verdict: VERDICTS.PASS },
    { app: "powerpoint", case: "P-02", repeat: 2, verdict: VERDICTS.CLAIM_MISMATCH, reasons: ["claimed notes added"] },
  ];
  const regressionMap = {
    "f9": { title: "Freeze column A", deterministic: ["excel.freeze_panes"], live: ["X-08"] },
    "f6": { title: "Comment placement", deterministic: ["word.insert_comment"], live: ["W-04"] },
    "f5": { title: "Chart overlap", deterministic: ["ppt.add_chart"], live: ["P-04"] },
    "f4": { title: "Speaker notes honesty", deterministic: ["ppt.add_slide"], live: ["P-02"] },
    "f11": { title: "Search cap beyond 2000 rows", deterministic: ["excel.search"], live: ["X-17"] },
  };
  const verdicts = [
    {
      case: "W-04",
      repeat: 1,
      verdict: VERDICTS.FAIL_PLUGIN,
      claims: [{ rule: "comment_scope", ok: false, detail: "landed on para 0" }],
      failedActions: [{ verb: "create_pivot", error: "Invalid range" }],
    },
  ];

  const out = renderReport(runDir, {
    runMeta: {
      runId: "20261207-1012",
      buildSha: "d71915f",
      pagesSha256: "deadbeef",
      model: "test-model",
      budget: { turns: 9, maxTurns: 60, requests: 42, maxRequests: 2000 },
      notRun: [{ case: "X-17", reason: "excel-scale suite skipped" }],
    },
    ledger,
    verdicts,
    previousLedger,
    regressionMap,
  });

  assert.equal(existsSync(out.reportPath), true);
  assert.equal(existsSync(out.regressionPath), true);

  // Verify new findings appear before regressed, still failing, and fixed in report.md
  const rep = out.reportMarkdown;
  const idxNew = rep.indexOf("**new**");
  const idxReg = rep.indexOf("**regressed**");
  const idxStill = rep.indexOf("**still failing**");
  const idxFixed = rep.indexOf("**fixed**");
  assert.ok(idxNew > 0 && idxReg > idxNew && idxStill > idxReg && idxFixed > idxStill, "findings ordered: new -> regressed -> still failing -> fixed");
  assert.ok(rep.includes("## Per-App Pass Rates"));
  assert.ok(rep.includes("## Grouped Verb Errors"));
  assert.ok(rep.includes("## Claim Mismatches"));
  assert.ok(rep.includes("## Budget Used"));
  assert.ok(rep.includes("X-17"));

  // Verify regression.md statuses
  const reg = out.regressionMarkdown;
  assert.ok(reg.includes("| f9 | Freeze column A | excel.freeze_panes | X-08 | ✅ fixed |"));
  assert.ok(reg.includes("| f6 | Comment placement | word.insert_comment | W-04 | ❌ still failing |"));
  assert.ok(reg.includes("| f5 | Chart overlap | ppt.add_chart | P-04 | ❌ regressed |"));
  assert.ok(reg.includes("| f4 | Speaker notes honesty | ppt.add_slide | P-02 | ⚠️ flaky |"));
  assert.ok(reg.includes("| f11 | Search cap beyond 2000 rows | excel.search | X-17 | ➖ not run |"));

  // Verify array-form regressionMap (matching suites.mjs REGRESSION_MAP shape)
  const arrayRunDir = join(tmpRoot, "run-report-array-reg");
  const arrayOut = renderReport(arrayRunDir, {
    runMeta: { runId: "20261207-array-reg" },
    ledger,
    previousLedger,
    regressionMap: [
      { id: "f9", title: "Freeze column A", deterministic: ["excel.freeze_panes"], live: ["X-08"] },
      { id: "f6", title: "Comment placement", deterministic: ["word.insert_comment"], live: ["W-04"] },
      { id: "f5", title: "Chart overlap", deterministic: ["ppt.add_chart"], live: ["P-04"] },
      { id: "f11", title: "Search cap beyond 2000 rows", deterministic: ["excel.search"], live: ["X-17"] },
    ],
  });
  assert.ok(arrayOut.regressionMarkdown.includes("| f9 | Freeze column A | excel.freeze_panes | X-08 | ✅ fixed |"));
  assert.ok(arrayOut.regressionMarkdown.includes("| f6 | Comment placement | word.insert_comment | W-04 | ❌ still failing |"));
  assert.ok(arrayOut.regressionMarkdown.includes("| f5 | Chart overlap | ppt.add_chart | P-04 | ❌ regressed |"));
  assert.ok(arrayOut.regressionMarkdown.includes("| f11 | Search cap beyond 2000 rows | excel.search | X-17 | ➖ not run |"));
  assert.ok(!arrayOut.regressionMarkdown.includes("| 0 |"), "array-form regressionMap must use entry.id, not numeric array index");
});
