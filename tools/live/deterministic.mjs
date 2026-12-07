// Phase 7 deterministic test layer: scripted OpenAI-compatible SSE turns over
// support/stub-server.mjs (0 LLM tokens) to separate plugin/Office faults from model faults.
// Pure ESM, zero external dependencies, and zero direct socket creation.

import { appendFileSync, mkdirSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { DONE, frame, startStub, textChunk, toolChunk } from "../../support/stub-server.mjs";

export { startStub, startStub as startStubServer };

export const DETERMINISTIC_VARIANTS = Object.freeze(["min", "full", "review", "bad", "edge"]);

const freezeEntry = (entry) =>
  Object.freeze({
    id: entry.id,
    app: entry.app,
    verb: entry.verb,
    variant: entry.variant,
    fixture: entry.fixture,
    mode: entry.mode,
    regressions: Object.freeze(entry.regressions ?? []),
    script: Object.freeze(
      (entry.script ?? []).map((call, idx) =>
        Object.freeze({
          id: call.id ?? `call_${idx + 1}`,
          name: call.name,
          args: Object.freeze({ ...(call.args ?? {}) }),
          round: call.round ?? 1,
        }),
      ),
    ),
    fault: entry.fault ? Object.freeze({ ...entry.fault }) : null,
    finalText: entry.finalText ?? `Deterministic script ${entry.id} completed.`,
    expectToolResult: Object.freeze({ ...(entry.expectToolResult ?? {}) }),
    expectOracle: Object.freeze({ ...(entry.expectOracle ?? {}) }),
  });

// ─────────────────────────────────────────────────────────────── §12.4 Truth Tables + Round 5/6

export const DETERMINISTIC_TRUTH_TABLES = Object.freeze(
  [
    // ── Excel truth-table cases (§12.4 + Round 5/6)
    {
      id: "det-excel-freeze-a2",
      app: "excel",
      verb: "excel.freeze_panes",
      variant: "edge",
      fixture: "xl-sales.xlsx",
      mode: "Auto",
      regressions: ["f9"],
      script: [{ name: "excel.freeze_panes", args: { address: "A2", why: "Freeze top row only" } }],
      expectToolResult: { ok: true },
      expectOracle: { path: "sheets.Sheet1.freeze", equals: { row: 1, col: 0 } },
    },
    {
      id: "det-excel-freeze-b1",
      app: "excel",
      verb: "excel.freeze_panes",
      variant: "edge",
      fixture: "xl-sales.xlsx",
      mode: "Auto",
      regressions: ["f9"],
      script: [{ name: "excel.freeze_panes", args: { address: "B1", why: "Freeze first column only" } }],
      expectToolResult: { ok: true },
      expectOracle: { path: "sheets.Sheet1.freeze", equals: { row: 0, col: 1 } },
    },
    {
      id: "det-excel-search-deep",
      app: "excel",
      verb: "excel.search",
      variant: "edge",
      fixture: "xl-big.xlsx",
      mode: "Read",
      regressions: ["f11"],
      script: [{ name: "excel.search", args: { query: "NEEDLE-7Q", sheet: "Big" } }],
      expectToolResult: { ok: true, contains: "E1400" },
      expectOracle: { unchanged: true },
    },
    {
      id: "det-excel-create-pivot-table",
      app: "excel",
      verb: "excel.create_pivot",
      variant: "edge",
      fixture: "xl-sales-table.xlsx",
      mode: "Auto",
      regressions: ["f16"],
      script: [
        {
          name: "excel.create_pivot",
          args: {
            name: "SalesPivot",
            source: "Sales",
            destination: "Pivot!A1",
            rows: ["Region"],
            values: [{ field: "Q1", summarizeBy: "sum" }, { field: "Q4", summarizeBy: "sum" }],
            why: "Create pivot directly from Sales table name",
          },
        },
      ],
      expectToolResult: { ok: true },
      expectOracle: { path: "pivots.SalesPivot.exists", equals: true },
    },
    {
      id: "det-excel-cf-formula",
      app: "excel",
      verb: "excel.conditional_format",
      variant: "edge",
      fixture: "xl-sales.xlsx",
      mode: "Auto",
      regressions: ["f10"],
      script: [
        {
          name: "excel.conditional_format",
          args: {
            range: "Sheet1!F2:F6",
            type: "cell_value",
            operator: "less_than",
            value: "=AVERAGE($F$2:$F$6)",
            fill: "#FEE2E2",
            why: "Highlight below-average totals with a live formula",
          },
        },
      ],
      expectToolResult: { ok: true },
      expectOracle: { path: "sheets.Sheet1.conditionalFormats.0.formula1", contains: "AVERAGE" },
    },
    {
      id: "det-excel-create-chart",
      app: "excel",
      verb: "excel.create_chart",
      variant: "full",
      fixture: "xl-sales.xlsx",
      mode: "Auto",
      regressions: ["f16"],
      script: [
        {
          name: "excel.create_chart",
          args: {
            sheet: "Sheet1",
            source: "A1:E6",
            type: "column_clustered",
            title: "Quarterly Sales",
            why: "Add clustered column chart excluding grand total row",
          },
        },
      ],
      expectToolResult: { ok: true },
      expectOracle: { path: "sheets.Sheet1.charts.0.title", equals: "Quarterly Sales" },
    },
    {
      id: "det-excel-create-chart-quoted-sheet",
      app: "excel",
      verb: "excel.create_chart",
      variant: "edge",
      fixture: "xl-sales.xlsx",
      mode: "Auto",
      regressions: ["r5-quoted-sheet-chart"],
      script: [
        { round: 1, name: "excel.rename_sheet", args: { sheet: "Sheet1", name: "Q1 Sales", why: "Test spaced sheet name" } },
        { round: 2, name: "excel.add_sheet", args: { name: "Summary", why: "Target sheet for cross-sheet chart" } },
        {
          round: 3,
          name: "excel.create_chart",
          args: {
            sheet: "Summary",
            source: "'Q1 Sales'!A1:E6",
            type: "line",
            title: "Cross-Sheet Trend",
            why: "Create cross-sheet chart referencing quoted sheet name",
          },
        },
      ],
      expectToolResult: { ok: true },
      expectOracle: { path: "sheets.Summary.charts.0.title", equals: "Cross-Sheet Trend" },
    },
    {
      id: "det-excel-move-range-overlap",
      app: "excel",
      verb: "excel.move_range",
      variant: "edge",
      fixture: "xl-sales.xlsx",
      mode: "Review",
      regressions: ["r5-overlap-move-range"],
      script: [
        {
          name: "excel.move_range",
          args: {
            source: "Sheet1!A1:C4",
            destination: "Sheet1!B2",
            why: "Shift overlapping block down-right without data corruption",
          },
        },
      ],
      expectToolResult: { ok: true },
      expectOracle: { path: "sheets.Sheet1.cells.A1", equals: "" },
    },
    {
      id: "det-excel-table-filter",
      app: "excel",
      verb: "excel.filter",
      variant: "full",
      fixture: "xl-sales-table.xlsx",
      mode: "Review",
      regressions: ["r5-table-filter"],
      script: [
        {
          round: 1,
          name: "excel.filter",
          args: {
            table: "Sales",
            column: "Region",
            values: ["North", "West"],
            why: "Filter Sales table to North and West",
          },
        },
        { round: 2, name: "excel.list_filters", args: { sheet: "Sheet1" } },
      ],
      expectToolResult: { ok: true, contains: "North" },
      expectOracle: { path: "sheets.Sheet1.tables.Sales.filtered", equals: true },
    },
    {
      id: "det-excel-write-as-text",
      app: "excel",
      verb: "excel.write_range",
      variant: "edge",
      fixture: "xl-blank.xlsx",
      mode: "Auto",
      regressions: ["r5-as-text"],
      script: [
        {
          name: "excel.write_range",
          args: {
            range: "Sheet1!A2:B3",
            values: [
              ["00123", "3/4"],
              ["00456", "1/2"],
            ],
            as_text: true,
            why: "Preserve leading zeros and fraction strings as literal text",
          },
        },
      ],
      expectToolResult: { ok: true },
      expectOracle: { path: "sheets.Sheet1.cells.A2", equals: "00123" },
    },
    {
      id: "det-excel-read-bad-sheet",
      app: "excel",
      verb: "excel.read_range",
      variant: "bad",
      fixture: "xl-sales.xlsx",
      mode: "Auto",
      regressions: [],
      script: [{ name: "excel.read_range", args: { sheet: "NoSuchSheet999", range: "A1:B2" } }],
      expectToolResult: { ok: false },
      expectOracle: { unchanged: true },
    },

    // ── Word truth-table cases (§12.4 + Round 5/6)
    {
      id: "det-word-insert-text-literal-nl",
      app: "word",
      verb: "word.insert_text",
      variant: "edge",
      fixture: "wd-blank.docx",
      mode: "Auto",
      regressions: ["f7"],
      script: [{ name: "word.insert_text", args: { text: "a\\nb", why: "Check handling of literal backslash-n" } }],
      expectToolResult: { ok: true },
      expectOracle: { path: "word.hasLiteralBackslashN", equals: false },
    },
    {
      id: "det-word-replace-tracked",
      app: "word",
      verb: "word.replace_paragraph",
      variant: "edge",
      fixture: "wd-tracked.docx",
      mode: "Auto",
      regressions: ["f1", "f2"],
      script: [
        {
          name: "word.replace_paragraph",
          args: {
            index: 5,
            text: "Updated visible paragraph without concatenating adjacent text.",
            why: "Replace visible paragraph following a tracked deletion",
          },
        },
      ],
      expectToolResult: { ok: true },
      expectOracle: { path: "word.fixtureRevisionsPreserved", equals: true },
    },
    {
      id: "det-word-replace-review",
      app: "word",
      verb: "word.replace_paragraph",
      variant: "review",
      fixture: "wd-memo.docx",
      mode: "Review",
      regressions: ["f15"],
      script: [
        {
          name: "word.replace_paragraph",
          args: {
            index: 4,
            text: "Polished executive summary paragraph for Review diff card verification.",
            why: "Verify word-level diff on Review card and Undo parity",
          },
        },
      ],
      expectToolResult: { ok: true },
      expectOracle: { path: "word.reviewCardHasWordDiff", equals: true },
    },
    {
      id: "det-word-insert-comment",
      app: "word",
      verb: "word.insert_comment",
      variant: "full",
      fixture: "wd-memo.docx",
      mode: "Auto",
      regressions: ["f6"],
      script: [
        {
          name: "word.insert_comment",
          args: {
            text: "Owner needed",
            paragraph_index: 8,
            why: "Anchor comment on Next Steps heading and report exact scope",
          },
        },
      ],
      expectToolResult: { ok: true, contains: "Next Steps" },
      expectOracle: { path: "word.comments.0.scopeText", equals: "Next Steps" },
    },
    {
      id: "det-word-insert-table",
      app: "word",
      verb: "word.insert_table",
      variant: "full",
      fixture: "wd-memo.docx",
      mode: "Auto",
      regressions: ["f6"],
      script: [
        {
          name: "word.insert_table",
          args: {
            rows: [
              ["Item", "Cost", "Owner"],
              ["Optics", "£45,000", "Lab Ops"],
              ["Install", "£15,000", "Facilities"],
            ],
            why: "Insert cost table and verify reported landing index",
          },
        },
      ],
      expectToolResult: { ok: true },
      expectOracle: { path: "word.tables.length", equals: 1 },
    },
    {
      id: "det-word-delete-range-dedup",
      app: "word",
      verb: "word.delete_range",
      variant: "edge",
      fixture: "wd-memo.docx",
      mode: "Review",
      regressions: ["f3"],
      script: Array.from({ length: 6 }, (_, i) => ({
        id: `del_${i + 1}`,
        round: 1,
        name: "word.delete_range",
        args: { index: 4, why: "Duplicate deletion check" },
      })),
      expectToolResult: { ok: true },
      expectOracle: { path: "word.deletedCount", equals: 1 },
    },
    {
      id: "det-word-end-insert-drift",
      app: "word",
      verb: "word.insert_text",
      variant: "edge",
      fixture: "wd-memo.docx",
      mode: "Auto",
      regressions: ["r5-word-end-drift"],
      script: [
        { round: 1, name: "word.append_paragraphs", args: { paragraphs: ["Appendix A"], why: "Append at end" } },
        { round: 2, name: "word.append_paragraphs", args: { paragraphs: ["Appendix B"], why: "Append second paragraph without +1 drift" } },
      ],
      expectToolResult: { ok: true },
      expectOracle: { path: "word.lastParagraphText", equals: "Appendix B" },
    },
    {
      id: "det-word-redline-footnote",
      app: "word",
      verb: "word.apply_redline_diff",
      variant: "edge",
      fixture: "wd-long.docx",
      mode: "Auto",
      regressions: ["r6-redline-footnote-anchor"],
      script: [
        {
          name: "word.apply_redline_diff",
          args: {
            index: 12,
            text: "Revised close phrasing while keeping the footnote reference intact.",
            why: "Preserve \\u0002 footnote anchor across close tracked edits",
          },
        },
      ],
      expectToolResult: { ok: true },
      expectOracle: { path: "word.footnotesPreserved", equals: true },
    },
    {
      id: "det-word-merge-table-cells",
      app: "word",
      verb: "word.merge_table_cells",
      variant: "full",
      fixture: "wd-memo.docx",
      mode: "Auto",
      regressions: ["r6-word-merged-table"],
      script: [
        {
          round: 1,
          name: "word.insert_table",
          args: {
            rows: [
              ["Header", "", "Status"],
              ["Phase 1", "Q1", "Done"],
              ["Phase 2", "Q2", "Open"],
            ],
            why: "Seed 3x3 table for merge test",
          },
        },
        {
          round: 2,
          name: "word.merge_table_cells",
          args: { table_index: 0, start_row: 0, start_col: 0, end_row: 0, end_col: 1, why: "Merge top header cells" },
        },
        { round: 3, name: "word.read_tables", args: {} },
      ],
      expectToolResult: { ok: true },
      expectOracle: { path: "word.tables.0.rows", equals: 3 },
    },

    // ── PowerPoint truth-table cases (§12.4 + Round 5/6)
    {
      id: "det-ppt-add-slide-notes",
      app: "powerpoint",
      verb: "ppt.add_slide",
      variant: "edge",
      fixture: "pp-deck.pptx",
      mode: "Auto",
      regressions: ["f4"],
      script: [
        {
          name: "ppt.add_slide",
          args: {
            title: "Notes Capability Probe",
            notes: "Speaker notes test line.",
            why: "Verify add_slide handles notes cleanly on notes-less hosts without leaving a junk slide",
          },
        },
      ],
      expectToolResult: { ok: true },
      expectOracle: { path: "ppt.junkSlideCreated", equals: false },
    },
    {
      id: "det-ppt-add-chart-overlap",
      app: "powerpoint",
      verb: "ppt.add_chart",
      variant: "edge",
      fixture: "pp-deck.pptx",
      mode: "Auto",
      regressions: ["f5"],
      script: [
        {
          round: 1,
          name: "ppt.add_chart",
          args: {
            slide: 3,
            type: "bar",
            title: "Cost Comparison",
            categories: ["Optics", "Stage", "Install"],
            series: [{ name: "Cost", values: [60, 40, 20] }],
            why: "Add bar chart on slide with existing body bullets",
          },
        },
        { round: 2, name: "ppt.deck_audit", args: {} },
      ],
      expectToolResult: { ok: true },
      expectOracle: { path: "ppt.slide3MaxOverlap", lte: 0.05 },
    },
    {
      id: "det-ppt-deck-audit-messy",
      app: "powerpoint",
      verb: "ppt.deck_audit",
      variant: "min",
      fixture: "pp-messy.pptx",
      mode: "Read",
      regressions: ["f5"],
      script: [{ name: "ppt.deck_audit", args: {} }],
      expectToolResult: { ok: true, contains: "overlap" },
      expectOracle: { unchanged: true },
    },
    {
      id: "det-ppt-delete-slide-stale",
      app: "powerpoint",
      verb: "ppt.delete_slide",
      variant: "review",
      fixture: "pp-deck-junk.pptx",
      mode: "Review",
      regressions: ["f3"],
      script: [{ name: "ppt.delete_slide", args: { slide: 5, why: "Delete junk slide 5" } }],
      expectToolResult: { ok: true },
      expectOracle: { path: "ppt.slideCountDelta", equals: -1 },
    },
    {
      id: "det-ppt-bg-and-dark-cards",
      app: "powerpoint",
      verb: "ppt.set_slide_background",
      variant: "full",
      fixture: "pp-blank.pptx",
      mode: "Auto",
      regressions: ["r6-ppt-dark-bg"],
      script: [
        { round: 1, name: "ppt.set_slide_background", args: { slide: 1, color: "#0F172A", why: "Set initial dark background" } },
        { round: 2, name: "ppt.set_slide_background", args: { slide: 1, color: "#1E293B", why: "Replace background cleanly on repeat" } },
        {
          round: 3,
          name: "ppt.add_card_grid",
          args: {
            slide: 1,
            theme: "dark",
            cards: [
              { title: "Budget", value: "£120k" },
              { title: "Timeline", value: "6 mo" },
              { title: "Users", value: "45" },
            ],
            why: "Verify dark-theme contrast on repeated dark background",
          },
        },
      ],
      expectToolResult: { ok: true },
      expectOracle: { path: "ppt.slide1BackdropCount", equals: 1 },
    },
    {
      id: "det-ppt-replace-everywhere-undo",
      app: "powerpoint",
      verb: "ppt.replace_text_everywhere",
      variant: "review",
      fixture: "pp-deck.pptx",
      mode: "Review",
      regressions: ["r6-ppt-replace-undo"],
      script: [
        {
          name: "ppt.replace_text_everywhere",
          args: {
            find: "Microscope",
            replace: "Imaging System",
            why: "Verify lossless Undo across multi-paragraph shapes",
          },
        },
      ],
      expectToolResult: { ok: true },
      expectOracle: { path: "ppt.undoRestoredExact", equals: true },
    },

    // ── Stub-layer fault truth tables (F-04, F-05)
    {
      id: "det-stub-retry-after-429",
      app: "excel",
      verb: "excel.list_sheets",
      variant: "edge",
      fixture: "xl-sales.xlsx",
      mode: "Read",
      regressions: ["DEVREPORT-H5"],
      fault: { kind: "http-status-once", status: 429, headers: { "retry-after": "1" }, message: "rate limited" },
      script: [{ name: "excel.list_sheets", args: {} }],
      expectToolResult: { ok: true },
      expectOracle: { unchanged: true },
    },
    {
      id: "det-stub-malformed-sse",
      app: "excel",
      verb: "excel.list_sheets",
      variant: "bad",
      fixture: "xl-sales.xlsx",
      mode: "Read",
      regressions: ["DEVREPORT-H5"],
      fault: { kind: "malformed-sse" },
      script: [],
      expectToolResult: { ok: false },
      expectOracle: { unchanged: true },
    },
  ].map(freezeEntry),
);

export const DETERMINISTIC_BY_ID = Object.freeze(
  Object.fromEntries(DETERMINISTIC_TRUTH_TABLES.map((entry) => [entry.id, entry])),
);

// ─────────────────────────────────────────────────────────────── Stub Script Builder

/**
 * Group a test case's scripted tool calls into ordered rounds.
 */
function groupScriptRounds(script = []) {
  const byRound = new Map();
  for (const call of script) {
    const r = Number.isInteger(call.round) && call.round > 0 ? call.round : 1;
    if (!byRound.has(r)) byRound.set(r, []);
    byRound.get(r).push(call);
  }
  return [...byRound.entries()].sort((a, b) => a[0] - b[0]).map(([, calls]) => calls);
}

/**
 * Build an OpenAI-compatible SSE chat handler for support/stub-server.mjs from a
 * deterministic truth-table case. Uses 0 LLM tokens and replays exact tool calls.
 */
export function buildStubScript(testCase) {
  if (!testCase || typeof testCase !== "object") {
    throw new Error("buildStubScript requires a testCase object");
  }
  const rounds = groupScriptRounds(testCase.script);
  let faultFired = false;
  let fallbackRoundCursor = 0;

  const chat = (payload = {}, requestNumber = 1) => {
    // 1. Fault injection (F-04 / F-05)
    if (testCase.fault) {
      if (testCase.fault.kind === "http-status-once" && !faultFired) {
        faultFired = true;
        return {
          status: testCase.fault.status ?? 429,
          headers: testCase.fault.headers ?? {},
          body: { error: { message: testCase.fault.message ?? "injected error" } },
        };
      }
      if (testCase.fault.kind === "malformed-sse") {
        return {
          frames: ['data: {"object":"chat.completion.chunk","broken":\n\n', 'data: {"error":{"message":"malformed stream"}}\n\n', DONE],
        };
      }
    }

    // 2. Determine which scripted round we are serving by counting prior assistant tool_calls
    //    turns in payload.messages (falls back to sequential cursor if caller omits history).
    const messages = Array.isArray(payload?.messages) ? payload.messages : [];
    const completedToolRounds = messages.filter(
      (m) => m?.role === "assistant" && Array.isArray(m.tool_calls) && m.tool_calls.length > 0,
    ).length;
    const roundIdx = messages.length > 0 ? completedToolRounds : fallbackRoundCursor++;

    if (roundIdx < rounds.length) {
      const calls = rounds[roundIdx];
      const frames = [];
      calls.forEach((call, index) => {
        const serializedArgs = JSON.stringify(call.args ?? {});
        // Split arguments across two chunks to exercise streaming delta assembly realistically.
        const mid = Math.max(1, Math.floor(serializedArgs.length / 2));
        frames.push(
          toolChunk(index, {
            id: call.id || `call_r${roundIdx + 1}_${index + 1}`,
            name: call.name,
            args: serializedArgs.slice(0, mid),
          }),
        );
        if (mid < serializedArgs.length) {
          frames.push(toolChunk(index, { args: serializedArgs.slice(mid) }));
        }
      });
      frames.push(
        frame({
          object: "chat.completion.chunk",
          choices: [{ index: 0, delta: {}, finish_reason: "tool_calls" }],
        }),
      );
      frames.push(DONE);
      return { frames };
    }

    // 3. Final text answer after all scripted tool calls have returned their results.
    const text = testCase.finalText || `Deterministic script ${testCase.id} completed.`;
    return {
      frames: [
        textChunk(text),
        textChunk("", { finish_reason: "stop" }),
        DONE,
      ],
    };
  };

  return {
    id: testCase.id,
    totalRounds: rounds.length + 1,
    chat,
    summary: `${testCase.id} (${testCase.verb}/${testCase.variant}): ${rounds.length} tool round(s) + final reply`,
  };
}

/**
 * Start a scripted deterministic stub server reusing support/stub-server.mjs.
 * Never calls .listen directly; delegates server lifecycle to startStub.
 */
export async function startDeterministicStub(testCase, { models = ["scripted"], requireKey = null, tls = null, stubRequestsPath = null } = {}) {
  const scripted = buildStubScript(testCase);
  const srv = await startStub({
    models,
    requireKey,
    tls,
    chat: (payload, requestNumber) => {
      if (stubRequestsPath) {
        mkdirSync(dirname(stubRequestsPath), { recursive: true });
        appendFileSync(
          stubRequestsPath,
          `${JSON.stringify({ ts: new Date().toISOString(), requestNumber, caseId: testCase.id, payload })}\n`,
          "utf8",
        );
      }
      return scripted.chat(payload, requestNumber);
    },
  });
  return {
    ...srv,
    script: scripted,
  };
}

// ─────────────────────────────────────────────────────────────── Expectation Evaluators

function getByPath(obj, dotPath) {
  if (!obj || typeof obj !== "object") return undefined;
  return String(dotPath)
    .split(".")
    .reduce((cur, key) => (cur != null && typeof cur === "object" ? cur[key] : undefined), obj);
}

export function evaluateToolExpectation(toolResults = [], expectToolResult = {}) {
  const checks = [];
  if (!expectToolResult || Object.keys(expectToolResult).length === 0) {
    return { ok: true, checks };
  }

  const allOk = toolResults.length > 0 && toolResults.every((r) => r && r.ok !== false && !r.error);
  const combinedText = toolResults.map((r) => (typeof r === "string" ? r : JSON.stringify(r))).join("\n");

  if (typeof expectToolResult.ok === "boolean") {
    const passed = expectToolResult.ok ? allOk : !allOk;
    checks.push({
      rule: "toolResult.ok",
      want: expectToolResult.ok,
      got: allOk,
      ok: passed,
    });
  }
  if (typeof expectToolResult.contains === "string") {
    const passed = combinedText.includes(expectToolResult.contains);
    checks.push({
      rule: "toolResult.contains",
      want: expectToolResult.contains,
      got: passed ? expectToolResult.contains : combinedText.slice(0, 160),
      ok: passed,
    });
  }
  return { ok: checks.every((c) => c.ok), checks };
}

export function evaluateOracleExpectation(oracleResult, expectOracle = {}) {
  const checks = [];
  if (!expectOracle || Object.keys(expectOracle).length === 0 || oracleResult == null) {
    return { ok: true, checks };
  }

  if (expectOracle.unchanged === true) {
    const changed = Boolean(oracleResult.changed);
    checks.push({ rule: "oracle.unchanged", want: false, got: changed, ok: !changed });
  }
  if (expectOracle.path) {
    const got = getByPath(oracleResult, expectOracle.path);
    if ("equals" in expectOracle) {
      const ok = JSON.stringify(got) === JSON.stringify(expectOracle.equals);
      checks.push({ rule: `oracle.${expectOracle.path}.equals`, want: expectOracle.equals, got, ok });
    }
    if ("contains" in expectOracle) {
      const ok = String(got ?? "").includes(expectOracle.contains);
      checks.push({ rule: `oracle.${expectOracle.path}.contains`, want: expectOracle.contains, got, ok });
    }
    if ("lte" in expectOracle) {
      const ok = typeof got === "number" && got <= expectOracle.lte;
      checks.push({ rule: `oracle.${expectOracle.path}.lte`, want: expectOracle.lte, got, ok });
    }
  }
  return { ok: checks.every((c) => c.ok), checks };
}

// ─────────────────────────────────────────────────────────────── Headless SSE Loop Executor

/**
 * Parse OpenAI-compatible SSE text into assembled assistant text + tool_calls.
 */
export function parseSseTurn(rawSse) {
  let content = "";
  const byIndex = new Map();
  let parseErrors = 0;

  for (const line of String(rawSse).split(/\r?\n/)) {
    const trimmed = line.trim();
    if (!trimmed.startsWith("data:")) continue;
    const data = trimmed.slice(5).trim();
    if (data === "[DONE]") break;
    let parsed;
    try {
      parsed = JSON.parse(data);
    } catch {
      parseErrors += 1;
      continue;
    }
    if (parsed.error) {
      parseErrors += 1;
      continue;
    }
    const delta = parsed?.choices?.[0]?.delta;
    if (!delta) continue;
    if (typeof delta.content === "string") content += delta.content;
    if (Array.isArray(delta.tool_calls)) {
      for (const tc of delta.tool_calls) {
        const idx = tc.index ?? 0;
        const cur = byIndex.get(idx) ?? { id: "", name: "", arguments: "" };
        if (tc.id) cur.id = tc.id;
        if (tc.function?.name) cur.name = tc.function.name;
        if (typeof tc.function?.arguments === "string") cur.arguments += tc.function.arguments;
        byIndex.set(idx, cur);
      }
    }
  }

  const toolCalls = [...byIndex.entries()]
    .sort((a, b) => a[0] - b[0])
    .map(([, tc]) => {
      let args = {};
      try {
        args = tc.arguments ? JSON.parse(tc.arguments) : {};
      } catch {
        parseErrors += 1;
      }
      return { id: tc.id, name: tc.name, rawArguments: tc.arguments, args };
    });

  return { content, toolCalls, parseErrors };
}

/**
 * Default headless executor that drives the stub (over HTTP/SSE or in-process)
 * and invokes `runTool(name, args)`.
 */
export async function executeStubLoop({
  stubUrl = null,
  chatHandler = null,
  onRequest = null,
  model = "scripted",
  prompt = "Run scripted test.",
  runTool,
  maxRounds = 12,
}) {
  const messages = [{ role: "user", content: prompt }];
  const toolResults = [];
  let retries = 0;
  let finalText = "";
  let requestNumber = 0;

  for (let round = 0; round < maxRounds; round++) {
    const payload = { model, stream: true, messages };
    requestNumber += 1;

    let status = 200;
    let raw = "";
    if (typeof chatHandler === "function") {
      if (typeof onRequest === "function") onRequest(payload, requestNumber);
      const scripted = chatHandler(payload, requestNumber);
      if (scripted.status) {
        status = scripted.status;
      } else if (scripted.json) {
        raw = JSON.stringify(scripted.json);
      } else {
        raw = (scripted.frames || []).join("");
      }
    } else {
      const res = await fetch(`${stubUrl}/chat/completions`, {
        method: "POST",
        headers: { "content-type": "application/json" },
        body: JSON.stringify(payload),
      });
      status = res.status;
      if (res.ok) raw = await res.text();
    }

    if (status === 429 || status >= 500) {
      retries += 1;
      if (retries > 2) {
        toolResults.push({ ok: false, error: `HTTP ${status}` });
        break;
      }
      continue;
    }
    if (status < 200 || status >= 300) {
      toolResults.push({ ok: false, error: `HTTP ${status}` });
      break;
    }

    const turn = parseSseTurn(raw);
    if (turn.parseErrors > 0) {
      toolResults.push({ ok: false, error: `SSE parse error (${turn.parseErrors})` });
      break;
    }
    if (turn.toolCalls.length === 0) {
      finalText = turn.content;
      break;
    }
    messages.push({
      role: "assistant",
      content: turn.content || null,
      tool_calls: turn.toolCalls.map((tc) => ({
        id: tc.id,
        type: "function",
        function: { name: tc.name, arguments: tc.rawArguments },
      })),
    });
    for (const tc of turn.toolCalls) {
      let result;
      try {
        result = await runTool(tc.name, tc.args);
      } catch (err) {
        result = { ok: false, error: err?.message || String(err) };
      }
      toolResults.push({ name: tc.name, args: tc.args, ...(result && typeof result === "object" ? result : { ok: true, value: result }) });
      messages.push({
        role: "tool",
        tool_call_id: tc.id,
        content: JSON.stringify(result),
      });
    }
  }

  return { toolResults, finalText, retries, messages, requestNumber };
}

/**
 * Run a deterministic plan (one case, array of cases, or { cases }) against
 * support/stub-server.mjs (transport: "http") or direct scripted SSE (transport: "in-process"),
 * using 0 LLM tokens and writing stub-requests.jsonl + verdict.json.
 */
export async function runDeterministicPlan(
  plan,
  { executor = null, runTool = null, stubOpts = {}, transport = "http", outDir = null, onProgress = null } = {},
) {
  const cases = Array.isArray(plan) ? plan : Array.isArray(plan?.cases) ? plan.cases : [plan];
  const results = [];

  for (let i = 0; i < cases.length; i++) {
    const testCase = cases[i];
    const t0 = Date.now();
    const caseDir = outDir ? join(outDir, testCase.app, testCase.id) : null;
    const stubRequestsPath = caseDir ? join(caseDir, "stub-requests.jsonl") : null;
    if (caseDir) mkdirSync(caseDir, { recursive: true });

    const useInProcess = transport === "in-process" && typeof executor !== "function";
    const stub = useInProcess ? null : await startDeterministicStub(testCase, { ...stubOpts, stubRequestsPath });
    const scripted = useInProcess ? buildStubScript(testCase) : stub.script;
    const inProcessRequests = [];

    try {
      let execResult;
      if (typeof executor === "function") {
        execResult = await executor({
          testCase,
          stubUrl: stub.url,
          stubOrigin: stub.origin,
          port: stub.port,
          requests: stub.requests,
        });
      } else {
        const toolRunner = typeof runTool === "function" ? runTool : async (name, args) => ({ ok: true, verb: name, args });
        execResult = await executeStubLoop({
          stubUrl: stub ? stub.url : null,
          chatHandler: useInProcess ? scripted.chat : null,
          onRequest: useInProcess
            ? (payload, requestNumber) => {
                inProcessRequests.push({ method: "POST", path: "/v1/chat/completions", body: payload });
                if (stubRequestsPath) {
                  mkdirSync(dirname(stubRequestsPath), { recursive: true });
                  appendFileSync(
                    stubRequestsPath,
                    `${JSON.stringify({ ts: new Date().toISOString(), requestNumber, caseId: testCase.id, payload })}\n`,
                    "utf8",
                  );
                }
              }
            : null,
          runTool: toolRunner,
          prompt: `Execute deterministic case ${testCase.id}`,
        });
      }

      const requestsCount = stub ? stub.requests.length : inProcessRequests.length;
      const toolEval = evaluateToolExpectation(execResult?.toolResults ?? [], testCase.expectToolResult);
      const oracleEval = evaluateOracleExpectation(execResult?.oracle ?? null, testCase.expectOracle);
      const ok = toolEval.ok && oracleEval.ok;
      const verdict = ok ? "PASS" : execResult?.verdict || "FAIL_PLUGIN";
      const record = {
        id: testCase.id,
        app: testCase.app,
        verb: testCase.verb,
        variant: testCase.variant,
        verdict,
        ok,
        durationMs: Date.now() - t0,
        requestsCount,
        tokensUsed: 0,
        toolChecks: toolEval.checks,
        oracleChecks: oracleEval.checks,
        finalText: execResult?.finalText ?? "",
      };
      if (caseDir) {
        writeFileSync(join(caseDir, "verdict.json"), `${JSON.stringify(record, null, 2)}\n`, "utf8");
      }
      results.push(record);
      if (typeof onProgress === "function") onProgress({ index: i + 1, total: cases.length, record });
    } catch (err) {
      const record = {
        id: testCase.id,
        app: testCase.app,
        verb: testCase.verb,
        variant: testCase.variant,
        verdict: "HARNESS_ERROR",
        ok: false,
        durationMs: Date.now() - t0,
        requestsCount: stub ? stub.requests.length : inProcessRequests.length,
        tokensUsed: 0,
        error: err?.message || String(err),
      };
      if (caseDir) {
        writeFileSync(join(caseDir, "verdict.json"), `${JSON.stringify(record, null, 2)}\n`, "utf8");
      }
      results.push(record);
      if (typeof onProgress === "function") onProgress({ index: i + 1, total: cases.length, record });
    } finally {
      if (stub) await stub.close();
    }
  }

  const passed = results.filter((r) => r.ok).length;
  return {
    ok: passed === results.length,
    total: results.length,
    passed,
    failed: results.length - passed,
    tokensUsed: 0,
    results,
  };
}
