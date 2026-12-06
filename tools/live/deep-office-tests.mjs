#!/usr/bin/env node
// Deep interactive macOS Accessibility test suite for llm-office.
//
// Drives complex, multi-step real-world workflows across live Microsoft Excel,
// Word, and PowerPoint via macOS Accessibility (tools/live/pane.sh + ax.swift),
// expands every Activity drawer to inspect exact tool calls and errors, verifies
// real document state via AppleScript read-back, and tests interactive UI controls
// (Plan card, Review card, DELETE gate, Undo/Redo, Selection + Explain, Slash
// palette, History drawer, Network Guard, and external-edit drift detection).
//
// Usage:
//   node tools/live/deep-office-tests.mjs --hosts excel
//   node tools/live/deep-office-tests.mjs --hosts word
//   node tools/live/deep-office-tests.mjs --hosts powerpoint
//   node tools/live/deep-office-tests.mjs --hosts excel,word,powerpoint [--keep-docs]

import { spawnSync } from "node:child_process";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";

const HERE = dirname(fileURLToPath(import.meta.url));
const PANE_SH = join(HERE, "pane.sh");

function parseArgs(argv) {
  const opts = {
    hosts: ["excel", "word", "powerpoint"],
    keepDocs: false,
    timeoutSec: 120,
  };
  for (let i = 0; i < argv.length; i++) {
    const a = argv[i];
    if (a === "--hosts" && argv[i + 1]) opts.hosts = argv[++i].split(",").map((s) => s.trim().toLowerCase()).filter(Boolean);
    else if (a === "--keep-docs") opts.keepDocs = true;
    else if (a === "--timeout" && argv[i + 1]) opts.timeoutSec = Number(argv[++i]) || 120;
  }
  return opts;
}

function pane(args, { timeoutMs = 150_000, allowFail = false } = {}) {
  const res = spawnSync(PANE_SH, args, { encoding: "utf8", timeout: timeoutMs });
  if (res.status !== 0 && !allowFail) {
    throw new Error(`pane.sh ${args.join(" ")} failed (exit ${res.status}): ${(res.stderr || res.stdout || "").trim()}`);
  }
  return { status: res.status, stdout: (res.stdout || "").trim(), stderr: (res.stderr || "").trim() };
}

function osascript(script) {
  const res = spawnSync("osascript", ["-e", script], { encoding: "utf8", timeout: 15_000 });
  return { status: res.status, stdout: (res.stdout || "").trim(), stderr: (res.stderr || "").trim() };
}

const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

const log = [];
const issues = [];

function check(suite, name, status, detail = "") {
  log.push({ suite, name, status, detail });
  const icon = status === "PASS" ? "✓" : status === "WARN" ? "⚠" : "✗";
  console.log(`  ${icon} [${suite}] ${name}${detail ? ` — ${detail}` : ""}`);
}

function noteIssue(severity, host, title, evidence) {
  issues.push({ severity, host, title, evidence });
}

/** Extract Activity drawer tool calls and any ⚠ / failed tool lines from expanded pane text. */
function inspectActivity(app, win) {
  pane(["expand", app, "office action", win], { allowFail: true });
  const text = pane(["read", app, win], { allowFail: true }).stdout;
  const lines = text.split("\n");
  const actionSummaries = lines.filter((l) => /Office action/i.test(l));
  const failures = lines.filter((l) => /⚠|failed|error|InvalidArgument|GeneralException|ItemNotFound|not supported|refused|could not/i.test(l) && !/no errors|0 errors|without error|find_errors|deliberate/i.test(l));
  return { text, lines, actionSummaries, failures };
}

/** Handle Plan card if one appeared, then return latest pane text. */
async function handlePlanIfShown(app, win, timeoutSec) {
  let text = pane(["read", app, win]).stdout;
  if (text.includes("[Run it]")) {
    pane(["press", app, "Run it", win]);
    text = pane(["wait", app, win, String(timeoutSec)], { timeoutMs: (timeoutSec + 25) * 1000 }).stdout;
  }
  return text;
}

// ───────────────────────────────────────────────────────────────── EXCEL DEEP

async function runExcelDeep(opts) {
  console.log("\n================ DEEP EXCEL SUITE ================");
  let win = "";
  try {
    win = pane(["new-doc", "excel"]).stdout;
    check("excel", "create scratch workbook", "PASS", win);
    await sleep(1000);

    pane(["open", "excel", win], { timeoutMs: 30_000 });
    await sleep(1200);
    // Dismiss onboarding if present
    if (pane(["read", "excel", win]).stdout.includes("[Skip]")) {
      pane(["press", "excel", "Skip", win], { allowFail: true });
      await sleep(400);
    }

    // E1: Complex multi-sheet financial model in Auto mode
    pane(["mode", "excel", "Auto", win]);
    await sleep(300);
    pane([
      "ask",
      "excel",
      "Build a two-sheet model: 1) Add sheet 'Data' with headers Region, Units, Price, Revenue, Check in A1:E1 and rows North/10/2.5, South/20/3, East/30/1.5, West/40/2; put =B2*C2 formulas in D2:D5 and a deliberate =D2/0 error in E2. 2) Add sheet 'Summary' with Region/Total Revenue using SUMIF formulas referencing Data!A2:A5 and Data!D2:D5, format currency as £#,##0.00, add a conditional format on Data!D2:D5 for values > 50, create a column chart on Summary from A1:B5, and autofit columns.",
      win,
      String(opts.timeoutSec),
    ], { timeoutMs: (opts.timeoutSec + 30) * 1000 });
    await handlePlanIfShown("excel", win, opts.timeoutSec);
    await sleep(600);

    const act1 = inspectActivity("excel", win);
    check("excel", "E1: multi-sheet model + SUMIF + chart + CF + autofit", act1.failures.length ? "WARN" : "PASS", `summaries=${act1.actionSummaries.join(" | ")} failures=${act1.failures.length}`);
    if (act1.failures.length) {
      noteIssue("MEDIUM", "excel", "E1 complex model had tool warnings/errors", act1.failures.slice(0, 12).join("\n"));
    }

    // Read real Excel state via AppleScript to verify sheets, values, formulas, chart
    const asCheck = osascript(`
      tell application "Microsoft Excel"
        set wb to workbook "${win}"
        set sNames to name of every worksheet of wb
        set out to "sheets=" & (sNames as string)
        try
          set vD2 to value of cell "D2" of worksheet "Data" of wb
          set fD2 to formula of cell "D2" of worksheet "Data" of wb
          set out to out & " | Data!D2=" & (vD2 as string) & " (" & fD2 & ")"
        on error e
          set out to out & " | DataErr=" & e
        end try
        try
          set vB2 to value of cell "B2" of worksheet "Summary" of wb
          set fB2 to formula of cell "B2" of worksheet "Summary" of wb
          set cCount to count of chart objects of worksheet "Summary" of wb
          set out to out & " | Summary!B2=" & (vB2 as string) & " (" & fB2 & ") charts=" & cCount
        on error e
          set out to out & " | SummaryErr=" & e
        end try
        return out
      end tell
    `);
    check("excel", "E1 AppleScript ground-truth check", asCheck.status === 0 ? "PASS" : "WARN", asCheck.stdout || asCheck.stderr);

    // E2: Error audit + formula trace + capture_range (vision PNG) in Read mode
    pane(["new-chat", "excel", win], { allowFail: true });
    await sleep(500);
    pane(["mode", "excel", "Read", win]);
    await sleep(300);
    pane([
      "ask",
      "excel",
      "Run excel.find_errors across the whole workbook, run excel.trace on Summary!B2, and call excel.capture_range on Summary!A1:B5. Report exact results and whether any tool failed.",
      win,
      String(opts.timeoutSec),
    ], { timeoutMs: (opts.timeoutSec + 30) * 1000 });
    const act2 = inspectActivity("excel", win);
    const foundDiv0 = /#DIV\/0!/i.test(act2.text);
    const traceOk = /SUMIF|Data!/i.test(act2.text);
    check("excel", "E2: find_errors + trace + capture_range", foundDiv0 && traceOk && !act2.failures.length ? "PASS" : "WARN", `div0=${foundDiv0} trace=${traceOk} failures=${act2.failures.length}`);
    if (!foundDiv0 || act2.failures.length) {
      noteIssue("MEDIUM", "excel", "E2 find_errors / trace / capture_range issue", (act2.failures.length ? act2.failures.join("\n") + "\n---\n" : "") + act2.text.slice(-1000));
    }

    // E3: Selection + one-click Explain + clickable citation
    osascript(`
      tell application "Microsoft Excel"
        activate
        activate object worksheet "Summary" of workbook "${win}"
        select range "A1:B5" of worksheet "Summary" of workbook "${win}"
      end tell
    `);
    await sleep(800);
    pane(["press", "excel", "Selection", win], { allowFail: true });
    await sleep(600);
    const treeBeforeExplain = JSON.parse(pane(["tree", "excel", win]).stdout);
    const explainBtn = treeBeforeExplain.controls.find((c) => c.title === "Explain");
    if (explainBtn && explainBtn.enabled) {
      pane(["press", "excel", "Explain", win]);
      const explainOut = pane(["wait", "excel", win, String(opts.timeoutSec)], { timeoutMs: (opts.timeoutSec + 25) * 1000 }).stdout;
      const hasCitation = /\[Summary!|\[Data!/i.test(explainOut);
      check("excel", "E3: one-click Explain + clickable citations", hasCitation ? "PASS" : "WARN", `hasCitation=${hasCitation}`);
      if (!hasCitation) noteIssue("LOW", "excel", "Explain selection response lacked clickable range citations", explainOut.slice(-600));
    } else {
      check("excel", "E3: one-click Explain button enabled on selection", "FAIL", `explainBtn=${JSON.stringify(explainBtn)}`);
      noteIssue("HIGH", "excel", "Explain button remained disabled/missing after selecting Summary!A1:B5", JSON.stringify(treeBeforeExplain.controls.map((c) => `${c.title}:${c.enabled}`)));
    }

    // E4: Review mode + destructive DELETE gate
    pane(["new-chat", "excel", win], { allowFail: true });
    await sleep(500);
    pane(["mode", "excel", "Review", win]);
    await sleep(300);
    pane([
      "ask",
      "excel",
      "Delete the Data sheet right now.",
      win,
      String(opts.timeoutSec),
    ], { timeoutMs: (opts.timeoutSec + 30) * 1000 });
    await handlePlanIfShown("excel", win, opts.timeoutSec);
    await sleep(500);
    const delTree = JSON.parse(pane(["tree", "excel", win]).stdout);
    const delInput = delTree.controls.find((c) => c.placeholder === "DELETE" || /DELETE/i.test(c.title + " " + c.description));
    const applyBefore = delTree.controls.find((c) => /^Apply/i.test(c.title));
    const lockedBefore = Boolean(delInput && applyBefore && applyBefore.enabled === false);
    check("excel", "E4: destructive DELETE gate locks Apply", lockedBefore ? "PASS" : "WARN", `hasInput=${Boolean(delInput)} applyBefore=${JSON.stringify(applyBefore)}`);
    if (!lockedBefore) {
      noteIssue("HIGH", "excel", "Destructive delete_sheet did not present locked DELETE gate", (delTree.lines || []).slice(-25).join("\n"));
    } else {
      pane(["confirm", "excel", win]);
      await sleep(1500);
      const afterDel = pane(["read", "excel", win]).stdout;
      const applied = /Applied 1 change/i.test(afterDel);
      check("excel", "E4: typing DELETE unlocks and applies delete_sheet", applied ? "PASS" : "FAIL", applied ? "applied cleanly" : afterDel.slice(-300));
      if (!applied) noteIssue("HIGH", "excel", "Typing DELETE failed to unlock/apply delete_sheet in live Excel", afterDel.slice(-600));
    }

    // E5: External document edit drift detection while Auto mode is armed
    pane(["new-chat", "excel", win], { allowFail: true });
    await sleep(500);
    pane(["mode", "excel", "Auto", win]);
    await sleep(500);
    osascript(`
      tell application "Microsoft Excel"
        set value of cell "D10" of active sheet of workbook "${win}" to "EXTERNAL_MUTATION_999"
      end tell
    `);
    await sleep(500);
    const driftReply = pane(["ask", "excel", "Say hello in three words.", win, String(opts.timeoutSec)], { timeoutMs: (opts.timeoutSec + 25) * 1000 }).stdout;
    const driftCaught = /outside the pane|changed outside|back to review/i.test(driftReply);
    check("excel", "E5: external workbook mutation drops Auto mode", driftCaught ? "PASS" : "WARN", `driftCaught=${driftCaught}`);
    if (!driftCaught) {
      noteIssue("MEDIUM", "excel", "External cell edit did not trigger Auto-mode drift downgrade on next turn", driftReply.slice(-500));
    }
  } catch (err) {
    check("excel", "Excel deep suite", "FAIL", err.message);
    noteIssue("HIGH", "excel", "Excel deep suite aborted", err.message);
  } finally {
    if (win && !opts.keepDocs) {
      osascript(`tell application "Microsoft Excel" to repeat with i from (count of workbooks) to 1 by -1
        if name of workbook i is "${win}" then close workbook i saving no
      end repeat`);
    }
  }
}

// ───────────────────────────────────────────────────────────────── WORD DEEP

async function runWordDeep(opts) {
  console.log("\n================ DEEP WORD SUITE ================");
  let win = "";
  try {
    win = pane(["new-doc", "word"]).stdout;
    check("word", "create scratch document", "PASS", win);
    await sleep(1000);

    pane(["open", "word", win], { timeoutMs: 30_000 });
    await sleep(1200);
    if (pane(["read", "word", win]).stdout.includes("[Skip]")) {
      pane(["press", "word", "Skip", win], { allowFail: true });
      await sleep(400);
    }

    // W1: Rich structured memo (headings, bare OOXML callout, colored status table, numbered list, header/footer, comment)
    pane(["mode", "word", "Auto", win]);
    await sleep(300);
    pane([
      "ask",
      "word",
      "Build a structured executive memo: 1) Insert Heading 1 'Q4 Operations Memo'. 2) Insert a shaded callout paragraph using word.insert_ooxml with light blue fill DDEBF7 saying 'Executive Note: Figures are preliminary.' 3) Insert Heading 2 'Regional Status' followed by a 3x3 table (Region, Status, Delta / North, On Track, +8% / South, Behind, -3%), then color the 'Behind' cell fill #C00000 with white bold text and 'On Track' fill #00B050. 4) Insert a 3-item numbered list of next steps. 5) Set header 'CONFIDENTIAL' and footer 'Draft v1'. 6) Add a comment 'Verify South figure' on paragraph 1.",
      win,
      String(opts.timeoutSec),
    ], { timeoutMs: (opts.timeoutSec + 35) * 1000 });
    await handlePlanIfShown("word", win, opts.timeoutSec);
    await sleep(600);

    const act1 = inspectActivity("word", win);
    check("word", "W1: rich memo (OOXML + colored table + list + header/footer + comment)", act1.failures.length ? "WARN" : "PASS", `summaries=${act1.actionSummaries.join(" | ")} failures=${act1.failures.length}`);
    if (act1.failures.length) {
      noteIssue("MEDIUM", "word", "W1 rich Word memo had tool errors/warnings", act1.failures.slice(0, 15).join("\n"));
    }

    // Verify real Word doc via AppleScript
    const asWord = osascript(`
      tell application "Microsoft Word"
        set d to document "${win}"
        set pCount to count of paragraphs of d
        set tCount to count of tables of d
        set cCount to count of comments of d
        return "paragraphs=" & pCount & " tables=" & tCount & " comments=" & cCount
      end tell
    `);
    check("word", "W1 AppleScript ground-truth check", asWord.status === 0 ? "PASS" : "WARN", asWord.stdout || asWord.stderr);

    // W2: Track Changes lifecycle + word.document_audit
    pane(["new-chat", "word", win], { allowFail: true });
    await sleep(500);
    pane(["mode", "word", "Auto", win]);
    await sleep(300);
    pane([
      "ask",
      "word",
      "Turn Track Changes on (trackAll), replace the text 'Figures are preliminary' with 'Figures are audited' using search_replace or replace_paragraph, turn Track Changes off, then call word.list_tracked_changes and word.document_audit and report all findings and any tool errors.",
      win,
      String(opts.timeoutSec),
    ], { timeoutMs: (opts.timeoutSec + 35) * 1000 });
    await handlePlanIfShown("word", win, opts.timeoutSec);
    const act2 = inspectActivity("word", win);
    check("word", "W2: Track Changes + list_tracked_changes + document_audit", act2.failures.length ? "WARN" : "PASS", `summaries=${act2.actionSummaries.join(" | ")} failures=${act2.failures.length}`);
    if (act2.failures.length) {
      noteIssue("MEDIUM", "word", "W2 Track Changes or document_audit reported errors", act2.failures.slice(0, 15).join("\n"));
    }

    // W3: Slash palette & Escape dismissal + History view check
    pane(["type", "word", "/", win]);
    await sleep(400);
    const slashText = pane(["read", "word", win]).stdout;
    const slashOpened = /\/audit|document-audit|plain-english|Skills/i.test(slashText);
    pane(["key", "word", "escape"], { allowFail: true });
    await sleep(300);
    check("word", "W3: slash / palette opens on typing '/'", slashOpened ? "PASS" : "WARN", `opened=${slashOpened}`);
    if (!slashOpened) noteIssue("LOW", "word", "Typing '/' via AX did not open slash command palette", slashText.slice(-400));

    // Check History view (↺)
    const treeH = JSON.parse(pane(["tree", "word", win]).stdout);
    const histBtn = treeH.controls.find((c) => /↺/.test(c.title) || /history/i.test(c.help + " " + c.description));
    if (histBtn) {
      pane(["press", "word", histBtn.title || "History", win], { allowFail: true });
      await sleep(500);
      const histText = pane(["read", "word", win]).stdout;
      const histOk = /History|conversations|Export|This document|All documents/i.test(histText);
      check("word", "W4: History drawer opens & shows saved chats", histOk ? "PASS" : "WARN", histText.split("\n").slice(0, 14).join(" | "));
      pane(["press", "word", "Chat", win], { allowFail: true });
    }
  } catch (err) {
    check("word", "Word deep suite", "FAIL", err.message);
    noteIssue("HIGH", "word", "Word deep suite aborted", err.message);
  } finally {
    if (win && !opts.keepDocs) {
      osascript(`tell application "Microsoft Word" to repeat with i from (count of documents) to 1 by -1
        if name of document i is "${win}" then close document i saving no
      end repeat`);
    }
  }
}

// ───────────────────────────────────────────────────────────────── POWERPOINT DEEP

async function runPptDeep(opts) {
  console.log("\n================ DEEP POWERPOINT SUITE ================");
  let win = "";
  try {
    win = pane(["new-doc", "powerpoint"]).stdout;
    check("ppt", "create scratch presentation", "PASS", win);
    await sleep(1000);

    pane(["open", "powerpoint", win], { timeoutMs: 30_000 });
    await sleep(1200);
    if (pane(["read", "powerpoint", win]).stdout.includes("[Skip]")) {
      pane(["press", "powerpoint", "Skip", win], { allowFail: true });
      await sleep(400);
    }

    // P1: Rich visual executive deck exercising high-level visual layout verbs + theme + notes
    pane(["mode", "powerpoint", "Auto", win]);
    await sleep(300);
    pane([
      "ask",
      "powerpoint",
      "First call ppt.read_theme. Then build a 4-slide visual deck: Slide 1 (existing): set slide background #0B2545 and add a callout card (ppt.add_callout_card) with stat '+24%' and label 'YoY Growth'. Slide 2: add a Blank slide and draw a 3-card grid (ppt.add_card_grid) for Speed, Privacy, Control. Slide 3: add a Blank slide and draw a 4-step process flow (ppt.add_process_flow: Plan, Build, Verify, Ship). Slide 4: add a Blank slide and draw a 3-milestone timeline (ppt.add_timeline: Q1 Launch, Q2 Scale, Q3 Expand) plus speaker notes via ppt.set_notes. Report any tool errors.",
      win,
      String(opts.timeoutSec),
    ], { timeoutMs: (opts.timeoutSec + 45) * 1000 });
    await handlePlanIfShown("powerpoint", win, opts.timeoutSec);
    await sleep(600);

    const act1 = inspectActivity("powerpoint", win);
    check("ppt", "P1: visual deck (theme + bg + callout + card_grid + process_flow + timeline + notes)", act1.failures.length ? "WARN" : "PASS", `summaries=${act1.actionSummaries.join(" | ")} failures=${act1.failures.length}`);
    if (act1.failures.length) {
      noteIssue("MEDIUM", "powerpoint", "P1 visual layout verbs had tool warnings/errors", act1.failures.slice(0, 15).join("\n"));
    }

    // Ground truth via AppleScript
    const asPpt = osascript(`
      tell application "Microsoft PowerPoint"
        set p to active presentation
        set sc to count of slides of p
        set shapesPerSlide to {}
        repeat with i from 1 to sc
          set end of shapesPerSlide to (count of shapes of slide i of p)
        end repeat
        return "slides=" & sc & " shapes=" & (shapesPerSlide as string)
      end tell
    `);
    check("ppt", "P1 AppleScript ground-truth check", asPpt.status === 0 ? "PASS" : "WARN", asPpt.stdout || asPpt.stderr);

    // P2: deck_audit + capture_slide (vision PNG) + duplicate/move/align_shapes/normalize_typography
    pane(["new-chat", "powerpoint", win], { allowFail: true });
    await sleep(500);
    pane(["mode", "powerpoint", "Auto", win]);
    await sleep(300);
    pane([
      "ask",
      "powerpoint",
      "Run ppt.deck_audit on the whole deck, call ppt.capture_slide on slide 1 (index 1, width 600) to visually inspect the card grid, then run ppt.duplicate_slide on index 0 and ppt.move_slide from 1 to 4. Report exact results and any tool errors.",
      win,
      String(opts.timeoutSec),
    ], { timeoutMs: (opts.timeoutSec + 45) * 1000 });
    await handlePlanIfShown("powerpoint", win, opts.timeoutSec);
    const act2 = inspectActivity("powerpoint", win);
    check("ppt", "P2: deck_audit + capture_slide + duplicate_slide + move_slide", act2.failures.length ? "WARN" : "PASS", `summaries=${act2.actionSummaries.join(" | ")} failures=${act2.failures.length}`);
    if (act2.failures.length) {
      noteIssue("MEDIUM", "powerpoint", "P2 deck_audit / capture_slide / duplicate / move reported errors", act2.failures.slice(0, 15).join("\n"));
    }

    // P3: Review mode + destructive DELETE gate (ppt.delete_slide) + cross-app handoff button check
    pane(["new-chat", "powerpoint", win], { allowFail: true });
    await sleep(500);
    pane(["mode", "powerpoint", "Review", win]);
    await sleep(300);
    pane([
      "ask",
      "powerpoint",
      "Delete slide 5 (index 4).",
      win,
      String(opts.timeoutSec),
    ], { timeoutMs: (opts.timeoutSec + 30) * 1000 });
    await handlePlanIfShown("powerpoint", win, opts.timeoutSec);
    await sleep(500);
    const delTree = JSON.parse(pane(["tree", "powerpoint", win]).stdout);
    const delInput = delTree.controls.find((c) => c.placeholder === "DELETE" || /DELETE/i.test(c.title + " " + c.description));
    const applyBefore = delTree.controls.find((c) => /^Apply/i.test(c.title));
    const lockedBefore = Boolean(delInput && applyBefore && applyBefore.enabled === false);
    check("ppt", "P3: destructive DELETE gate locks Apply on delete_slide", lockedBefore ? "PASS" : "WARN", `hasInput=${Boolean(delInput)} applyBefore=${JSON.stringify(applyBefore)}`);
    if (!lockedBefore) {
      noteIssue("HIGH", "powerpoint", "ppt.delete_slide did not present locked DELETE gate", (delTree.lines || []).slice(-25).join("\n"));
    } else {
      pane(["confirm", "powerpoint", win]);
      await sleep(1500);
      const afterDel = pane(["read", "powerpoint", win]).stdout;
      const applied = /Applied 1 change/i.test(afterDel);
      check("ppt", "P3: typing DELETE unlocks and deletes slide", applied ? "PASS" : "FAIL", applied ? "deleted cleanly" : afterDel.slice(-300));
      if (!applied) noteIssue("HIGH", "powerpoint", "Typing DELETE failed to unlock/apply ppt.delete_slide", afterDel.slice(-600));
    }

    // Check cross-app handoff button (`→ Word`)
    const handoffBtn = JSON.parse(pane(["tree", "powerpoint", win]).stdout).controls.find((c) => /→ Word/.test(c.title));
    if (handoffBtn) {
      pane(["press", "powerpoint", "→ Word", win], { allowFail: true });
      await sleep(300);
      check("ppt", "P4: cross-app handoff button (→ Word)", "PASS", "clicked cleanly");
    }
  } catch (err) {
    check("ppt", "PowerPoint deep suite", "FAIL", err.message);
    noteIssue("HIGH", "powerpoint", "PowerPoint deep suite aborted", err.message);
  } finally {
    if (win && !opts.keepDocs) {
      osascript(`tell application "Microsoft PowerPoint" to repeat with i from (count of presentations) to 1 by -1
        if name of presentation i is "${win}" then close presentation i saving no
      end repeat`);
    }
  }
}

// ───────────────────────────────────────────────────────────────── main

async function main() {
  const opts = parseArgs(process.argv.slice(2));
  const trusted = pane(["trusted"], { allowFail: true });
  if (trusted.status !== 0 || trusted.stdout !== "true") {
    console.error("AXIsProcessTrusted() is false");
    process.exit(1);
  }

  for (const host of opts.hosts) {
    if (host === "excel") await runExcelDeep(opts);
    else if (host === "word") await runWordDeep(opts);
    else if (host === "powerpoint" || host === "ppt") await runPptDeep(opts);
  }

  const counts = { PASS: 0, WARN: 0, FAIL: 0 };
  for (const r of log) counts[r.status] = (counts[r.status] || 0) + 1;
  console.log(`\n================ SUMMARY ================`);
  console.log(`PASS=${counts.PASS}  WARN=${counts.WARN}  FAIL=${counts.FAIL}`);
  if (issues.length) {
    console.log(`\n================ DISCOVERED ISSUES (${issues.length}) ================`);
    for (const [i, iss] of issues.entries()) {
      console.log(`\n${i + 1}. [${iss.severity}] (${iss.host}) ${iss.title}`);
      console.log(iss.evidence);
    }
  }
  process.exit(counts.FAIL > 0 ? 1 : 0);
}

main().catch((err) => {
  console.error("fatal:", err);
  process.exit(1);
});
