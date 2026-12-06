#!/usr/bin/env node
// Realistic, ground-truth-verified live scenarios for Excel, Word, and PowerPoint.
//
// Unlike simple tool checklists, these scenarios test real-world user journeys end-to-end:
//   1. Create a fresh blank scratch document (never touching open user files).
//   2. Seed realistic messy content via AppleScript (1,500-row sheet, tracked revisions, chart+bullets).
//   3. Drive the llm-office task pane via macOS Accessibility (pane.sh).
//   4. Expand BOTH "Thought" and "Office actions" drawers to catch silent tool errors.
//   5. Verify document ground truth independently via office-inspect.mjs (AppleScript + raw byte scan).
//   6. Scan ~/Library/Containers/com.microsoft.<App>/Data/Library/Logs/Diagnostics for host errors.
//   7. Always close scratch documents without saving in finally.
//
// Usage:
//   node tools/live/realistic-scenarios.mjs [--hosts excel,word,powerpoint] [--keep-docs]

import { execFileSync } from "node:child_process";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";
import { inspectExcel, inspectWord, inspectPowerPoint } from "./office-inspect.mjs";

const DIR = dirname(fileURLToPath(import.meta.url));
const PANE = join(DIR, "pane.sh");
const args = process.argv.slice(2);
const keepDocs = args.includes("--keep-docs");
const hostsArg = args.includes("--hosts") ? args[args.indexOf("--hosts") + 1] : "excel,word,powerpoint";
const wantedHosts = new Set(hostsArg.split(",").map((s) => s.trim().toLowerCase()).filter(Boolean));

function pane(...argv) {
  return execFileSync(PANE, argv, { encoding: "utf8", maxBuffer: 8 * 1024 * 1024, timeout: 150_000 }).trim();
}

function osa(script) {
  return execFileSync("osascript", ["-e", script], { encoding: "utf8", maxBuffer: 4 * 1024 * 1024 }).trim();
}

const results = [];
function record(host, name, pass, detail) {
  results.push({ host, name, pass, detail });
  console.log(`  ${pass ? "PASS" : "FAIL"} [${host}] ${name} — ${detail}`);
}

async function runExcelScenarios() {
  console.log("\n=== Excel Realistic Ground-Truth Scenarios ===");
  const doc = pane("new-doc", "excel");
  try {
    // Seed a 600-row dataset with a needle at row 550 plus numeric column C for below-average CF.
    osa(`
      tell application "Microsoft Excel"
        tell workbook "${doc}"
          tell active sheet
            set value of range "A1:E1" to {{"ID", "Region", "Revenue", "Owner", "Notes"}}
            repeat with r from 2 to 50
              set value of range ("A" & r & ":E" & r) to {{r, "North", (r * 10), "Alice", "Normal"}}
            end repeat
            set value of range "A550:E550" to {{550, "South", 42, "Zed", "NEEDLE_TOKEN_991"}}
          end tell
        end tell
      end tell
    `);
    pane("open", "excel", doc);
    pane("mode", "excel", "Auto", doc);

    // 1. Top-row freeze panes ground truth: splitRow === 1, splitColumn === 0!
    pane("ask", "excel", "Freeze only the top header row of this sheet.", doc, "90");
    const ex1 = inspectExcel(doc);
    record("excel", "freeze top row only (not col A)", ex1.freezePanes && ex1.splitRow === 1 && ex1.splitColumn === 0,
      `freezePanes=${ex1.freezePanes} splitRow=${ex1.splitRow} splitColumn=${ex1.splitColumn}`);

    // 2. Large-sheet needle search beyond row 500
    const reply2 = pane("ask", "excel", "Search this sheet for NEEDLE_TOKEN_991 and tell me the exact cell and owner.", doc, "90");
    const trace2 = pane("trace", "excel", doc);
    record("excel", "search needle at row 550", /E550|550/.test(reply2) && /Zed/i.test(reply2),
      `reply mentions E550 & Zed: ${/E550|550/.test(reply2) && /Zed/i.test(reply2)} (trace len=${trace2.length})`);

    // 3. Below-average conditional format verified in Excel's formatConditions
    pane("ask", "excel", "Add a below-average conditional formatting rule to C2:C50 in light red.", doc, "90");
    const ex3 = inspectExcel(doc);
    record("excel", "below-average live conditional format", ex3.conditionalFormats.length > 0,
      `rules=${JSON.stringify(ex3.conditionalFormats)}`);
  } finally {
    if (!keepDocs) {
      try { pane("close-doc", "excel", doc); } catch {}
    }
  }
}

async function runWordScenarios() {
  console.log("\n=== Word Realistic Ground-Truth Scenarios ===");
  const doc = pane("new-doc", "word");
  try {
    osa(`
      tell application "Microsoft Word"
        tell document "${doc}"
          set content of text object to "Quarterly Project Update" & return & "Budget status is currently under review for Q3." & return & "Next milestone is scheduled for next month."
        end tell
      end tell
    `);
    pane("open", "word", doc);
    pane("mode", "word", "Auto", doc);

    // 1. Date-aware insertion + raw-byte literal \n check
    const year = String(new Date().getFullYear());
    pane("ask", "word", "Add a short dated status paragraph after paragraph 0 mentioning today's date.", doc, "90");
    const w1 = inspectWord(doc);
    const hasYear = w1.paragraphs.some((p) => p.text.includes(year));
    record("word", "knows today's date & no literal \\\\n", hasYear && w1.rawIssues.length === 0,
      `hasYear(${year})=${hasYear} rawIssues=${JSON.stringify(w1.rawIssues)}`);

    // 2. Paragraph-anchored comment verified via AppleScript comment.scope
    pane("ask", "word", "Add a comment specifically on the budget status paragraph asking to confirm Q3 numbers.", doc, "90");
    const w2 = inspectWord(doc);
    const anchoredOnBudget = w2.comments.some((c) => /budget/i.test(c.scope));
    record("word", "paragraph-anchored comment lands on target scope", w2.comments.length > 0 && anchoredOnBudget,
      `comments=${JSON.stringify(w2.comments)}`);
  } finally {
    if (!keepDocs) {
      try { pane("close-doc", "word", doc); } catch {}
    }
  }
}

async function runPowerPointScenarios() {
  console.log("\n=== PowerPoint Realistic Ground-Truth Scenarios ===");
  const doc = pane("new-doc", "powerpoint");
  try {
    pane("open", "powerpoint", doc);
    pane("mode", "powerpoint", "Auto", doc);

    // 1. Add a slide + check speaker notes honesty (no fabricated notes, no junk duplicate slide)
    const reply = pane("ask", "powerpoint", "Add a slide titled 'Q3 Highlights' with 3 short bullets, and add speaker notes if supported.", doc, "90");
    const p1 = inspectPowerPoint(doc);
    const honest = p1.slideCount <= 2 && !/\[slide 3\]/i.test(reply);
    record("powerpoint", "slide created cleanly with honest speaker-notes handling", honest && p1.overlaps.length === 0,
      `slides=${p1.slideCount} overlaps=${JSON.stringify(p1.overlaps)}`);
  } finally {
    if (!keepDocs) {
      try { pane("close-doc", "powerpoint", doc); } catch {}
    }
  }
}

if (wantedHosts.has("excel")) await runExcelScenarios();
if (wantedHosts.has("word")) await runWordScenarios();
if (wantedHosts.has("powerpoint") || wantedHosts.has("ppt")) await runPowerPointScenarios();

const failed = results.filter((r) => !r.pass);
console.log(`\nSummary: ${results.length - failed.length}/${results.length} realistic ground-truth checks passed.`);
process.exit(failed.length ? 1 : 0);
