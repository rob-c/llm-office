#!/usr/bin/env node
// Adversarial & edge-case live macOS Accessibility stress probe for llm-office.
//
// Targets the trickiest real-world Office.js APIs, host adapter edge cases,
// multi-step UI interactions, and visual rendering defects across Excel, Word,
// and PowerPoint. Prints FULL expanded Activity drawers so every individual
// tool error is exposed verbatim.
//
// Usage:
//   node tools/live/adversarial-probe.mjs --host excel
//   node tools/live/adversarial-probe.mjs --host word
//   node tools/live/adversarial-probe.mjs --host powerpoint [--screenshot-dir /path]

import { spawnSync } from "node:child_process";
import { mkdirSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";

const HERE = dirname(fileURLToPath(import.meta.url));
const PANE_SH = join(HERE, "pane.sh");

function parseArgs(argv) {
  const opts = { host: "excel", screenshotDir: "", keepDocs: false, timeoutSec: 150 };
  for (let i = 0; i < argv.length; i++) {
    if (argv[i] === "--host" && argv[i + 1]) opts.host = argv[++i].toLowerCase();
    else if (argv[i] === "--screenshot-dir" && argv[i + 1]) opts.screenshotDir = argv[++i];
    else if (argv[i] === "--keep-docs") opts.keepDocs = true;
    else if (argv[i] === "--timeout" && argv[i + 1]) opts.timeoutSec = Number(argv[++i]) || 150;
  }
  return opts;
}

function pane(args, { timeoutMs = 180_000, allowFail = false } = {}) {
  const res = spawnSync(PANE_SH, args, { encoding: "utf8", timeout: timeoutMs });
  if (res.status !== 0 && !allowFail) {
    throw new Error(`pane.sh ${args.join(" ")} failed (${res.status}): ${(res.stderr || res.stdout || "").trim()}`);
  }
  return { status: res.status, stdout: (res.stdout || "").trim(), stderr: (res.stderr || "").trim() };
}

function osascript(script) {
  const res = spawnSync("osascript", ["-e", script], { encoding: "utf8", timeout: 20_000 });
  return { status: res.status, stdout: (res.stdout || "").trim(), stderr: (res.stderr || "").trim() };
}

const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

async function askAndInspect(app, win, prompt, timeoutSec, label) {
  console.log(`\n--- [${app}] ${label} ---`);
  pane(["ask", app, prompt, win, String(timeoutSec)], { timeoutMs: (timeoutSec + 30) * 1000 });
  // If a Plan card appeared, click Run it
  let cur = pane(["read", app, win]).stdout;
  if (cur.includes("[Run it]")) {
    console.log("  [Plan card appeared -> clicking Run it]");
    pane(["press", app, "Run it", win]);
    cur = pane(["wait", app, win, String(timeoutSec)], { timeoutMs: (timeoutSec + 30) * 1000 }).stdout;
  }
  // Expand all Activity drawers to see individual tool calls & errors!
  const exp = pane(["expand", app, "", win], { allowFail: true });
  await sleep(300);
  const full = pane(["read", app, win]).stdout;
  const lines = full.split("\n");
  const drawerLines = lines.filter((l) => /Office action|ok,.*failed|⚠|✗|✓/i.test(l));
  console.log(`  expand=${exp.stdout}`);
  if (drawerLines.length) {
    console.log("  Activity highlights:");
    for (const dl of drawerLines.slice(0, 35)) console.log(`    ${dl}`);
  }
  const cutIdx = lines.findIndex((l) => l === "NEXT" || l === "{AXTextArea: }");
  const bodyLines = (cutIdx > 0 ? lines.slice(0, cutIdx) : lines).slice(-45);
  console.log("  Assistant body:");
  for (const tl of bodyLines) console.log(`    ${tl}`);
  return full;
}

async function runExcelAdversarial(opts) {
  const win = pane(["new-doc", "excel"]).stdout;
  console.log("Excel scratch:", win);
  try {
    pane(["open", "excel", win], { timeoutMs: 30_000 });
    await sleep(1000);
    if (pane(["read", "excel", win]).stdout.includes("[Skip]")) {
      pane(["press", "excel", "Skip", win], { allowFail: true });
      await sleep(400);
    }

    // 1. Apostrophe/space sheet name + Pivot table + Slicer + Goal Seek + Comments + Spilled array
    pane(["mode", "excel", "Auto", win]);
    await sleep(300);
    await askAndInspect(
      "excel",
      win,
      "Test these advanced Excel features and report EVERY tool that succeeds or fails verbatim: 1) Add a sheet named \"Q1 '26 O'Brien\" with A1:C5 = Region,Units,Price / North,10,2.5 / South,20,3 / North,15,2.5 / East,30,1.5 and create a table named SalesTbl on it. 2) Create a PivotTable named SalesPivot on a new sheet 'Pivot' from SalesTbl (rows: Region, values: Units sum), then call excel.list_pivots, excel.update_pivot (summarize by average), excel.sort_pivot, excel.filter_pivot (North only), and excel.refresh_pivot. 3) Create a slicer on SalesTbl for Region via excel.create_slicer. 4) Add a comment on A1 of \"Q1 '26 O'Brien\", list comments, reply and resolve it.",
      opts.timeoutSec,
      "EX-ADV-1: Apostrophe sheet + Pivot lifecycle + Slicer + Comments",
    );

    // 2. Dynamic array spill guard + Goal Seek + Semicolon formula guard + Evaluate on apostrophe sheet
    pane(["new-chat", "excel", win], { allowFail: true });
    await sleep(400);
    pane(["mode", "excel", "Auto", win]);
    await sleep(300);
    await askAndInspect(
      "excel",
      win,
      "On sheet \"Q1 '26 O'Brien\": 1) Write =SEQUENCE(4) into F1 using excel.write_formulas, then try to write 99 into F3 using excel.write_range (report the exact refusal/error). 2) Put 5 in H1 and =H1*3 in H2, then run excel.goal_seek to set H2 to 30 by changing H1. 3) Try writing a European semicolon formula =SUM(B2;B5) into H5 (report exact error). 4) Call excel.evaluate with =SUM(B2:B5) on sheet \"Q1 '26 O'Brien\". Report exact results and any failures.",
      opts.timeoutSec,
      "EX-ADV-2: Spilled array + Goal Seek + Semicolon guard + Apostrophe evaluate",
    );

    // 3. Review card cherry-pick (uncheck 1 of 3 queued changes) + Stop button mid-stream
    pane(["new-chat", "excel", win], { allowFail: true });
    await sleep(400);
    pane(["mode", "excel", "Review", win]);
    await sleep(300);
    await askAndInspect(
      "excel",
      win,
      "Queue three separate writes on sheet 'Pivot': put 'One' in F1, 'Two' in F2, and 'Three' in F3.",
      opts.timeoutSec,
      "EX-ADV-3: Review card cherry-pick setup",
    );
    const revTree = JSON.parse(pane(["tree", "excel", win]).stdout);
    const checks = revTree.controls.filter((c) => c.role === "AXCheckBox");
    console.log(`  Review checkboxes found: ${checks.length}`);
    if (checks.length >= 2) {
      // Uncheck the first checkbox
      const firstLabel = checks[0].title || checks[0].description;
      pane(["click-control", "excel", firstLabel, win], { allowFail: true });
      await sleep(300);
      const afterUncheck = JSON.parse(pane(["tree", "excel", win]).stdout);
      const applyBtn = afterUncheck.controls.find((c) => /^Apply/i.test(c.title));
      console.log(`  After unchecking 1 checkbox -> Apply button: ${JSON.stringify(applyBtn?.title)}`);
      if (applyBtn) {
        pane(["press", "excel", applyBtn.title, win]);
        await sleep(1500);
        const afterApply = pane(["read", "excel", win]).stdout;
        console.log("  After cherry-pick Apply:", afterApply.split("\n").slice(-10).join(" | "));
      }
    }

    // 4. Stop button mid-stream + verify next turn doesn't break wire protocol
    pane(["new-chat", "excel", win], { allowFail: true });
    await sleep(400);
    pane(["mode", "excel", "Read", win]);
    await sleep(300);
    console.log("\n--- [excel] EX-ADV-4: Stop button mid-stream + follow-up turn ---");
    pane(["press", "excel", "Read", win], { allowFail: true });
    // Send a long prompt using ax ask directly (non-blocking), wait 1.8s, click Stop!
    spawnSync(PANE_SH, ["type", "excel", "Write a detailed 600-word essay explaining every financial formula pattern in Excel.", win], { encoding: "utf8" });
    pane(["press", "excel", "Send", win]);
    await sleep(1800);
    const stopRes = pane(["press", "excel", "Stop", win], { allowFail: true });
    console.log(`  Stop click: status=${stopRes.status} out=${stopRes.stdout} err=${stopRes.stderr}`);
    await sleep(1000);
    const followUp = pane(["ask", "excel", "Reply with exactly: RECOVERED_AFTER_STOP", win, "45"]).stdout;
    console.log("  Follow-up after Stop:", followUp.split("\n").slice(-10).join(" | "));
  } finally {
    if (!opts.keepDocs) {
      osascript(`tell application "Microsoft Excel" to repeat with i from (count of workbooks) to 1 by -1
        if name of workbook i is "${win}" then close workbook i saving no
      end repeat`);
    }
  }
}

async function runWordAdversarial(opts) {
  const win = pane(["new-doc", "word"]).stdout;
  console.log("Word scratch:", win);
  try {
    pane(["open", "word", win], { timeoutMs: 30_000 });
    await sleep(1000);
    if (pane(["read", "word", win]).stdout.includes("[Skip]")) {
      pane(["press", "word", "Skip", win], { allowFail: true });
      await sleep(400);
    }

    pane(["mode", "word", "Auto", win]);
    await sleep(300);

    // 1. Diagnose Word comments + footnotes + endnotes + TOC + fields + page setup + content controls
    await askAndInspect(
      "word",
      win,
      "Test these Word verbs one by one and report the EXACT result or EXACT error message for each: 1) word.append_paragraphs with ['Heading Alpha', 'Body beta with a typo here.']. 2) word.insert_comment with text 'Check beta' -> then word.list_comments -> then word.reply_comment -> then word.resolve_comment. 3) word.insert_toc. 4) word.insert_field (field: 'date', location: 'end'). 5) word.add_footnote on paragraph 1. 6) word.add_endnote on paragraph 1. 7) word.set_page_setup orientation landscape. 8) word.insert_content_control tag='client' title='Client' text='Acme' then word.fill_content_controls setting client='Contoso'.",
      opts.timeoutSec,
      "WD-ADV-1: Comments + TOC + Fields + Footnote/Endnote + PageSetup + ContentControls",
    );

    // 2. Style bleeding + List preservation + Table merge/column + Redline diff
    pane(["new-chat", "word", win], { allowFail: true });
    await sleep(400);
    pane(["mode", "word", "Auto", win]);
    await sleep(300);
    await askAndInspect(
      "word",
      win,
      "Test these Word formatting edge cases and report EXACT results/errors: 1) word.insert_heading text='Attendees' level=2, then word.insert_ooxml bare fragment '<w:p><w:r><w:t>Ada Lovelace</w:t></w:r></w:p>' at end, then read paragraphs to check if 'Ada Lovelace' stayed Normal style or bled into Heading 2. 2) word.insert_list items=['Item 1', 'Item 2'] style='number', then word.replace_paragraph on 'Item 2' to 'Item 2 edited', then read back to check if list style was preserved. 3) word.insert_table 2x2 [['A','B'],['C','D']], then word.add_table_column, then word.merge_table_cells top_row=0 left_col=0 bottom_row=0 right_col=1. 4) word.apply_redline_diff on the first paragraph changing 'Alpha' to 'Omega'.",
      opts.timeoutSec,
      "WD-ADV-2: Style bleed + List preservation + Table merge/col + Redline diff",
    );

    // 3. Test Review + 1-click Undo / Undo all on Word
    pane(["new-chat", "word", win], { allowFail: true });
    await sleep(400);
    pane(["mode", "word", "Review", win]);
    await sleep(300);
    await askAndInspect(
      "word",
      win,
      "Replace paragraph 0 text with 'Replaced Title' using word.replace_paragraph.",
      opts.timeoutSec,
      "WD-ADV-3: Review + Apply + Undo + Redo",
    );
    const applyRes = pane(["press", "word", "Apply", win], { allowFail: true });
    await sleep(1500);
    const afterApply = pane(["read", "word", win]).stdout;
    console.log("  After Apply:", afterApply.split("\n").slice(-12).join(" | "));
    if (afterApply.includes("[Undo]")) {
      pane(["press", "word", "Undo", win], { allowFail: true });
      await sleep(1000);
      const afterUndo = pane(["read", "word", win]).stdout;
      console.log("  After Undo (expect [Redo]):", afterUndo.split("\n").slice(-10).join(" | "));
      if (afterUndo.includes("[Redo]")) {
        pane(["press", "word", "Redo", win], { allowFail: true });
        await sleep(1000);
        console.log("  Redo pressed cleanly!");
      }
    }
  } finally {
    if (!opts.keepDocs) {
      osascript(`tell application "Microsoft Word" to repeat with i from (count of documents) to 1 by -1
        if name of document i is "${win}" then close document i saving no
      end repeat`);
    }
  }
}

async function runPptAdversarial(opts) {
  if (opts.screenshotDir) mkdirSync(opts.screenshotDir, { recursive: true });
  const win = pane(["new-doc", "powerpoint"]).stdout;
  console.log("PowerPoint scratch:", win);
  try {
    pane(["open", "powerpoint", win], { timeoutMs: 30_000 });
    await sleep(1000);
    if (pane(["read", "powerpoint", win]).stdout.includes("[Skip]")) {
      pane(["press", "powerpoint", "Skip", win], { allowFail: true });
      await sleep(400);
    }

    pane(["mode", "powerpoint", "Auto", win]);
    await sleep(300);

    // 1. Visual deck + tricky layout/API verbs + screenshots for visual inspection!
    await askAndInspect(
      "powerpoint",
      win,
      "Test ALL of these PowerPoint verbs and report the EXACT result or EXACT error for each: 1) On Slide 1: set Title 1 text to 'Executive Overview', set slide background #0B2545, add a callout card (ppt.add_callout_card stat='+24%' label='YoY Growth' left=60 top=220 width=260 height=160). 2) Add Slide 2 (Blank) with ppt.add_card_grid of 3 cards (Speed / Fast execution, Privacy / Zero cloud leaks, Control / Review every diff). 3) Add Slide 3 (Blank) with ppt.add_process_flow of 4 steps (Measure, Analyze, Improve, Control). 4) Add Slide 4 (Blank) with ppt.add_timeline of 3 milestones (Q1 Seed, Q2 Launch, Q3 Scale). 5) Add Slide 5 (Blank) with a styled table (ppt.add_table 3x2 header_fill='#0B2545' band_fill='#E8EEF6') AND ppt.format_table_cell (row=1 col=1 fill='#C00000' bold=true) AND a column chart (ppt.add_chart). 6) Call ppt.set_notes on Slide 1 and ppt.read_notes on Slide 1, and ppt.export_rehearsal_script.",
      opts.timeoutSec,
      "PPT-ADV-1: Full visual suite + table cell formatting + notes + rehearsal script",
    );

    if (opts.screenshotDir) {
      // Navigate through slides 1..5 via AppleScript and screenshot each!
      for (let s = 1; s <= 5; s++) {
        osascript(`tell application "Microsoft PowerPoint"
          activate
          try
            go to slide (view of active window) number ${s}
          end try
        end tell`);
        await sleep(700);
        const shot = join(opts.screenshotDir, `ppt-slide-${s}.png`);
        const res = pane(["screenshot", "powerpoint", shot, win], { allowFail: true });
        console.log(`  Screenshot slide ${s}: ${res.stdout || res.stderr}`);
      }
    }

    // 2. Overlap guard, contrast guard, align_shapes, match_size, normalize_typography, apply_layout, hide_slide, set_shape_style
    pane(["new-chat", "powerpoint", win], { allowFail: true });
    await sleep(400);
    pane(["mode", "powerpoint", "Auto", win]);
    await sleep(300);
    await askAndInspect(
      "powerpoint",
      win,
      "Test these PowerPoint edge verbs and report EXACT results/warnings/errors: 1) Call ppt.apply_layout on slide 1 (index 0) with layout 'Title Only'. 2) Call ppt.hide_slide on slide 4 (index 3) hidden=true then hidden=false. 3) Call ppt.align_shapes on slide 2 (index 1) and ppt.match_size on two cards. 4) Call ppt.normalize_typography on the deck. 5) Call ppt.set_shape_style on a shape on slide 1. 6) Deliberately format Title 1 on slide 1 with color '#0B2545' (same dark blue as slide background!) and report whether llm-office returned a contrast warning.",
      opts.timeoutSec,
      "PPT-ADV-2: apply_layout + hide_slide + align/match_size + normalize_typography + contrast guard",
    );
  } finally {
    if (!opts.keepDocs) {
      osascript(`tell application "Microsoft PowerPoint" to repeat with i from (count of presentations) to 1 by -1
        if name of presentation i is "${win}" then close presentation i saving no
      end repeat`);
    }
  }
}

async function main() {
  const opts = parseArgs(process.argv.slice(2));
  if (opts.host === "excel") await runExcelAdversarial(opts);
  else if (opts.host === "word") await runWordAdversarial(opts);
  else if (opts.host === "powerpoint" || opts.host === "ppt") await runPptAdversarial(opts);
  else {
    console.error("unknown --host (use excel, word, or powerpoint)");
    process.exit(1);
  }
}

main().catch((err) => {
  console.error("fatal:", err);
  process.exit(1);
});
