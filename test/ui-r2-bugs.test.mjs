// Comprehensive R2 verification suite for UI-01..UI-34 and live AX aria-pressed.
// Runs each pane scenario in an isolated child process with an in-process mocked fetch
// (zero TCP sockets, zero local server binds), contributing directly to V8 coverage of src/ui/app.js.

import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { readFileSync } from "node:fs";
import test from "node:test";
import { fileURLToPath } from "node:url";

import { openPage, pressKey, setChecked, settled, startPane, textOf, typeInto, waitFor } from "../support/pane/harness.mjs";

const SELF = fileURLToPath(import.meta.url);
const SCENARIO = process.env.UI_R2_SCENARIO || "";

// ───────────────────────────────────────────────────── in-process SSE fetch helper

function sseResponse(frames, status = 200) {
  const payload = frames.map((f) => `data: ${typeof f === "string" ? f : JSON.stringify(f)}\n\n`).join("");
  const encoder = new TextEncoder();
  const stream = new ReadableStream({
    start(controller) {
      controller.enqueue(encoder.encode(payload));
      controller.close();
    },
  });
  return new Response(stream, { status, headers: { "content-type": "text/event-stream" } });
}

function jsonResponse(body, status = 200) {
  return new Response(JSON.stringify(body), { status, headers: { "content-type": "application/json" } });
}

function chunk(delta, finish_reason = null) {
  return { id: "c", object: "chat.completion.chunk", choices: [{ index: 0, delta, finish_reason }] };
}

function textF(content, finish_reason = null) {
  return chunk({ content }, finish_reason);
}

function thinkF(reasoning_content) {
  return chunk({ reasoning_content }, null);
}

function toolF(index, { id, name, args }) {
  return chunk({ tool_calls: [{ index, id, type: "function", function: { name, arguments: args } }] }, null);
}

function makeExcelGlobal(opts = {}) {
  const sheets = opts.sheets ?? ["Sheet1", "Sheet2"];
  let failReadOnce = opts.failReadOnce ?? false;
  let failSelect = opts.failSelect ?? false;
  let selectionValues = opts.selectionValues ?? [["Header", "Val"], ["A", 10]];
  let selectionFormulas = opts.selectionFormulas ?? [["Header", "Val"], ["A", "=SUM(B2:B2)"]];
  let selectionAddr = opts.selectionAddr ?? "Sheet1!A1:B2";
  let failWrite = false;
  let failRun = false;

  const makeRange = (addr, values = selectionValues, formulas = selectionFormulas) => ({
    address: addr,
    values,
    formulas,
    rowCount: Array.isArray(values) ? values.length : 0,
    columnCount: Array.isArray(values?.[0]) ? values[0].length : 0,
    rowIndex: 0,
    columnIndex: 0,
    isNullObject: false,
    numberFormat: (values ?? []).map((r) => (Array.isArray(r) ? r.map(() => "General") : ["General"])),
    format: { font: {}, fill: {}, borders: { getItem: () => ({}) }, autofitColumns() {}, autofitRows() {} },
    load() {},
    clear() {},
    select() {
      if (failSelect) throw new Error("navigate failed");
    },
    getIntersectionOrNullObject: () => ({ isNullObject: true, address: "", load() {} }),
    getResizedRange: () => makeRange(addr, values, formulas),
    getImage: () => ({ value: "iVBORw0KGgo=" }),
  });

  const makeSheet = (name) => ({
    name,
    id: `ws_${name}`,
    visibility: "Visible",
    tabColor: null,
    tables: { items: [], load() {}, add: () => ({ name: "T1", load() {} }) },
    charts: { items: [], load() {} },
    names: { items: [], load() {} },
    pivotTables: { items: [], load() {} },
    load() {},
    activate() {},
    delete() {},
    getUsedRangeOrNullObject: () => makeRange(`${name}!A1:B2`),
    getRange: (addr) => {
      if (failReadOnce) {
        failReadOnce = false;
        throw new Error("sheet missing for read");
      }
      if (failWrite) throw new Error("write boom");
      return makeRange(`${name}!${addr || "A1"}`);
    },
    getRangeByIndexes: () => makeRange(`${name}!A1:B2`),
  });

  const ctrl = {
    sheets,
    setFailReadOnce: (v) => { failReadOnce = v; },
    setFailSelect: (v) => { failSelect = v; },
    setFailWrite: (v) => { failWrite = v; },
    setFailRun: (v) => { failRun = v; },
    setSelection: ({ addr, values, formulas }) => {
      if (addr !== undefined) selectionAddr = addr;
      if (values !== undefined) selectionValues = values;
      if (formulas !== undefined) selectionFormulas = formulas;
    },
    Excel: {
      CalculationMode: { automatic: "Automatic", manual: "Manual" },
      run: async (cb) => {
        if (failRun) throw new Error("excel run failed");
        const ctx = {
          workbook: {
            name: "Book.xlsx",
            application: { calculationMode: "Automatic", cultureInfo: { name: "en-US", numberFormat: { numberDecimalSeparator: "." } }, load() {} },
            names: { items: [], load() {} },
            tables: { items: [], load() {} },
            getSelectedRange: () => makeRange(selectionAddr, selectionValues, selectionFormulas),
            worksheets: {
              get items() { return ctrl.sheets.map(makeSheet); },
              load() {},
              getActiveWorksheet: () => makeSheet(ctrl.sheets[0]),
              getItem: (name) => {
                if (!ctrl.sheets.includes(name)) throw new Error(`missing sheet ${name}`);
                return makeSheet(name);
              },
              getItemOrNullObject: (name) =>
                ctrl.sheets.includes(name) ? { ...makeSheet(name), isNullObject: false } : { isNullObject: true, name, load() {} },
              add: (name) => {
                const next = name || `Sheet${ctrl.sheets.length + 1}`;
                if (!ctrl.sheets.includes(next)) ctrl.sheets.push(next);
                return makeSheet(next);
              },
            },
            load() {},
          },
          sync: async () => {},
        };
        return cb(ctx);
      },
    },
  };
  return ctrl;
}

// ───────────────────────────────────────────────────── Scenario 1: review-and-modes

async function runReviewAndModes() {
  const realSetInterval = globalThis.setInterval;
  const intervals = [];
  globalThis.setInterval = (fn, ms, ...rest) => {
    const id = realSetInterval(fn, ms, ...rest);
    intervals.push({ fn, ms, id });
    return id;
  };

  const ctrl = makeExcelGlobal({ failReadOnce: true, failSelect: true });
  globalThis.Excel = ctrl.Excel;

  let modeCase = "bulk22";
  let releaseHold = null;
  let activeLabel = null;

  globalThis.fetch = async (url, init) => {
    const body = init?.body ? JSON.parse(init.body) : {};
    const last = body.messages?.at(-1);
    if (modeCase === "held") {
      await new Promise((r) => { releaseHold = r; });
      return sseResponse([textF("After held stream.", "stop"), "[DONE]"]);
    }
    if (last?.role === "tool") {
      return sseResponse([textF("Queued for review.", "stop"), "[DONE]"]);
    }
    if (modeCase === "bulk22") {
      const calls = [];
      for (let i = 0; i < 21; i += 1) {
        calls.push(toolF(i, { id: `b_${i}`, name: "excel.write_range", args: JSON.stringify({ address: `A${i + 1}`, values: [[i]] }) }));
      }
      // Put destructive item LAST so UI-01 must sort it FIRST!
      calls.push(toolF(21, { id: "b_dest", name: "excel.delete_sheet", args: JSON.stringify({ sheet: "Sheet2" }) }));
      return sseResponse([...calls, textF("", "tool_calls"), "[DONE]"]);
    }
    if (modeCase === "partial-stale") {
      return sseResponse([
        toolF(0, { id: "ps_ok", name: "excel.write_range", args: JSON.stringify({ sheet: "Sheet1", address: "A1", values: [[1]] }) }),
        toolF(1, { id: "ps_stale", name: "excel.write_range", args: JSON.stringify({ sheet: "NoSuchSheet", address: "A1", values: [[2]] }) }),
        textF("", "tool_calls"),
        "[DONE]",
      ]);
    }
    if (modeCase === "plan-and-write") {
      if (last?.role === "tool") {
        return sseResponse([textF("Planned and done.", "stop"), "[DONE]"]);
      }
      return sseResponse([
        toolF(0, {
          id: "pl_1",
          name: "meta.plan",
          args: JSON.stringify({
            steps: [
              { what: "Read A1", verb: "excel.read_range", where: "Sheet1!A1" },
              { what: "Update A1", verb: "excel.write_range", where: "Sheet1!A1" },
              { what: "Format A1", verb: "excel.format_range", where: "Sheet1!A1" },
            ],
          }),
        }),
        textF("", "tool_calls"),
        "[DONE]",
      ]);
    }
    if (modeCase === "yolo-apply") {
      return sseResponse([
        toolF(0, { id: "ya_1", name: "excel.write_range", args: JSON.stringify({ sheet: "Sheet1", address: "B2", values: [[99]] }) }),
        textF("", "tool_calls"),
        "[DONE]",
      ]);
    }
    return sseResponse([textF("Plain reply.", "stop"), "[DONE]"]);
  };

  const page = openPage({
    settings: {
      baseUrl: "https://llm.local/v1",
      model: "test-model",
      authKind: "none",
      toolsEnabled: true,
      allowWrites: true,
      labelPolicy: { threshold: "confidential", unknownIsRestricted: false },
    },
    Office: {
      context: {
        host: "excel",
        document: {},
        requirements: { isSetSupported: () => true },
        sensitivityLabels: {
          getAsync(cb) {
            cb({ status: "succeeded", value: activeLabel });
          },
        },
      },
      onReady: (cb) => cb({ host: "excel" }),
    },
    location: { href: "https://pane.local/taskpane.html" },
  });
  const { document } = page;
  await startPane(document);

  const app = () => document.getElementById("app");
  const seg = (label) => document.querySelectorAll(".seg-btn").find((b) => b.textContent.startsWith(label));

  // A1: aria-pressed on mode bar segments
  assert.equal(seg("Review").getAttribute("aria-pressed"), "true");
  assert.equal(seg("Read").getAttribute("aria-pressed"), "false");

  // UI-06: unsent composer draft persists across view switches (Chat -> Settings -> Chat)
  typeInto(document.getElementById("input"), "unsent draft text");
  document.querySelectorAll(".topbar-actions .icon-button").find((b) => b.textContent === "⚙").click();
  assert.equal(app().dataset.view, "settings");
  document.querySelectorAll("button").find((b) => b.textContent === "Cancel").click();
  assert.equal(app().dataset.view, "chat");
  assert.equal(document.getElementById("input").value, "unsent draft text");

  // UI-01 + UI-05 + UI-26: 22 queued changes -> destructive surfaced FIRST, expand shows all 22, scroll preserved, cite navigate failure marked
  typeInto(document.getElementById("input"), "queue 22 changes");
  pressKey(document.getElementById("input"), "Enter");
  await settled(document);
  await waitFor(() => document.getElementById("review-card"), "bulk review card");

  const itemsBefore = document.querySelectorAll("#review-card .review-item");
  assert.equal(itemsBefore.length, 20, "initially capped at 20");
  assert.match(textOf(itemsBefore[0]), /destructive/i, "UI-01: destructive item surfaced first");

  // UI-05: failed read_range still produced diff preview with before: null
  assert.ok(document.querySelectorAll("#review-card .diff-preview").length >= 15, "UI-05: >8 diffs prefetched including null-before fallback");

  // UI-26: cite click with failing navigate marks button without throwing
  const citeBtn = document.querySelectorAll("#review-card button.cite")[0];
  assert.ok(citeBtn, "UI-26: activeSheet populated anchor even when args.sheet omitted");
  citeBtn.click();
  await waitFor(() => citeBtn.classList.contains("nav-failed"), "UI-26: failed navigate surfaces subtle feedback");
  ctrl.setFailSelect(false);

  // UI-06: preserveScroll on review expand & checkbox toggle
  document.getElementById("transcript").scrollTop = 77;
  document.getElementById("review-expand-btn").click();
  assert.equal(document.querySelectorAll("#review-card .review-item").length, 22, "UI-01: expand shows all 22");
  assert.equal(document.getElementById("transcript").scrollTop, 77, "UI-06: scrollTop preserved on expand");

  // UI-02: switching to Read disables Apply & Apply all; forcing click triggers read-only guard
  seg("Read").click();
  assert.equal(seg("Read").getAttribute("aria-pressed"), "true");
  assert.equal(document.getElementById("apply-all-btn").disabled, true, "UI-02: Apply all disabled in Read mode");
  assert.match(document.getElementById("apply-all-btn").title, /Read mode/);
  const applyAll = document.getElementById("apply-all-btn");
  applyAll.disabled = false;
  applyAll.click();
  await waitFor(() => /cannot be applied in Read-only mode/i.test(textOf(app())), "UI-02: applyPending read-only guard");

  // Back to Review -> apply 1 non-destructive item (partial apply refreshes beforeCache per UI-05)
  seg("Review").click();
  const singleBtns = () => document.querySelectorAll("#review-card .review-item button").filter((b) => b.textContent === "Apply");
  singleBtns()[1].click();
  await settled(document);
  await waitFor(() => /Applied 1 change/.test(textOf(app())), "partial apply succeeded");

  // UI-04: starting a new turn removes stale #review-card DOM; while streaming, applyPending is guarded
  modeCase = "held";
  typeInto(document.getElementById("input"), "start held turn");
  pressKey(document.getElementById("input"), "Enter");
  await waitFor(() => releaseHold !== null, "held fetch started");
  assert.equal(document.getElementById("review-card"), null, "UI-04: stale #review-card removed on new turn");
  releaseHold();
  releaseHold = null;
  await settled(document);

  // UI-03: partial stale preflight (1 valid + 1 stale) warns & returns WITHOUT applying the valid item
  modeCase = "partial-stale";
  typeInto(document.getElementById("input"), "queue partial stale");
  pressKey(document.getElementById("input"), "Enter");
  await settled(document);
  await waitFor(() => document.getElementById("review-card"), "partial-stale review card");
  document.getElementById("apply-all-btn").click();
  await waitFor(
    () => /no longer applies|missing/i.test(textOf(app())) && document.querySelectorAll("#review-card .review-item").length === 1,
    "UI-03: partial stale warning and remaining valid item awaits confirmation",
  );
  assert.equal(document.querySelectorAll("#review-card .review-item").length, 1, "UI-03: remaining valid item awaits confirmation");
  document.querySelectorAll("#review-card button").find((b) => b.textContent === "Discard").click();

  // UI-11: YOLO expiry during streaming updates mode bar in-place without clobbering live bubble!
  seg("Auto").click();
  assert.equal(seg("Auto").getAttribute("aria-pressed"), "true");
  modeCase = "held";
  typeInto(document.getElementById("input"), "stream while yolo expires");
  pressKey(document.getElementById("input"), "Enter");
  await waitFor(() => releaseHold !== null, "held stream in yolo");
  const yoloTicker = intervals.find((x) => x.ms === 5000);
  const realNow = Date.now;
  Date.now = () => realNow() + 60 * 60 * 1000;
  yoloTicker.fn();
  Date.now = realNow;
  assert.equal(seg("Review").getAttribute("aria-pressed"), "true", "UI-11: mode bar refreshed in-place to Review during streaming");
  assert.ok(document.querySelector(".msg.assistant.streaming"), "UI-11: live streaming bubble was NOT clobbered");
  releaseHold();
  releaseHold = null;
  await settled(document);

  // UI-12: confidential label disables Auto/Append in mode bar AND forces meta.plan into Review wait gate (runnerMode)
  activeLabel = { id: "c1", name: "Confidential", tooltip: "" };
  ctrl.sheets.push("TriggerHints");
  modeCase = "plain";
  typeInto(document.getElementById("input"), "refresh label");
  pressKey(document.getElementById("input"), "Enter");
  await settled(document);
  await waitFor(() => seg("Auto").disabled === true, "UI-12: Auto disabled on Confidential label");
  assert.equal(seg("Append").disabled, true, "UI-12: Append disabled on Confidential label");

  // Force into Auto to test runnerMode passed to planGate (must wait with Run it button instead of Auto grace!)
  seg("Auto").disabled = false;
  seg("Auto").click();
  modeCase = "plan-and-write";
  typeInto(document.getElementById("input"), "plan while confidential");
  pressKey(document.getElementById("input"), "Enter");
  await waitFor(() => document.getElementById("plan-run-btn"), "UI-12: planGate used runnerMode=review and waited for Run it");
  document.getElementById("plan-run-btn").click();
  await settled(document);

  for (const it of intervals) clearInterval(it.id);
}

// ───────────────────────────────────────────────────── Scenario 2: undo-redo-rewind-chat

async function runUndoRedoRewindChat() {
  const ctrl = makeExcelGlobal();
  globalThis.Excel = ctrl.Excel;

  let turnMode = "write1";
  let retryRound = 0;
  let holdSnapshot = null;

  globalThis.fetch = async (url, init) => {
    const body = init?.body ? JSON.parse(init.body) : {};
    const last = body.messages?.at(-1);
    if (turnMode === "write1") {
      if (last?.role === "tool") return sseResponse([textF("Wrote A1.", "stop"), "[DONE]"]);
      return sseResponse([
        toolF(0, { id: "u1", name: "excel.write_range", args: JSON.stringify({ sheet: "Sheet1", address: "A1", values: [["one"]] }) }),
        textF("", "tool_calls"),
        "[DONE]",
      ]);
    }
    if (turnMode === "write2") {
      if (last?.role === "tool") return sseResponse([textF("Wrote A2.", "stop"), "[DONE]"]);
      return sseResponse([
        toolF(0, { id: "u2", name: "excel.write_range", args: JSON.stringify({ sheet: "Sheet1", address: "A2", values: [["two"]] }) }),
        textF("", "tool_calls"),
        "[DONE]",
      ]);
    }
    if (turnMode === "fail401") {
      return jsonResponse({ error: { message: "bad key" } }, 401);
    }
    if (turnMode === "multi-round-retry") {
      if (last?.role === "tool") {
        retryRound += 1;
        if (retryRound === 1) {
          return jsonResponse({ error: { message: "upstream busy" } }, 503);
        }
        return sseResponse([thinkF("Round two thought."), textF("Round two answer.", "stop"), "[DONE]"]);
      }
      return sseResponse([
        thinkF("Round one thought."),
        textF("Round one intro."),
        toolF(0, { id: "mr1", name: "excel.read_range", args: JSON.stringify({ sheet: "Sheet1", address: "A1" }) }),
        textF("", "tool_calls"),
        "[DONE]",
      ]);
    }
    if (turnMode === "abort-before-output") {
      return new Promise((_resolve, reject) => {
        init.signal?.addEventListener("abort", () => reject(new DOMException("aborted", "AbortError")));
      });
    }
    return sseResponse([textF("Read-only answer.", "stop"), "[DONE]"]);
  };

  const page = openPage({
    settings: {
      baseUrl: "https://llm.local/v1",
      model: "test-model",
      authKind: "none",
      toolsEnabled: true,
      allowWrites: true,
    },
    Office: {
      context: { host: "excel", document: {}, requirements: { isSetSupported: () => true } },
      onReady: (cb) => cb({ host: "excel" }),
    },
    location: { href: "https://pane.local/taskpane.html" },
  });
  const { document } = page;
  await startPane(document);

  const app = () => document.getElementById("app");
  const seg = (label) => document.querySelectorAll(".seg-btn").find((b) => b.textContent.startsWith(label));

  seg("Auto").click();

  // Apply 2 reversible edits
  turnMode = "write1";
  typeInto(document.getElementById("input"), "write edit 1");
  pressKey(document.getElementById("input"), "Enter");
  await settled(document);

  turnMode = "write2";
  typeInto(document.getElementById("input"), "write edit 2");
  pressKey(document.getElementById("input"), "Enter");
  await settled(document);

  // UI-09: two pure read turns should NOT duplicate restore points!
  turnMode = "read";
  typeInto(document.getElementById("input"), "read 1");
  pressKey(document.getElementById("input"), "Enter");
  await settled(document);
  typeInto(document.getElementById("input"), "read 2");
  pressKey(document.getElementById("input"), "Enter");
  await settled(document);

  document.querySelector(".timeline-toggle").click();
  await waitFor(() => document.getElementById("timeline-drawer"), "timeline drawer");
  const rpCount = document.querySelectorAll("#timeline-drawer .timeline-row button").filter((b) => b.textContent === "Restore").length;
  assert.ok(rpCount <= 3, `UI-09: deduplicated restore points (got ${rpCount})`);

  // UI-08: Undo both edits -> Redo must pick the OLDEST reverted edit ("A1", not "A2")!
  const undoBtn = () => document.querySelectorAll("#undo-bar button").find((b) => b.textContent === "Undo");
  undoBtn().click();
  await waitFor(() => /1 applied/.test(textOf(document.getElementById("undo-bar"))), "first undo");
  undoBtn().click();
  await waitFor(() => /2 undone/.test(textOf(document.getElementById("undo-bar"))), "second undo");

  document.querySelectorAll("#undo-bar button").find((b) => b.textContent === "Redo").click();
  await waitFor(() => /Redid/.test(textOf(app())), "redo oldest");
  assert.match(textOf(app()), /Redid “.*A1/i, "UI-08: Redo re-applied oldest reverted change (A1) first");

  // UI-09: Rewind truncates state.transcript (removes post-checkpoint messages!)
  if (!document.getElementById("timeline-drawer")) document.querySelector(".timeline-toggle").click();
  await waitFor(() => document.getElementById("timeline-drawer"), "drawer open for rewind");
  document.querySelectorAll("#timeline-drawer .timeline-row button").find((b) => b.textContent === "Restore").click();
  await settled(document);
  await waitFor(() => /Rewound|Already at that point/i.test(textOf(app())), "rewind completed");
  assert.doesNotMatch(textOf(document.getElementById("transcript")), /read 2/, "UI-09: transcript truncated on rewind");

  // UI-14: multi-round thinking separator + retry preserving round 1 text & thinking
  turnMode = "multi-round-retry";
  typeInto(document.getElementById("input"), "multi round");
  pressKey(document.getElementById("input"), "Enter");
  await settled(document);
  await waitFor(() => /Round two answer/.test(textOf(app())), "round 2 finished after retry");
  assert.match(textOf(app()), /Round one intro/, "UI-14: retry on round 2 preserved round 1 text");
  assert.match(textOf(app()), /Round one thought/, "UI-14: round 1 thinking preserved");
  assert.match(textOf(app()), /Round two thought/, "UI-14: round 2 thinking appended");

  // UI-13 + UI-16: failed turn renders .msg.assistant.failed with .error/.hint, omits handoffs, keeps Retry without clobbering draft!
  turnMode = "fail401";
  typeInto(document.getElementById("input"), "trigger failure");
  pressKey(document.getElementById("input"), "Enter");
  await settled(document);
  const failedBubble = document.querySelector(".msg.assistant.failed");
  assert.ok(failedBubble, "UI-13: failed entry renders .msg.assistant.failed");
  assert.ok(failedBubble.querySelector(".error .hint"), "UI-13: failed entry renders .error and .hint");
  assert.equal(failedBubble.querySelectorAll(".msg-action.handoff").length, 0, "UI-13: handoff buttons omitted on failed entry");

  // Put unsent text in composer, click Retry on failed turn -> unsent text preserved & failed turn replaced!
  typeInto(document.getElementById("input"), "keep my draft");
  turnMode = "read";
  failedBubble.querySelectorAll(".msg-action").find((b) => b.textContent === "Retry").click();
  await settled(document);
  await waitFor(() => /Read-only answer/.test(textOf(app())), "retry succeeded");
  assert.equal(document.getElementById("input").value, "keep my draft", "UI-16: Retry did not overwrite composer draft");
  assert.equal(document.querySelector(".msg.assistant.failed"), null, "UI-16: retried failed turn was trimmed cleanly");

  // UI-17: Copy & Handoff blocked clipboard shows "Copy blocked" and resets cleanly to target.label
  Object.defineProperty(globalThis, "navigator", { value: {}, configurable: true });
  document.execCommand = () => false;
  const lastAssistant = document.querySelectorAll(".msg.assistant").at(-1);
  const copyBtn = lastAssistant.querySelectorAll(".msg-action").find((b) => b.textContent === "Copy");
  const handoffBtn = lastAssistant.querySelectorAll(".msg-action.handoff")[0];
  copyBtn.click();
  await waitFor(() => copyBtn.textContent === "Copy blocked", "UI-17: Copy shows Copy blocked");
  handoffBtn.click();
  await waitFor(() => handoffBtn.textContent === "Copy blocked", "UI-17: Handoff shows Copy blocked");

  // UI-15: abort before any assistant output records (stopped) cleanly
  turnMode = "abort-before-output";
  typeInto(document.getElementById("input"), "abort immediately");
  pressKey(document.getElementById("input"), "Enter");
  await waitFor(() => document.getElementById("stop")?.hidden === false, "streaming started");
  document.getElementById("stop").click();
  await settled(document);
  assert.match(textOf(app()), /\(stopped\)/, "UI-15: stopped recorded");

  // UI-10: New Chat resets promptHistory, historyCursor, draft, ghost
  document.querySelectorAll(".topbar-actions .icon-button").find((b) => b.textContent === "+").click();
  assert.equal(document.getElementById("input").value, "", "UI-10: draft cleared on newChat");
  pressKey(document.getElementById("input"), "ArrowUp");
  assert.equal(document.getElementById("input").value, "", "UI-10: promptHistory reset on newChat");
  void holdSnapshot;
}

// ───────────────────────────────────────────────────── Scenario 3: composer-vision-word-ppt

async function runComposerVisionWordPpt() {
  // Part A: Word host — UI-19 (track-pill aria-pressed) + UI-23 (empty selection feedback & null explainRequest)
  {
    const realSetTimeout = globalThis.setTimeout;
    const timers = [];
    globalThis.setTimeout = (fn, ms, ...rest) => {
      if (ms === 1400) timers.push(fn);
      return realSetTimeout(fn, ms, ...rest);
    };
    globalThis.Word = {
      run: async (cb) =>
        cb({
          document: {
            body: { text: "", paragraphs: { items: [], load() {} }, tables: { items: [], load() {} }, load() {} },
            getSelection: () => ({ text: "", paragraphs: { items: [], load() {} }, load() {} }),
            comments: { items: [], load() {} },
            load() {},
          },
          sync: async () => {},
        }),
    };
    const page = openPage({
      settings: { baseUrl: "https://llm.local/v1", model: "vision-m", authKind: "none", toolsEnabled: true, allowWrites: true },
      Office: {
        context: { host: "word", document: {}, requirements: { isSetSupported: () => true } },
        onReady: (cb) => cb({ host: "word" }),
      },
      location: { href: "https://pane.local/taskpane.html" },
    });
    const { document } = page;
    await startPane(document);
    const track = document.querySelector(".track-pill");
    assert.ok(track, "Word track pill rendered");
    assert.equal(track.getAttribute("aria-pressed"), "false", "A1: track-pill aria-pressed false");
    track.click();
    assert.equal(document.querySelector(".track-pill").getAttribute("aria-pressed"), "true", "A1: track-pill aria-pressed true after toggle");

    // UI-23: useSelection on empty Word selection shows brief "No selection" feedback & resets after timer
    const selBtn = document.getElementById("use-selection");
    selBtn.click();
    await waitFor(() => selBtn.textContent === "No selection", "UI-23: empty Word selection feedback");
    for (const fn of timers.splice(0)) fn();
    assert.equal(selBtn.textContent, "Selection", "UI-23: selection button label reset");

    // UI-23: explainCurrentSelection returns cleanly when explainRequest returns null
    const explainBtn = document.getElementById("explain-selection");
    explainBtn.disabled = false;
    explainBtn.click();
    assert.equal(document.getElementById("input").value, "", "UI-23: null explainRequest did not populate composer");
  }
}

async function runPptAndExcelComposer() {
  // Excel host with 12 skills, visionMode: "auto", lazy /models fetch, lazy @mentions, attachments, ghost text
  globalThis.__LLM_OFFICE_SKILLS__ = Array.from({ length: 12 }, (_, i) => ({
    name: `excel-skill-${i + 1}`,
    description: `Skill description ${i + 1}`,
    hosts: ["excel"],
    body: `Do skill ${i + 1}`,
  }));

  const ctrl = makeExcelGlobal({
    selectionAddr: "Sheet1!B2",
    selectionValues: [[100]],
    selectionFormulas: [["=SUM(A1:A10)"]],
  });
  globalThis.Excel = ctrl.Excel;

  let modelsCalled = 0;
  let chatCalls = 0;
  let failNextChat = false;
  let lastBody = null;

  globalThis.fetch = async (url, init) => {
    if (String(url).endsWith("/models")) {
      modelsCalled += 1;
      return jsonResponse({ data: [{ id: "non-vision-model", capabilities: { vision: false } }, { id: "vision-model", vision: true }] });
    }
    chatCalls += 1;
    lastBody = init?.body ? JSON.parse(init.body) : {};
    if (failNextChat) {
      failNextChat = false;
      return jsonResponse({ error: { message: "boom" } }, 500);
    }
    return sseResponse([textF("Inspected.", "stop"), "[DONE]"]);
  };

  const page = openPage({
    settings: {
      baseUrl: "https://llm.local/v1",
      model: "vision-model",
      authKind: "none",
      toolsEnabled: true,
      allowWrites: true,
      visionMode: "auto",
    },
    Office: {
      context: { host: "excel", document: {}, requirements: { isSetSupported: () => true } },
      onReady: (cb) => cb({ host: "excel" }),
    },
    location: { href: "https://pane.local/taskpane.html" },
  });
  const { document } = page;
  await startPane(document);

  const app = () => document.getElementById("app");
  const input = () => document.getElementById("input");

  // UI-20: lazy /models fetch resolved vision capability in "auto" mode and rendered Look button
  await waitFor(() => modelsCalled >= 1 && Boolean(document.getElementById("look-selection")), "UI-20: auto visionMode lazily fetched /models and enabled Look");

  // UI-22: facts.selection populated for insightsFor -> formula insight chip rendered!
  await waitFor(() => /Explain the formula in B2/i.test(textOf(app())), "UI-22: formula insight chip surfaced from liveSelection");

  // UI-24: toggleSlashPalette has NO 10-item cap (shows all 12 skills!), and preserves existing text on accept
  typeInto(input(), "extra user context");
  document.getElementById("skills-btn").click();
  await waitFor(() => document.getElementById("popup-menu")?.hidden === false, "slash palette opened");
  assert.ok(document.querySelectorAll("#popup-menu .popup-item").length >= 12, "UI-24: >10 skills shown without cap");
  let scrolled = false;
  const activeItem = document.querySelector("#popup-menu .popup-item.active");
  const btnProto = Object.getPrototypeOf(activeItem);
  btnProto.scrollIntoView = () => { scrolled = true; };
  pressKey(input(), "ArrowDown");
  delete btnProto.scrollIntoView;
  assert.equal(scrolled, true, "UI-24: active popup item scrolled into view");
  document.querySelector("#popup-menu .popup-item.active").dispatchEvent({ type: "mousedown", preventDefault() {} });
  assert.match(input().value, /extra user context/, "UI-24: palette selection preserved existing composer text");

  // UI-24: outside mousedown closes popup
  document.getElementById("skills-btn").click();
  assert.equal(document.getElementById("popup-menu").hidden, false);
  document.dispatchEvent({ type: "mousedown", target: document.querySelector(".brand") });
  assert.equal(document.getElementById("popup-menu").hidden, true, "UI-24: outside click closed popup");

  // UI-24: slash at caret preserves trailing text
  input().value = "/skill-1 keep trailing";
  input().selectionStart = 8;
  input().selectionEnd = 8;
  input().dispatchEvent({ type: "input" });
  await waitFor(() => document.getElementById("popup-menu")?.hidden === false, "slash popup at caret");
  document.querySelector("#popup-menu .popup-item").dispatchEvent({ type: "mousedown", preventDefault() {} });
  assert.match(input().value, /keep trailing/, "UI-24: trailing text preserved after slash accept");
  input().value = "";

  // UI-21: multiple attribute on #attach-file, >4 files warning, >24000 truncation warning, empty composer sends with attachment
  assert.equal(document.getElementById("attach-file").getAttribute("multiple"), "", "UI-21: #attach-file supports multiple");
  const bigText = "x".repeat(25000);
  const files = [
    { name: "big.txt", type: "text/plain", text: async () => bigText },
    { name: "f2.txt", type: "text/plain", text: async () => "2" },
    { name: "f3.txt", type: "text/plain", text: async () => "3" },
    { name: "f4.txt", type: "text/plain", text: async () => "4" },
    { name: "f5.txt", type: "text/plain", text: async () => "5" },
  ];
  document.getElementById("attach-file").dispatchEvent({ type: "change", target: { files } });
  await waitFor(() => /1 skipped/i.test(textOf(app())), "UI-21: warned about skipped 5th file");
  assert.match(textOf(app()), /truncated to 24,000/i, "UI-21: warned about truncated text attachment");

  // Send with empty composer text (only attachments)
  input().value = "";
  document.getElementById("send").click();
  await settled(document);
  assert.equal(chatCalls, 1, "UI-21: sent successfully with attachments and empty composer");
  assert.match(JSON.stringify(lastBody.messages), /Inspect the attached file/);

  // UI-25: Escape dismisses ghost text and restores default placeholder; missing #ghost-layer is guarded
  pressKey(input(), "Escape");
  assert.match(input().placeholder, /Ask anything/, "UI-25: default placeholder restored on ghost dismiss");
}

async function runPptPrefetch() {
  // Verify UI-05 PPT shape & notes before-state prefetch
  globalThis.PowerPoint = {
    run: async (cb) =>
      cb({
        presentation: {
          slides: {
            items: [
              {
                id: "s0",
                shapes: {
                  items: [
                    {
                      id: "sh1",
                      name: "Title 1",
                      type: "GeometricShape",
                      left: 10,
                      top: 10,
                      width: 400,
                      height: 60,
                      textFrame: { hasText: true, textRange: { text: "Old Slide Title", load() {} }, load() {} },
                      load() {},
                    },
                    {
                      id: "sh_empty",
                      name: "Body",
                      type: "GeometricShape",
                      left: 10,
                      top: 90,
                      width: 400,
                      height: 60,
                      textFrame: { hasText: false, textRange: { text: undefined, load() {} }, load() {} },
                      load() {},
                    },
                  ],
                  load() {},
                },
                notesSlide: { body: { text: "", load() {} }, load() {} },
                load() {},
              },
            ],
            load() {},
          },
          load() {},
        },
        sync: async () => {},
      }),
  };
  globalThis.fetch = async (url, init) => {
    const body = init?.body ? JSON.parse(init.body) : {};
    if (body.messages?.at(-1)?.role === "tool") return sseResponse([textF("Queued PPT edits.", "stop"), "[DONE]"]);
    return sseResponse([
      toolF(0, { id: "p1", name: "ppt.set_shape_text", args: JSON.stringify({ slide: 0, shape: "Title 1", text: "New Slide Title" }) }),
      toolF(1, { id: "p2", name: "ppt.set_shape_text", args: JSON.stringify({ slide: 0, shape: "MissingShape", text: null }) }),
      toolF(2, { id: "p3", name: "ppt.set_notes", args: JSON.stringify({ slide: 0, text: "New notes" }) }),
      toolF(3, { id: "p4", name: "ppt.set_notes", args: JSON.stringify({ slide: 0 }) }),
      toolF(4, { id: "p5", name: "ppt.set_shape_text", args: JSON.stringify({ slide: 99, shape: "Title 1", text: "Out of bounds" }) }),
      textF("", "tool_calls"),
      "[DONE]",
    ]);
  };
  const page = openPage({
    settings: { baseUrl: "https://llm.local/v1", model: "m", authKind: "none", toolsEnabled: true, allowWrites: true },
    Office: {
      context: { host: "powerpoint", document: {}, requirements: { isSetSupported: () => true } },
      onReady: (cb) => cb({ host: "powerpoint" }),
    },
    location: { href: "https://pane.local/taskpane.html" },
  });
  const { document } = page;
  await startPane(document);
  typeInto(document.getElementById("input"), "update title and notes");
  pressKey(document.getElementById("input"), "Enter");
  await settled(document);
  await waitFor(() => document.getElementById("review-card"), "PPT review card");
  const diffText = textOf(document.getElementById("review-card"));
  assert.match(diffText, /Old/, "UI-05: PPT shape/notes before-state diff rendered");
  assert.match(diffText, /New/, "UI-05: PPT shape/notes after-state diff rendered");
}

// ───────────────────────────────────────────────────── Scenario 4: settings-history-onboarding-boot

async function runSettingsHistoryOnboardingBoot() {
  // Capture timers to trigger 5s officeReady timeout THEN fire late Office.onReady!
  const realSetTimeout = globalThis.setTimeout;
  let officeTimeoutCb = null;
  globalThis.setTimeout = (fn, ms, ...rest) => {
    if (ms === 5000) {
      officeTimeoutCb = fn;
      return 99999;
    }
    return realSetTimeout(fn, ms, ...rest);
  };

  let lateReadyCb = null;
  delete globalThis.Excel;

  globalThis.fetch = async (url) => {
    if (String(url).endsWith("/models")) {
      return jsonResponse({ data: [{ id: "chip-model-a" }, { id: "chip-model-b" }] });
    }
    return sseResponse([textF("Hi.", "stop"), "[DONE]"]);
  };

  const page = openPage({
    Office: {
      context: { document: {} }, // NO host until late Office.onReady fires, and NO requirements.isSetSupported -> UI-34 defaults to true!
      onReady: (cb) => { lateReadyCb = cb; },
    },
    location: { href: "https://pane.local/taskpane.html" },
  });
  const { document, storage } = page;

  // Fire 5s timeout immediately so boot finishes without host, then verify late Office.onReady recovers!
  const panePromise = startPane(document);
  await waitFor(() => officeTimeoutCb !== null, "5s officeReady timer registered");
  officeTimeoutCb();
  await panePromise;

  const app = () => document.getElementById("app");
  assert.equal(app().dataset.view, "welcome");

  // UI-31: Enter on a button does NOT double-advance!
  const nextBtn = document.getElementById("onboard-next");
  document.getElementById("welcome-pane").dispatchEvent({ type: "keydown", key: "Enter", target: nextBtn, preventDefault() {} });
  assert.match(textOf(app()), /Step 1 of 4/, "UI-31: Enter on button ignored by welcome-pane keydown");

  // Advance to Step 2 -> verify authKind select & local example auto-sets authKind="none"
  nextBtn.click();
  assert.match(textOf(app()), /Step 2 of 4/);
  const authSel = document.getElementById("onboard-authKind");
  assert.ok(authSel, "UI-31: Step 2 has authKind select");
  document.querySelectorAll(".welcome-examples button")[0].click();
  assert.equal(authSel.value, "none", "UI-31: local example auto-sets authKind to none");

  // Type draft values, then click Skip -> UI-31 Skip MUST discard draft!
  typeInto(document.getElementById("onboard-baseUrl"), "http://127.0.0.1:11434/v1");
  typeInto(document.getElementById("onboard-model"), "discarded-model");
  document.getElementById("onboard-skip").click();
  const savedAfterSkip = JSON.parse(storage.getItem("llm-office.settings.v1"));
  assert.equal(savedAfterSkip.model, "", "UI-31: Skip discarded onboardingDraft");
  assert.ok(savedAfterSkip.onboardedAt, "UI-31: Skip persisted onboardedAt");

  // UI-34: Fire late Office.onReady() AFTER timeout -> host adapter initializes!
  globalThis.Excel = makeExcelGlobal().Excel;
  lateReadyCb({ host: "excel" });
  await waitFor(() => app().dataset.host === "excel", "UI-34: late Office.onReady initialized Excel adapter");

  // UI-30: Settings preserves draft across custom skill add/delete, renders clickable model chips, clearAll resets customSkills
  document.querySelectorAll(".topbar-actions .icon-button").find((b) => b.textContent === "⚙").click();
  await waitFor(() => app().dataset.view === "settings", "settings view");
  typeInto(document.getElementById("field-baseUrl"), "https://llm.local/v1");
  typeInto(document.getElementById("field-model"), "unsaved-model-id");
  typeInto(document.querySelectorAll(".skills-card input")[0], "my-skill");
  typeInto(document.querySelectorAll(".skills-card textarea")[0], "Do custom thing.");
  document.querySelectorAll(".skills-card button").find((b) => b.textContent === "Add / skill").click();
  await waitFor(() => /\/my-skill/.test(textOf(app())), "custom skill added");
  assert.equal(document.getElementById("field-model").value, "unsaved-model-id", "UI-30: settingsDraft preserved across skill add");

  // List models renders clickable model chips
  document.getElementById("list-models").click();
  await waitFor(() => document.querySelectorAll("#model-chips .model-chip").length === 2, "UI-30: clickable model chips rendered");
  document.querySelectorAll("#model-chips .model-chip")[1].click();
  assert.equal(document.getElementById("field-model").value, "chip-model-b", "UI-30: clicking model chip populates field-model");

  // Save profile, then open profile popover -> Escape closes it; reopen -> shield closes it & shows networkView with Back to chat + entry.why
  typeInto(document.querySelector(".profiles-card input"), "P1");
  document.querySelectorAll(".profiles-card button").find((b) => b.textContent === "Save profile").click();
  await waitFor(() => /P1/.test(textOf(app())), "profile saved");

  document.getElementById("model-pill").click();
  assert.ok(document.getElementById("profile-popover"), "popover opened");
  document.dispatchEvent({ type: "keydown", key: "Escape" });
  assert.equal(document.getElementById("profile-popover"), null, "UI-30: Escape closed profile popover");

  document.getElementById("model-pill").click();
  assert.ok(document.getElementById("profile-popover"), "popover reopened");
  await globalThis.fetch("https://blocked.example/secret").catch(() => {});
  document.querySelector(".shield-btn").click();
  assert.equal(document.getElementById("profile-popover"), null, "UI-30: shield closed profile popover");
  assert.equal(app().dataset.view, "network");
  assert.match(textOf(app()), /the only address this pane may contact/i, "UI-30: networkView displays entry.why");
  document.querySelectorAll("button").find((b) => b.textContent === "Back to chat").click();
  assert.equal(app().dataset.view, "chat", "UI-30: networkView Back to chat button works");

  // Clear all resets customSkills
  document.querySelectorAll(".topbar-actions .icon-button").find((b) => b.textContent === "⚙").click();
  document.querySelectorAll("button").find((b) => b.textContent === "Clear all").click();
  await waitFor(() => !/\/my-skill/.test(textOf(app())), "UI-30: clearAll reset customSkills");
}

// ───────────────────────────────────────────────────── Scenario 5: storage-throws & late-ready-noop

async function runStorageThrows() {
  const { document } = openPage({
    Office: {
      context: { host: "excel", document: {} },
      onReady: (cb) => {
        cb({ host: "excel" });
        // Second (late) call when adapter is already initialized hits early return in onLateReady
        setTimeout(() => cb({ host: "excel" }), 20);
      },
    },
    location: { href: "https://pane.local/taskpane.html" },
  });
  Object.defineProperty(globalThis, "localStorage", {
    get() {
      throw new Error("localStorage denied");
    },
    configurable: true,
  });
  globalThis.Excel = makeExcelGlobal().Excel;
  await startPane(document);
  await new Promise((r) => setTimeout(r, 40));
  assert.equal(document.getElementById("app").dataset.view, "welcome");

  // Step 2 authKind onchange + Step 4 starter while unconfigured (does not loadIntoComposer)
  document.getElementById("onboard-next").click();
  const authSel = document.getElementById("onboard-authKind");
  authSel.value = "basic";
  authSel.dispatchEvent({ type: "change", target: authSel });
  document.getElementById("onboard-next").click();
  document.getElementById("onboard-next").click();
  document.querySelectorAll(".starter-grid button")[0].click();
  await waitFor(() => document.getElementById("app").dataset.view === "chat", "chat after unconfigured starter");
  assert.equal(document.getElementById("input").value, "", "UI-31: unconfigured starter did not load into disabled composer");
}

// ───────────────────────────────────────────────────── Scenario 6: edge-branches

async function runEdgeBranches() {
  const realSetTimeout = globalThis.setTimeout;
  const timers = [];
  globalThis.setTimeout = (fn, ms, ...rest) => {
    if (ms === 1400 || ms === 1600) timers.push(fn);
    return realSetTimeout(fn, ms, ...rest);
  };

  let allowMentionables = false;
  let holdSnapshotResolve = null;
  let throwOnSync = false;
  let chatBehavior = "write-queue";
  let releaseStream = null;
  let failIdbGet = false;
  let returnEmptyModels = true;

  // Minimal in-memory IndexedDB that supports failing get() on demand for historyView Open/Export catches!
  const idbStore = new Map([
    ["conv_pre", { id: "conv_pre", title: "Pre-seeded", host: "excel", docId: "doc_pre", updatedAt: new Date().toISOString(), turnCount: 1 }],
  ]);
  globalThis.indexedDB = {
    open() {
      const req = {
        result: {
          objectStoreNames: { contains: () => true },
          createObjectStore: () => ({}),
          transaction() {
            const tx = {
              objectStore: () => ({
                put(val) {
                  idbStore.set(val.id, val);
                  const r = {};
                  queueMicrotask(() => {
                    r.onsuccess?.();
                    tx.oncomplete?.();
                  });
                  return r;
                },
                get(id) {
                  const r = {};
                  queueMicrotask(() => {
                    if (failIdbGet) {
                      r.error = new Error("idb read boom");
                      r.onerror?.();
                    } else {
                      r.result = idbStore.get(id);
                      r.onsuccess?.();
                    }
                  });
                  return r;
                },
                getAll() {
                  const r = {};
                  queueMicrotask(() => {
                    r.result = [...idbStore.values()];
                    r.onsuccess?.();
                  });
                  return r;
                },
                delete(id) {
                  idbStore.delete(id);
                  const r = {};
                  queueMicrotask(() => {
                    r.onsuccess?.();
                    tx.oncomplete?.();
                  });
                  return r;
                },
              }),
            };
            return tx;
          },
        },
      };
      queueMicrotask(() => req.onsuccess?.());
      return req;
    },
  };

  const ctrl = makeExcelGlobal({
    selectionAddr: "Sheet1!A1",
    selectionValues: [],
    selectionFormulas: [[null]],
  });
  const origRun = ctrl.Excel.run;
  ctrl.Excel.run = async (cb) => {
    if (throwOnSync) throw new Error("adapter exploded");
    if (holdSnapshotResolve) {
      await new Promise((r) => {
        const prev = holdSnapshotResolve;
        holdSnapshotResolve = null;
        prev(r);
      });
    }
    return origRun(async (ctx) => {
      const origLoad = ctx.workbook.worksheets.load.bind(ctx.workbook.worksheets);
      ctx.workbook.worksheets.load = (...a) => {
        if (!allowMentionables && String(a[0] ?? "").includes("items/name")) {
          throw new Error("mentionables temporary fail");
        }
        return origLoad(...a);
      };
      return cb(ctx);
    });
  };
  globalThis.Excel = ctrl.Excel;
  globalThis.__LLM_OFFICE_SKILLS__ = [
    { name: "excel-clean", description: "Clean data", hosts: ["excel"], body: "Clean it." },
  ];

  globalThis.fetch = async (url, init) => {
    if (String(url).endsWith("/models")) {
      return jsonResponse({ data: returnEmptyModels ? [] : [{ id: "text-only-model", capabilities: { vision: false } }] });
    }
    if (chatBehavior === "hold") {
      await new Promise((r) => { releaseStream = r; });
      return sseResponse([textF("Held done.", "stop"), "[DONE]"]);
    }
    if (chatBehavior === "fail") {
      return jsonResponse({ error: { message: "server error" } }, 400);
    }
    const body = init?.body ? JSON.parse(init.body) : {};
    if (body.messages?.at(-1)?.role === "tool") return sseResponse([textF("Done.", "stop"), "[DONE]"]);
    return sseResponse([
      toolF(0, { id: "eb1", name: "excel.write_range", args: JSON.stringify({ sheet: "Sheet1", address: "A1", values: [[1]] }) }),
      toolF(1, { id: "eb2", name: "excel.write_range", args: JSON.stringify({ sheet: "Sheet1", address: "B1", values: [[2]] }) }),
      textF("", "tool_calls"),
      "[DONE]",
    ]);
  };

  const page = openPage({
    settings: {
      baseUrl: "https://llm.local/v1",
      model: "text-only-model",
      authKind: "none",
      toolsEnabled: true,
      allowWrites: true,
      visionMode: "auto",
      profiles: [{ id: "p1", name: "P1", baseUrl: "https://llm.local/v1", model: "text-only-model", authKind: "none" }],
    },
    Office: {
      context: { host: "excel", document: {}, requirements: { isSetSupported: () => true } },
      onReady: (cb) => cb({ host: "excel" }),
    },
    location: { href: "https://pane.local/taskpane.html" },
  });
  const { document } = page;
  await startPane(document);
  const app = () => document.getElementById("app");
  const input = () => document.getElementById("input");

  // 1. UI-30: outside mousedown closes profile popover
  document.getElementById("model-pill").click();
  assert.ok(document.getElementById("profile-popover"));
  document.dispatchEvent({ type: "mousedown", target: document.querySelector(".brand") });
  assert.equal(document.getElementById("profile-popover"), null, "outside mousedown closed profile popover");

  // 2. UI-24: lazy @mention fetch when state.mentions was empty after boot fail (first fails -> noop, then succeeds) + blur closes popup
  typeInto(input(), "@Sh");
  await new Promise((r) => setTimeout(r, 30));
  allowMentionables = true;
  typeInto(input(), "@Sheet");
  await waitFor(() => document.getElementById("popup-menu")?.hidden === false, "UI-24: lazy @mention fetch populated popup");
  input().dispatchEvent({ type: "blur" });
  assert.equal(document.getElementById("popup-menu").hidden, true, "UI-24: blur closed popup");

  // Slash palette with empty input -> uses bare item.prompt
  input().value = "";
  document.getElementById("skills-btn").click();
  document.querySelector("#popup-menu .popup-item").dispatchEvent({ type: "mousedown", preventDefault() {} });
  assert.match(input().value, /excel-clean/);
  input().value = "";

  // 3. UI-25: updateGhostText safely guards missing #ghost-layer
  document.getElementById("ghost-layer").remove();
  typeInto(input(), "a");
  input().value = "";

  // 4. UI-22: refreshLiveSelection with empty values & non-formula handled cleanly
  ctrl.setSelection({ addr: "Sheet1!A1", values: [[1]], formulas: [[""]] });
  document.getElementById("use-selection").click();
  await new Promise((r) => setTimeout(r, 20));

  // 5. UI-21: auto vision with non-vision model blocks image & failed turn does NOT commit attachedImages
  chatBehavior = "fail";
  globalThis.FileReader = class {
    readAsDataURL() {
      this.result = "data:image/png;base64,iVBORw0KGgo=";
      this.onload?.();
    }
  };
  input().dispatchEvent({
    type: "paste",
    clipboardData: { items: [{ kind: "file", type: "image/png", getAsFile: () => ({ name: "a.png", type: "image/png" }) }] },
    preventDefault() {},
  });
  await waitFor(() => document.querySelectorAll(".attachment-pill").length === 1, "image attached");
  typeInto(input(), "look at image");
  pressKey(input(), "Enter");
  await settled(document);
  assert.match(textOf(app()), /Vision is disabled|attached images were not sent/i);

  // 6. UI-15: abort during pre-agent await (snapshot)
  let resumeSnap = null;
  holdSnapshotResolve = (r) => { resumeSnap = r; };
  chatBehavior = "write-queue";
  typeInto(input(), "abort before agent");
  pressKey(input(), "Enter");
  await waitFor(() => resumeSnap !== null, "waiting inside pre-agent Excel call");
  document.getElementById("stop").click();
  resumeSnap();
  await settled(document);
  assert.match(textOf(app()), /\(stopped\)/);

  // 7. UI-04 & UI-30: while streaming, save() & applyImported() warn and refuse; applyPending() is guarded!
  chatBehavior = "write-queue";
  typeInto(input(), "queue 1 for apply");
  pressKey(input(), "Enter");
  await settled(document);
  await waitFor(() => document.getElementById("review-card"), "review card queued");

  // Trigger applyPending with empty selected list (uncheck all -> force click -> early return!)
  for (const c of document.querySelectorAll("#review-card .review-check")) {
    c.checked = false;
    c.dispatchEvent({ type: "change" });
  }
  const applyAllBtn = document.getElementById("apply-all-btn");
  applyAllBtn.disabled = false;
  applyAllBtn.click(); // targetList.length === 0 -> early return!
  await new Promise((r) => setTimeout(r, 20));
  // Apply item 1 (succeeds, bumping docVersion 0->1), then fail item 2 -> recordRestorePoint pushes fresh point and !res.applied.length pops it!
  document.querySelectorAll("#review-card .review-item button").find((b) => b.textContent === "Apply").click();
  await waitFor(() => /Applied 1 change/.test(textOf(app())), "applied item 1");
  const savedApplyBtn = document.getElementById("apply-all-btn");
  ctrl.setFailWrite(true);
  document.querySelectorAll("#review-card .review-item button").find((b) => b.textContent === "Apply").click();
  await settled(document);
  await waitFor(() => /failed 1/i.test(textOf(app())), "write failed so !res.applied.length popped restore point");
  ctrl.setFailWrite(false);

  // Start held stream, force click on stale Apply button (hits applyPending streaming guard!),
  // open Settings -> form submit & Paste Apply JSON hit streaming guards!
  chatBehavior = "hold";
  typeInto(input(), "hold for settings guard");
  pressKey(input(), "Enter");
  await waitFor(() => releaseStream !== null, "held stream active");
  savedApplyBtn.disabled = false;
  savedApplyBtn.click(); // hits if (state.streaming || state.applying) return;
  document.querySelectorAll(".topbar-actions .icon-button").find((b) => b.textContent === "⚙").click();
  document.querySelector("form.settings").dispatchEvent({ type: "submit", preventDefault() {} });
  await waitFor(() => /Wait for the current response to finish before saving/i.test(textOf(app())), "UI-30: save guarded during streaming");
  document.querySelectorAll("button").find((b) => b.textContent === "Paste config").click();
  document.querySelectorAll("button").find((b) => b.textContent === "Apply JSON").click();
  await waitFor(() => /Wait for the current response to finish before importing/i.test(textOf(app())), "UI-30: applyImported guarded during streaming");
  releaseStream();
  releaseStream = null;
  document.querySelectorAll("button").find((b) => b.textContent === "Cancel").click();
  await settled(document);

  // 8. UI-07: runRedo !plan.ok (click stale Redo button twice)
  chatBehavior = "write-queue";
  typeInto(input(), "queue for undo redo");
  pressKey(input(), "Enter");
  await settled(document);
  await waitFor(() => document.getElementById("review-card"), "card for undo/redo");
  document.getElementById("apply-all-btn").click();
  await waitFor(() => /Applied 2 changes/.test(textOf(app())), "applied 2");
  document.querySelectorAll("#undo-bar button").find((b) => b.textContent === "Undo").click();
  await waitFor(() => document.querySelectorAll("#undo-bar button").some((b) => b.textContent === "Redo"), "undone 1");
  const staleRedoBtn = document.querySelectorAll("#undo-bar button").find((b) => b.textContent === "Redo");
  staleRedoBtn.click();
  await waitFor(() => /Redid/.test(textOf(app())), "redid 1");
  // Click stale Redo button again -> planRedo returns !plan.ok!
  staleRedoBtn.click();
  await waitFor(() => /Nothing has been undone/i.test(textOf(app())), "UI-07: runRedo !plan.ok guarded");

  // Trigger withApplying catch via stale Restore button (index out of bounds after rewind!)
  document.querySelector(".timeline-toggle").click();
  await waitFor(() => document.getElementById("timeline-drawer"), "timeline drawer for stale restore");
  const restoreBtn = document.querySelectorAll("#timeline-drawer .timeline-row button").find((b) => b.textContent === "Restore");
  restoreBtn.click();
  await waitFor(() => /Rewound|Already at that point/i.test(textOf(app())), "first restore");
  restoreBtn.click();
  await waitFor(() => /Could not restore checkpoint/i.test(textOf(app())), "UI-09: withApplying caught restore error");

  // 9. UI-29: History Open/Export catch on IDB load error & exportHistoryJson error (!json branch)
  await new Promise((r) => setTimeout(r, 80));
  document.querySelectorAll(".topbar-actions .icon-button").find((b) => /↺/.test(b.textContent)).click();
  await waitFor(() => app().dataset.view === "history", "history view");
  document.querySelectorAll(".segmented button").find((b) => /^All/.test(b.textContent)).click();
  await waitFor(() => document.querySelectorAll("button").some((b) => b.textContent === "Open"), "saved row visible");
  failIdbGet = true;
  document.querySelectorAll("button").find((b) => b.textContent === "Open").click();
  await waitFor(() => /idb read boom/.test(textOf(app())), "UI-29: Open caught historyStore.load error");
  document.querySelectorAll("button").find((b) => b.textContent === "Export").click();
  await waitFor(() => /idb read boom/.test(textOf(app())), "UI-29: Export caught historyStore.load error");
  failIdbGet = false;

  // exportHistoryJson throws (!json branch in downloadArchive — test both Error.message and plain string throw)
  const origCrypto = globalThis.crypto;
  Object.defineProperty(globalThis, "crypto", { value: null, configurable: true });
  document.querySelectorAll("button").find((b) => b.textContent === "Export encrypted JSON").click();
  await waitFor(() => /Web Crypto|Could not export/i.test(textOf(app())), "UI-29: downloadArchive !json error branch");
  Object.defineProperty(globalThis, "crypto", {
    value: { subtle: origCrypto.subtle, getRandomValues() { throw "raw-crypto-string"; } },
    configurable: true,
  });
  document.querySelectorAll("button").find((b) => b.textContent === "Export encrypted JSON").click();
  await waitFor(() => /raw-crypto-string/.test(textOf(app())), "UI-29: downloadArchive string error fallback");
  Object.defineProperty(globalThis, "crypto", { value: origCrypto, configurable: true });
  void throwOnSync;
}

// ───────────────────────────────────────────────────── Dispatcher / Test Registration

if (SCENARIO) {
  const runners = {
    "review-and-modes": runReviewAndModes,
    "undo-redo-rewind-chat": runUndoRedoRewindChat,
    "composer-vision-word-ppt": runComposerVisionWordPpt,
    "ppt-and-excel-composer": runPptAndExcelComposer,
    "ppt-prefetch": runPptPrefetch,
    "settings-history-onboarding-boot": runSettingsHistoryOnboardingBoot,
    "storage-throws": runStorageThrows,
    "edge-branches": runEdgeBranches,
  };
  await runners[SCENARIO]();
  process.exit(0);
} else {
  const scenarios = [
    ["UI-01..06, UI-11..12, UI-26 & aria-pressed: review card, modes, stale preflight, labels, scroll/draft", "review-and-modes"],
    ["UI-07..10, UI-13..17: undo/redo/rewind, newChat, failed bubbles, multi-round retry, abort, copy/handoff", "undo-redo-rewind-chat"],
    ["UI-19, UI-23 & aria-pressed: Word track toggle & empty selection feedback", "composer-vision-word-ppt"],
    ["UI-18, UI-20..22, UI-24..25: lazy vision /models, attachments, slash/mention popups, ghost text", "ppt-and-excel-composer"],
    ["UI-05: PowerPoint shape & notes before-state diff prefetch", "ppt-prefetch"],
    ["UI-29..31, UI-34: onboarding, settings draft/chips/popover, network why, late Office.onReady", "settings-history-onboarding-boot"],
    ["UI-31, UI-34: blocked localStorage fallback, duplicate late onReady, unconfigured Step 4 starter", "storage-throws"],
    ["UI-04, UI-07, UI-15, UI-21..25, UI-29..30: streaming guards, lazy @mentions, abort, IDB/crypto catches", "edge-branches"],
  ];

  for (const [label, key] of scenarios) {
    test(label, () => {
      const res = spawnSync(process.execPath, [SELF], {
        env: { ...process.env, UI_R2_SCENARIO: key },
        encoding: "utf8",
        timeout: 20_000,
      });
      assert.equal(res.status, 0, `${key} failed (status=${res.status}):\n${res.stdout}\n${res.stderr}`);
    });
  }

  test("UI-17, UI-25, UI-27, UI-32, UI-33: CSS layout, markdown styles, and valid variables", () => {
    const css = readFileSync(new URL("../src/ui/app.css", import.meta.url), "utf8");
    assert.equal(css.includes("var(--ink"), false, "UI-33: zero undefined var(--ink*) references");
    assert.match(css, /\.msg \.body \.md-h\b/, "UI-27: .md-h styled");
    assert.match(css, /\.msg \.body blockquote\b/, "UI-27: blockquote styled");
    assert.match(css, /\.msg \.body hr\b/, "UI-27: hr styled");
    assert.match(css, /\.msg \.body \.md-table\b/, "UI-27: .md-table styled");
    assert.match(css, /\.msg-actions\s*\{[^}]*flex-wrap:\s*wrap/, "UI-17: .msg-actions wraps");
    assert.match(css, /\.confirm-delete\s*\{[^}]*flex-wrap:\s*wrap/, "UI-33: .confirm-delete wraps");
    assert.match(css, /\.history-filter-row\s*\{[^}]*flex-wrap:\s*wrap/, "UI-33: .history-filter-row wraps");
    assert.match(css, /\.review-item\s*>\s*button\s*\{[^}]*flex:\s*none/, "UI-33: .review-item > button flex: none");
    assert.match(css, /\.row select\b/, "UI-33: .row select flex rules present");
    assert.match(css, /\.ghost-kbd\s*\{[^}]*white-space:\s*nowrap/, "UI-25: .ghost-kbd stays on one line");
    assert.match(css, /@media \(max-width: 350px\)[\s\S]*?\.brand-name/, "UI-32: narrow topbar hides brand-name");
    assert.match(css, /@media \(max-width: 360px\)[\s\S]*\.profile-popover/, "UI-32: narrow profile popover anchored");
    assert.match(css, /\.app:not\(\[data-host="generic"\]\)\s*\.topbar\s*\{[^}]*padding-right:\s*44px/, "Office topbar reserves top-right clearance for floating 'i' overlay");
    assert.match(css, /\.card\s*\{[^}]*overflow-wrap:\s*anywhere/, "cards wrap long URLs inside narrow panes");
    assert.match(css, /\.popup-menu\s*\{[^}]*position:\s*absolute/, "skills/mention popup floats without shrinking transcript");
    assert.match(css, /\.mode-meta\s*\{/, "mode-bar metadata stays grouped");
    assert.match(css, /input\[type="checkbox"\]:checked/, "explicit checkbox styling works in unfocused Office WebViews");
  });
}
