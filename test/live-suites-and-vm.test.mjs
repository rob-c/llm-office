// Comprehensive unit and integration tests for:
//   - tools/live/suites.mjs (catalogue integrity, suites, REGRESSION_MAP, selectCases, mapDiffToSuites)
//   - tools/live/deterministic.mjs (truth tables, buildStubScript, runDeterministicPlan over support/stub-server.mjs)
//   - tools/live/run-suite.mjs (CLI --dry-run, budget caps, pacing, three-strike gateway abort, HARNESS_ERROR retry)
//   - tools/live/vm/orchestrate.mjs (§17.1 host-isolation safety scan, buildJobSpec, planCycle, doctor, secret scan, reports)
//   - tools/live/vm/guest-run.mjs (§17.2 VM guard refusal and stub execution)

import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { createHash } from "node:crypto";
import { existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { dirname, join, resolve } from "node:path";
import test from "node:test";
import { fileURLToPath } from "node:url";

import { VERBS } from "../src/core/verbs.js";
import "../src/hosts/excel/verbs.js";
import "../src/hosts/word/verbs.js";
import "../src/hosts/powerpoint/verbs.js";

import {
  ALL_CASES,
  APPS,
  CASES_BY_ID,
  EXCEL_CASES,
  FAULT_CASES,
  MODES,
  PANE_CASES,
  PPT_CASES,
  REGRESSION_MAP,
  SUITES,
  WORD_CASES,
  mapDiffToSuites,
  selectCases,
} from "../tools/live/suites.mjs";

import {
  DETERMINISTIC_BY_ID,
  DETERMINISTIC_TRUTH_TABLES,
  DETERMINISTIC_VARIANTS,
  buildStubScript,
  parseSseTurn,
  runDeterministicPlan,
  startDeterministicStub,
} from "../tools/live/deterministic.mjs";

import {
  executeLiveAttempt,
  parseRunSuiteArgs,
  resolveRunPlan,
  resolveStubCases,
  runWithGuardrails,
} from "../tools/live/run-suite.mjs";

import {
  MAX_CONCURRENT_GUESTS,
  buildJobSpec,
  buildSecretSyncCommands,
  checkHostPrerequisites,
  collectLedgerRows,
  generateCycleReport,
  planCycle,
  resolveRunDir,
  scanDirectoryForSecrets,
} from "../tools/live/vm/orchestrate.mjs";

import { assertRunningInVm, executeGuestJob } from "../tools/live/vm/guest-run.mjs";

const HERE = dirname(fileURLToPath(import.meta.url));
const ROOT = resolve(HERE, "..");

const scratch = mkdtempSync(join(tmpdir(), "llmo-suites-vm-test-"));
process.on("exit", () => rmSync(scratch, { recursive: true, force: true }));

// ─────────────────────────────────────────────────────────────── 1. Suites Catalogue

test("suites.mjs: all case IDs are unique and cover X-01..26, W-01..21, P-01..16, C-01..16, F-01..09", () => {
  const ids = ALL_CASES.map((c) => c.id);
  assert.equal(ids.length, new Set(ids).size, "every case ID must be unique");

  assert.equal(EXCEL_CASES.length, 26);
  assert.equal(WORD_CASES.length, 21);
  assert.equal(PPT_CASES.length, 16);
  assert.equal(PANE_CASES.length, 16);
  assert.equal(FAULT_CASES.length, 9);

  for (let i = 1; i <= 26; i++) assert.ok(CASES_BY_ID[`X-${String(i).padStart(2, "0")}`], `missing X-${i}`);
  for (let i = 1; i <= 21; i++) assert.ok(CASES_BY_ID[`W-${String(i).padStart(2, "0")}`], `missing W-${i}`);
  for (let i = 1; i <= 16; i++) assert.ok(CASES_BY_ID[`P-${String(i).padStart(2, "0")}`], `missing P-${i}`);
  for (let i = 1; i <= 16; i++) assert.ok(CASES_BY_ID[`C-${String(i).padStart(2, "0")}`], `missing C-${i}`);
  for (let i = 1; i <= 9; i++) assert.ok(CASES_BY_ID[`F-${String(i).padStart(2, "0")}`], `missing F-${i}`);

  for (const c of ALL_CASES) {
    assert.ok(typeof c.id === "string" && c.id.length > 0);
    assert.ok(["excel", "word", "powerpoint", "cross"].includes(c.app), `${c.id}: invalid app ${c.app}`);
    assert.ok(Array.isArray(c.apps) && c.apps.length > 0, `${c.id}: apps must be non-empty`);
    for (const a of c.apps) assert.ok(APPS.includes(a), `${c.id}: unknown app in apps: ${a}`);
    assert.ok(MODES.includes(c.mode), `${c.id}: invalid mode ${c.mode}`);
    assert.ok(typeof c.feature === "string" && c.feature.length > 0, `${c.id}: missing feature`);
    assert.ok(typeof c.fixture === "string" && c.fixture.length > 0, `${c.id}: missing fixture`);
    assert.ok(typeof c.expect === "string" && c.expect.length > 0, `${c.id}: missing expect`);
  }
});

test("suites.mjs: all required named suites exist and reference valid case IDs", () => {
  const requiredSuites = [
    "smoke",
    "excel-core",
    "excel-scale",
    "word-core",
    "word-revisions",
    "word-scale",
    "ppt-core",
    "ppt-audit-scale",
    "pane",
    "faults",
    "regression",
  ];
  for (const name of requiredSuites) {
    assert.ok(Array.isArray(SUITES[name]) && SUITES[name].length > 0, `suite ${name} must exist and be non-empty`);
    for (const id of SUITES[name]) {
      assert.ok(CASES_BY_ID[id], `suite ${name} references unknown case ${id}`);
    }
  }
  assert.equal(SUITES.smoke.length, 6, "smoke suite has 2 cases per app");
});

test("suites.mjs: every REGRESSION_MAP live and deterministic ID resolves to a defined test", () => {
  const regIds = REGRESSION_MAP.map((r) => r.id);
  assert.equal(regIds.length, new Set(regIds).size, "REGRESSION_MAP IDs must be unique");

  for (const entry of REGRESSION_MAP) {
    assert.ok(entry.live.length > 0 || entry.deterministic.length > 0, `${entry.id} must map to at least one test`);
    for (const liveId of entry.live) {
      assert.ok(CASES_BY_ID[liveId], `REGRESSION_MAP ${entry.id} references unknown live case ${liveId}`);
    }
    for (const detId of entry.deterministic) {
      assert.ok(DETERMINISTIC_BY_ID[detId], `REGRESSION_MAP ${entry.id} references unknown deterministic case ${detId}`);
    }
  }
  // Verify Round 5/6 regressions are mapped
  for (const rId of [
    "r5-quoted-sheet-chart",
    "r5-overlap-move-range",
    "r5-table-filter",
    "r5-as-text",
    "r5-word-end-drift",
    "r6-redline-footnote-anchor",
    "r6-word-merged-table",
    "r6-ppt-dark-bg",
    "r6-ppt-replace-undo",
  ]) {
    assert.ok(regIds.includes(rId), `missing Round 5/6 regression entry ${rId}`);
  }
});

test("suites.mjs: selectCases filters by app, suite, cases, and layer and rejects unknown IDs", () => {
  const xlSmoke = selectCases({ app: "excel", suite: "smoke" });
  assert.deepEqual(xlSmoke.map((c) => c.id), ["X-01", "X-02"]);

  const explicit = selectCases({ cases: "X-01,W-14,P-15" });
  assert.deepEqual(explicit.map((c) => c.id), ["X-01", "W-14", "P-15"]);

  const stubFaults = selectCases({ suite: "faults", layer: "stub" });
  assert.deepEqual(stubFaults.map((c) => c.id), ["F-04", "F-05"]);

  const crossWordPane = selectCases({ app: "word", suite: "pane" });
  assert.ok(crossWordPane.some((c) => c.id === "C-01"));
  assert.ok(crossWordPane.some((c) => c.id === "C-14"));
  assert.ok(!crossWordPane.some((c) => c.id === "C-10"), "C-10 is Excel-only");

  assert.throws(() => selectCases({ suite: "nonexistent-suite" }), /Unknown suite/);
  assert.throws(() => selectCases({ cases: "Z-99" }), /Unknown case ID/);
  assert.throws(() => selectCases({ app: "outlook" }), /Unknown app/);
});

test("suites.mjs: mapDiffToSuites maps host, core, UI, and docs diffs to minimal suites", () => {
  const excelDiff = mapDiffToSuites(["src/hosts/excel/extra.js", "src/hosts/excel/inverse.js"]);
  assert.deepEqual(excelDiff.apps, ["excel"]);
  assert.ok(excelDiff.suites.includes("excel-core"));
  assert.ok(excelDiff.suites.includes("excel-scale"));
  assert.ok(excelDiff.suites.includes("excel-regressions"));
  assert.ok(!excelDiff.suites.includes("word-core"));

  const wordDiff = mapDiffToSuites(" src/hosts/word/index.js | 120 +++--\n 1 file changed, 80 insertions(+), 40 deletions(-)\n");
  assert.deepEqual(wordDiff.apps, ["word"]);
  assert.ok(wordDiff.suites.includes("word-revisions"));
  assert.ok(!wordDiff.suites.includes("ppt-core"));

  const pptDiff = mapDiffToSuites(["src/hosts/powerpoint/chart.js"]);
  assert.deepEqual(pptDiff.apps, ["powerpoint"]);
  assert.ok(pptDiff.suites.includes("ppt-core"));
  assert.ok(pptDiff.suites.includes("ppt-audit-scale"));

  const coreAgentDiff = mapDiffToSuites(["src/core/agent.js"]);
  assert.deepEqual(coreAgentDiff.apps, ["excel", "word", "powerpoint"]);
  assert.ok(coreAgentDiff.suites.includes("pane"));
  assert.ok(coreAgentDiff.suites.includes("faults"));
  assert.ok(coreAgentDiff.suites.includes("regression"));

  const docsOnly = mapDiffToSuites(["README.md", "docs/gotchas/the-readme-is-a-tested-artefact.md"]);
  assert.deepEqual(docsOnly.suites, []);
  assert.deepEqual(docsOnly.apps, []);
});

// ─────────────────────────────────────────────────────────────── 2. Deterministic Layer

test("deterministic.mjs: truth tables have valid schemas, unique IDs, and real registered verb names", () => {
  assert.ok(DETERMINISTIC_TRUTH_TABLES.length >= 24);
  const ids = DETERMINISTIC_TRUTH_TABLES.map((t) => t.id);
  assert.equal(ids.length, new Set(ids).size, "truth-table IDs must be unique");

  const variantsSeen = new Set();
  for (const tc of DETERMINISTIC_TRUTH_TABLES) {
    assert.ok(APPS.includes(tc.app), `${tc.id}: invalid app ${tc.app}`);
    assert.ok(DETERMINISTIC_VARIANTS.includes(tc.variant), `${tc.id}: invalid variant ${tc.variant}`);
    variantsSeen.add(tc.variant);
    assert.ok(VERBS[tc.verb], `${tc.id}: verb ${tc.verb} is not a real registered verb in src/core/verbs.js`);
    for (const call of tc.script) {
      assert.ok(VERBS[call.name], `${tc.id}: scripted tool call ${call.name} is not a registered verb`);
    }
  }
  for (const v of DETERMINISTIC_VARIANTS) {
    assert.ok(variantsSeen.has(v), `expected at least one truth-table case with variant "${v}"`);
  }
});

test("deterministic.mjs: buildStubScript generates valid OpenAI SSE tool_calls and final stop turns", () => {
  const tc = DETERMINISTIC_BY_ID["det-excel-freeze-a2"];
  const scripted = buildStubScript(tc);
  assert.equal(scripted.totalRounds, 2);

  // Round 1: user message only -> emits tool_calls SSE
  const r1 = scripted.chat({ messages: [{ role: "user", content: "Freeze A2" }] }, 1);
  assert.ok(Array.isArray(r1.frames));
  const parsed1 = parseSseTurn(r1.frames.join(""));
  assert.equal(parsed1.parseErrors, 0);
  assert.equal(parsed1.toolCalls.length, 1);
  assert.equal(parsed1.toolCalls[0].name, "excel.freeze_panes");
  assert.equal(parsed1.toolCalls[0].args.address, "A2");

  // Round 2: assistant tool_call + tool result present -> emits final text stop
  const r2 = scripted.chat(
    {
      messages: [
        { role: "user", content: "Freeze A2" },
        { role: "assistant", tool_calls: [{ id: "call_1", type: "function", function: { name: "excel.freeze_panes", arguments: "{}" } }] },
        { role: "tool", tool_call_id: "call_1", content: '{"ok":true}' },
      ],
    },
    2,
  );
  const parsed2 = parseSseTurn(r2.frames.join(""));
  assert.equal(parsed2.toolCalls.length, 0);
  assert.ok(parsed2.content.includes("det-excel-freeze-a2"));
});

async function detectStubTransport() {
  const probe = await startDeterministicStub(DETERMINISTIC_BY_ID["det-excel-freeze-a2"]);
  try {
    assert.match(probe.url, /^http:\/\/127\.0\.0\.1:\d+\/v1$/);
    const res = await fetch(`${probe.url}/models`);
    return res.ok ? "http" : "in-process";
  } catch {
    return "in-process";
  } finally {
    await probe.close();
  }
}

test("deterministic.mjs: runDeterministicPlan runs end-to-end with 0 tokens and records stub-requests.jsonl", async () => {
  const transport = await detectStubTransport();
  const outDir = join(scratch, "det-run");
  const plan = [
    DETERMINISTIC_BY_ID["det-excel-freeze-a2"],
    DETERMINISTIC_BY_ID["det-excel-create-chart-quoted-sheet"],
    DETERMINISTIC_BY_ID["det-excel-read-bad-sheet"],
    DETERMINISTIC_BY_ID["det-stub-retry-after-429"],
    DETERMINISTIC_BY_ID["det-stub-malformed-sse"],
  ];

  const invoked = [];
  const res = await runDeterministicPlan(plan, {
    transport,
    outDir,
    runTool: async (name, args) => {
      invoked.push({ name, args });
      if (name === "excel.read_range" && args.sheet === "NoSuchSheet999") {
        return { ok: false, error: "Worksheet not found" };
      }
      return { ok: true, verb: name };
    },
  });

  assert.equal(res.tokensUsed, 0);
  assert.equal(res.total, 5);
  assert.equal(res.passed, 5, `expected all 5 deterministic cases to pass: ${JSON.stringify(res.results, null, 2)}`);
  assert.equal(res.ok, true);
  assert.ok(invoked.some((c) => c.name === "excel.freeze_panes" && c.args.address === "A2"));
  assert.ok(invoked.some((c) => c.name === "excel.create_chart" && c.args.source === "'Q1 Sales'!A1:E6"));

  // Check stub-requests.jsonl and verdict.json were persisted
  const reqLog = join(outDir, "excel", "det-excel-freeze-a2", "stub-requests.jsonl");
  assert.ok(existsSync(reqLog), "stub-requests.jsonl should be written");
  const lines = readFileSync(reqLog, "utf8").trim().split("\n");
  assert.equal(lines.length, 2, "2 requests recorded (tool round + final round)");

  // Verify FAIL_PLUGIN verdict when oracle expectation fails
  const failRes = await runDeterministicPlan(DETERMINISTIC_BY_ID["det-excel-freeze-a2"], {
    executor: async ({ stubUrl }) => {
      assert.match(stubUrl, /^http:\/\/127\.0\.0\.1:\d+\/v1$/);
      return {
        toolResults: [{ ok: true }],
        oracle: { sheets: { Sheet1: { freeze: { row: 1, col: 1 } } } },
      };
    },
  });
  assert.equal(failRes.ok, false);
  assert.equal(failRes.results[0].verdict, "FAIL_PLUGIN");
});

// ─────────────────────────────────────────────────────────────── 3. CLI Runner (run-suite.mjs)

test("run-suite.mjs: CLI --dry-run resolves plan & budget cleanly without touching Office", () => {
  const stdout = execFileSync(
    process.execPath,
    [join(ROOT, "tools/live/run-suite.mjs"), "--app", "excel", "--suite", "smoke", "--repeat", "2", "--dry-run", "--json"],
    { encoding: "utf8" },
  );
  const plan = JSON.parse(stdout);
  assert.equal(plan.layer, "live");
  assert.deepEqual(plan.apps, ["excel"]);
  assert.equal(plan.repeat, 2);
  assert.equal(plan.attempts.length, 4, "2 Excel smoke cases x 2 repeats = 4 attempts");
  assert.equal(plan.budget.estTurns, 4);
  assert.equal(plan.budget.truncatedByBudget, false);

  // Also test stub layer dry-run via CLI
  const stubOut = execFileSync(
    process.execPath,
    [join(ROOT, "tools/live/run-suite.mjs"), "--app", "word", "--layer", "stub", "--dry-run"],
    { encoding: "utf8" },
  );
  assert.match(stubOut, /layer:\s+stub/);
  assert.match(stubOut, /det-word-replace-tracked/);
});

test("run-suite.mjs: enforces --max-turns budget cap, three-strike gateway abort, and 1x HARNESS_ERROR retry", async () => {
  const opts = parseRunSuiteArgs(["--app", "excel", "--suite", "excel-core", "--repeat", "1", "--max-turns", "3", "--pacing", "0"]);
  const plan = resolveRunPlan(opts, { runId: "test-budget" });
  assert.equal(plan.budget.truncatedByBudget, true);
  assert.equal(plan.attempts.length, 3);

  // Three-strike consecutive gateway error abort
  const strikeOpts = parseRunSuiteArgs(["--app", "excel", "--cases", "X-01,X-02,X-04,X-05,X-06", "--pacing", "0"]);
  const strikePlan = resolveRunPlan(strikeOpts, { runId: "test-strike" });
  let calls = 0;
  const strikeRes = await runWithGuardrails({
    plan: strikePlan,
    runAttempt: async () => {
      calls += 1;
      return { verdict: "GATEWAY_ERROR", httpStatus: 429, error: "HTTP 429 rate limited" };
    },
  });
  assert.equal(calls, 3, "must abort immediately on 3rd consecutive gateway error");
  assert.equal(strikeRes.stopReason, "GATEWAY_THREE_STRIKE");
  assert.equal(strikeRes.ok, false);

  // 1x automatic retry on HARNESS_ERROR
  const retryOpts = parseRunSuiteArgs(["--app", "excel", "--cases", "X-01", "--pacing", "0"]);
  const retryPlan = resolveRunPlan(retryOpts, { runId: "test-retry" });
  let attemptCount = 0;
  const retryRes = await runWithGuardrails({
    plan: retryPlan,
    runAttempt: async () => {
      attemptCount += 1;
      return attemptCount === 1 ? { verdict: "HARNESS_ERROR", error: "transient AX timeout" } : { verdict: "PASS" };
    },
  });
  assert.equal(attemptCount, 2, "HARNESS_ERROR must trigger exactly one retry");
  assert.equal(retryRes.ok, true);
  assert.equal(retryRes.results[0].verdict, "PASS");
});

test("run-suite.mjs: --layer stub respects --suite regression, --suite faults, and rejects unknown suites", () => {
  const regCases = resolveStubCases({ suite: "regression" });
  assert.ok(regCases.length > 0);
  assert.ok(regCases.every((c) => c.regressions.length > 0), "regression suite must include only regression cases");
  assert.ok(!regCases.some((c) => c.id === "det-excel-read-bad-sheet"), "non-regression bad-sheet case excluded");

  const faultCases = resolveStubCases({ suite: "faults" });
  assert.deepEqual(
    faultCases.map((c) => c.id),
    ["det-stub-retry-after-429", "det-stub-malformed-sse"],
  );

  const plan = resolveRunPlan(parseRunSuiteArgs(["--layer", "stub", "--suite", "faults", "--dry-run"]));
  assert.deepEqual(
    plan.attempts.map((a) => a.id),
    ["det-stub-retry-after-429", "det-stub-malformed-sse"],
  );

  assert.throws(() => resolveStubCases({ suite: "not-a-real-suite" }), /Unknown suite/);
});

test("run-suite.mjs: executeLiveAttempt drives full pane/oracle lifecycle and always closes scratch doc", async () => {
  const liveOut = join(scratch, "live-attempt-run");
  const calls = [];
  const fakePane = (args) => {
    calls.push(args);
    const cmd = args[0];
    if (cmd === "new-doc") return { status: 0, stdout: "ScratchBook1.xlsx", stderr: "" };
    if (cmd === "dump-json") return { status: 0, stdout: JSON.stringify({ role: "AXWebArea", children: [] }), stderr: "" };
    if (cmd === "read") return { status: 0, stdout: "Applied requested changes cleanly.", stderr: "" };
    if (cmd === "logs") return { status: 0, stdout: "(no matching add-in errors)", stderr: "" };
    return { status: 0, stdout: "ok", stderr: "" };
  };
  let inspectCount = 0;
  const fakeInspect = (app, win) => {
    inspectCount += 1;
    return { ok: true, data: { app, win, step: inspectCount } };
  };

  const plan = resolveRunPlan(parseRunSuiteArgs(["--app", "excel", "--cases", "X-11", "--pacing", "0", "--out", liveOut]));
  const outcome = await executeLiveAttempt(plan.attempts[0], {
    outDir: liveOut,
    paneExec: fakePane,
    inspectExec: fakeInspect,
    modules: {
      transcriptParser: {
        parsePaneAxTree: () => ({ answer: "Done", actions: [{ ok: true, verb: "write range" }], notices: [] }),
      },
      oracleDiff: {
        diffOracles: () => ({ expected: [], missing: [], collateral: [] }),
      },
    },
  });

  assert.equal(outcome.verdict, "PASS");
  assert.ok(calls.some((c) => c[0] === "new-doc" && c[1] === "excel"));
  assert.ok(calls.some((c) => c[0] === "open" && c[2] === "ScratchBook1.xlsx"));
  assert.ok(calls.some((c) => c[0] === "mode" && c[2] === "Review"));
  assert.ok(calls.some((c) => c[0] === "ask" && c[1] === "excel"));
  assert.ok(calls.some((c) => c[0] === "expand-all"));
  assert.ok(calls.some((c) => c[0] === "press" && c[2] === "Apply all"), "cardScript apply-all should press Apply all");
  assert.equal(calls.at(-1)[0], "close-doc", "close-doc must run last in finally");

  const caseDir = join(liveOut, "excel", "X-11", "1");
  for (const fname of ["prompt.txt", "pane.ax.json", "pane.txt", "transcript.json", "oracle.before.json", "oracle.after.json", "cards.json", "diff.json", "diag.log.txt", "verdict.json"]) {
    assert.ok(existsSync(join(caseDir, fname)), `expected evidence file ${fname}`);
  }

  // Verify STUCK exit 76 and guaranteed close-doc on failure
  const stuckCalls = [];
  const stuckOutcome = await executeLiveAttempt(plan.attempts[0], {
    outDir: join(scratch, "live-stuck"),
    paneExec: (args) => {
      stuckCalls.push(args);
      if (args[0] === "new-doc") return { status: 0, stdout: "StuckBook.xlsx", stderr: "" };
      if (args[0] === "ask") return { status: 76, stdout: "", stderr: "STUCK: unchanged 180s" };
      return { status: 0, stdout: "", stderr: "" };
    },
    inspectExec: fakeInspect,
  });
  assert.equal(stuckOutcome.verdict, "STUCK");
  assert.equal(stuckCalls.at(-1)[0], "close-doc", "close-doc must still execute when turn is STUCK");

  // Verify object-shaped checkClaims ({ ok: false, results, mismatches }) -> CLAIM_MISMATCH
  const claimAttempt = { ...plan.attempts[0], source: { ...plan.attempts[0].source, claimRules: ["freeze_top_row_only"] } };
  const claimOutcome = await executeLiveAttempt(claimAttempt, {
    outDir: join(scratch, "live-claims"),
    paneExec: fakePane,
    inspectExec: fakeInspect,
    modules: {
      transcriptParser: {
        parsePaneAxTree: () => ({ answer: "Top row frozen", actions: [{ ok: true, verb: "freeze panes" }], notices: [] }),
      },
      oracleDiff: {
        diffOracles: () => ({ expected: [], missing: [], collateral: [] }),
        checkClaims: () => ({ ok: false, results: [{ rule: "freeze_top_row_only", ok: false }], mismatches: ["splitColumn=1"] }),
      },
    },
  });
  assert.equal(claimOutcome.verdict, "CLAIM_MISMATCH");

  // Verify 3-arg writeEvidenceBundle(baseDir, runMeta, caseAttempt) + SECRET_LEAK propagation
  const leakBase = join(scratch, "evidence-root");
  const leakOut = join(leakBase, "run-leak-001");
  let capturedArgs = null;
  const leakOutcome = await executeLiveAttempt(plan.attempts[0], {
    outDir: leakOut,
    paneExec: fakePane,
    inspectExec: fakeInspect,
    modules: {
      transcriptParser: {
        parsePaneAxTree: () => ({ answer: "Done", actions: [], notices: [] }),
      },
      evidence: {
        writeEvidenceBundle: async (baseDir, runMeta, caseAttempt) => {
          capturedArgs = { baseDir, runMeta, caseAttempt };
          return { ok: false, verdict: "SECRET_LEAK", secretLeak: true };
        },
      },
    },
  });
  assert.equal(capturedArgs.baseDir, leakBase);
  assert.deepEqual(capturedArgs.runMeta, { runId: "run-leak-001" });
  assert.equal(capturedArgs.caseAttempt.app, "excel");
  assert.equal(capturedArgs.caseAttempt.case, "X-11");
  assert.equal(capturedArgs.caseAttempt.repeat, 1);
  assert.deepEqual(capturedArgs.caseAttempt.paneAx, { role: "AXWebArea", children: [] });
  assert.ok(Array.isArray(capturedArgs.caseAttempt.scanPaths));
  assert.equal(leakOutcome.verdict, "SECRET_LEAK");
});

// ─────────────────────────────────────────────────────────────── 4. §17.1 Host-Isolation Safety Scan

test("§17.1 host-isolation safety: tools/live/vm/orchestrate.mjs and its dependency graph have ZERO references to host UI automation tools", () => {
  const forbiddenTokens = ["osascript", "pane.sh", "ax.swift", "screencapture"];
  const entry = join(ROOT, "tools/live/vm/orchestrate.mjs");
  const visited = new Set();
  const queue = [entry];
  const importRe = /(?:^|\n)[ \t]*(?:import|export)[ \t]+(?:[^;'"\n]+(?:\n[^;'"\n]+){0,20}[ \t]+from[ \t]+)?["'](\.[^"'\n]+)["']|\bimport\s*\(\s*["'](\.[^"'\n]+)["']\s*\)/g;

  while (queue.length > 0) {
    const file = queue.shift();
    if (visited.has(file)) continue;
    visited.add(file);
    const src = readFileSync(file, "utf8");
    for (const token of forbiddenTokens) {
      assert.ok(!src.includes(token), `Host-isolation violation: ${file} references forbidden token "${token}"`);
    }
    for (const m of src.matchAll(importRe)) {
      const rel = m[1] || m[2];
      if (rel) queue.push(resolve(dirname(file), rel));
    }
  }
  assert.ok(visited.size >= 2, "should scan orchestrate.mjs and its local imports (suites.mjs)");
});

test("hygiene: none of our new tools/live files contain a direct socket-listen call", () => {
  const needle = ".listen(";
  for (const rel of [
    "tools/live/suites.mjs",
    "tools/live/deterministic.mjs",
    "tools/live/run-suite.mjs",
    "tools/live/vm/orchestrate.mjs",
    "tools/live/vm/guest-run.mjs",
    "tools/live/vm/llmo-runner.swift",
  ]) {
    const text = readFileSync(join(ROOT, rel), "utf8");
    assert.ok(!text.includes(needle), `${rel} must not contain ${needle}`);
  }
});

// ─────────────────────────────────────────────────────────────── 5. VM Orchestrator & Guest Runner

test("vm/orchestrate.mjs: buildJobSpec produces valid §26.2 job spec and validates inputs", () => {
  const job = buildJobSpec({
    runId: "20261207-1012",
    app: "excel",
    layer: "live",
    suite: "smoke",
    repeat: 3,
    maxTurns: 60,
  });
  assert.equal(job.app, "excel");
  assert.equal(job.layer, "live");
  assert.deepEqual(job.cases, ["X-01", "X-02"]);
  assert.equal(job.repeat, 3);
  assert.equal(job.maxTurns, 60);
  assert.equal(job.pacingSec, 5);
  assert.equal(job.timeouts.turnSec, 600);
  assert.equal(job.timeouts.jobSec, 7200);

  const stubJob = buildJobSpec({ app: "word", layer: "stub" });
  assert.equal(stubJob.layer, "stub");
  assert.equal(stubJob.pacingSec, 0);
  assert.equal(stubJob.repeat, 1);

  assert.throws(() => buildJobSpec({ app: "outlook" }), /Invalid app/);
  assert.throws(() => buildJobSpec({ app: "excel", layer: "bogus" }), /Invalid layer/);
});

test("vm/orchestrate.mjs: planCycle enforces max-2-guest cap, memory-pressure throttle, budget split, and secret cleanup", () => {
  // Even if caller asks for maxGuests=4 with 3 apps, Apple Virtualization limit caps waves at 2
  const plan = planCycle({
    apps: ["excel", "word", "powerpoint"],
    suites: ["smoke"],
    layer: "live",
    maxTurns: 90,
    maxGuests: 4,
    runId: "20261207-1200",
  });
  assert.equal(plan.maxGuests, MAX_CONCURRENT_GUESTS);
  assert.equal(plan.waves.length, 2, "3 apps at max 2 guests/wave -> 2 waves (2 + 1)");
  assert.equal(plan.waves[0].length, 2);
  assert.equal(plan.waves[1].length, 1);
  assert.equal(plan.budget.perAppMaxTurns, 30);

  // Verify live layer secret sync wipes config.json with rm -P and always tears down clone
  for (const wave of plan.waves) {
    for (const item of wave) {
      assert.equal(item.transferSecret, true);
      assert.ok(item.secretCommands.some((c) => c.includes("chmod 600")));
      assert.ok(item.secretCommands.some((c) => c.includes("config.mjs import")));
      assert.ok(item.secretCommands.some((c) => c.includes("rm -P")));
      assert.ok(item.steps.includes("down:stop-and-delete-clone"));
    }
  }

  // Under warn memory pressure, concurrency drops to 1 guest at a time (§17.1)
  const pressured = planCycle({
    apps: ["excel", "word"],
    suites: ["smoke"],
    memoryPressure: "warn",
  });
  assert.equal(pressured.maxGuests, 1);
  assert.equal(pressured.waves.length, 2);

  // Stub layer never transfers host secrets
  const stubSecrets = buildSecretSyncCommands({ layer: "stub" });
  assert.equal(stubSecrets.transferSecret, false);
  assert.ok(stubSecrets.commands[0].includes("https://localhost:8443/v1"));
});

test("vm/orchestrate.mjs: checkHostPrerequisites, scanDirectoryForSecrets, and generateCycleReport work cleanly", () => {
  const healthy = checkHostPrerequisites({
    arch: "arm64",
    osVersion: "15.4",
    freeDiskGb: 320,
    tartVersion: "2.24.0",
    xcodeSelect: "/Library/Developer/CommandLineTools",
    sshKeyExists: true,
    resultsDirExists: true,
    goldenManifestExists: true,
    runningRunGuests: [],
  });
  assert.equal(healthy.ok, true);
  assert.equal(healthy.errors.length, 0);
  assert.equal(healthy.warnings.length, 0);

  const missingTart = checkHostPrerequisites({
    arch: "arm64",
    osVersion: "15.4",
    freeDiskGb: 120,
    tartVersion: null,
    xcodeSelect: "/Library/Developer/CommandLineTools",
    sshKeyExists: false,
    resultsDirExists: false,
    goldenManifestExists: false,
    runningRunGuests: ["run-old-excel running"],
  });
  assert.equal(missingTart.ok, false);
  assert.ok(missingTart.errors.some((e) => e.startsWith("tart:")));
  assert.ok(missingTart.warnings.some((w) => w.startsWith("disk:")));
  assert.ok(missingTart.warnings.some((w) => w.startsWith("stale-guests:")));

  // Secret leak scan detects both pattern and SHA-256 hash matches and deletes offending files
  const leakDir = join(scratch, "leak-scan");
  mkdirSync(leakDir, { recursive: true });
  const canaryToken = "canaryTokenValue9876543210XYZ";
  const canaryHash = createHash("sha256").update(canaryToken, "utf8").digest("hex");
  const cleanFile = join(leakDir, "clean.txt");
  const leakyFile = join(leakDir, "leaked.log");
  writeFileSync(cleanFile, "normal test output\n", "utf8");
  writeFileSync(leakyFile, `oops ${canaryToken} leaked\n`, "utf8");

  const scan = scanDirectoryForSecrets(leakDir, { secretHash: canaryHash });
  assert.equal(scan.ok, false);
  assert.equal(scan.leaks.length, 1);
  assert.equal(existsSync(leakyFile), false, "leaking file must be deleted");
  assert.equal(existsSync(cleanFile), true, "clean file must remain");

  // Report generation
  const repDir = join(scratch, "report-run");
  mkdirSync(repDir, { recursive: true });
  writeFileSync(
    join(repDir, "ledger.jsonl"),
    [
      JSON.stringify({ id: "X-08", app: "excel", repeat: 1, verdict: "PASS" }),
      JSON.stringify({ id: "W-14", app: "word", repeat: 1, verdict: "FAIL_PLUGIN" }),
    ].join("\n") + "\n",
    "utf8",
  );
  const rep = generateCycleReport(repDir);
  assert.equal(rep.total, 2);
  assert.equal(rep.passed, 1);
  assert.ok(rep.regressionMd.includes("✅ fixed"));
  assert.ok(rep.regressionMd.includes("❌ still failing"));
  assert.ok(existsSync(join(repDir, "report.md")));
  assert.ok(existsSync(join(repDir, "regression.md")));

  // Nested per-app ledger merge (as produced by `orchestrate.mjs cycle`) + resolveRunDir by run-id
  const fakeHome = join(scratch, "fake-home");
  const nestedRunId = "20261207-153000";
  const nestedRunDir = join(fakeHome, "llmo-live-results", nestedRunId);
  mkdirSync(join(nestedRunDir, "excel", "job-xl"), { recursive: true });
  mkdirSync(join(nestedRunDir, "word", "job-wd"), { recursive: true });
  writeFileSync(
    join(nestedRunDir, "excel", "job-xl", "ledger.jsonl"),
    `${JSON.stringify({ id: "X-08", app: "excel", repeat: 1, verdict: "PASS", durationMs: 1200 })}\n`,
    "utf8",
  );
  writeFileSync(
    join(nestedRunDir, "word", "job-wd", "ledger.jsonl"),
    `${JSON.stringify({ id: "W-14", app: "word", repeat: 1, verdict: "PASS", durationMs: 1500 })}\n`,
    "utf8",
  );

  assert.equal(resolveRunDir(nestedRunId, fakeHome), nestedRunDir, "resolveRunDir resolves bare run-id under ~/llmo-live-results/");
  assert.equal(resolveRunDir(nestedRunDir, fakeHome), nestedRunDir, "resolveRunDir preserves explicit directory path");

  const mergedRows = collectLedgerRows(nestedRunDir);
  assert.equal(mergedRows.length, 2);
  const nestedRep = generateCycleReport(nestedRunDir);
  assert.equal(nestedRep.total, 2);
  assert.equal(nestedRep.passed, 2);
  assert.ok(nestedRep.reportMd.includes("| X-08 |"));
  assert.ok(nestedRep.reportMd.includes("| W-14 |"));
});

test("vm/guest-run.mjs: assertRunningInVm refuses outside VM and executeGuestJob runs stub jobs inside mocked VM", async () => {
  assert.throws(() => assertRunningInVm({ hvVmmPresent: "0", markerExists: true }), /kern\.hv_vmm_present/);
  assert.throws(() => assertRunningInVm({ hvVmmPresent: "1", markerExists: false }), /\.guest-marker/);
  assert.equal(assertRunningInVm({ hvVmmPresent: "1", markerExists: true }), true);

  const transport = await detectStubTransport();
  const guestOut = join(scratch, "guest-results");
  const res = await executeGuestJob(
    {
      id: "job-stub-001",
      app: "excel",
      layer: "stub",
      cases: ["det-excel-freeze-a2"],
    },
    {
      resultsRoot: guestOut,
      probes: { hvVmmPresent: "1", markerExists: true },
      transport,
    },
  );
  assert.equal(res.ok, true);
  assert.ok(existsSync(join(guestOut, "job-stub-001", "DONE")), "DONE marker must be written");
  assert.ok(existsSync(join(guestOut, "job-stub-001", "progress.log")), "progress.log must be written");
});
