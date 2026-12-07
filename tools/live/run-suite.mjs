#!/usr/bin/env node
// CLI runner for local scratch-doc and deterministic llm-office test suites.
// Enforces pacing, --max-turns budget caps, and three-strike consecutive gateway-error aborts (§13.5).
// Pure ESM, zero external dependencies.

import { spawnSync } from "node:child_process";
import { appendFileSync, chmodSync, existsSync, mkdirSync, writeFileSync } from "node:fs";
import { homedir } from "node:os";
import { basename, dirname, join, resolve } from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";

import { DETERMINISTIC_BY_ID, DETERMINISTIC_TRUTH_TABLES, runDeterministicPlan } from "./deterministic.mjs";
import { APPS, REGRESSION_MAP, SUITES, selectCases } from "./suites.mjs";

const HERE = dirname(fileURLToPath(import.meta.url));
const PANE_SH = join(HERE, "pane.sh");
const INSPECT_MJS = join(HERE, "office-inspect.mjs");

export const DEFAULT_MAX_TURNS = 300;
export const DEFAULT_MAX_REQUESTS = 2000;
export const DEFAULT_PACING_SEC = 5;
export const DEFAULT_TURN_TIMEOUT_SEC = 600;
export const THREE_STRIKE_LIMIT = 3;

const USAGE = `llm-office suite runner (live & deterministic layers)

Usage:
  node tools/live/run-suite.mjs [options]

Options:
  --app <excel|word|powerpoint>   Filter to one or more apps (comma-separated)
  --suite <name>                  Named suite(s): ${Object.keys(SUITES).join(", ")}
  --cases <id,id,...>             Explicit case IDs (e.g. X-01,X-08 or det-excel-freeze-a2)
  --layer <live|stub>             Execution layer (default: live)
  --repeat <N>                    Repeats per case (default: 1 local, 3 with --full)
  --full                          Full repeat mode (default repeat = 3)
  --max-turns <N>                 Per-run turn budget cap (default: ${DEFAULT_MAX_TURNS})
  --max-requests <N>              Per-run gateway request budget cap (default: ${DEFAULT_MAX_REQUESTS})
  --pacing <sec>                  Minimum seconds between live turns (default: ${DEFAULT_PACING_SEC}, 0 for stub)
  --timeout <sec>                 Per-turn timeout in seconds (default: ${DEFAULT_TURN_TIMEOUT_SEC})
  --out <dir>                     Output directory (default: ~/llmo-live-results/<run-id>)
  --dry-run                       Resolve plan & budget and print without touching Office
  --json                          Emit machine-readable JSON output
  --help                          Show this help text
`;

export function makeRunId(now = new Date()) {
  const pad = (n) => String(n).padStart(2, "0");
  return [
    now.getUTCFullYear(),
    pad(now.getUTCMonth() + 1),
    pad(now.getUTCDate()),
    "-",
    pad(now.getUTCHours()),
    pad(now.getUTCMinutes()),
    pad(now.getUTCSeconds()),
  ].join("");
}

export function defaultResultsDir(runId = makeRunId(), home = homedir()) {
  return join(home, "llmo-live-results", runId);
}

export function parseRunSuiteArgs(argv = []) {
  const opts = {
    app: null,
    suite: null,
    cases: null,
    layer: "live",
    repeat: null,
    full: false,
    maxTurns: DEFAULT_MAX_TURNS,
    maxRequests: DEFAULT_MAX_REQUESTS,
    pacingSec: null,
    timeoutSec: DEFAULT_TURN_TIMEOUT_SEC,
    out: null,
    dryRun: false,
    json: false,
    help: false,
  };

  for (let i = 0; i < argv.length; i++) {
    const raw = String(argv[i]);
    const eq = raw.startsWith("--") ? raw.indexOf("=") : -1;
    const flag = eq > 0 ? raw.slice(0, eq) : raw;
    const nextVal = () => {
      if (eq > 0) return raw.slice(eq + 1);
      if (i + 1 >= argv.length) throw new Error(`Missing value for ${flag}`);
      return String(argv[++i]);
    };

    switch (flag) {
      case "--app":
      case "--apps":
        opts.app = nextVal();
        break;
      case "--suite":
      case "--suites":
        opts.suite = nextVal();
        break;
      case "--cases":
        opts.cases = nextVal();
        break;
      case "--layer":
        opts.layer = nextVal().toLowerCase();
        break;
      case "--repeat":
        opts.repeat = Number(nextVal());
        break;
      case "--full":
        opts.full = true;
        break;
      case "--max-turns":
        opts.maxTurns = Number(nextVal());
        break;
      case "--max-requests":
        opts.maxRequests = Number(nextVal());
        break;
      case "--pacing":
        opts.pacingSec = Number(nextVal());
        break;
      case "--timeout":
        opts.timeoutSec = Number(nextVal());
        break;
      case "--out":
        opts.out = nextVal();
        break;
      case "--dry-run":
        opts.dryRun = true;
        break;
      case "--json":
        opts.json = true;
        break;
      case "--help":
      case "-h":
        opts.help = true;
        break;
      default:
        throw new Error(`Unknown option "${raw}"`);
    }
  }

  if (!["live", "stub"].includes(opts.layer)) {
    throw new Error(`Invalid --layer "${opts.layer}" (expected "live" or "stub")`);
  }
  if (opts.repeat === null) {
    opts.repeat = opts.layer === "stub" ? 1 : opts.full ? 3 : 1;
  }
  if (!Number.isInteger(opts.repeat) || opts.repeat < 1) {
    throw new Error(`Invalid --repeat "${opts.repeat}" (must be a positive integer)`);
  }
  if (!Number.isInteger(opts.maxTurns) || opts.maxTurns < 1) {
    throw new Error(`Invalid --max-turns "${opts.maxTurns}" (must be a positive integer)`);
  }
  if (!Number.isInteger(opts.maxRequests) || opts.maxRequests < 1) {
    throw new Error(`Invalid --max-requests "${opts.maxRequests}" (must be a positive integer)`);
  }
  if (opts.pacingSec === null) {
    opts.pacingSec = opts.layer === "stub" ? 0 : DEFAULT_PACING_SEC;
  }
  if (!Number.isFinite(opts.pacingSec) || opts.pacingSec < 0) {
    throw new Error(`Invalid --pacing "${opts.pacingSec}" (must be >= 0)`);
  }
  if (!Number.isFinite(opts.timeoutSec) || opts.timeoutSec < 1) {
    throw new Error(`Invalid --timeout "${opts.timeoutSec}" (must be >= 1)`);
  }

  return opts;
}

/**
 * Lazy loader for peer harness modules (oracle-diff.mjs, evidence.mjs, transcript-parser.mjs)
 * so integration works seamlessly while remaining safe when run standalone.
 */
export async function loadOptionalHarnessModule(filename) {
  const full = join(HERE, filename);
  if (!existsSync(full)) return null;
  return import(pathToFileURL(full).href);
}

/**
 * Resolve deterministic truth-table cases for `--layer stub`, respecting `--app`, `--suite`, and `--cases`.
 */
export function resolveStubCases({ app = null, suite = null, cases = null } = {}) {
  const appList = app
    ? String(app)
        .split(",")
        .map((s) => s.trim().toLowerCase())
        .filter(Boolean)
    : [];
  for (const a of appList) {
    if (!APPS.includes(a)) throw new Error(`Unknown app "${a}" (expected one of: ${APPS.join(", ")})`);
  }

  const suiteList = suite
    ? String(suite)
        .split(",")
        .map((s) => s.trim())
        .filter(Boolean)
    : [];

  let pool = [];
  if (cases) {
    const ids = String(cases)
      .split(",")
      .map((s) => s.trim())
      .filter(Boolean);
    for (const id of ids) {
      if (id === "sweep") {
        pool.push(...DETERMINISTIC_TRUTH_TABLES);
      } else if (DETERMINISTIC_BY_ID[id]) {
        pool.push(DETERMINISTIC_BY_ID[id]);
      } else {
        throw new Error(`Unknown deterministic case ID "${id}"`);
      }
    }
  }

  if (suiteList.length > 0) {
    for (const sName of suiteList) {
      if (sName === "all" || sName === "sweep") {
        pool.push(...DETERMINISTIC_TRUTH_TABLES);
      } else if (sName === "regression") {
        pool.push(...DETERMINISTIC_TRUTH_TABLES.filter((c) => c.regressions.length > 0));
      } else if (sName === "faults") {
        pool.push(...DETERMINISTIC_TRUTH_TABLES.filter((c) => c.fault != null));
      } else if (sName === "smoke") {
        for (const a of APPS) {
          pool.push(...DETERMINISTIC_TRUTH_TABLES.filter((c) => c.app === a && !c.fault).slice(0, 2));
        }
      } else if (Object.prototype.hasOwnProperty.call(SUITES, sName)) {
        // Resolve deterministic cases mapped via REGRESSION_MAP from live cases in this suite.
        const liveIds = new Set(SUITES[sName]);
        const detIds = new Set();
        for (const reg of REGRESSION_MAP) {
          if (reg.live.some((lid) => liveIds.has(lid))) {
            for (const did of reg.deterministic) detIds.add(did);
          }
        }
        if (detIds.size > 0) {
          for (const did of detIds) {
            if (DETERMINISTIC_BY_ID[did]) pool.push(DETERMINISTIC_BY_ID[did]);
          }
        } else {
          // Fallback to truth-table cases matching the apps covered by this suite.
          const suiteApps = new Set(selectCases({ suite: sName }).flatMap((c) => c.apps));
          pool.push(...DETERMINISTIC_TRUTH_TABLES.filter((c) => suiteApps.has(c.app)));
        }
      } else {
        throw new Error(`Unknown suite "${sName}" (available: ${Object.keys(SUITES).join(", ")}, sweep)`);
      }
    }
  } else if (!cases) {
    pool = [...DETERMINISTIC_TRUTH_TABLES];
  }

  // Deduplicate preserving order and apply optional app filter
  const seen = new Set();
  const deduped = [];
  for (const item of pool) {
    if (seen.has(item.id)) continue;
    if (appList.length > 0 && !appList.includes(item.app)) continue;
    seen.add(item.id);
    deduped.push(item);
  }
  return deduped;
}

/**
 * Resolve the full execution plan and budget breakdown without touching Office.
 */
export function resolveRunPlan(opts, { runId = makeRunId(), home = homedir() } = {}) {
  const outDir = opts.out ? resolve(opts.out) : defaultResultsDir(runId, home);
  const items = [];

  if (opts.layer === "stub") {
    const detCases = resolveStubCases({ app: opts.app, suite: opts.suite, cases: opts.cases });
    for (const c of detCases) {
      for (let repeat = 1; repeat <= opts.repeat; repeat++) {
        items.push({
          id: c.id,
          app: c.app,
          fixture: c.fixture,
          mode: c.mode,
          repeat,
          estTurns: 1,
          estRequests: 0,
          verb: c.verb,
          variant: c.variant,
          source: c,
        });
      }
    }
  } else {
    const selected = selectCases({
      app: opts.app,
      suite: opts.suite ?? (opts.cases ? null : "smoke"),
      cases: opts.cases,
      layer: "live",
    });
    const appFilter = opts.app
      ? String(opts.app)
          .split(",")
          .map((s) => s.trim().toLowerCase())
          .filter(Boolean)
      : null;

    for (const c of selected) {
      const targetApps = appFilter ? c.apps.filter((a) => appFilter.includes(a)) : c.apps;
      for (const app of targetApps) {
        for (let repeat = 1; repeat <= opts.repeat; repeat++) {
          items.push({
            id: c.id,
            app,
            fixture: c.fixture,
            mode: c.mode,
            repeat,
            estTurns: c.estTurns ?? 1,
            estRequests: (c.estTurns ?? 1) * 6,
            feature: c.feature,
            source: c,
          });
        }
      }
    }
  }

  // Enforce --max-turns and --max-requests budget caps cleanly at planning time too
  const planned = [];
  let estTurns = 0;
  let estRequests = 0;
  let truncatedByBudget = false;
  for (const item of items) {
    if (estTurns + item.estTurns > opts.maxTurns || estRequests + item.estRequests > opts.maxRequests) {
      truncatedByBudget = true;
      break;
    }
    planned.push(item);
    estTurns += item.estTurns;
    estRequests += item.estRequests;
  }

  return {
    runId,
    layer: opts.layer,
    outDir,
    repeat: opts.repeat,
    pacingSec: opts.pacingSec,
    timeoutSec: opts.timeoutSec ?? DEFAULT_TURN_TIMEOUT_SEC,
    budget: {
      maxTurns: opts.maxTurns,
      maxRequests: opts.maxRequests,
      estTurns,
      estRequests,
      totalCandidateAttempts: items.length,
      plannedAttempts: planned.length,
      truncatedByBudget,
      tokensExpected: opts.layer === "stub" ? 0 : null,
    },
    apps: [...new Set(planned.map((p) => p.app))],
    attempts: planned,
  };
}

/**
 * Detect whether a case outcome represents a gateway error (HTTP 429/5xx) for three-strike tracking (§13.5).
 */
export function isGatewayErrorOutcome(outcome) {
  if (!outcome) return false;
  if (outcome.verdict === "GATEWAY_ERROR") return true;
  if (outcome.gatewayError === true) return true;
  const status = Number(outcome.httpStatus || 0);
  if (status === 429 || status >= 500) return true;
  const msg = String(outcome.error || "");
  return /\b(429|500|502|503|504)\b|rate[- ]?limit|gateway/i.test(msg);
}

// ─────────────────────────────────────────────────────────────── Live Attempt Driver (§13.2)

function defaultPaneExec(args, { timeoutMs = 120_000 } = {}) {
  const res = spawnSync(PANE_SH, args, { encoding: "utf8", timeout: timeoutMs, maxBuffer: 16 * 1024 * 1024 });
  return {
    status: res.status ?? (res.error ? 1 : 0),
    stdout: (res.stdout || "").trim(),
    stderr: (res.stderr || "").trim(),
    error: res.error ? res.error.message : null,
  };
}

function defaultInspectExec(app, winTitle = "") {
  const args = [INSPECT_MJS, app];
  if (winTitle) args.push(winTitle);
  const res = spawnSync(process.execPath, args, { encoding: "utf8", timeout: 60_000, maxBuffer: 16 * 1024 * 1024 });
  if (res.status !== 0) {
    return { ok: false, error: (res.stderr || res.stdout || `inspect exit ${res.status}`).trim() };
  }
  try {
    return { ok: true, data: JSON.parse(res.stdout) };
  } catch (err) {
    return { ok: false, error: `inspect JSON parse failed: ${err.message}` };
  }
}

function parseTranscriptFallback(paneText = "") {
  const lines = String(paneText).split(/\r?\n/);
  const failed = lines.filter((l) => /✕|⚠\s*\d+\s*ok,\s*[1-9]\d*\s*failed/i.test(l));
  const gatewayMatch = String(paneText).match(/\bHTTP\s*(429|500|502|503|504)\b|rate[- ]?limit|gateway\s+error/i);
  return {
    answer: String(paneText).trim(),
    actions: failed.map((line) => ({ ok: false, verb: "unknown", error: line.trim() })),
    cards: [],
    notices: [],
    gatewayError: Boolean(gatewayMatch),
    httpStatus: gatewayMatch && gatewayMatch[1] ? Number(gatewayMatch[1]) : 0,
  };
}

function detectGatewayStatus(transcript, paneText = "") {
  const text = [transcript?.answer || "", ...(transcript?.notices || []), String(paneText || "")].join("\n");
  const m = text.match(/\b(?:HTTP\s*)?(429|500|502|503|504)\b/i);
  if (m) return Number(m[1]);
  if (/rate[- ]?limit|gateway\s+(?:error|timeout|unavailable)/i.test(text)) return 503;
  return 0;
}

/**
 * Execute one live-model attempt against real Office via `pane.sh` and `office-inspect.mjs`,
 * integrating lazy-loaded `transcript-parser.mjs`, `oracle-diff.mjs`, and `evidence.mjs`.
 * Guarantees `close-doc` in `finally` so zero scratch documents leak.
 */
export async function executeLiveAttempt(
  attempt,
  {
    outDir,
    timeoutSec = DEFAULT_TURN_TIMEOUT_SEC,
    paneExec = defaultPaneExec,
    inspectExec = defaultInspectExec,
    modules = {},
  } = {},
) {
  const t0 = Date.now();
  const caseDef = attempt.source || {};
  const caseDir = join(outDir, attempt.app, attempt.id, String(attempt.repeat));
  ensurePrivateDir(caseDir);

  const evidenceFiles = [];
  let winTitle = "";
  let createdDoc = false;

  try {
    // 1. Fresh scratch document (never touch user's open documents)
    const created = paneExec(["new-doc", attempt.app], { timeoutMs: 30_000 });
    if (created.status !== 0) {
      return {
        verdict: "HARNESS_ERROR",
        durationMs: Date.now() - t0,
        error: `new-doc failed (exit ${created.status}): ${created.stderr || created.stdout}`,
      };
    }
    winTitle = created.stdout.split(/\r?\n/).pop()?.trim() || "";
    createdDoc = true;

    // 2. Open / focus the llm-office task pane
    const opened = paneExec(["open", attempt.app, winTitle], { timeoutMs: 35_000 });
    if (opened.status !== 0) {
      return {
        verdict: "HARNESS_ERROR",
        durationMs: Date.now() - t0,
        error: `open pane failed (exit ${opened.status}): ${opened.stderr || opened.stdout}`,
      };
    }

    // 3. Start a clean chat and set editing mode explicitly (R11)
    paneExec(["press", attempt.app, "+", winTitle], { timeoutMs: 15_000 });
    if (attempt.mode && ["Read", "Review", "Append", "Auto"].includes(attempt.mode)) {
      paneExec(["mode", attempt.app, attempt.mode, winTitle], { timeoutMs: 15_000 });
    }

    // 4. Before oracle + before screenshot
    const beforeRes = inspectExec(attempt.app, winTitle);
    const oracleBefore = beforeRes.ok ? beforeRes.data : null;
    if (oracleBefore) {
      writeFileSync(join(caseDir, "oracle.before.json"), `${JSON.stringify(oracleBefore, null, 2)}\n`, "utf8");
      evidenceFiles.push("oracle.before.json");
    }
    const shotBeforePath = join(caseDir, "shot-before.png");
    const shotBefore = paneExec(["screenshot", attempt.app, shotBeforePath, winTitle], { timeoutMs: 15_000 });
    if (shotBefore.status === 0 && existsSync(shotBeforePath)) evidenceFiles.push("shot-before.png");

    // 5. Send prompt and wait for turn completion
    const prompt = caseDef.prompt || "";
    writeFileSync(join(caseDir, "prompt.txt"), `${prompt}\n`, "utf8");
    evidenceFiles.push("prompt.txt");

    let turnStatus = 0;
    let turnError = null;
    if (prompt) {
      const askRes = paneExec(["ask", attempt.app, prompt, winTitle, String(timeoutSec)], {
        timeoutMs: (timeoutSec + 30) * 1000,
      });
      turnStatus = askRes.status;
      if (turnStatus !== 0) {
        turnError = askRes.stderr || askRes.stdout || `ask exited ${turnStatus}`;
      }
      // If pane.sh ask only submits without waiting in older variants, wait-turn handles completion cleanly.
      if (turnStatus === 0 && !askRes.stdout) {
        const waitRes = paneExec(["wait-turn", attempt.app, winTitle, String(timeoutSec)], {
          timeoutMs: (timeoutSec + 30) * 1000,
        });
        turnStatus = waitRes.status;
        if (turnStatus !== 0) turnError = waitRes.stderr || waitRes.stdout || `wait-turn exited ${turnStatus}`;
      }
    }

    // 6. Expand disclosures + dump structured AX JSON + plain text
    const expandRes = paneExec(["expand-all", attempt.app, winTitle], { timeoutMs: 25_000 });
    if (expandRes.status !== 0) {
      paneExec(["trace", attempt.app, winTitle], { timeoutMs: 25_000 });
    }
    const dumpRes = paneExec(["dump-json", attempt.app, winTitle], { timeoutMs: 20_000 });
    const readRes = paneExec(["read", attempt.app, winTitle], { timeoutMs: 20_000 });
    const paneText = readRes.stdout || "";
    writeFileSync(join(caseDir, "pane.txt"), `${paneText}\n`, "utf8");
    evidenceFiles.push("pane.txt");

    let axTree = null;
    if (dumpRes.status === 0 && dumpRes.stdout) {
      try {
        axTree = JSON.parse(dumpRes.stdout);
        writeFileSync(join(caseDir, "pane.ax.json"), `${JSON.stringify(axTree, null, 2)}\n`, "utf8");
        evidenceFiles.push("pane.ax.json");
      } catch {
        // Fallback to text parser when dump-json output is non-JSON.
      }
    }

    // 7. Parse transcript via transcript-parser.mjs (if integrated) or fallback
    let transcript;
    if (modules.transcriptParser?.parsePaneAxTree && axTree) {
      transcript = modules.transcriptParser.parsePaneAxTree(axTree);
    } else if (modules.transcriptParser?.parsePaneTextFallback) {
      transcript = modules.transcriptParser.parsePaneTextFallback(paneText);
    } else {
      transcript = parseTranscriptFallback(paneText);
    }
    writeFileSync(join(caseDir, "transcript.json"), `${JSON.stringify(transcript, null, 2)}\n`, "utf8");
    evidenceFiles.push("transcript.json");

    // 8. Run card script steps (Apply / DELETE confirmation / Undo / Redo) with step snapshots
    const cardSteps = [];
    const runCardStep = (label, args) => {
      const r = paneExec(args, { timeoutMs: 30_000 });
      const snap = inspectExec(attempt.app, winTitle);
      const stepIdx = cardSteps.length + 1;
      if (snap.ok) {
        const fname = `oracle.step-${stepIdx}.json`;
        writeFileSync(join(caseDir, fname), `${JSON.stringify(snap.data, null, 2)}\n`, "utf8");
        evidenceFiles.push(fname);
      }
      cardSteps.push({ step: stepIdx, label, status: r.status, oracleCaptured: snap.ok });
    };

    if (turnStatus === 0 && caseDef.cardScript) {
      if (caseDef.cardScript === "apply-all") {
        runCardStep("apply-all", ["press", attempt.app, "Apply all", winTitle]);
      } else if (caseDef.cardScript === "delete-confirm") {
        runCardStep("confirm-delete", ["confirm", attempt.app, winTitle]);
      } else if (caseDef.cardScript === "apply-then-undo-all") {
        runCardStep("apply-all", ["press", attempt.app, "Apply all", winTitle]);
        runCardStep("undo-all", ["press", attempt.app, "Undo all", winTitle]);
      } else if (caseDef.cardScript === "apply-undo-redo-undoall") {
        runCardStep("apply-all", ["press", attempt.app, "Apply all", winTitle]);
        runCardStep("undo", ["press", attempt.app, "Undo", winTitle]);
        runCardStep("redo", ["press", attempt.app, "Redo", winTitle]);
        runCardStep("undo-all", ["press", attempt.app, "Undo all", winTitle]);
      }
      writeFileSync(join(caseDir, "cards.json"), `${JSON.stringify(cardSteps, null, 2)}\n`, "utf8");
      evidenceFiles.push("cards.json");
    }

    // 9. After oracle + after screenshot + Office diagnostic logs
    const afterRes = inspectExec(attempt.app, winTitle);
    const oracleAfter = afterRes.ok ? afterRes.data : null;
    if (oracleAfter) {
      writeFileSync(join(caseDir, "oracle.after.json"), `${JSON.stringify(oracleAfter, null, 2)}\n`, "utf8");
      evidenceFiles.push("oracle.after.json");
    }
    const shotAfterPath = join(caseDir, "shot-after.png");
    const shotAfter = paneExec(["screenshot", attempt.app, shotAfterPath, winTitle], { timeoutMs: 15_000 });
    if (shotAfter.status === 0 && existsSync(shotAfterPath)) evidenceFiles.push("shot-after.png");

    const logsRes = paneExec(["logs", attempt.app, "60"], { timeoutMs: 15_000 });
    writeFileSync(join(caseDir, "diag.log.txt"), `${logsRes.stdout || ""}\n`, "utf8");
    evidenceFiles.push("diag.log.txt");

    // 10. Oracle diff, claim checks & verdict classification
    let diff = null;
    if (modules.oracleDiff?.diffOracles && oracleBefore && oracleAfter) {
      diff = modules.oracleDiff.diffOracles(attempt.app, oracleBefore, oracleAfter, {
        expected: caseDef.expectedDiff || [],
        allowCollateral: caseDef.allowCollateral || [],
      });
      writeFileSync(join(caseDir, "diff.json"), `${JSON.stringify(diff, null, 2)}\n`, "utf8");
      evidenceFiles.push("diff.json");
    }

    let claims = null;
    if (modules.oracleDiff?.checkClaims && oracleAfter && Array.isArray(caseDef.claimRules) && caseDef.claimRules.length > 0) {
      claims = modules.oracleDiff.checkClaims(transcript, oracleAfter, diff, caseDef.claimRules);
      writeFileSync(join(caseDir, "claims.json"), `${JSON.stringify(claims, null, 2)}\n`, "utf8");
      evidenceFiles.push("claims.json");
    }

    const httpStatus = detectGatewayStatus(transcript, paneText);
    const failedActions = (transcript?.actions || []).filter((a) => a && a.ok === false);

    const claimsFailed = Boolean(claims && (Array.isArray(claims) ? claims.some((c) => !c.ok) : claims.ok === false));

    let verdict = "PASS";
    let error = turnError;
    if (turnStatus === 76) {
      verdict = "STUCK";
    } else if (turnStatus === 124) {
      verdict = "TIMEOUT";
    } else if (turnStatus === 75) {
      verdict = "HARNESS_ERROR";
    } else if (httpStatus === 429 || httpStatus >= 500) {
      verdict = "GATEWAY_ERROR";
      error = error || `HTTP ${httpStatus} reported in pane`;
    } else if (turnStatus !== 0) {
      verdict = "HARNESS_ERROR";
    } else if (modules.evidence?.classifyVerdict) {
      const classified = modules.evidence.classifyVerdict({
        diff,
        claims,
        transcript,
        expectFailedActions: Boolean(caseDef.expectFailedActions),
      });
      verdict = typeof classified === "string" ? classified : classified?.verdict || "PASS";
    } else if (diff && (diff.missing?.length > 0 || diff.collateral?.length > 0)) {
      verdict = "FAIL_PLUGIN";
    } else if (claimsFailed) {
      verdict = "CLAIM_MISMATCH";
    } else if (failedActions.length > 0) {
      verdict = "FAIL_PLUGIN";
      error = failedActions.map((a) => a.error || a.verb).join("; ");
    }

    const durationMs = Date.now() - t0;
    const verdictPayload = {
      case: attempt.id,
      id: attempt.id,
      app: attempt.app,
      repeat: attempt.repeat,
      verdict,
      httpStatus: httpStatus || undefined,
      actions: { total: (transcript?.actions || []).length, failed: failedActions.length },
      durationMs,
      error: error || null,
      evidence: evidenceFiles,
    };

    if (modules.evidence?.writeEvidenceBundle) {
      const bundleRes = await modules.evidence.writeEvidenceBundle(
        dirname(outDir),
        { runId: basename(outDir) },
        {
          app: attempt.app,
          case: attempt.id,
          repeat: attempt.repeat,
          prompt,
          paneText,
          paneAx: axTree,
          transcript,
          oracleBefore,
          oracleAfter,
          diff,
          claims,
          diagLog: logsRes.stdout || "",
          verdict: verdictPayload,
          scanPaths: [shotBeforePath, shotAfterPath].filter((p) => existsSync(p)),
        },
      );
      if (bundleRes?.verdict === "SECRET_LEAK" || bundleRes?.secretLeak) {
        verdict = "SECRET_LEAK";
        verdictPayload.verdict = "SECRET_LEAK";
      }
    } else {
      writeFileSync(join(caseDir, "verdict.json"), `${JSON.stringify(verdictPayload, null, 2)}\n`, "utf8");
    }

    return {
      verdict,
      httpStatus,
      gatewayError: verdict === "GATEWAY_ERROR",
      durationMs,
      turnsUsed: attempt.estTurns ?? 1,
      requestsUsed: Math.max(1, (transcript?.actions || []).length + 1),
      error,
    };
  } finally {
    // Always close the scratch document so user's workspace stays completely clean.
    if (createdDoc) {
      paneExec(["close-doc", attempt.app, winTitle], { timeoutMs: 20_000 });
    }
  }
}

/**
 * Execute a resolved plan with §13.5 guardrails:
 *  - pacing between turns
 *  - strict max-turns & max-requests caps
 *  - three-strike consecutive gateway-error abort
 *  - immediate stop on SECRET_LEAK
 *  - 1x automatic retry on HARNESS_ERROR (§15.2)
 */
export async function runWithGuardrails({
  plan,
  runAttempt,
  sleep = (ms) => new Promise((r) => setTimeout(r, ms)),
  onProgress = null,
  threeStrikeLimit = THREE_STRIKE_LIMIT,
}) {
  const results = [];
  let turnsUsed = 0;
  let requestsUsed = 0;
  let consecutiveGatewayErrors = 0;
  let stopReason = null;

  for (let i = 0; i < plan.attempts.length; i++) {
    const attempt = plan.attempts[i];
    if (turnsUsed + attempt.estTurns > plan.budget.maxTurns) {
      stopReason = "BUDGET_REACHED";
      break;
    }
    if (requestsUsed >= plan.budget.maxRequests && plan.layer === "live") {
      stopReason = "REQUEST_BUDGET_REACHED";
      break;
    }
    if (i > 0 && plan.pacingSec > 0) {
      await sleep(plan.pacingSec * 1000);
    }

    let outcome = await runAttempt(attempt, { attemptIndex: i, retry: 0 });
    if (outcome?.verdict === "HARNESS_ERROR") {
      outcome = await runAttempt(attempt, { attemptIndex: i, retry: 1 });
    }

    const turnsSpent = Number.isFinite(outcome?.turnsUsed) ? outcome.turnsUsed : attempt.estTurns;
    const reqsSpent = Number.isFinite(outcome?.requestsUsed) ? outcome.requestsUsed : attempt.estRequests;
    turnsUsed += turnsSpent;
    requestsUsed += reqsSpent;

    const record = {
      id: attempt.id,
      app: attempt.app,
      repeat: attempt.repeat,
      verdict: outcome?.verdict ?? "HARNESS_ERROR",
      durationMs: outcome?.durationMs ?? 0,
      turnsUsed: turnsSpent,
      requestsUsed: reqsSpent,
      error: outcome?.error ?? null,
    };
    results.push(record);
    if (typeof onProgress === "function") onProgress(record, { turnsUsed, requestsUsed });

    if (record.verdict === "SECRET_LEAK") {
      stopReason = "SECRET_LEAK";
      break;
    }

    if (isGatewayErrorOutcome(outcome)) {
      consecutiveGatewayErrors += 1;
      if (consecutiveGatewayErrors >= threeStrikeLimit) {
        stopReason = "GATEWAY_THREE_STRIKE";
        break;
      }
    } else {
      consecutiveGatewayErrors = 0;
    }
  }

  return {
    runId: plan.runId,
    layer: plan.layer,
    completed: results.length,
    planned: plan.attempts.length,
    turnsUsed,
    requestsUsed,
    consecutiveGatewayErrors,
    stopReason,
    ok: stopReason === null && results.every((r) => r.verdict === "PASS"),
    results,
  };
}

function ensurePrivateDir(dir) {
  mkdirSync(dir, { recursive: true, mode: 0o700 });
  try {
    chmodSync(dir, 0o700);
  } catch {
    // Non-fatal on filesystems without POSIX chmod support.
  }
}

function formatPlanSummary(plan) {
  const lines = [
    `llm-office suite plan (dry-run)`,
    `  runId:      ${plan.runId}`,
    `  layer:      ${plan.layer}`,
    `  apps:       ${plan.apps.join(", ") || "(none)"}`,
    `  outDir:     ${plan.outDir}`,
    `  repeat:     ${plan.repeat}`,
    `  pacingSec:  ${plan.pacingSec}`,
    `  attempts:   ${plan.budget.plannedAttempts} / ${plan.budget.totalCandidateAttempts}${plan.budget.truncatedByBudget ? " (capped by budget)" : ""}`,
    `  budget:     ${plan.budget.estTurns}/${plan.budget.maxTurns} turns, ${plan.budget.estRequests}/${plan.budget.maxRequests} est. requests`,
    `  cases:`,
  ];
  for (const a of plan.attempts) {
    lines.push(`    - [${a.app}] ${a.id} (repeat ${a.repeat}, mode=${a.mode}, fixture=${a.fixture})`);
  }
  return lines.join("\n");
}

export async function main(argv = process.argv.slice(2), deps = {}) {
  const opts = parseRunSuiteArgs(argv);
  if (opts.help) {
    process.stdout.write(USAGE);
    return 0;
  }

  const plan = resolveRunPlan(opts);
  if (opts.dryRun) {
    if (opts.json) {
      process.stdout.write(`${JSON.stringify(plan, null, 2)}\n`);
    } else {
      process.stdout.write(`${formatPlanSummary(plan)}\n`);
    }
    return 0;
  }

  ensurePrivateDir(plan.outDir);
  const ledgerPath = join(plan.outDir, "ledger.jsonl");
  const runMetaPath = join(plan.outDir, "run.json");
  const startedAt = new Date().toISOString();

  // Lazily load peer harness modules so integrated runs use transcript-parser, oracle-diff & evidence.
  const [evidence, oracleDiff, transcriptParser] = await Promise.all([
    loadOptionalHarnessModule("evidence.mjs"),
    loadOptionalHarnessModule("oracle-diff.mjs"),
    loadOptionalHarnessModule("transcript-parser.mjs"),
  ]);
  const modules = { evidence, oracleDiff, transcriptParser };

  let summary;
  if (plan.layer === "stub") {
    const detPlan = plan.attempts.map((a) => a.source);
    const stubResult = await runDeterministicPlan(detPlan, {
      outDir: plan.outDir,
      executor: deps.deterministicExecutor ?? null,
      transport: deps.transport ?? "http",
      onProgress: ({ record }) => {
        appendFileSync(ledgerPath, `${JSON.stringify(record)}\n`, "utf8");
      },
    });
    summary = {
      runId: plan.runId,
      layer: "stub",
      startedAt,
      finishedAt: new Date().toISOString(),
      outDir: plan.outDir,
      tokensUsed: 0,
      modules: {
        evidence: Boolean(evidence),
        oracleDiff: Boolean(oracleDiff),
        transcriptParser: Boolean(transcriptParser),
      },
      ...stubResult,
    };
  } else {
    const attemptRunner =
      typeof deps.runAttempt === "function"
        ? deps.runAttempt
        : (attempt) =>
            executeLiveAttempt(attempt, {
              outDir: plan.outDir,
              timeoutSec: plan.timeoutSec,
              paneExec: deps.paneExec ?? defaultPaneExec,
              inspectExec: deps.inspectExec ?? defaultInspectExec,
              modules,
            });

    summary = await runWithGuardrails({
      plan,
      runAttempt: attemptRunner,
      sleep: deps.sleep,
      onProgress: (record) => {
        appendFileSync(ledgerPath, `${JSON.stringify(record)}\n`, "utf8");
      },
    });
    summary.startedAt = startedAt;
    summary.finishedAt = new Date().toISOString();
    summary.outDir = plan.outDir;
    summary.modules = {
      evidence: Boolean(evidence),
      oracleDiff: Boolean(oracleDiff),
      transcriptParser: Boolean(transcriptParser),
    };
  }

  writeFileSync(runMetaPath, `${JSON.stringify(summary, null, 2)}\n`, "utf8");
  if (opts.json) {
    process.stdout.write(`${JSON.stringify(summary, null, 2)}\n`);
  } else {
    process.stdout.write(`Run ${plan.runId} (${plan.layer}) finished: ok=${summary.ok}, out=${plan.outDir}\n`);
  }
  return summary.ok ? 0 : 1;
}

const isMain = process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url);
if (isMain) {
  main().then(
    (code) => process.exit(code),
    (err) => {
      process.stderr.write(`run-suite error: ${err?.message || err}\n`);
      process.exit(2);
    },
  );
}
