#!/usr/bin/env node
// Host-side Tart VM orchestrator for isolated, per-app live testing of llm-office.
// Implements CLAUDETESTPLAN.md §8.4, §17.1, §17.3, and §26.1.
//
// Host isolation guarantee: this module and its imports ONLY talk to Tart, SSH, SCP,
// rsync, and host prerequisite checks. All UI automation lives strictly inside the VM guest.
// Pure ESM, zero external dependencies.

import { spawn, spawnSync } from "node:child_process";
import { createHash } from "node:crypto";
import {
  chmodSync,
  existsSync,
  mkdirSync,
  readdirSync,
  readFileSync,
  rmSync,
  statSync,
  unlinkSync,
  writeFileSync,
} from "node:fs";
import { homedir } from "node:os";
import { dirname, join, relative, resolve } from "node:path";
import { fileURLToPath } from "node:url";

import { APPS, REGRESSION_MAP, selectCases } from "../suites.mjs";

const HERE = dirname(fileURLToPath(import.meta.url));
const REPO_ROOT = resolve(HERE, "../../..");

export const MAX_CONCURRENT_GUESTS = 2;
export const RECOMMENDED_FREE_DISK_GB = 200;
export const DEFAULT_GOLDEN_IMAGE = "golden-office";
export const GUEST_USER = "admin";
export const GUEST_ROOT = `/Users/${GUEST_USER}/llmo`;

export const DEFAULT_GUEST_RESOURCES = Object.freeze({
  cpu: 8,
  memoryMb: 16384,
  display: "1920x1200",
  diskGb: 120,
});

export const DEFAULT_BUDGET = Object.freeze({
  maxTurns: 300,
  maxRequests: 2000,
  turnSec: 600,
  jobSec: 7200,
  pacingSec: 5,
});

export const SSH_OPTS = Object.freeze([
  "-o",
  "BatchMode=yes",
  "-o",
  "StrictHostKeyChecking=accept-new",
  "-o",
  "ConnectTimeout=10",
]);

const USAGE = `llm-office isolated VM orchestrator (Tart + SSH/rsync)

Usage:
  node tools/live/vm/orchestrate.mjs doctor [--json]
  node tools/live/vm/orchestrate.mjs up <app> [--layer live|stub] [--build pages|local:<sha>] [--golden <name>] [--run-id <id>]
  node tools/live/vm/orchestrate.mjs job <vm-name> <suite> [--cases X-01,X-08] [--repeat N] [--max-turns N]
  node tools/live/vm/orchestrate.mjs pull <vm-name> [--out <dir>]
  node tools/live/vm/orchestrate.mjs down <vm-name>
  node tools/live/vm/orchestrate.mjs cycle <apps> <suites> [--layer live|stub] [--repeat N] [--max-turns N] [--max-guests 2] [--dry-run] [--json]
  node tools/live/vm/orchestrate.mjs report <run-dir-or-run-id>
  node tools/live/vm/orchestrate.mjs watch <vm-name>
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

export function vmNameFor(runId, app) {
  return `run-${runId}-${app}`;
}

export function sshKeyPath(home = homedir()) {
  return join(home, ".ssh", "llmo_guest_ed25519");
}

export function knownHostsPath(home = homedir()) {
  return join(home, ".ssh", "llmo_known_hosts");
}

export function resultsRootDir(home = homedir()) {
  return join(home, "llmo-live-results");
}

export function sshArgsFor(ip, { home = homedir(), user = GUEST_USER } = {}) {
  return [
    "-i",
    sshKeyPath(home),
    ...SSH_OPTS,
    "-o",
    `UserKnownHostsFile=${knownHostsPath(home)}`,
    `${user}@${ip}`,
  ];
}

// ─────────────────────────────────────────────────────────────── Pure Planning & Validation Helpers

/**
 * Build a §26.2 job specification JSON object.
 */
export function buildJobSpec({
  runId = makeRunId(),
  app,
  layer = "live",
  suite = null,
  suites = null,
  cases = null,
  repeat = null,
  maxTurns = DEFAULT_BUDGET.maxTurns,
  maxRequests = DEFAULT_BUDGET.maxRequests,
  pacingSec = null,
  timeouts = {},
  build = { source: "pages", url: null, sha256: null },
} = {}) {
  const normApp = String(app || "").toLowerCase();
  if (!APPS.includes(normApp)) {
    throw new Error(`Invalid app "${app}" (expected one of: ${APPS.join(", ")})`);
  }
  const normLayer = String(layer || "live").toLowerCase();
  if (!["live", "stub"].includes(normLayer)) {
    throw new Error(`Invalid layer "${layer}" (expected "live" or "stub")`);
  }

  let resolvedCases;
  if (normLayer === "stub" && cases) {
    resolvedCases = Array.isArray(cases) ? cases : String(cases).split(",").map((s) => s.trim()).filter(Boolean);
  } else if (normLayer === "stub") {
    resolvedCases = ["sweep"];
  } else {
    const selected = selectCases({
      app: normApp,
      suite: suites ?? suite ?? (cases ? null : "smoke"),
      cases,
      layer: "live",
    });
    resolvedCases = selected.map((c) => c.id);
  }

  const resolvedRepeat = repeat ?? (normLayer === "stub" ? 1 : 3);
  if (!Number.isInteger(resolvedRepeat) || resolvedRepeat < 1) {
    throw new Error(`Invalid repeat "${resolvedRepeat}"`);
  }
  if (!Number.isInteger(maxTurns) || maxTurns < 1) {
    throw new Error(`Invalid maxTurns "${maxTurns}"`);
  }
  if (!Number.isInteger(maxRequests) || maxRequests < 1) {
    throw new Error(`Invalid maxRequests "${maxRequests}"`);
  }

  const effectivePacing = pacingSec ?? (normLayer === "stub" ? 0 : DEFAULT_BUDGET.pacingSec);
  const label = suites || suite || (Array.isArray(cases) ? "custom" : cases || "smoke");

  return {
    id: `${runId}-${normApp}-${String(label).replace(/[^a-zA-Z0-9_-]+/g, "_")}`,
    runId,
    app: normApp,
    layer: normLayer,
    build: {
      source: build?.source ?? "pages",
      url: build?.url ?? null,
      sha256: build?.sha256 ?? null,
    },
    cases: resolvedCases,
    repeat: resolvedRepeat,
    maxTurns,
    maxRequests,
    timeouts: {
      turnSec: Number(timeouts.turnSec) || DEFAULT_BUDGET.turnSec,
      jobSec: Number(timeouts.jobSec) || DEFAULT_BUDGET.jobSec,
    },
    pacingSec: effectivePacing,
  };
}

/**
 * Build the remote shell commands that configure settings inside a clone.
 * For the live layer, secrets are transferred via scp (never CLI args), locked to 0600,
 * synced into Office storage, and immediately wiped with `rm -P` (§17.3).
 * For the stub layer, no host secrets ever enter the guest.
 */
export function buildSecretSyncCommands({
  layer = "live",
  remoteRepoDir = `${GUEST_ROOT}/repo`,
  remoteSecretPath = `${GUEST_ROOT}/secrets/config.json`,
  stubBaseUrl = "https://localhost:8443/v1",
} = {}) {
  if (layer === "stub") {
    return {
      transferSecret: false,
      commands: [
        `cd ${remoteRepoDir} && node scripts/config.mjs set --base-url ${stubBaseUrl} --model scripted --auth none --sync`,
      ],
    };
  }
  return {
    transferSecret: true,
    commands: [
      `chmod 600 ${remoteSecretPath}`,
      `cd ${remoteRepoDir} && node scripts/config.mjs import ${remoteSecretPath} --sync`,
      `rm -P ${remoteSecretPath}`,
    ],
  };
}

/**
 * Plan a multi-app test cycle obeying Apple Virtualization's max-2-guest limit (§3.1, §17.1),
 * host memory pressure throttling, per-run turn/request budget caps, secret cleanup,
 * and guaranteed guest teardown.
 */
export function planCycle({
  apps = APPS,
  suites = ["smoke"],
  cases = null,
  layer = "live",
  repeat = null,
  maxTurns = DEFAULT_BUDGET.maxTurns,
  maxRequests = DEFAULT_BUDGET.maxRequests,
  maxGuests = MAX_CONCURRENT_GUESTS,
  golden = DEFAULT_GOLDEN_IMAGE,
  runId = makeRunId(),
  memoryPressure = "normal",
  build = { source: "pages", url: null, sha256: null },
} = {}) {
  const appList = (Array.isArray(apps) ? apps : String(apps).split(","))
    .map((a) => a.trim().toLowerCase())
    .filter(Boolean);
  if (appList.length === 0) throw new Error("planCycle requires at least one app");
  for (const a of appList) {
    if (!APPS.includes(a)) throw new Error(`Unknown app "${a}" (expected one of: ${APPS.join(", ")})`);
  }

  const requestedCap = Math.max(1, Math.min(Number(maxGuests) || MAX_CONCURRENT_GUESTS, MAX_CONCURRENT_GUESTS));
  const pressure = String(memoryPressure || "normal").toLowerCase();
  const effectiveMaxGuests = pressure === "warn" || pressure === "critical" ? 1 : requestedCap;

  const perAppTurns = Math.max(1, Math.floor(maxTurns / appList.length));
  const perAppRequests = Math.max(1, Math.floor(maxRequests / appList.length));
  const secretPlan = buildSecretSyncCommands({ layer });

  const jobs = appList.map((app) => {
    const jobSpec = buildJobSpec({
      runId,
      app,
      layer,
      suites,
      cases,
      repeat,
      maxTurns: perAppTurns,
      maxRequests: perAppRequests,
      build,
    });
    return {
      app,
      vmName: vmNameFor(runId, app),
      golden,
      layer,
      transferSecret: secretPlan.transferSecret,
      secretCommands: secretPlan.commands,
      jobSpec,
      steps: [
        "up:clone-and-boot-headless",
        secretPlan.transferSecret ? "up:scp-secret-sync-and-wipe" : "up:configure-stub-only",
        "up:sideload-manifest",
        "job:rsync-spool-and-heartbeat",
        "pull:rsync-results-and-secret-scan",
        "down:stop-and-delete-clone",
      ],
    };
  });

  const waves = [];
  for (let i = 0; i < jobs.length; i += effectiveMaxGuests) {
    waves.push(jobs.slice(i, i + effectiveMaxGuests));
  }

  return {
    runId,
    layer,
    golden,
    memoryPressure: pressure,
    maxGuests: effectiveMaxGuests,
    budget: {
      totalMaxTurns: maxTurns,
      totalMaxRequests: maxRequests,
      perAppMaxTurns: perAppTurns,
      perAppMaxRequests: perAppRequests,
    },
    waves,
    totalGuests: jobs.length,
  };
}

// ─────────────────────────────────────────────────────────────── Doctor / Host Prerequisites

function runQuickCmd(cmd, args) {
  const res = spawnSync(cmd, args, { encoding: "utf8", timeout: 10_000 });
  return {
    ok: res.status === 0,
    status: res.status,
    stdout: (res.stdout || "").trim(),
    stderr: (res.stderr || "").trim(),
  };
}

function parseFreeDiskGb(dfOutput) {
  // Parse `df -k /` second line: Filesystem 1024-blocks Used Available Capacity ...
  const lines = String(dfOutput || "").trim().split(/\r?\n/);
  if (lines.length < 2) return null;
  const cols = lines[1].trim().split(/\s+/);
  const availKb = Number(cols[3]);
  if (!Number.isFinite(availKb)) return null;
  return Math.round((availKb / (1024 * 1024)) * 10) / 10;
}

/**
 * Check host prerequisites for running isolated Tart VMs (§5, §8.4).
 * Accepts optional `probes` object for pure unit testing without running host commands.
 */
export function checkHostPrerequisites(probes = null) {
  const home = probes?.home ?? homedir();
  const resultsDir = resultsRootDir(home);
  const keyFile = sshKeyPath(home);
  const goldenManifest = join(resultsDir, "golden-office.manifest.json");

  const arch = probes?.arch ?? runQuickCmd("uname", ["-m"]).stdout;
  const osVersion = probes?.osVersion ?? runQuickCmd("sw_vers", ["-productVersion"]).stdout;
  const freeDiskGb = probes && "freeDiskGb" in probes ? probes.freeDiskGb : parseFreeDiskGb(runQuickCmd("df", ["-k", "/"]).stdout);
  const tartVersion =
    probes && "tartVersion" in probes
      ? probes.tartVersion
      : (() => {
          const r = runQuickCmd("tart", ["--version"]);
          return r.ok ? r.stdout : null;
        })();
  const xcodeSelect =
    probes && "xcodeSelect" in probes
      ? probes.xcodeSelect
      : (() => {
          const r = runQuickCmd("xcode-select", ["-p"]);
          return r.ok ? r.stdout : null;
        })();
  const sshKeyExists = probes && "sshKeyExists" in probes ? probes.sshKeyExists : existsSync(keyFile);
  const resultsDirExists = probes && "resultsDirExists" in probes ? probes.resultsDirExists : existsSync(resultsDir);
  const goldenManifestExists = probes && "goldenManifestExists" in probes ? probes.goldenManifestExists : existsSync(goldenManifest);
  const runningRunGuests =
    probes && "runningRunGuests" in probes
      ? probes.runningRunGuests
      : (() => {
          if (!tartVersion) return [];
          const list = runQuickCmd("tart", ["list"]);
          if (!list.ok) return [];
          return list.stdout
            .split(/\r?\n/)
            .filter((line) => /\brun-\S+/.test(line) && /\brunning\b/i.test(line))
            .map((line) => line.trim());
        })();

  const checks = [
    { name: "arch", ok: arch === "arm64", level: arch === "arm64" ? "pass" : "error", detail: arch || "unknown" },
    { name: "macos", ok: Boolean(osVersion), level: osVersion ? "pass" : "error", detail: osVersion || "unknown" },
    {
      name: "disk",
      ok: typeof freeDiskGb === "number" && freeDiskGb >= RECOMMENDED_FREE_DISK_GB,
      level: typeof freeDiskGb === "number" && freeDiskGb >= RECOMMENDED_FREE_DISK_GB ? "pass" : "warn",
      detail: freeDiskGb != null ? `${freeDiskGb} GB free (recommended >= ${RECOMMENDED_FREE_DISK_GB} GB)` : "unknown",
    },
    {
      name: "tart",
      ok: Boolean(tartVersion),
      level: tartVersion ? "pass" : "error",
      detail: tartVersion || "missing (install: brew install cirruslabs/cli/tart)",
    },
    {
      name: "xcode-clt",
      ok: Boolean(xcodeSelect),
      level: xcodeSelect ? "pass" : "error",
      detail: xcodeSelect || "missing Command Line Tools",
    },
    {
      name: "ssh-key",
      ok: Boolean(sshKeyExists),
      level: sshKeyExists ? "pass" : "warn",
      detail: sshKeyExists ? keyFile : `missing ${keyFile}`,
    },
    {
      name: "results-dir",
      ok: Boolean(resultsDirExists),
      level: resultsDirExists ? "pass" : "warn",
      detail: resultsDirExists ? resultsDir : `not yet created (${resultsDir})`,
    },
    {
      name: "golden-manifest",
      ok: Boolean(goldenManifestExists),
      level: goldenManifestExists ? "pass" : "warn",
      detail: goldenManifestExists ? goldenManifest : `missing ${goldenManifest}`,
    },
    {
      name: "stale-guests",
      ok: runningRunGuests.length === 0,
      level: runningRunGuests.length === 0 ? "pass" : "warn",
      detail: runningRunGuests.length === 0 ? "none" : `${runningRunGuests.length} running: ${runningRunGuests.join("; ")}`,
    },
  ];

  const errors = checks.filter((c) => c.level === "error").map((c) => `${c.name}: ${c.detail}`);
  const warnings = checks.filter((c) => c.level === "warn").map((c) => `${c.name}: ${c.detail}`);

  return {
    ok: errors.length === 0,
    checks,
    errors,
    warnings,
  };
}

// ─────────────────────────────────────────────────────────────── §17.3 Secret Leak Scanner

const DEFAULT_SECRET_PATTERNS = [
  /\bsk-[A-Za-z0-9_-]{16,}\b/g,
  /\bBearer\s+[A-Za-z0-9._-]{16,}\b/g,
  /"apiKey"\s*:\s*"[^"\s]{8,}"/g,
];

function walkFiles(dir, out = []) {
  if (!existsSync(dir)) return out;
  for (const entry of readdirSync(dir, { withFileTypes: true })) {
    const full = join(dir, entry.name);
    if (entry.isDirectory()) walkFiles(full, out);
    else out.push(full);
  }
  return out;
}

/**
 * Scan every text file under `dir` for leaked secrets (§17.3).
 * Matches against either a SHA-256 hash of token-shaped substrings or credential regexes.
 * Deletes any offending file immediately and never logs the secret value.
 */
export function scanDirectoryForSecrets(dir, { secretHash = null, secretPatterns = DEFAULT_SECRET_PATTERNS, deleteOffenders = true } = {}) {
  const leaks = [];
  const files = walkFiles(dir);
  for (const file of files) {
    if (/\.(png|jpe?g|gif|webp|pdf|zip|docx|xlsx|pptx)$/i.test(file)) continue;
    let text;
    try {
      text = readFileSync(file, "utf8");
    } catch {
      continue;
    }
    let matchedReason = null;
    for (const pat of secretPatterns) {
      pat.lastIndex = 0;
      if (pat.test(text)) {
        matchedReason = "credential-pattern";
        break;
      }
    }
    if (!matchedReason && secretHash) {
      const tokens = text.match(/[A-Za-z0-9._+/=-]{12,128}/g) || [];
      for (const tok of tokens) {
        const digest = createHash("sha256").update(tok, "utf8").digest("hex");
        if (digest === secretHash) {
          matchedReason = "secret-hash-match";
          break;
        }
      }
    }
    if (matchedReason) {
      if (deleteOffenders) {
        try {
          unlinkSync(file);
        } catch {
          // ignore unlink errors
        }
      }
      leaks.push({ file: relative(dir, file), reason: matchedReason });
    }
  }
  return { ok: leaks.length === 0, scanned: files.length, leaks };
}

// ─────────────────────────────────────────────────────────────── Report Generator (§15.4)

/**
 * Resolve a `report` argument as either an explicit path or a `<run-id>` under `~/llmo-live-results/`.
 */
export function resolveRunDir(target, home = homedir()) {
  const direct = resolve(String(target));
  if (existsSync(direct)) return direct;
  const underResults = join(resultsRootDir(home), String(target));
  if (existsSync(underResults)) return underResults;
  return direct;
}

function parseLedgerFile(filePath) {
  const out = [];
  for (const line of readFileSync(filePath, "utf8").split(/\r?\n/)) {
    if (!line.trim()) continue;
    try {
      out.push(JSON.parse(line));
    } catch {
      // skip malformed lines
    }
  }
  return out;
}

/**
 * Collect ledger rows from `<runDir>/ledger.jsonl` and any nested `ledger.jsonl` files
 * (e.g. `<runDir>/<app>/ledger.jsonl` or `<runDir>/<app>/<job-id>/ledger.jsonl`),
 * deduplicating rows that appear in both merged and per-app ledgers.
 */
export function collectLedgerRows(runDir) {
  const topLedger = join(runDir, "ledger.jsonl");
  const ledgerFiles = [];
  if (existsSync(topLedger)) ledgerFiles.push(topLedger);

  for (const file of walkFiles(runDir)) {
    if (file === topLedger) continue;
    if (file.endsWith("/ledger.jsonl") || file.endsWith("\\ledger.jsonl")) {
      ledgerFiles.push(file);
    }
  }

  const seen = new Set();
  const rows = [];
  for (const file of ledgerFiles) {
    for (const row of parseLedgerFile(file)) {
      const key = JSON.stringify([row.id || row.case || "", row.app || "", row.repeat ?? 1, row.verdict || "", row.durationMs ?? 0]);
      if (seen.has(key)) continue;
      seen.add(key);
      rows.push(row);
    }
  }
  return rows;
}

export function generateCycleReport(runDir, { regressionMap = REGRESSION_MAP } = {}) {
  const rows = collectLedgerRows(runDir);

  const byCase = new Map();
  for (const row of rows) {
    const id = row.id || row.case;
    if (!id) continue;
    if (!byCase.has(id)) byCase.set(id, []);
    byCase.get(id).push(row);
  }

  const total = rows.length;
  const passed = rows.filter((r) => r.verdict === "PASS").length;

  const regLines = [
    "# Regression Report",
    "",
    "| Finding | Title | Live Cases | Status |",
    "| --- | --- | --- | --- |",
  ];
  for (const reg of regressionMap) {
    const caseRows = reg.live.flatMap((cid) => byCase.get(cid) || []);
    let status = "➖ not run";
    if (caseRows.length > 0) {
      const allPass = caseRows.every((r) => r.verdict === "PASS");
      const anyPass = caseRows.some((r) => r.verdict === "PASS");
      status = allPass ? "✅ fixed" : anyPass ? "⚠ flaky" : "❌ still failing";
    }
    regLines.push(`| ${reg.id} | ${reg.title} | ${reg.live.join(", ") || "—"} | ${status} |`);
  }

  const reportLines = [
    `# Live Test Run Report`,
    "",
    `- Run directory: \`${runDir}\``,
    `- Total attempts: ${total}`,
    `- Passed: ${passed}`,
    `- Failed/Other: ${total - passed}`,
    "",
    "## Case Summary",
    "",
    "| Case | App | Attempts | Pass Rate | Verdicts |",
    "| --- | --- | --- | --- | --- |",
  ];
  for (const [id, list] of [...byCase.entries()].sort((a, b) => a[0].localeCompare(b[0]))) {
    const p = list.filter((r) => r.verdict === "PASS").length;
    const verdicts = [...new Set(list.map((r) => r.verdict))].join(", ");
    reportLines.push(`| ${id} | ${list[0].app || "—"} | ${list.length} | ${p}/${list.length} | ${verdicts} |`);
  }

  const reportMd = `${reportLines.join("\n")}\n`;
  const regressionMd = `${regLines.join("\n")}\n`;
  if (existsSync(runDir)) {
    writeFileSync(join(runDir, "report.md"), reportMd, "utf8");
    writeFileSync(join(runDir, "regression.md"), regressionMd, "utf8");
  }
  return { reportMd, regressionMd, total, passed };
}

// ─────────────────────────────────────────────────────────────── Live Tart / SSH Operations

function execStrict(cmd, args, opts = {}) {
  const res = spawnSync(cmd, args, { encoding: "utf8", ...opts });
  if (res.status !== 0) {
    throw new Error(`${cmd} ${args.join(" ")} failed (exit ${res.status}): ${(res.stderr || res.stdout || "").trim()}`);
  }
  return (res.stdout || "").trim();
}

function sshExec(ip, remoteCmd, home = homedir()) {
  return execStrict("ssh", [...sshArgsFor(ip, { home }), remoteCmd]);
}

function getGuestIp(vmName, waitSec = 120) {
  return execStrict("tart", ["ip", vmName, "--wait", String(waitSec)], { timeout: (waitSec + 15) * 1000 });
}

async function waitForSsh(ip, { timeoutSec = 90, home = homedir() } = {}) {
  const deadline = Date.now() + timeoutSec * 1000;
  while (Date.now() < deadline) {
    const res = spawnSync("ssh", [...sshArgsFor(ip, { home }), "true"], { encoding: "utf8", timeout: 10_000 });
    if (res.status === 0) return;
    await new Promise((r) => setTimeout(r, 2000));
  }
  throw new Error(`SSH did not become ready on ${ip} within ${timeoutSec}s`);
}

function hostMemoryPressure() {
  const res = runQuickCmd("memory_pressure", ["-Q"]);
  if (!res.ok) return "normal";
  if (/critical/i.test(res.stdout)) return "critical";
  if (/warn/i.test(res.stdout)) return "warn";
  return "normal";
}

async function cmdUp(app, opts) {
  const home = homedir();
  const runId = opts.runId || makeRunId();
  const vmName = vmNameFor(runId, app);
  const golden = opts.golden || DEFAULT_GOLDEN_IMAGE;
  const layer = opts.layer || "live";

  execStrict("tart", ["clone", golden, vmName]);
  const child = spawn("tart", ["run", "--no-graphics", vmName], { detached: true, stdio: "ignore" });
  child.unref();

  const ip = getGuestIp(vmName, 120);
  await waitForSsh(ip, { timeoutSec: 90, home });

  // Push repository checkout excluding .git and node_modules
  execStrict("rsync", [
    "-a",
    "--delete",
    "--exclude",
    ".git",
    "--exclude",
    "node_modules",
    "-e",
    `ssh -i ${sshKeyPath(home)} ${SSH_OPTS.join(" ")} -o UserKnownHostsFile=${knownHostsPath(home)}`,
    `${REPO_ROOT}/`,
    `${GUEST_USER}@${ip}:${GUEST_ROOT}/repo/`,
  ]);

  const secretPlan = buildSecretSyncCommands({ layer });
  if (secretPlan.transferSecret) {
    const hostCfg = join(home, ".llm-office", "config.json");
    if (!existsSync(hostCfg)) {
      throw new Error(`Host config missing at ${hostCfg}; required for live layer`);
    }
    sshExec(ip, `mkdir -p ${GUEST_ROOT}/secrets && chmod 700 ${GUEST_ROOT}/secrets`, home);
    execStrict("scp", [
      "-q",
      "-i",
      sshKeyPath(home),
      ...SSH_OPTS,
      "-o",
      `UserKnownHostsFile=${knownHostsPath(home)}`,
      hostCfg,
      `${GUEST_USER}@${ip}:${GUEST_ROOT}/secrets/config.json`,
    ]);
  }
  for (const cmd of secretPlan.commands) {
    sshExec(ip, cmd, home);
  }
  sshExec(ip, `cd ${GUEST_ROOT}/repo && node scripts/sideload.mjs install`, home);

  return { vmName, ip, app, layer, runId };
}

async function cmdJob(vmName, suite, opts) {
  const home = homedir();
  const ip = getGuestIp(vmName, 30);
  const appMatch = vmName.match(/-(excel|word|powerpoint)$/);
  const app = opts.app || (appMatch ? appMatch[1] : "excel");
  const jobSpec = buildJobSpec({
    runId: opts.runId || makeRunId(),
    app,
    layer: opts.layer || "live",
    suite,
    cases: opts.cases,
    repeat: opts.repeat,
    maxTurns: opts.maxTurns || DEFAULT_BUDGET.maxTurns,
  });

  const tmpDir = join(resultsRootDir(home), ".spool-tmp");
  mkdirSync(tmpDir, { recursive: true, mode: 0o700 });
  const localJobFile = join(tmpDir, `${jobSpec.id}.json`);
  writeFileSync(localJobFile, `${JSON.stringify(jobSpec, null, 2)}\n`, "utf8");

  execStrict("rsync", [
    "-a",
    "-e",
    `ssh -i ${sshKeyPath(home)} ${SSH_OPTS.join(" ")} -o UserKnownHostsFile=${knownHostsPath(home)}`,
    localJobFile,
    `${GUEST_USER}@${ip}:${GUEST_ROOT}/spool/in/`,
  ]);
  rmSync(localJobFile, { force: true });

  // Poll progress.log every 15s until DONE or FAILED marker appears (§8.4)
  const remoteResultDir = `${GUEST_ROOT}/results/${jobSpec.id}`;
  const deadline = Date.now() + jobSpec.timeouts.jobSec * 1000;
  while (Date.now() < deadline) {
    const check = spawnSync(
      "ssh",
      [
        ...sshArgsFor(ip, { home }),
        `if [ -f "${remoteResultDir}/DONE" ]; then echo DONE; elif [ -f "${remoteResultDir}/FAILED" ]; then echo FAILED; else tail -n 1 "${remoteResultDir}/progress.log" 2>/dev/null || echo WAITING; fi`,
      ],
      { encoding: "utf8", timeout: 15_000 },
    );
    const out = (check.stdout || "").trim();
    if (out === "DONE" || out === "FAILED") {
      return { jobId: jobSpec.id, status: out };
    }
    process.stdout.write(`[heartbeat ${new Date().toISOString()}] ${vmName} ${jobSpec.id}: ${out || "running"}\n`);
    await new Promise((r) => setTimeout(r, 15_000));
  }
  throw new Error(`Job ${jobSpec.id} on ${vmName} exceeded timeout ${jobSpec.timeouts.jobSec}s`);
}

function cmdPull(vmName, opts) {
  const home = homedir();
  const ip = getGuestIp(vmName, 30);
  const outDir = opts.out ? resolve(opts.out) : join(resultsRootDir(home), vmName);
  mkdirSync(outDir, { recursive: true, mode: 0o700 });
  try {
    chmodSync(outDir, 0o700);
  } catch {
    // ignore
  }
  execStrict("rsync", [
    "-a",
    "-e",
    `ssh -i ${sshKeyPath(home)} ${SSH_OPTS.join(" ")} -o UserKnownHostsFile=${knownHostsPath(home)}`,
    `${GUEST_USER}@${ip}:${GUEST_ROOT}/results/`,
    `${outDir}/`,
  ]);

  const scan = scanDirectoryForSecrets(outDir);
  if (!scan.ok) {
    throw new Error(`SECRET_LEAK detected in pulled results (${scan.leaks.length} offending file(s) deleted)`);
  }
  return { outDir, scan };
}

function cmdDown(vmName) {
  spawnSync("tart", ["stop", vmName], { encoding: "utf8", timeout: 30_000 });
  execStrict("tart", ["delete", vmName], { timeout: 30_000 });
  return { vmName, deleted: true };
}

function cmdWatch(vmName) {
  const ip = getGuestIp(vmName, 30);
  execStrict("open", [`vnc://${GUEST_USER}@${ip}`]);
  return { vmName, vnc: `vnc://${GUEST_USER}@${ip}` };
}

// ─────────────────────────────────────────────────────────────── CLI Dispatch

function parseCli(argv) {
  const [command, ...rest] = argv;
  const positional = [];
  const opts = {};
  for (let i = 0; i < rest.length; i++) {
    const tok = rest[i];
    if (tok.startsWith("--")) {
      const eq = tok.indexOf("=");
      const key = (eq > 0 ? tok.slice(2, eq) : tok.slice(2)).replace(/-([a-z])/g, (_, c) => c.toUpperCase());
      if (["json", "dryRun", "help"].includes(key)) {
        opts[key] = true;
      } else {
        opts[key] = eq > 0 ? tok.slice(eq + 1) : rest[++i];
      }
    } else {
      positional.push(tok);
    }
  }
  if (opts.repeat != null) opts.repeat = Number(opts.repeat);
  if (opts.maxTurns != null) opts.maxTurns = Number(opts.maxTurns);
  if (opts.maxRequests != null) opts.maxRequests = Number(opts.maxRequests);
  if (opts.maxGuests != null) opts.maxGuests = Number(opts.maxGuests);
  return { command, positional, opts };
}

export async function main(argv = process.argv.slice(2)) {
  const { command, positional, opts } = parseCli(argv);
  if (!command || command === "help" || command === "--help" || opts.help) {
    process.stdout.write(USAGE);
    return 0;
  }

  switch (command) {
    case "doctor": {
      const report = checkHostPrerequisites();
      if (opts.json) {
        process.stdout.write(`${JSON.stringify(report, null, 2)}\n`);
      } else {
        for (const c of report.checks) {
          const icon = c.level === "pass" ? "✓" : c.level === "warn" ? "⚠" : "✗";
          process.stdout.write(`  ${icon} ${c.name}: ${c.detail}\n`);
        }
      }
      return report.ok ? 0 : 1;
    }
    case "up": {
      const app = positional[0];
      if (!app) throw new Error("up requires <app> (excel|word|powerpoint)");
      const res = await cmdUp(app, opts);
      process.stdout.write(`${JSON.stringify(res, null, 2)}\n`);
      return 0;
    }
    case "job": {
      const [vmName, suite] = positional;
      if (!vmName || !suite) throw new Error("job requires <vm-name> <suite>");
      const res = await cmdJob(vmName, suite, opts);
      process.stdout.write(`${JSON.stringify(res, null, 2)}\n`);
      return res.status === "DONE" ? 0 : 1;
    }
    case "pull": {
      const [vmName] = positional;
      if (!vmName) throw new Error("pull requires <vm-name>");
      const res = cmdPull(vmName, opts);
      process.stdout.write(`${JSON.stringify(res, null, 2)}\n`);
      return 0;
    }
    case "down": {
      const [vmName] = positional;
      if (!vmName) throw new Error("down requires <vm-name>");
      const res = cmdDown(vmName);
      process.stdout.write(`${JSON.stringify(res, null, 2)}\n`);
      return 0;
    }
    case "cycle": {
      const [appsArg, suitesArg] = positional;
      if (!appsArg || !suitesArg) throw new Error("cycle requires <apps> <suites>");
      const plan = planCycle({
        apps: appsArg,
        suites: suitesArg,
        cases: opts.cases,
        layer: opts.layer || "live",
        repeat: opts.repeat ?? null,
        maxTurns: opts.maxTurns || DEFAULT_BUDGET.maxTurns,
        maxRequests: opts.maxRequests || DEFAULT_BUDGET.maxRequests,
        maxGuests: opts.maxGuests || MAX_CONCURRENT_GUESTS,
        golden: opts.golden || DEFAULT_GOLDEN_IMAGE,
        memoryPressure: hostMemoryPressure(),
      });
      if (opts.dryRun) {
        process.stdout.write(`${JSON.stringify(plan, null, 2)}\n`);
        return 0;
      }
      const runDir = join(resultsRootDir(), plan.runId);
      mkdirSync(runDir, { recursive: true, mode: 0o700 });
      for (const wave of plan.waves) {
        await Promise.all(
          wave.map(async (item) => {
            let started = false;
            try {
              const upInfo = await cmdUp(item.app, { runId: plan.runId, golden: item.golden, layer: item.layer });
              started = true;
              await cmdJob(upInfo.vmName, suitesArg, {
                app: item.app,
                runId: plan.runId,
                layer: item.layer,
                cases: opts.cases,
                repeat: item.jobSpec.repeat,
                maxTurns: item.jobSpec.maxTurns,
              });
              cmdPull(upInfo.vmName, { out: join(runDir, item.app) });
            } finally {
              if (started) cmdDown(item.vmName);
            }
          }),
        );
      }
      const mergedRows = collectLedgerRows(runDir);
      if (mergedRows.length > 0) {
        writeFileSync(
          join(runDir, "ledger.jsonl"),
          `${mergedRows.map((row) => JSON.stringify(row)).join("\n")}\n`,
          "utf8",
        );
      }
      const rep = generateCycleReport(runDir);
      process.stdout.write(`Cycle ${plan.runId} complete: ${rep.passed}/${rep.total} passed -> ${runDir}\n`);
      return 0;
    }
    case "report": {
      const [runTarget] = positional;
      if (!runTarget) throw new Error("report requires <run-dir-or-run-id>");
      const rep = generateCycleReport(resolveRunDir(runTarget));
      process.stdout.write(rep.reportMd);
      return 0;
    }
    case "watch": {
      const [vmName] = positional;
      if (!vmName) throw new Error("watch requires <vm-name>");
      const res = cmdWatch(vmName);
      process.stdout.write(`${JSON.stringify(res, null, 2)}\n`);
      return 0;
    }
    default:
      throw new Error(`Unknown subcommand "${command}"`);
  }
}

const isMain = process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url);
if (isMain) {
  main().then(
    (code) => process.exit(code),
    (err) => {
      process.stderr.write(`orchestrate error: ${err?.message || err}\n`);
      process.exit(2);
    },
  );
}
