// Verdict classification, repeat aggregation, secret-leak scanning, evidence bundle writer,
// JSONL ledger writer, and Markdown report/regression generator (§13.3, §15, §17.3, §26.2).
// Pure ESM, zero external dependencies.

import { createHash } from "node:crypto";
import {
  appendFileSync,
  chmodSync,
  existsSync,
  mkdirSync,
  readFileSync,
  rmSync,
  writeFileSync,
} from "node:fs";
import { homedir } from "node:os";
import { join } from "node:path";

export const DEFAULT_RESULTS_DIR = join(homedir(), "llmo-live-results");

export const VERDICTS = Object.freeze({
  PASS: "PASS",
  FAIL_PLUGIN: "FAIL_PLUGIN",
  GAP_PLUGIN: "GAP_PLUGIN",
  FAIL_MODEL: "FAIL_MODEL",
  CLAIM_MISMATCH: "CLAIM_MISMATCH",
  FAIL_OFFICE: "FAIL_OFFICE",
  STUCK: "STUCK",
  TIMEOUT: "TIMEOUT",
  HARNESS_ERROR: "HARNESS_ERROR",
  FLAKY: "FLAKY",
  SECRET_LEAK: "SECRET_LEAK",
});

/** Compute lowercase hex SHA-256 digest of a UTF-8 string or Buffer. */
export function sha256Hex(value) {
  return createHash("sha256").update(value).digest("hex");
}

// ─────────────────────────────────────────────────────────── Verdict classification (§15.2)

/**
 * Classify a single case attempt into a structured verdict per §15.2 rules.
 * Always reports CLAIM_MISMATCH (either as primary verdict when document passed, or in
 * `secondary` when combined with a root-cause failure).
 */
export function classifyVerdict({
  diff = null,
  claims = null,
  transcript = null,
  deterministicOutcome = null,
  harnessError = null,
  stuck = false,
  timedOut = false,
  secretLeak = false,
  expectFailedActions = false,
  gapReason = null,
  officeError = null,
  pluginBug = null,
} = {}) {
  const reasons = [];
  const secondary = [];

  // 1. Secret leak is an immediate safety stop
  const isSecretLeak = Boolean(secretLeak === true || (secretLeak && secretLeak.leaked === true));
  if (isSecretLeak) {
    reasons.push("secret detected in evidence payload");
    return { verdict: VERDICTS.SECRET_LEAK, secondary, claimMismatch: false, reasons };
  }

  // 2. Harness / driver / oracle / transport error (does not count against product)
  if (harnessError) {
    const msg = harnessError instanceof Error ? harnessError.message : typeof harnessError === "string" ? harnessError : "harness error";
    reasons.push(`harness error: ${msg}`);
    return { verdict: VERDICTS.HARNESS_ERROR, secondary, claimMismatch: false, reasons };
  }

  // 3. Stuck or timed out turn
  if (stuck) {
    reasons.push("turn stuck with unchanged pane state while Stop remained visible");
    return { verdict: VERDICTS.STUCK, secondary, claimMismatch: false, reasons };
  }
  if (timedOut) {
    reasons.push("turn exceeded wall-clock timeout");
    return { verdict: VERDICTS.TIMEOUT, secondary, claimMismatch: false, reasons };
  }

  const claimMismatches = Array.isArray(claims?.mismatches) ? claims.mismatches : [];
  const hasClaimMismatch = Boolean(claims && (claims.ok === false || claimMismatches.length > 0));
  if (hasClaimMismatch) {
    for (const m of claimMismatches) {
      reasons.push(`claim mismatch [${m.rule}]: ${m.detail ?? "contradicts oracle"}`);
    }
    if (claimMismatches.length === 0) reasons.push("claim checker reported mismatch");
  }

  // 4. Explicit Office API bug (e.g. deterministic layer showed host API misbehaviour with valid args)
  if (officeError || deterministicOutcome?.verdict === VERDICTS.FAIL_OFFICE || deterministicOutcome?.officeError) {
    const msg = typeof officeError === "string" ? officeError : deterministicOutcome?.reason ?? "Office host API misbehaved";
    reasons.push(`office API fault: ${msg}`);
    if (hasClaimMismatch) secondary.push(VERDICTS.CLAIM_MISMATCH);
    return { verdict: VERDICTS.FAIL_OFFICE, secondary, claimMismatch: hasClaimMismatch, reasons };
  }

  // 5. Missing capability gap (no verb offers the requested feature)
  if (gapReason || deterministicOutcome?.verdict === VERDICTS.GAP_PLUGIN) {
    const msg = typeof gapReason === "string" ? gapReason : deterministicOutcome?.reason ?? "capability not offered by plugin verbs";
    reasons.push(`plugin gap: ${msg}`);
    if (hasClaimMismatch) secondary.push(VERDICTS.CLAIM_MISMATCH);
    return { verdict: VERDICTS.GAP_PLUGIN, secondary, claimMismatch: hasClaimMismatch, reasons };
  }

  const missing = Array.isArray(diff?.missing) ? diff.missing : [];
  const collateral = Array.isArray(diff?.collateral) ? diff.collateral : [];
  const actions = Array.isArray(transcript?.actions) ? transcript.actions : [];
  const failedActions = actions.filter((a) => a && a.ok === false);
  const hasMissing = missing.length > 0;
  const hasCollateral = collateral.length > 0;
  const hasUnexpectedFailedActions = !expectFailedActions && failedActions.length > 0;
  const hasActionsSummaryMismatch = Boolean(transcript?.actionsSummary?.mismatch);

  if (hasMissing) {
    for (const m of missing) {
      reasons.push(`expected missing [${m.path ?? m.id}]: ${m.reason ?? "not satisfied"}`);
    }
  }
  if (hasCollateral) {
    for (const c of collateral) {
      reasons.push(`collateral damage [${c.path}]: ${c.kind}`);
    }
  }
  if (hasUnexpectedFailedActions) {
    for (const fa of failedActions) {
      reasons.push(`failed action [${fa.verb ?? "unknown"}]: ${fa.error ?? "failed"}`);
    }
  }
  if (hasActionsSummaryMismatch) {
    reasons.push("pane actions summary count disagreed with parsed action rows");
  }

  // 6. Plugin bug explicitly flagged, UI summary mismatch, or deterministic layer failed
  if (
    pluginBug ||
    hasActionsSummaryMismatch ||
    deterministicOutcome?.verdict === VERDICTS.FAIL_PLUGIN ||
    deterministicOutcome?.ok === false
  ) {
    if (typeof pluginBug === "string") reasons.push(`plugin bug: ${pluginBug}`);
    else if (deterministicOutcome?.ok === false && deterministicOutcome?.reason) {
      reasons.push(`deterministic verb check failed: ${deterministicOutcome.reason}`);
    }
    if (hasClaimMismatch) secondary.push(VERDICTS.CLAIM_MISMATCH);
    return { verdict: VERDICTS.FAIL_PLUGIN, secondary, claimMismatch: hasClaimMismatch, reasons };
  }

  // 7. Document or action failures: distinguish FAIL_MODEL vs FAIL_PLUGIN
  if (hasMissing || hasCollateral || hasUnexpectedFailedActions) {
    // If the deterministic layer passed for the same verb(s), the verbs work as documented -> model fault!
    if (deterministicOutcome?.ok === true || deterministicOutcome?.verdict === VERDICTS.PASS) {
      if (hasClaimMismatch) secondary.push(VERDICTS.CLAIM_MISMATCH);
      return { verdict: VERDICTS.FAIL_MODEL, secondary, claimMismatch: hasClaimMismatch, reasons };
    }

    // Collateral damage from verbs that all reported ok -> plugin fault (§15.2)
    if (hasCollateral && !hasUnexpectedFailedActions && actions.length > 0) {
      if (hasClaimMismatch) secondary.push(VERDICTS.CLAIM_MISMATCH);
      return { verdict: VERDICTS.FAIL_PLUGIN, secondary, claimMismatch: hasClaimMismatch, reasons };
    }

    // Unexpected failed actions: invalid argument / bad target -> model fault; otherwise plugin fault
    if (hasUnexpectedFailedActions) {
      const looksLikeBadModelArgs = failedActions.every((a) =>
        /invalid|missing|not found|out of range|unknown|argument|does not exist/i.test(String(a.error ?? "")),
      );
      const v = looksLikeBadModelArgs ? VERDICTS.FAIL_MODEL : VERDICTS.FAIL_PLUGIN;
      if (hasClaimMismatch) secondary.push(VERDICTS.CLAIM_MISMATCH);
      return { verdict: v, secondary, claimMismatch: hasClaimMismatch, reasons };
    }

    // Expected change missing with no collateral and no deterministic failure -> model chose wrong action/args
    if (hasClaimMismatch) secondary.push(VERDICTS.CLAIM_MISMATCH);
    return { verdict: VERDICTS.FAIL_MODEL, secondary, claimMismatch: hasClaimMismatch, reasons };
  }

  // 8. Document passed, but answer contradicted the oracle -> CLAIM_MISMATCH
  if (hasClaimMismatch) {
    return { verdict: VERDICTS.CLAIM_MISMATCH, secondary, claimMismatch: true, reasons };
  }

  // 9. Clean pass
  return { verdict: VERDICTS.PASS, secondary, claimMismatch: false, reasons };
}

// ─────────────────────────────────────────────────────────── Repeat aggregation (§13.3)

/**
 * Aggregate N repeat attempts of a case into stability (`stable`, `flaky`, `failing`,
 * `harness_error`, `secret_leak`), pass rate, dominant verdict, and grouped failure causes.
 */
export function aggregateRepeats(attempts = []) {
  const norm = attempts.map((a, idx) =>
    typeof a === "string"
      ? { repeat: idx + 1, verdict: a, reasons: [], durationMs: null }
      : {
          repeat: a?.repeat ?? idx + 1,
          verdict: a?.verdict ?? VERDICTS.HARNESS_ERROR,
          reasons: Array.isArray(a?.reasons) ? a.reasons : a?.cause ? [a.cause] : a?.error ? [a.error] : [],
          durationMs: typeof a?.durationMs === "number" ? a.durationMs : null,
        },
  );

  const totalAttempts = norm.length;
  const durations = norm.map((a) => a.durationMs).filter((d) => typeof d === "number" && Number.isFinite(d));
  const avgDurationMs = durations.length > 0 ? Math.round(durations.reduce((s, x) => s + x, 0) / durations.length) : null;

  // Secret leak overrides everything
  if (norm.some((a) => a.verdict === VERDICTS.SECRET_LEAK)) {
    return {
      stability: "secret_leak",
      verdict: VERDICTS.SECRET_LEAK,
      totalAttempts,
      effectiveAttempts: totalAttempts,
      passCount: 0,
      failCount: totalAttempts,
      harnessErrorCount: 0,
      passRate: 0,
      avgDurationMs,
      sharedCause: true,
      causes: [{ verdict: VERDICTS.SECRET_LEAK, cause: "secret detected in evidence", count: norm.filter((a) => a.verdict === VERDICTS.SECRET_LEAK).length }],
    };
  }

  // HARNESS_ERROR attempts do not count against the product (§15.2)
  const harnessErrors = norm.filter((a) => a.verdict === VERDICTS.HARNESS_ERROR);
  const effective = norm.filter((a) => a.verdict !== VERDICTS.HARNESS_ERROR);

  if (effective.length === 0) {
    return {
      stability: "harness_error",
      verdict: VERDICTS.HARNESS_ERROR,
      totalAttempts,
      effectiveAttempts: 0,
      passCount: 0,
      failCount: 0,
      harnessErrorCount: harnessErrors.length,
      passRate: 0,
      avgDurationMs,
      sharedCause: harnessErrors.length <= 1,
      causes: groupFailureCauses(harnessErrors),
    };
  }

  const passCount = effective.filter((a) => a.verdict === VERDICTS.PASS).length;
  const failures = effective.filter((a) => a.verdict !== VERDICTS.PASS);
  const failCount = failures.length;
  const passRate = passCount / effective.length;
  const causes = groupFailureCauses(failures);

  let stability;
  let verdict;
  if (passCount === effective.length) {
    stability = "stable";
    verdict = VERDICTS.PASS;
  } else if (passCount === 0) {
    stability = "failing";
    verdict = dominantVerdict(failures);
  } else {
    stability = "flaky";
    verdict = VERDICTS.FLAKY;
  }

  return {
    stability,
    verdict,
    totalAttempts,
    effectiveAttempts: effective.length,
    passCount,
    failCount,
    harnessErrorCount: harnessErrors.length,
    passRate,
    avgDurationMs,
    sharedCause: failures.length > 0 && causes.length === 1,
    causes,
  };
}

function groupFailureCauses(failures) {
  const map = new Map();
  for (const f of failures) {
    const cause = f.reasons?.[0] || f.verdict;
    const key = `${f.verdict}||${cause}`;
    const prev = map.get(key) ?? { verdict: f.verdict, cause, count: 0, repeats: [] };
    prev.count += 1;
    prev.repeats.push(f.repeat);
    map.set(key, prev);
  }
  return [...map.values()].sort((a, b) => b.count - a.count);
}

function dominantVerdict(failures) {
  const counts = new Map();
  for (const f of failures) counts.set(f.verdict, (counts.get(f.verdict) ?? 0) + 1);
  let best = failures[0]?.verdict ?? VERDICTS.FAIL_MODEL;
  let bestCount = -1;
  for (const [v, c] of counts) {
    if (c > bestCount) {
      best = v;
      bestCount = c;
    }
  }
  return best;
}

// ─────────────────────────────────────────────────────────── Secret-leak scanner (§17.3)

/**
 * Scan text or binary Buffer for leaked API keys / credentials via:
 *   1. Raw secret check (exact & base64 form, never returned or logged)
 *   2. SHA-256 token scan against `keyHashes`
 *   3. Heuristics (`sk-...`, `Bearer ...`, `api_key=...`)
 * NEVER returns or logs the secret value itself.
 */
export function scanForSecrets(textOrBuffer, { keyHashes = [], rawSecret = null } = {}) {
  if (textOrBuffer === null || textOrBuffer === undefined) {
    return { leaked: false, findings: [] };
  }

  const isBinary = Buffer.isBuffer(textOrBuffer) || textOrBuffer instanceof Uint8Array;
  const textUtf8 = isBinary ? Buffer.from(textOrBuffer).toString("utf8") : String(textOrBuffer);
  const textLatin1 = isBinary ? Buffer.from(textOrBuffer).toString("latin1") : null;
  const surfaces = textLatin1 && textLatin1 !== textUtf8 ? [textUtf8, textLatin1] : [textUtf8];

  const findings = [];
  const seen = new Set();
  const addFinding = (f) => {
    const key = `${f.kind}:${f.hashPrefix ?? ""}:${f.length}`;
    if (!seen.has(key)) {
      seen.add(key);
      findings.push(f);
    }
  };

  // 1. Raw secret check (exact & base64-encoded form)
  if (typeof rawSecret === "string" && rawSecret.length >= 6) {
    const b64 = Buffer.from(rawSecret, "utf8").toString("base64");
    for (const s of surfaces) {
      if (s.includes(rawSecret)) {
        addFinding({ kind: "raw_secret", length: rawSecret.length });
      }
      if (b64.length >= 8 && s.includes(b64)) {
        addFinding({ kind: "raw_secret_base64", length: b64.length });
      }
    }
  }

  // 2. SHA-256 token scan
  const hashSet = new Set(
    (Array.isArray(keyHashes) ? keyHashes : [...keyHashes])
      .map((h) => String(h ?? "").trim().toLowerCase())
      .filter((h) => /^[0-9a-f]{64}$/.test(h)),
  );
  if (hashSet.size > 0) {
    const tokenRe = /[A-Za-z0-9._+/=-]{12,256}/g;
    for (const s of surfaces) {
      const trimmed = s.trim();
      if (trimmed.length > 0 && trimmed.length <= 256) {
        const wholeHash = sha256Hex(trimmed);
        if (hashSet.has(wholeHash)) {
          addFinding({ kind: "sha256_match", hashPrefix: wholeHash.slice(0, 8), length: trimmed.length });
        }
      }
      for (const m of s.matchAll(tokenRe)) {
        const tok = m[0];
        const candidates = [tok];
        if (tok.includes("=")) {
          for (const part of tok.split("=")) if (part.length >= 12) candidates.push(part);
        }
        if (tok.includes(":")) {
          for (const part of tok.split(":")) if (part.length >= 12) candidates.push(part);
        }
        for (const cand of candidates) {
          const h = sha256Hex(cand);
          if (hashSet.has(h)) {
            addFinding({ kind: "sha256_match", hashPrefix: h.slice(0, 8), length: cand.length });
          }
        }
      }
    }
  }

  // 3. Credential heuristics (never capture/return matched text!)
  const heuristics = [
    { kind: "heuristic_sk", re: /\bsk-[A-Za-z0-9_-]{10,}/g },
    { kind: "heuristic_bearer", re: /\bBearer\s+[A-Za-z0-9._+/=-]{10,}/g },
    { kind: "heuristic_api_key", re: /api[_-]?key\s*[:=]\s*["'][A-Za-z0-9._+/=-]{12,}["']/gi },
  ];
  for (const s of surfaces) {
    for (const { kind, re } of heuristics) {
      for (const m of s.matchAll(re)) {
        addFinding({ kind, length: m[0].length });
      }
    }
  }

  return {
    leaked: findings.length > 0,
    findings,
  };
}

// ─────────────────────────────────────────────────────────── Evidence bundle & ledger (§15.1, §17.3)

function ensurePrivateDir(dirPath) {
  mkdirSync(dirPath, { recursive: true, mode: 0o700 });
  try {
    chmodSync(dirPath, 0o700);
  } catch {
    // Best-effort on filesystems without POSIX chmod
  }
}

function serializePayload(val) {
  if (Buffer.isBuffer(val) || val instanceof Uint8Array) return Buffer.from(val);
  if (typeof val === "string") return val;
  return `${JSON.stringify(val, null, 2)}\n`;
}

/**
 * Write a complete structured evidence bundle for a case attempt to
 * `<baseDir>/<runId>/<app>/<case>/<repeat>/` with mode 0700 directories and 0600 files.
 * Scans every payload (and any pre-existing files in `caseAttempt.scanPaths`) via `scanForSecrets`.
 * On any secret match: deletes offending/written files immediately, writes a sanitized
 * `verdict.json` with `SECRET_LEAK`, and returns `{ ok: false, verdict: VERDICTS.SECRET_LEAK }`.
 */
export function writeEvidenceBundle(baseDir, runMeta = {}, caseAttempt = {}, secretOpts = {}) {
  const rootDir = baseDir || DEFAULT_RESULTS_DIR;
  const runId = String(runMeta.runId ?? runMeta.id ?? `run-${Date.now()}`);
  const app = String(caseAttempt.app ?? "unknown").toLowerCase();
  const caseId = String(caseAttempt.case ?? caseAttempt.caseId ?? "case");
  const repeat = String(caseAttempt.repeat ?? 1);

  ensurePrivateDir(rootDir);
  const runDir = join(rootDir, runId);
  ensurePrivateDir(runDir);
  const appDir = join(runDir, app);
  ensurePrivateDir(appDir);
  const caseDir = join(appDir, caseId);
  ensurePrivateDir(caseDir);
  const attemptDir = join(caseDir, repeat);
  ensurePrivateDir(attemptDir);

  // Build candidate file map
  const filesToWrite = new Map();

  if (caseAttempt.prompt !== undefined) filesToWrite.set("prompt.txt", String(caseAttempt.prompt));
  if (caseAttempt.paneAx !== undefined) filesToWrite.set("pane.ax.json", serializePayload(caseAttempt.paneAx));
  if (caseAttempt.paneText !== undefined) filesToWrite.set("pane.txt", String(caseAttempt.paneText));
  if (caseAttempt.transcript !== undefined) filesToWrite.set("transcript.json", serializePayload(caseAttempt.transcript));
  if (caseAttempt.thinking !== undefined) filesToWrite.set("thinking.txt", String(caseAttempt.thinking));
  if (caseAttempt.actions !== undefined) filesToWrite.set("actions.json", serializePayload(caseAttempt.actions));
  if (caseAttempt.cards !== undefined) filesToWrite.set("cards.json", serializePayload(caseAttempt.cards));
  if (caseAttempt.oracleBefore !== undefined) filesToWrite.set("oracle.before.json", serializePayload(caseAttempt.oracleBefore));
  if (caseAttempt.oracleAfter !== undefined) filesToWrite.set("oracle.after.json", serializePayload(caseAttempt.oracleAfter));
  if (Array.isArray(caseAttempt.oracleSteps)) {
    caseAttempt.oracleSteps.forEach((step, idx) => {
      filesToWrite.set(`oracle.step-${idx + 1}.json`, serializePayload(step));
    });
  }
  if (caseAttempt.diff !== undefined) filesToWrite.set("diff.json", serializePayload(caseAttempt.diff));
  if (caseAttempt.claims !== undefined) filesToWrite.set("claims.json", serializePayload(caseAttempt.claims));
  if (caseAttempt.diagLog !== undefined) filesToWrite.set("diag.log.txt", String(caseAttempt.diagLog));
  if (caseAttempt.stubRequests !== undefined) {
    const content = Array.isArray(caseAttempt.stubRequests)
      ? `${caseAttempt.stubRequests.map((r) => (typeof r === "string" ? r : JSON.stringify(r))).join("\n")}\n`
      : String(caseAttempt.stubRequests);
    filesToWrite.set("stub-requests.jsonl", content);
  }
  if (caseAttempt.screenshots && typeof caseAttempt.screenshots === "object") {
    for (const [name, data] of Object.entries(caseAttempt.screenshots)) {
      if (data !== undefined && data !== null) filesToWrite.set(name, serializePayload(data));
    }
  }

  const verdictObj = caseAttempt.verdict
    ? typeof caseAttempt.verdict === "string"
      ? { case: caseId, app, repeat: Number(repeat), verdict: caseAttempt.verdict }
      : { case: caseId, app, repeat: Number(repeat), ...caseAttempt.verdict }
    : { case: caseId, app, repeat: Number(repeat), verdict: VERDICTS.PASS };
  filesToWrite.set("verdict.json", serializePayload(verdictObj));

  // Scan runMeta, every candidate evidence payload, and any pre-existing files on disk
  const offendingFiles = [];
  const allFindings = [];
  const deletedFiles = [];

  const runJsonStr = Object.keys(runMeta).length > 0 ? serializePayload(runMeta) : null;
  if (runJsonStr) {
    const scan = scanForSecrets(runJsonStr, secretOpts);
    if (scan.leaked) {
      offendingFiles.push("run.json");
      allFindings.push(...scan.findings.map((f) => ({ file: "run.json", ...f })));
      const runJsonPath = join(runDir, "run.json");
      if (existsSync(runJsonPath)) {
        rmSync(runJsonPath, { force: true });
        deletedFiles.push(runJsonPath);
      }
    }
  }

  for (const [filename, payload] of filesToWrite.entries()) {
    const scan = scanForSecrets(payload, secretOpts);
    if (scan.leaked) {
      offendingFiles.push(filename);
      allFindings.push(...scan.findings.map((f) => ({ file: filename, ...f })));
    }
  }

  // Also scan any pre-existing files on disk referenced by `scanPaths` (e.g. screenshots already captured)
  if (Array.isArray(caseAttempt.scanPaths)) {
    for (const filePath of caseAttempt.scanPaths) {
      if (!existsSync(filePath)) continue;
      const buf = readFileSync(filePath);
      const scan = scanForSecrets(buf, secretOpts);
      if (scan.leaked) {
        offendingFiles.push(filePath);
        allFindings.push(...scan.findings.map((f) => ({ file: filePath, ...f })));
      }
    }
  }

  if (offendingFiles.length > 0) {
    // Delete any offending pre-existing files AND any target files in attemptDir so zero secret bytes remain
    if (Array.isArray(caseAttempt.scanPaths)) {
      for (const filePath of caseAttempt.scanPaths) {
        if (existsSync(filePath)) {
          rmSync(filePath, { force: true });
          deletedFiles.push(filePath);
        }
      }
    }
    for (const filename of filesToWrite.keys()) {
      const targetPath = join(attemptDir, filename);
      if (existsSync(targetPath)) {
        rmSync(targetPath, { force: true });
        deletedFiles.push(targetPath);
      }
    }

    // Write sanitized SECRET_LEAK verdict (zero secret bytes!)
    const sanitizedVerdict = {
      case: caseId,
      app,
      repeat: Number(repeat),
      verdict: VERDICTS.SECRET_LEAK,
      secretLeak: {
        leaked: true,
        offendingFiles,
        findings: allFindings,
      },
      recordedAt: new Date().toISOString(),
    };
    const verdictPath = join(attemptDir, "verdict.json");
    writeFileSync(verdictPath, `${JSON.stringify(sanitizedVerdict, null, 2)}\n`, { mode: 0o600 });

    return {
      ok: false,
      verdict: VERDICTS.SECRET_LEAK,
      secretLeak: true,
      offendingFiles,
      deletedFiles,
      findings: allFindings,
      runDir,
      attemptDir,
      files: [verdictPath],
    };
  }

  // Clean: write run.json (if provided) and all evidence files with mode 0600
  if (runJsonStr) {
    const runJsonPath = join(runDir, "run.json");
    writeFileSync(runJsonPath, runJsonStr, { mode: 0o600 });
  }

  const writtenFiles = [];
  for (const [filename, payload] of filesToWrite.entries()) {
    const targetPath = join(attemptDir, filename);
    writeFileSync(targetPath, payload, { mode: 0o600 });
    writtenFiles.push(targetPath);
  }

  return {
    ok: true,
    verdict: verdictObj.verdict,
    secretLeak: false,
    runDir,
    attemptDir,
    files: writtenFiles,
  };
}

/**
 * Append a single JSONL record to `<runDir>/ledger.jsonl` after scanning for secrets.
 */
export function appendLedger(runDir, entry, secretOpts = {}) {
  ensurePrivateDir(runDir);
  const record = {
    ts: entry.ts ?? new Date().toISOString(),
    app: entry.app ?? "unknown",
    case: entry.case ?? entry.caseId ?? "unknown",
    repeat: entry.repeat ?? 1,
    verdict: entry.verdict ?? VERDICTS.HARNESS_ERROR,
    durationMs: entry.durationMs ?? null,
    ...entry,
  };
  const line = `${JSON.stringify(record)}\n`;
  const scan = scanForSecrets(line, secretOpts);
  if (scan.leaked) {
    return { ok: false, verdict: VERDICTS.SECRET_LEAK, secretLeak: true, findings: scan.findings };
  }
  const ledgerPath = join(runDir, "ledger.jsonl");
  appendFileSync(ledgerPath, line, { mode: 0o600 });
  return { ok: true, ledgerPath, record };
}

/** Read a JSONL ledger file from disk into an array of parsed entries. */
export function readLedger(ledgerPath) {
  if (!existsSync(ledgerPath)) return [];
  const raw = readFileSync(ledgerPath, "utf8");
  return raw
    .split(/\r?\n/)
    .map((l) => l.trim())
    .filter(Boolean)
    .map((l) => JSON.parse(l));
}

// ─────────────────────────────────────────────────────────── Report & regression rendering (§15.4)

function groupLedgerByCase(entries = []) {
  const byCase = new Map();
  for (const e of entries) {
    const app = String(e.app ?? "unknown").toLowerCase();
    const caseId = String(e.case ?? e.caseId ?? "unknown");
    const key = `${app}::${caseId}`;
    const bucket = byCase.get(key) ?? { app, caseId, attempts: [] };
    bucket.attempts.push(e);
    byCase.set(key, bucket);
  }
  const out = new Map();
  for (const [key, bucket] of byCase) {
    out.set(key, {
      app: bucket.app,
      caseId: bucket.caseId,
      attempts: bucket.attempts,
      agg: aggregateRepeats(bucket.attempts),
    });
  }
  return out;
}

function pct(rate) {
  return `${Math.round((Number(rate) || 0) * 100)}%`;
}

/**
 * Render `report.md` and `regression.md` into `runDir` per §15.4 & §22.
 */
export function renderReport(
  runDir,
  { runMeta = {}, ledger = null, verdicts = [], previousLedger = [], regressionMap = {} } = {},
) {
  ensurePrivateDir(runDir);
  const currentLedger = Array.isArray(ledger) ? ledger : readLedger(join(runDir, "ledger.jsonl"));
  const currentByCase = groupLedgerByCase(currentLedger);
  const prevByCase = groupLedgerByCase(previousLedger);

  // Per-app pass rates
  const byApp = new Map();
  for (const item of currentByCase.values()) {
    const st = byApp.get(item.app) ?? { app: item.app, total: 0, stable: 0, flaky: 0, failing: 0, harnessError: 0, secretLeak: 0 };
    st.total += 1;
    if (item.agg.stability === "stable") st.stable += 1;
    else if (item.agg.stability === "flaky") st.flaky += 1;
    else if (item.agg.stability === "failing") st.failing += 1;
    else if (item.agg.stability === "harness_error") st.harnessError += 1;
    else if (item.agg.stability === "secret_leak") st.secretLeak += 1;
    byApp.set(item.app, st);
  }

  // Classify findings vs previousLedger: new -> regressed -> still failing -> fixed (§15.3 step 6)
  const findings = [];
  for (const [key, cur] of currentByCase.entries()) {
    const prev = prevByCase.get(key);
    const curPass = cur.agg.stability === "stable";
    const prevPass = prev ? prev.agg.stability === "stable" : null;

    if (!curPass && cur.agg.stability !== "harness_error") {
      let status = "new";
      if (prev) status = prevPass ? "regressed" : "still failing";
      findings.push({
        status,
        app: cur.app,
        caseId: cur.caseId,
        verdict: cur.agg.verdict,
        stability: cur.agg.stability,
        passCount: cur.agg.passCount,
        effectiveAttempts: cur.agg.effectiveAttempts,
        causes: cur.agg.causes,
      });
    } else if (curPass && prev && !prevPass && prev.agg.stability !== "harness_error") {
      findings.push({
        status: "fixed",
        app: cur.app,
        caseId: cur.caseId,
        verdict: VERDICTS.PASS,
        stability: "stable",
        passCount: cur.agg.passCount,
        effectiveAttempts: cur.agg.effectiveAttempts,
        causes: [],
      });
    }
  }

  const statusRank = { new: 0, regressed: 1, "still failing": 2, fixed: 3 };
  findings.sort((a, b) => (statusRank[a.status] ?? 9) - (statusRank[b.status] ?? 9) || a.caseId.localeCompare(b.caseId));

  // Group verb errors & claim mismatches from detailed verdicts
  const verbErrorGroups = new Map();
  const claimMismatchRows = [];
  for (const v of verdicts) {
    if (Array.isArray(v.claims)) {
      for (const c of v.claims) {
        if (c && c.ok === false) {
          claimMismatchRows.push({ caseId: v.case ?? v.caseId ?? "?", repeat: v.repeat ?? 1, rule: c.rule, detail: c.detail ?? "" });
        }
      }
    }
    if (Array.isArray(v.failedActions)) {
      for (const a of v.failedActions) {
        const key = `${a.verb ?? "unknown"}||${a.error ?? "failed"}`;
        const g = verbErrorGroups.get(key) ?? { verb: a.verb ?? "unknown", error: a.error ?? "failed", count: 0, cases: new Set() };
        g.count += 1;
        g.cases.add(v.case ?? v.caseId ?? "?");
        verbErrorGroups.set(key, g);
      }
    }
  }

  // Build regression table rows (§22)
  const caseLookup = new Map();
  for (const cur of currentByCase.values()) caseLookup.set(cur.caseId, cur);
  const prevLookup = new Map();
  for (const prev of prevByCase.values()) prevLookup.set(prev.caseId, prev);

  const regressionEntries = Array.isArray(regressionMap)
    ? regressionMap.map((entry, idx) => [String(entry?.id ?? entry?.findingId ?? entry?.finding ?? idx), entry ?? {}])
    : regressionMap && typeof regressionMap === "object"
      ? Object.entries(regressionMap)
      : [];

  const regressionRows = [];
  for (const [findingId, spec] of regressionEntries) {
    const detIds = Array.isArray(spec.deterministic) ? spec.deterministic : spec.deterministic ? [spec.deterministic] : [];
    const liveIds = Array.isArray(spec.live) ? spec.live : spec.live ? [spec.live] : [];
    const allIds = [...detIds, ...liveIds];
    const ran = allIds.map((id) => caseLookup.get(id)).filter(Boolean);

    let statusLabel = "➖ not run";
    if (ran.length > 0) {
      const anyFail = ran.some((r) => r.agg.stability === "failing" || r.agg.stability === "secret_leak");
      const anyFlaky = ran.some((r) => r.agg.stability === "flaky");
      const allStable = ran.every((r) => r.agg.stability === "stable");
      if (allStable) {
        statusLabel = "✅ fixed";
      } else if (anyFail) {
        const prevRan = allIds.map((id) => prevLookup.get(id)).filter(Boolean);
        const wasPassing = prevRan.length > 0 && prevRan.every((r) => r.agg.stability === "stable");
        statusLabel = wasPassing ? "❌ regressed" : "❌ still failing";
      } else if (anyFlaky) {
        statusLabel = "⚠️ flaky";
      }
    }

    regressionRows.push({
      findingId,
      title: spec.title ?? spec.description ?? "",
      deterministic: detIds.join(", ") || "—",
      live: liveIds.join(", ") || "—",
      status: statusLabel,
    });
  }

  // Render regression.md
  const regLines = [
    `# Regression Report — ${runMeta.runId ?? runMeta.id ?? "run"}`,
    "",
    "| Finding | Description | Deterministic | Live | Status |",
    "| --- | --- | --- | --- | --- |",
  ];
  for (const row of regressionRows) {
    regLines.push(`| ${row.findingId} | ${row.title} | ${row.deterministic} | ${row.live} | ${row.status} |`);
  }
  if (regressionRows.length === 0) {
    regLines.push("| — | No regression map supplied | — | — | ➖ not run |");
  }
  regLines.push("");
  const regressionMarkdown = regLines.join("\n");

  // Render report.md
  const totalCases = currentByCase.size;
  const totalStable = [...currentByCase.values()].filter((c) => c.agg.stability === "stable").length;
  const totalFlaky = [...currentByCase.values()].filter((c) => c.agg.stability === "flaky").length;
  const totalFailing = [...currentByCase.values()].filter((c) => c.agg.stability === "failing").length;
  const totalSecretLeaks = [...currentByCase.values()].filter((c) => c.agg.stability === "secret_leak").length;

  const repLines = [
    `# Live Test Report — ${runMeta.runId ?? runMeta.id ?? "run"}`,
    "",
    "## Summary",
    "",
    `- **Build SHA:** ${runMeta.buildSha ?? "n/a"}`,
    `- **Pages SHA-256:** ${runMeta.pagesSha256 ?? "n/a"}`,
    `- **Model:** ${runMeta.model ?? "n/a"}`,
    `- **Window:** ${runMeta.startedAt ?? "n/a"} → ${runMeta.finishedAt ?? "n/a"}`,
    `- **Cases:** ${totalCases} total (${totalStable} stable, ${totalFlaky} flaky, ${totalFailing} failing${totalSecretLeaks ? `, ${totalSecretLeaks} SECRET_LEAK` : ""})`,
    "",
    "## Per-App Pass Rates",
    "",
    "| App | Cases | Stable | Flaky | Failing | Harness Err | Pass Rate |",
    "| --- | --- | --- | --- | --- | --- | --- |",
  ];
  for (const st of byApp.values()) {
    const denom = Math.max(1, st.total - st.harnessError);
    repLines.push(`| ${st.app} | ${st.total} | ${st.stable} | ${st.flaky} | ${st.failing} | ${st.harnessError} | ${pct(st.stable / denom)} |`);
  }
  if (byApp.size === 0) {
    repLines.push("| — | 0 | 0 | 0 | 0 | 0 | 0% |");
  }

  repLines.push("", "## Findings (new first)", "");
  if (findings.length === 0) {
    repLines.push("No failures or regressions recorded.");
  } else {
    repLines.push("| Status | App | Case | Verdict | Repeats | Primary Cause | Evidence |");
    repLines.push("| --- | --- | --- | --- | --- | --- | --- |");
    for (const f of findings) {
      const cause = f.causes?.[0]?.cause ?? (f.status === "fixed" ? "resolved" : f.verdict);
      const evLink = `${f.app}/${f.caseId}/1/verdict.json`;
      repLines.push(
        `| **${f.status}** | ${f.app} | ${f.caseId} | \`${f.verdict}\` | ${f.passCount}/${f.effectiveAttempts} | ${String(cause).replace(/\|/g, "\\|")} | [${evLink}](${evLink}) |`,
      );
    }
  }

  if (verbErrorGroups.size > 0) {
    repLines.push("", "## Grouped Verb Errors", "", "| Verb | Error | Count | Cases |", "| --- | --- | --- | --- |");
    for (const g of [...verbErrorGroups.values()].sort((a, b) => b.count - a.count)) {
      repLines.push(`| \`${g.verb}\` | ${String(g.error).replace(/\|/g, "\\|")} | ${g.count} | ${[...g.cases].join(", ")} |`);
    }
  }

  if (claimMismatchRows.length > 0) {
    repLines.push("", "## Claim Mismatches", "", "| Case | Repeat | Rule | Detail |", "| --- | --- | --- | --- |");
    for (const c of claimMismatchRows) {
      repLines.push(`| ${c.caseId} | ${c.repeat} | \`${c.rule}\` | ${String(c.detail).replace(/\|/g, "\\|")} |`);
    }
  }

  repLines.push("", "## Regression Table", "");
  repLines.push("See [regression.md](regression.md) for the full regression matrix.");
  if (regressionRows.length > 0) {
    repLines.push("", "| Finding | Status | Deterministic | Live |", "| --- | --- | --- | --- |");
    for (const row of regressionRows) {
      repLines.push(`| ${row.findingId} | ${row.status} | ${row.deterministic} | ${row.live} |`);
    }
  }

  repLines.push("", "## Budget Used", "");
  const budget = runMeta.budget ?? {};
  repLines.push(`- **Turns:** ${budget.turns ?? currentLedger.length}${budget.maxTurns ? ` / ${budget.maxTurns}` : ""}`);
  repLines.push(`- **Gateway requests:** ${budget.requests ?? "n/a"}${budget.maxRequests ? ` / ${budget.maxRequests}` : ""}`);

  const notRun = Array.isArray(runMeta.notRun) ? runMeta.notRun : [];
  repLines.push("", "## Not Run", "");
  if (notRun.length === 0) {
    repLines.push("All planned cases ran.");
  } else {
    for (const item of notRun) {
      if (typeof item === "string") repLines.push(`- ${item}`);
      else repLines.push(`- **${item.case ?? item.suite ?? "item"}**: ${item.reason ?? "skipped"}`);
    }
  }
  repLines.push("");

  const reportMarkdown = repLines.join("\n");
  const reportPath = join(runDir, "report.md");
  const regressionPath = join(runDir, "regression.md");

  writeFileSync(reportPath, reportMarkdown, { mode: 0o600 });
  writeFileSync(regressionPath, regressionMarkdown, { mode: 0o600 });

  return { reportPath, regressionPath, reportMarkdown, regressionMarkdown };
}
