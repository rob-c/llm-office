#!/usr/bin/env node
// In-guest job executor spawned by llmo-runner inside a Tart macOS VM guest
// (CLAUDETESTPLAN.md §8.3, §17.2). Refuses to run outside a provisioned VM.
// Pure ESM, zero external dependencies.

import { spawnSync } from "node:child_process";
import { appendFileSync, existsSync, mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, join, resolve } from "node:path";
import { fileURLToPath } from "node:url";

import { DETERMINISTIC_BY_ID, DETERMINISTIC_TRUTH_TABLES, runDeterministicPlan } from "../deterministic.mjs";
import { main as runSuiteMain } from "../run-suite.mjs";
import { scanDirectoryForSecrets } from "./orchestrate.mjs";

export const GUEST_ROOT = "/Users/admin/llmo";
export const GUEST_MARKER_PATH = `${GUEST_ROOT}/.guest-marker`;

/**
 * Enforce §17.2 VM isolation guard: refuse to execute unless running under a hypervisor
 * (sysctl -n kern.hv_vmm_present === "1") AND the golden guest marker file exists.
 * Accepts optional `probes` for unit testing.
 */
export function assertRunningInVm(probes = null) {
  const hvVmm =
    probes && "hvVmmPresent" in probes
      ? String(probes.hvVmmPresent).trim()
      : (() => {
          const res = spawnSync("sysctl", ["-n", "kern.hv_vmm_present"], { encoding: "utf8", timeout: 5_000 });
          return res.status === 0 ? (res.stdout || "").trim() : "0";
        })();

  if (hvVmm !== "1") {
    throw new Error(`REFUSED: kern.hv_vmm_present is "${hvVmm}" (expected "1"). guest-run.mjs only runs inside a VM guest.`);
  }

  const markerExists = probes && "markerExists" in probes ? Boolean(probes.markerExists) : existsSync(GUEST_MARKER_PATH);
  if (!markerExists) {
    throw new Error(`REFUSED: missing ${GUEST_MARKER_PATH}. Refusing to run outside a provisioned golden guest.`);
  }

  return true;
}

function appendProgress(resultDir, message) {
  mkdirSync(resultDir, { recursive: true });
  appendFileSync(join(resultDir, "progress.log"), `[${new Date().toISOString()}] ${message}\n`, "utf8");
}

function writeMarker(resultDir, name, payload) {
  mkdirSync(resultDir, { recursive: true });
  writeFileSync(join(resultDir, name), `${JSON.stringify(payload, null, 2)}\n`, "utf8");
}

function selectGuestDeterministicCases(job) {
  const requested = Array.isArray(job.cases) ? job.cases : [];
  if (requested.length === 0 || requested.includes("sweep")) {
    return DETERMINISTIC_TRUTH_TABLES.filter((c) => !job.app || c.app === job.app);
  }
  return requested.map((id) => {
    const entry = DETERMINISTIC_BY_ID[id];
    if (!entry) throw new Error(`Unknown deterministic case "${id}" in guest job ${job.id}`);
    return entry;
  });
}

/**
 * Execute one parsed job inside the guest and write DONE or FAILED marker.
 */
export async function executeGuestJob(
  job,
  { resultsRoot = `${GUEST_ROOT}/results`, probes = null, deterministicExecutor = null, transport = "http" } = {},
) {
  assertRunningInVm(probes);

  if (!job || typeof job !== "object" || !job.id) {
    throw new Error("Invalid job JSON: missing required 'id' field");
  }

  const resultDir = join(resultsRoot, job.id);
  mkdirSync(resultDir, { recursive: true });
  const startedAt = new Date().toISOString();
  appendProgress(resultDir, `GUEST-START id=${job.id} app=${job.app} layer=${job.layer}`);

  try {
    let summary;
    if (job.layer === "stub") {
      const cases = selectGuestDeterministicCases(job);
      summary = await runDeterministicPlan(cases, {
        outDir: resultDir,
        executor: deterministicExecutor,
        transport,
        onProgress: ({ index, total, record }) => {
          appendProgress(resultDir, `STUB ${index}/${total} ${record.id} verdict=${record.verdict}`);
        },
      });
    } else if (job.layer === "live") {
      const argv = [
        "--app",
        String(job.app),
        "--layer",
        "live",
        "--repeat",
        String(job.repeat ?? 3),
        "--max-turns",
        String(job.maxTurns ?? 300),
        "--pacing",
        String(job.pacingSec ?? 5),
        "--out",
        resultDir,
        "--json",
      ];
      if (Array.isArray(job.cases) && job.cases.length > 0) {
        argv.push("--cases", job.cases.join(","));
      }
      const exitCode = await runSuiteMain(argv);
      summary = { ok: exitCode === 0, exitCode, layer: "live" };
    } else {
      throw new Error(`Unsupported job layer "${job.layer}"`);
    }

    // §17.3 Secret-leak scan before marking job DONE
    const leakScan = scanDirectoryForSecrets(resultDir);
    if (!leakScan.ok) {
      const reason = `SECRET_LEAK detected in ${leakScan.leaks.length} result file(s)`;
      appendProgress(resultDir, `FAILED ${reason}`);
      writeMarker(resultDir, "FAILED", {
        id: job.id,
        verdict: "SECRET_LEAK",
        reason,
        leaks: leakScan.leaks,
        startedAt,
        finishedAt: new Date().toISOString(),
      });
      return { ok: false, verdict: "SECRET_LEAK", resultDir };
    }

    const finishedAt = new Date().toISOString();
    appendProgress(resultDir, `GUEST-DONE id=${job.id} ok=${summary.ok}`);
    writeMarker(resultDir, "DONE", {
      id: job.id,
      app: job.app,
      layer: job.layer,
      ok: summary.ok,
      startedAt,
      finishedAt,
    });
    return { ok: Boolean(summary.ok), summary, resultDir };
  } catch (err) {
    const reason = err?.message || String(err);
    appendProgress(resultDir, `GUEST-FAILED id=${job.id} error=${reason}`);
    writeMarker(resultDir, "FAILED", {
      id: job.id,
      reason,
      startedAt,
      finishedAt: new Date().toISOString(),
    });
    return { ok: false, error: reason, resultDir };
  }
}

export async function main(argv = process.argv.slice(2)) {
  assertRunningInVm();
  const jobPath = argv[0];
  if (!jobPath) {
    throw new Error("Usage: node tools/live/vm/guest-run.mjs <path-to-job.json>");
  }
  const job = JSON.parse(readFileSync(resolve(jobPath), "utf8"));
  const res = await executeGuestJob(job);
  return res.ok ? 0 : 1;
}

const isMain = process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url);
if (isMain) {
  main().then(
    (code) => process.exit(code),
    (err) => {
      process.stderr.write(`guest-run error: ${err?.message || err}\n`);
      process.exit(2);
    },
  );
}
