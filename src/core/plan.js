// Plan before the first tool call: validation, mode gating, and activity summary.
//
// Keeps the model's plan steps verbatim (never fabricated or paraphrased) and refuses
// malformed plans with a coded HostError so the model can repair cleanly.

import { CODES, HostError } from "./errors.js";
import { RISK, VERBS } from "./verbs.js";

/**
 * Validate and normalise arguments passed to `meta.plan`.
 * Refuses with HostError(CODES.INVALID) when `steps` is empty or any step lacks `what`.
 *
 * @param {object} args
 * @returns {{ steps: Array<{ what: string, verb: string, where: string, estimate: string }>, assumptions: string[], risks: string[], problem: string }}
 */
export function normalisePlan(args = {}) {
  const rawSteps = args?.steps;
  if (!Array.isArray(rawSteps) || rawSteps.length === 0) {
    throw new HostError(CODES.INVALID, "meta.plan requires a non-empty steps array describing each intended action.");
  }

  const steps = rawSteps.map((raw, index) => {
    const what = typeof raw?.what === "string" ? raw.what.trim() : "";
    if (!what) {
      throw new HostError(CODES.INVALID, `Step ${index + 1} in meta.plan is missing a non-empty "what" description.`);
    }
    return {
      what,
      verb: typeof raw.verb === "string" ? raw.verb.trim() : "",
      where: typeof raw.where === "string" ? raw.where.trim() : "",
      estimate:
        typeof raw.estimate === "string"
          ? raw.estimate.trim()
          : typeof raw.estimate === "number" && Number.isFinite(raw.estimate)
            ? String(raw.estimate)
            : "",
    };
  });

  const cleanList = (list) =>
    Array.isArray(list)
      ? list
          .filter((item) => typeof item === "string" || typeof item === "number")
          .map((item) => String(item).trim())
          .filter(Boolean)
      : [];

  return {
    steps,
    assumptions: cleanList(args.assumptions),
    risks: cleanList(args.risks),
    problem: "",
  };
}

/**
 * Decide whether the pane must pause on the plan card before continuing.
 *
 * @param {{ plan: { steps: unknown[] }, mode?: string }} input
 * @returns {{ wait: boolean, graceMs: number, note: string }}
 */
export function planGate({ plan, mode = "review" } = {}) {
  const steps = Array.isArray(plan?.steps) ? plan.steps : [];
  const count = steps.length;
  if (mode === "read-only") {
    return {
      wait: false,
      graceMs: 0,
      note: "Read-only mode only reads the document; any edits in this plan will be refused unless you switch modes.",
    };
  }
  if (mode === "yolo") {
    const hasDestructive = steps.some((s) => VERBS[s?.verb]?.risk === RISK.DESTRUCTIVE);
    if (hasDestructive) {
      return {
        wait: true,
        graceMs: 0,
        note: `Review the ${count}-step plan: it includes destructive actions that require confirmation even in auto mode.`,
      };
    }
    return {
      wait: false,
      graceMs: 2000,
      note: `Auto mode will run ${count} planned step${count === 1 ? "" : "s"} after a 2-second grace to cancel.`,
    };
  }
  if (mode === "append") {
    return {
      wait: true,
      graceMs: 0,
      note: `Review the ${count}-step plan: new additions will apply automatically, while overwrites and deletions will still ask.`,
    };
  }
  return {
    wait: true,
    graceMs: 0,
    note: `Review the ${count}-step plan and press Run it before any change is proposed.`,
  };
}

/** One-line summary for the activity drawer after a plan has been accepted. */
export function planSummary({ plan, mode = "review" } = {}) {
  const count = Array.isArray(plan?.steps) ? plan.steps.length : 0;
  return `Plan: ${count} step${count === 1 ? "" : "s"} (${mode})`;
}
