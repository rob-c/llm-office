// Modes, risk classes and the decision that sits between the model and the
// document. docs/12-changeset-modes-and-policy.md is the specification.
//
// Invariants this file must keep:
//   · read-only refuses every mutation with a message the model can act on;
//   · destructive changes ask even in yolo;
//   · a user or environment can only ever *tighten* the effective mode;
//   · the model cannot change the mode (there is no verb for it).

import { RISK } from "./verbs.js";

export const MODES = ["read-only", "review", "append", "yolo"];
const RANK = new Map(MODES.map((m, i) => [m, i]));

export const DEFAULT_MODE = "review";

export function isMode(value) {
  return typeof value === "string" && RANK.has(value);
}

/** The stricter of two modes. Unknown values are treated as the strictest. */
export function stricter(a, b) {
  const ra = RANK.has(a) ? RANK.get(a) : 0;
  const rb = RANK.has(b) ? RANK.get(b) : 0;
  return MODES[Math.min(ra, rb)];
}

export function atLeast(mode, minimum) {
  return (RANK.get(mode) ?? 0) >= (RANK.get(minimum) ?? 0);
}

/**
 * What should happen to one action.
 * @returns {"apply"|"ask"|"refuse"}
 */
export function decide({ mode = DEFAULT_MODE, risk, gated = false, allowExecuteJs = false }) {
  if (gated && !allowExecuteJs) return "refuse";
  // The escape hatch can do anything, so it exists only where everything is reviewed
  // (or everything is allowed): never in read-only, never in append (docs/12 §3).
  if (gated && (mode === "read-only" || mode === "append")) return "refuse";
  if (mode === "read-only") return risk === RISK.READ ? "apply" : "refuse";
  if (risk === RISK.READ) return "apply";
  // Irreversible loss always asks, whatever the mode.
  if (risk === RISK.DESTRUCTIVE) return "ask";
  if (mode === "review") return "ask";
  if (mode === "append") return risk === RISK.ADDITIVE ? "apply" : "ask";
  return "apply"; // yolo
}

/**
 * Refine a verb's declared risk against what was actually asked for.
 * An "additive" verb aimed at cells that already hold something is an
 * overwrite, and must be treated as one. `probe` is supplied by the adapter.
 */
export function classify(verb, declaredRisk, probe) {
  if (declaredRisk !== RISK.ADDITIVE) return declaredRisk;
  if (!probe || probe.empty !== false) return declaredRisk;
  return RISK.OVERWRITE;
}

export const DEFAULT_TENANT_POLICY = {
  maxMode: "yolo",
  allowExecuteJs: false,
  allowedModels: [],
  destructiveRequiresTypedConfirm: true,
  hosts: ["excel", "word", "powerpoint"],
  maxCellsPerWrite: 5000,
  sessionRetentionDays: 90,
  audit: { values: false, prompts: false },
};

const KNOWN_KEYS = new Set(Object.keys(DEFAULT_TENANT_POLICY));

/** A typo in a security policy must be an error, not a silent no-op. */
export function validatePolicy(raw) {
  if (raw == null) return { ...DEFAULT_TENANT_POLICY };
  if (typeof raw !== "object" || Array.isArray(raw)) throw new Error("policy must be an object");
  for (const key of Object.keys(raw)) {
    if (!KNOWN_KEYS.has(key)) throw new Error(`policy: unknown key "${key}"`);
  }
  if (raw.maxMode !== undefined && !isMode(raw.maxMode)) {
    throw new Error(`policy.maxMode must be one of ${MODES.join(", ")}`);
  }
  if (raw.allowedModels !== undefined && !Array.isArray(raw.allowedModels)) {
    throw new Error("policy.allowedModels must be an array of substrings");
  }
  return { ...DEFAULT_TENANT_POLICY, ...raw, audit: { ...DEFAULT_TENANT_POLICY.audit, ...(raw.audit ?? {}) } };
}

/**
 * User preferences may only narrow the tenant policy. This is OpenPlugin's
 * mergePolicy rule, kept because it is the right one.
 */
export function mergePolicy(tenant, user = {}) {
  const t = validatePolicy(tenant);
  const u = user ?? {};
  const merged = { ...t };

  merged.maxMode = u.maxMode && isMode(u.maxMode) ? stricter(t.maxMode, u.maxMode) : t.maxMode;
  // A user policy that says nothing about execute_officejs has no opinion; only an explicit
  // `false` narrows it. Otherwise choosing any preference at all would silently withdraw a
  // permission the deployment granted, which is the opposite of "users may only narrow".
  merged.allowExecuteJs = Boolean(t.allowExecuteJs) && u.allowExecuteJs !== false;
  merged.destructiveRequiresTypedConfirm = t.destructiveRequiresTypedConfirm || Boolean(u.destructiveRequiresTypedConfirm);

  if (t.allowedModels.length) {
    const extra = Array.isArray(u.allowedModels) ? u.allowedModels : [];
    const narrowed = extra.length ? t.allowedModels.filter((m) => extra.includes(m)) : t.allowedModels;
    merged.allowedModels = narrowed.length ? narrowed : t.allowedModels;
  }
  if (Array.isArray(u.hosts) && u.hosts.length) {
    merged.hosts = t.hosts.filter((h) => u.hosts.includes(h));
  }
  if (typeof u.sessionRetentionDays === "number") {
    merged.sessionRetentionDays = Math.min(t.sessionRetentionDays || Infinity, u.sessionRetentionDays);
  }
  merged.audit = {
    values: Boolean(t.audit.values) || Boolean(u.audit?.values),
    prompts: Boolean(t.audit.prompts) || Boolean(u.audit?.prompts),
  };
  return merged;
}

export function effectiveMode({ tenantPolicy, requested }) {
  const capped = tenantPolicy?.maxMode ?? "yolo";
  return stricter(capped, isMode(requested) ? requested : DEFAULT_MODE);
}

/** Copy shown when a change is refused — the model reads this verbatim. */
export function refusalMessage({ mode, risk, verb }) {
  if (mode === "read-only") {
    return `${verb} changes the document and editing is switched off (read-only mode). Ask the user to switch the mode to review, or offer the change as text instead.`;
  }
  return `${verb} (${risk}) is not permitted in ${mode} mode.`;
}

export function modeSummary(mode) {
  switch (mode) {
    case "read-only":
      return "Reading only. Nothing can change the document.";
    case "review":
      return "Every change is shown for approval before it is applied.";
    case "append":
      return "New content applies immediately; anything that replaces existing content still asks.";
    case "yolo":
      return "Changes apply immediately. Deletions still ask. This session only.";
    default:
      return "";
  }
}
