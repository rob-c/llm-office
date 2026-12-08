// Local-only sensitivity label reader and policy evaluator.
//
// Reads only what the host Office build exposes on Office.context.sensitivityLabels —
// never contacts Microsoft Graph, MIP, or any external service. A host that does not
// expose sensitivity labels is a first-class "unavailable" state, not an error.

export const DEFAULT_ORDER = Object.freeze([
  "public",
  "general",
  "internal",
  "confidential",
  "highly confidential",
]);

function confidentialRank(order) {
  const idx = order.findIndex((name) => name.toLowerCase() === "confidential");
  return idx >= 0 ? idx : Math.max(0, order.length - 2);
}

/**
 * Normalise a raw Office sensitivity label object (or string) into a clean value.
 * Returns null when no label name is present.
 */
export function normaliseLabel(raw) {
  if (!raw) return null;
  if (typeof raw === "string") {
    const name = raw.trim();
    return name ? { id: "", name, sensitivity: null, tooltip: "" } : null;
  }
  if (typeof raw !== "object") return null;
  const name = String(raw.name ?? raw.displayName ?? raw.label ?? "").trim();
  if (!name) return null;
  const id = String(raw.id ?? raw.sensitivityLabelId ?? "").trim();
  const sensitivity = raw.sensitivity !== undefined && raw.sensitivity !== null ? Number(raw.sensitivity) : null;
  const tooltip = String(raw.tooltip ?? raw.description ?? "").trim();
  return {
    id,
    name,
    sensitivity: Number.isFinite(sensitivity) ? sensitivity : null,
    tooltip,
  };
}

function matchesLabelPrefix(lower, key) {
  if (!key || !lower.startsWith(key)) return false;
  if (lower.length === key.length) return true;
  return !/[a-z0-9]/i.test(lower[key.length]);
}

/**
 * Map a label (object or name string) to its rank in `order` (0 = least sensitive).
 * Matches case-insensitively with word/separator boundary after the prefix (longest
 * matching entry wins so "Highly Confidential" beats "Confidential"). Unknown names
 * default to the safe "confidential" rank.
 */
export function labelRank(label, order = DEFAULT_ORDER) {
  const name = typeof label === "string" ? label.trim() : String(label?.name ?? "").trim();
  if (!name) return 0;
  const lower = name.toLowerCase();
  const indexed = order
    .map((entry, idx) => ({ key: String(entry).trim().toLowerCase(), idx }))
    .sort((a, b) => b.key.length - a.key.length);

  for (const { key, idx } of indexed) {
    if (matchesLabelPrefix(lower, key)) return idx;
  }
  return confidentialRank(order);
}

/** True when a label name does not match any known entry in `order`. */
export function isUnknownLabel(label, order = DEFAULT_ORDER) {
  const name = typeof label === "string" ? label.trim() : String(label?.name ?? "").trim();
  if (!name) return false;
  const lower = name.toLowerCase();
  return !order.some((entry) => matchesLabelPrefix(lower, String(entry).trim().toLowerCase()));
}

/**
 * Evaluate local write restrictions for the open document's sensitivity label.
 * Always returns full-sentence notes in both permitted and restricted directions.
 */
export function labelPolicy({
  label = null,
  status = "available",
  mode = "read-only",
  allowWrites = false,
  threshold = "confidential",
  unknownIsRestricted = false,
  order = DEFAULT_ORDER,
} = {}) {
  const allModes = ["read-only", "review", "append", "yolo"];
  const reviewOnly = ["read-only", "review"];

  if (status !== "available") {
    if (unknownIsRestricted) {
      const note =
        "Sensitivity labels are unavailable in this host and unknown labels are restricted, so writes require Review mode and typing DELETE.";
      return {
        restricted: true,
        allowedModes: reviewOnly,
        requireDelete: true,
        note,
        banner: allowWrites ? { tone: "warn", text: note } : null,
      };
    }
    return {
      restricted: false,
      allowedModes: allModes,
      requireDelete: false,
      note: "Sensitivity labels are unavailable in this host, so no label restriction is applied.",
      banner: null,
    };
  }

  const clean = normaliseLabel(label);
  if (!clean) {
    return {
      restricted: false,
      allowedModes: allModes,
      requireDelete: false,
      note: "This document has no sensitivity label, so standard editing modes apply.",
      banner: null,
    };
  }

  const rank = labelRank(clean, order);
  const cutoff = labelRank(threshold || "confidential", order);
  const unknown = isUnknownLabel(clean, order);
  const extra = unknown ? " (unrecognised label treated as Confidential for safety)" : "";

  if (rank >= cutoff || (unknown && unknownIsRestricted)) {
    const modeBlocked = !reviewOnly.includes(mode);
    const note = modeBlocked
      ? `This document is labelled “${clean.name}”${extra}, which blocks automatic edits in ${mode} mode; switch to Review mode and type DELETE to apply changes.`
      : `This document is labelled “${clean.name}”${extra}; edits are restricted to Review mode and require typing DELETE to apply.`;
    return {
      restricted: true,
      allowedModes: reviewOnly,
      requireDelete: true,
      note,
      banner: { tone: "warn", text: note },
    };
  }

  return {
    restricted: false,
    allowedModes: allModes,
    requireDelete: false,
    note: `This document is labelled “${clean.name}”, which is below the “${threshold || "confidential"}” restriction threshold.`,
    banner: null,
  };
}

/**
 * Inspect `Office.context.sensitivityLabels` safely without blocking the pane.
 * Returns synchronously with status "unavailable" when the API is absent, or
 * status "pending" with a timeout-bounded `.promise` resolving to the final result.
 *
 * @param {object | null | undefined} office
 * @param {{ timeoutMs?: number }} [opts]
 */
export function labelFromOffice(office, { timeoutMs = 800 } = {}) {
  const api = office?.context?.sensitivityLabels;
  if (!api || typeof api.getAsync !== "function") {
    return {
      status: "unavailable",
      label: null,
      reason: "Labels unavailable in this host.",
    };
  }

  const promise = new Promise((resolve) => {
    let settled = false;
    const finish = (outcome) => {
      if (settled) return;
      settled = true;
      clearTimeout(timer);
      resolve(outcome);
    };
    const timer = setTimeout(() => {
      finish({
        status: "unavailable",
        label: null,
        reason: "Timed out waiting for sensitivity label.",
      });
    }, timeoutMs);

    try {
      api.getAsync((result) => {
        if (!result || result.status === "failed") {
          finish({
            status: "unavailable",
            label: null,
            reason: String(result?.error?.message ?? "Host could not read sensitivity label."),
          });
          return;
        }
        const label = normaliseLabel(result.value);
        if (label && isUnknownLabel(label) && !label.tooltip) {
          label.tooltip = "Unrecognised sensitivity label; ranked as Confidential for safety.";
        }
        finish({
          status: "available",
          label,
          reason: label ? `Labelled ${label.name}.` : "No sensitivity label assigned.",
        });
      });
    } catch (err) {
      finish({
        status: "unavailable",
        label: null,
        reason: String(err?.message ?? "Host threw while reading sensitivity label."),
      });
    }
  });

  return {
    status: "pending",
    label: null,
    reason: "Reading sensitivity label…",
    promise,
  };
}
