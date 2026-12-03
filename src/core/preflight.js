// Re-checking a review before it is applied (docs/12 §5).
//
// A changeset is a claim about a document state. If the state moved between the
// preview and the Apply — the user typed, renamed a sheet, deleted a slide — the
// honest response is not "start again": it is to check each change against the
// document as it is now, apply the ones that still make sense, and name the ones that
// do not.
//
// This is the decision half. The adapter supplies `facts()`; nothing here touches
// Office.js.

/**
 * @param {{changes: Array, facts: {sheets?: string[], paragraphs?: number, slides?: number}}} opts
 * @returns {{valid: Array, stale: Array<{id, preview, reason}>, reason: string}}
 */
export function preflight({ changes = [], facts = {} } = {}) {
  const live = changes.filter((change) => change && change.state !== "skipped");
  const valid = [];
  const stale = [];

  for (const change of live) {
    const problem = checkChange(change, facts);
    if (problem) stale.push({ id: change.id, preview: change.preview, verb: change.verb, reason: problem });
    else valid.push(change);
  }

  const reason = stale.length
    ? `${stale.length} of ${live.length} change${live.length === 1 ? "" : "s"} no longer ${stale.length === 1 ? "applies" : "apply"}: ${stale
        .slice(0, 3)
        .map((s) => `${s.preview || s.verb} (${s.reason})`)
        .join("; ")}${stale.length > 3 ? "…" : ""}`
    : "";

  return { valid, stale, reason };
}

function checkChange(change, facts) {
  const args = change?.args ?? {};
  const host = String(change?.verb ?? "").split(".")[0];

  if (host === "excel") {
    if (!Array.isArray(facts.sheets) || !facts.sheets.length) return null; // nothing to check against

    // Creation is checked *first*: it has no `sheet` argument, and the sheet it must
    // not collide with may have been created while the review was open.
    if (change.verb === "excel.add_sheet" || change.verb === "excel.duplicate_sheet") {
      const target = change.verb === "excel.add_sheet" ? args.name : args.new_name;
      if (target && facts.sheets.includes(target)) return `a sheet called “${target}” already exists`;
      return null;
    }

    // Every sheet the change names has to still be there: a copy into a sheet that was
    // deleted while the review was open fails at Apply, which is what this check is for.
    const named = [args.sheet, args.dest_sheet].filter((name) => typeof name === "string" && name);
    const gone = named.find((name) => !facts.sheets.includes(name));
    if (gone) return `sheet “${gone}” is gone`;
    return null;
  }

  if (host === "word") {
    if (typeof facts.paragraphs !== "number") return null;
    if (typeof args.index === "number" && args.index >= facts.paragraphs) {
      return `there is no paragraph ${args.index} any more (${facts.paragraphs} paragraphs)`;
    }
    return null;
  }

  if (host === "ppt") {
    if (typeof facts.slides !== "number") return null;
    const index = typeof args.slide === "number" ? args.slide : typeof args.index === "number" ? args.index : null;
    if (index != null && index >= facts.slides) return `there is no slide ${index + 1} any more (${facts.slides} slides)`;
    return null;
  }

  return null;
}

/** What to show before applying a partially-valid set. */
export function describePreflight(result) {
  if (!result.stale.length) return "";
  if (!result.valid.length) return `${result.reason} Nothing can be applied — ask again.`;
  return `${result.reason}\n\nApply the remaining ${result.valid.length} change${result.valid.length === 1 ? "" : "s"}?`;
}
