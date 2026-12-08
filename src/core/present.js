// How a batch of proposed changes is presented (docs/14 §5).
//
// A turn can legitimately produce 34 actions — "make this sheet tidy" is a batch. The
// UI must not answer that with 34 full cards, nor with a single opaque "Apply all".
// The rule is by count: individuals, then groups by target, then one summary entry
// that expands. This module is the pure decision; the pane renders it.

import { WORD_NON_PARAGRAPH_INDEX_VERBS } from "./citations.js";

export const INDIVIDUAL_MAX = 5;
export const GROUP_MAX = 20;

/** Where a change lands, as a stable key and a human label. */
export function targetOf(change) {
  const args = change?.args ?? {};
  const host = String(change?.verb ?? "").split(".")[0];
  if (host === "excel") {
    const sheet = args.sheet ?? args.dest_sheet ?? (change.verb === "excel.add_sheet" ? args.name : null) ?? "active sheet";
    return { key: `excel:${String(sheet).toLowerCase()}`, label: String(sheet) };
  }
  if (host === "ppt") {
    const slide =
      Number.isInteger(args.slide) && args.slide >= 0
        ? args.slide
        : Number.isInteger(args.index) && args.index >= 0
          ? args.index
          : null;
    return slide == null ? { key: "ppt:deck", label: "Deck" } : { key: `ppt:${slide}`, label: `Slide ${slide + 1}` };
  }
  if (host === "word") {
    if (WORD_NON_PARAGRAPH_INDEX_VERBS.has(change.verb)) {
      if (Number.isInteger(args.table) && args.table >= 0) {
        return { key: `word:table:${args.table}`, label: `Table ${args.table + 1}` };
      }
      return { key: "word:document", label: "Document" };
    }
    if (Number.isInteger(args.index) && args.index >= 0) return { key: `word:${args.index}`, label: `¶${args.index}` };
    return { key: "word:document", label: "Document" };
  }
  return { key: "other", label: "Other" };
}

function groupByTarget(live) {
  const groups = [];
  const byKey = new Map();
  for (const change of live) {
    const target = targetOf(change);
    let group = byKey.get(target.key);
    if (!group) {
      group = { key: target.key, label: target.label, changes: [] };
      byKey.set(target.key, group);
      groups.push(group);
    }
    group.changes.push(change);
  }
  return groups;
}

/**
 * @param {Array} changes proposed/applied changes
 * @returns {{mode: "empty"|"individual"|"grouped"|"bulk", count: number, groups: Array<{key,label,changes}>, summary: string}}
 */
export function presentChanges(changes = [], { individualMax = INDIVIDUAL_MAX, groupMax = GROUP_MAX } = {}) {
  const live = changes.filter((change) => change.state !== "skipped");
  if (!live.length) {
    return { mode: "empty", count: 0, groups: [], summary: "No changes." };
  }
  if (live.length <= individualMax) {
    return {
      mode: "individual",
      count: live.length,
      groups: live.map((change) => ({ key: change.id, label: change.preview, changes: [change] })),
      summary: `${live.length} change${live.length === 1 ? "" : "s"} to review`,
    };
  }
  const groups = groupByTarget(live);
  const risk = riskSummary(live);
  if (live.length <= groupMax) {
    return {
      mode: "grouped",
      count: live.length,
      groups,
      summary: `${live.length} changes in ${groups.length} place${groups.length === 1 ? "" : "s"}${risk}`,
    };
  }
  return {
    mode: "bulk",
    count: live.length,
    groups,
    summary: `Review ${live.length} changes${risk}`,
  };
}

/** " · 2 overwrite formulas · 1 deletion" — the part that must be visible before Apply. */
export function riskSummary(changes = []) {
  const counts = { overwrite: 0, structural: 0, destructive: 0, additive: 0 };
  for (const change of changes) {
    if (counts[change.risk] !== undefined) counts[change.risk] += 1;
  }
  const parts = [];
  if (counts.destructive) parts.push(`${counts.destructive} deletion${counts.destructive === 1 ? "" : "s"}`);
  if (counts.structural) parts.push(`${counts.structural} structural`);
  if (counts.overwrite) parts.push(`${counts.overwrite} overwrite`);
  if (counts.additive && !counts.overwrite && !counts.structural && !counts.destructive) parts.push(`${counts.additive} additive`);
  return parts.length ? ` · ${parts.join(" · ")}` : "";
}
