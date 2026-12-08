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

import { WORD_NON_PARAGRAPH_INDEX_VERBS } from "./citations.js";
import { Changeset } from "./changeset.js";
import { parseRange } from "./a1.js";
import { VERBS } from "./verbs.js";

const sheetIndex = (sheets, name) => {
  const target = String(name).toLowerCase();
  return sheets.findIndex((s) => String(s).toLowerCase() === target);
};
const hasSheet = (sheets, name) => sheetIndex(sheets, name) !== -1;

function extractSheetPrefix(ref) {
  if (typeof ref !== "string" || !ref.includes("!")) return null;
  try {
    return parseRange(ref).sheet ?? null;
  } catch {
    return null;
  }
}

function executionOrder(live) {
  const cs = new Changeset();
  const byTempId = new Map();
  live.forEach((change, i) => {
    const tempId = change.id != null ? `pf_${i}_${change.id}` : `pf_${i}`;
    byTempId.set(tempId, change);
    cs.add({
      id: tempId,
      verb: change.verb,
      args: change.args ?? {},
      risk: change.risk ?? VERBS[change.verb]?.risk,
      state: "approved",
      dependsOn: change.dependsOn ?? [],
    });
  });
  return cs.ordered().map((c) => byTempId.get(c.id));
}

/**
 * @param {{changes: Array, facts: {sheets?: string[], paragraphs?: number, slides?: number}}} opts
 * @returns {{valid: Array, stale: Array<{id, preview, reason}>, reason: string}}
 */
export function preflight({ changes = [], facts = {} } = {}) {
  const live = changes.filter((change) => change && change.state !== "skipped");
  const ordered = executionOrder(live);
  const valid = [];
  const stale = [];
  // Clone mutable facts so creations earlier in the same batch (e.g. add_sheet followed by
  // write_range on that new sheet, or add_slide followed by add_callout_card) validate cleanly.
  const virtual = {
    sheets: Array.isArray(facts.sheets) ? [...facts.sheets] : null,
    paragraphs: typeof facts.paragraphs === "number" ? facts.paragraphs : null,
    slides: typeof facts.slides === "number" ? facts.slides : null,
  };

  for (const change of ordered) {
    const problem = checkChange(change, virtual);
    if (problem) stale.push({ id: change.id, preview: change.preview, verb: change.verb, reason: problem });
    else {
      valid.push(change);
      advanceVirtual(change, virtual);
    }
  }

  const reason = stale.length
    ? `${stale.length} of ${live.length} change${live.length === 1 ? "" : "s"} no longer ${stale.length === 1 ? "applies" : "apply"}: ${stale
        .slice(0, 3)
        .map((s) => `${s.preview || s.verb} (${s.reason})`)
        .join("; ")}${stale.length > 3 ? "…" : ""}`
    : "";

  return { valid, stale, reason };
}

function advanceVirtual(change, virtual) {
  const args = change?.args ?? {};
  if (virtual.sheets) {
    if (change.verb === "excel.add_sheet" && args.name) virtual.sheets.push(args.name);
    else if (change.verb === "excel.duplicate_sheet" && args.new_name) virtual.sheets.push(args.new_name);
    else if (change.verb === "excel.rename_sheet" && args.sheet && args.new_name) {
      const idx = sheetIndex(virtual.sheets, args.sheet);
      if (idx !== -1) virtual.sheets[idx] = args.new_name;
    } else if (change.verb === "excel.delete_sheet" && args.sheet) {
      const idx = sheetIndex(virtual.sheets, args.sheet);
      if (idx !== -1) virtual.sheets.splice(idx, 1);
    }
  }
  if (typeof virtual.paragraphs === "number") {
    if (
      change.verb === "word.insert_heading" ||
      change.verb === "word.insert_text" ||
      change.verb === "word.insert_ooxml" ||
      change.verb === "word.insert_page_break" ||
      change.verb === "word.insert_section_break"
    ) {
      virtual.paragraphs += 1;
    } else if (change.verb === "word.append_paragraphs") {
      virtual.paragraphs += Array.isArray(args.paragraphs) ? args.paragraphs.length : 0;
    } else if (change.verb === "word.insert_list") {
      virtual.paragraphs += Array.isArray(args.items) ? args.items.length : 0;
    } else if (change.verb === "word.insert_table") {
      virtual.paragraphs += Math.max(1, (Number(args.rows) || 1) * (Number(args.cols) || 1));
    } else if (change.verb === "word.delete_range" && args.target === "paragraph") {
      virtual.paragraphs = Math.max(0, virtual.paragraphs - Math.max(1, Number(args.count) || 1));
    }
  }
  if (typeof virtual.slides === "number") {
    if (change.verb === "ppt.add_slide" || change.verb === "ppt.duplicate_slide") virtual.slides += 1;
    else if (change.verb === "ppt.delete_slide") virtual.slides = Math.max(0, virtual.slides - 1);
  }
}

function checkChange(change, facts) {
  const args = change?.args ?? {};
  const host = String(change?.verb ?? "").split(".")[0];

  if (host === "excel") {
    if (!Array.isArray(facts.sheets) || !facts.sheets.length) return null; // nothing to check against

    if (change.verb === "excel.add_sheet") {
      if (args.name && hasSheet(facts.sheets, args.name)) return `a sheet called “${args.name}” already exists`;
      return null;
    }
    if (change.verb === "excel.duplicate_sheet") {
      if (args.sheet && !hasSheet(facts.sheets, args.sheet)) return `sheet “${args.sheet}” is gone`;
      if (args.new_name && hasSheet(facts.sheets, args.new_name)) return `a sheet called “${args.new_name}” already exists`;
      return null;
    }
    if (change.verb === "excel.rename_sheet") {
      if (args.sheet && !hasSheet(facts.sheets, args.sheet)) return `sheet “${args.sheet}” is gone`;
      if (
        args.new_name &&
        hasSheet(facts.sheets, args.new_name) &&
        String(args.new_name).toLowerCase() !== String(args.sheet ?? "").toLowerCase()
      ) {
        return `a sheet called “${args.new_name}” already exists`;
      }
      return null;
    }

    const named = [
      args.sheet,
      args.dest_sheet,
      args.target_sheet,
      extractSheetPrefix(args.source),
      extractSheetPrefix(args.address),
      extractSheetPrefix(args.dest),
    ].filter((name) => typeof name === "string" && name);
    const gone = named.find((name) => !hasSheet(facts.sheets, name));
    if (gone) return `sheet “${gone}” is gone`;
    return null;
  }

  if (host === "word") {
    if (typeof facts.paragraphs !== "number") return null;
    if (typeof args.index === "number" && !WORD_NON_PARAGRAPH_INDEX_VERBS.has(change.verb)) {
      if (args.index < 0 || args.index >= facts.paragraphs) {
        return `there is no paragraph ${args.index} any more (${facts.paragraphs} paragraphs)`;
      }
      if (change.verb === "word.delete_range" && args.target === "paragraph") {
        const count = Math.max(1, Number(args.count) || 1);
        if (args.index + count > facts.paragraphs) {
          return `paragraphs ${args.index}–${args.index + count - 1} exceed the document (${facts.paragraphs} paragraphs)`;
        }
      }
    }
    return null;
  }

  if (host === "ppt") {
    if (typeof facts.slides !== "number") return null;
    if (change.verb === "ppt.move_slide") {
      if (typeof args.from === "number" && (args.from < 0 || args.from >= facts.slides)) {
        return `there is no slide ${args.from + 1} any more (${facts.slides} slides)`;
      }
      if (typeof args.to === "number" && (args.to < 0 || args.to >= facts.slides)) {
        return `there is no slide ${args.to + 1} any more (${facts.slides} slides)`;
      }
      return null;
    }
    const index = typeof args.slide === "number" ? args.slide : typeof args.index === "number" ? args.index : null;
    if (index != null && (index < 0 || index >= facts.slides)) return `there is no slide ${index + 1} any more (${facts.slides} slides)`;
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
