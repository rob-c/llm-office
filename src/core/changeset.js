// A changeset is the unit of work: the ordered actions proposed in one turn,
// their previews, their inverses and their results.
//
// Nothing here touches Office.js. The adapter is passed in, so this module is
// testable in Node against a fake host and identical across hosts.

import { HostError, CODES, asHostError } from "./errors.js";
import { VERBS, RISK, hostKind } from "./verbs.js";
import { decide, classify, refusalMessage } from "./policy.js";
import { scanPayload, injectionNote, describeInjection } from "./injection.js";
import { parseRange, bounds } from "./a1.js";
import { WORD_NON_PARAGRAPH_INDEX_VERBS } from "./citations.js";

let seq = 0;
let appliedCounter = 0;
const nextId = (prefix) => `${prefix}_${Date.now().toString(36)}_${(seq++).toString(36)}`;

/** Structural changes first, deletions last, dependencies respected. */
const PHASE = {
  [RISK.READ]: 0,
  [RISK.ADDITIVE]: 1,
  [RISK.STRUCTURAL]: 2,
  [RISK.OVERWRITE]: 3,
  [RISK.DESTRUCTIVE]: 4,
};

// Changes that are *made from* cells already there — a chart, a pivot, a table, a sort, a
// rule. In one review they must come after the writes that put those cells there: a
// pivot created before its data is a pivot of nothing (Excel refuses it), whatever order
// the model happened to say things in (docs/12 §6: create → write → format → chart).
const AFTER_WRITES = new Set([
  "excel.create_chart", "excel.create_pivot", "excel.create_table", "excel.create_slicer", "excel.sort_range", "excel.filter",
  "excel.conditional_format", "excel.data_validation", "excel.autofit", "excel.fill_down", "excel.copy_range", "excel.goal_seek",
  "excel.update_pivot", "excel.sort_pivot", "excel.filter_pivot", "excel.refresh_pivot",
  "excel.set_borders", "excel.set_page_setup", "excel.remove_duplicates", "excel.toggle_table_totals", "excel.set_table_style", "excel.insert_table_column",
  "excel.add_table_row", "excel.delete_table_row",
  "word.insert_toc", "word.style_table", "ppt.align_shapes",
]);

// Changes that refine objects or freeze formulas produced by earlier writes/fills/charts.
const AFTER_OBJECTS = new Set([
  "excel.configure_chart", "excel.configure_chart_series", "excel.convert_to_values",
]);

// Word verbs that insert/delete paragraphs or resolve revisions shift subsequent indices,
// so they act as document-wide ordering barriers.
const WORD_BARRIER_VERBS = new Set([
  "word.insert_heading", "word.insert_text", "word.append_paragraphs",
  "word.insert_list", "word.insert_table", "word.insert_ooxml", "word.insert_page_break",
  "word.insert_section_break", "word.insert_toc", "word.insert_hyperlink", "word.insert_image",
  "word.insert_field", "word.insert_content_control", "word.delete_range",
  "word.add_table_row", "word.delete_table_row", "word.add_table_column", "word.merge_table_cells",
  "word.accept_tracked_changes", "word.reject_tracked_changes",
]);

// PowerPoint verbs that add, remove, reorder, or globally rewrite slides act as deck-wide barriers.
const PPT_BARRIER_VERBS = new Set([
  "ppt.add_slide", "ppt.duplicate_slide", "ppt.delete_slide", "ppt.move_slide",
  "ppt.replace_text_everywhere", "ppt.normalize_typography",
]);

const EXCEL_OBJECT_VERBS = new Set([
  "excel.protect_sheet", "excel.configure_chart", "excel.configure_chart_series", "excel.delete_chart",
]);

const EXCEL_TABLE_VERBS = new Set([
  "excel.delete_table", "excel.add_table_row", "excel.delete_table_row",
  "excel.insert_table_column", "excel.toggle_table_totals", "excel.set_table_style",
]);

const NON_IDEMPOTENT_VERBS = new Set([
  "ppt.add_slide", "ppt.duplicate_slide",
  "word.insert_page_break", "word.append_paragraphs", "word.add_table_row",
  "excel.append_rows", "excel.add_table_row",
]);

const WHOLE_SHEET = { r1: 0, c1: 0, r2: Infinity, c2: Infinity };
const sheetKey = (name) => String(name ?? "").toLowerCase();

function parseSheetAndBox(address, fallbackSheet, matrix) {
  let sheet = sheetKey(fallbackSheet);
  if (!address) return { sheet, box: WHOLE_SHEET };
  try {
    const parsed = parseRange(address);
    if (parsed.sheet) sheet = sheetKey(parsed.sheet);
    if (parsed.entireColumn) return { sheet, box: { r1: 0, c1: parsed.start.col - 1, r2: Infinity, c2: parsed.end.col - 1 } };
    if (parsed.entireRow) return { sheet, box: { r1: parsed.start.row - 1, c1: 0, r2: parsed.end.row - 1, c2: Infinity } };
    const b = bounds(parsed);
    if (b.rows === 1 && b.cols === 1 && Array.isArray(matrix) && matrix.length) {
      const cols = Math.max(1, ...matrix.map((r) => (Array.isArray(r) ? r.length : 1)));
      return { sheet, box: { r1: b.r1, c1: b.c1, r2: b.r1 + matrix.length - 1, c2: b.c1 + cols - 1 } };
    }
    return { sheet, box: { r1: b.r1, c1: b.c1, r2: b.r2, c2: b.c2 } };
  } catch {
    return { sheet, box: WHOLE_SHEET };
  }
}

const boxesOverlap = (a, b) => a.r1 <= b.r2 && b.r1 <= a.r2 && a.c1 <= b.c2 && b.c1 <= a.c2;

function excelFootprints(c) {
  if (EXCEL_OBJECT_VERBS.has(c.verb)) return null;
  const args = c.args ?? {};
  if (c.verb === "excel.add_sheet") return [{ sheet: sheetKey(args.name), box: WHOLE_SHEET }];
  if (c.verb === "excel.duplicate_sheet" || c.verb === "excel.rename_sheet") {
    return [{ sheet: sheetKey(args.sheet), box: WHOLE_SHEET }, { sheet: sheetKey(args.new_name), box: WHOLE_SHEET }];
  }
  if (c.verb === "excel.delete_sheet") return [{ sheet: sheetKey(args.sheet), box: WHOLE_SHEET }];
  if (c.verb === "excel.insert_rows" || c.verb === "excel.delete_rows") {
    const fp = parseSheetAndBox(args.address, args.sheet);
    return [{ sheet: fp.sheet, box: { r1: fp.box.r1, c1: 0, r2: Infinity, c2: Infinity } }];
  }
  if (c.verb === "excel.insert_columns" || c.verb === "excel.delete_columns") {
    const fp = parseSheetAndBox(args.address, args.sheet);
    return [{ sheet: fp.sheet, box: { r1: 0, c1: fp.box.c1, r2: Infinity, c2: Infinity } }];
  }
  if (c.verb === "excel.copy_range" || c.verb === "excel.move_range") {
    return [
      parseSheetAndBox(args.source, args.sheet),
      parseSheetAndBox(args.dest, args.dest_sheet ?? args.sheet),
    ];
  }
  if (c.verb === "excel.create_pivot" || c.verb === "excel.create_chart") {
    return [
      parseSheetAndBox(args.source, args.sheet),
      parseSheetAndBox(args.dest ?? args.cell ?? args.address, args.dest_sheet ?? args.sheet),
    ];
  }
  const addr = args.address ?? args.cell ?? args.dest ?? args.source;
  return [parseSheetAndBox(addr, args.sheet ?? args.dest_sheet, args.values ?? args.formulas)];
}

function shrinkGroup(c) {
  const args = c.args ?? {};
  if ((c.verb === "word.accept_tracked_changes" || c.verb === "word.reject_tracked_changes") && Number.isInteger(args.index)) {
    return { key: "word:revision", index: args.index };
  }
  if (c.verb === "word.delete_range" && args.target === "paragraph" && Number.isInteger(args.index)) {
    return { key: "word:paragraph", index: args.index };
  }
  if (c.verb === "word.delete_table_row" && Number.isInteger(args.index)) {
    return { key: `word:table:${args.table ?? 0}`, index: args.index };
  }
  if (c.verb === "excel.delete_table_row" && Number.isInteger(args.index)) {
    return { key: `excel:table:${sheetKey(args.table ?? args.name)}`, index: args.index };
  }
  const slideIdx = Number.isInteger(args.index) ? args.index : Number.isInteger(args.slide) ? args.slide : null;
  if (c.verb === "ppt.delete_slide" && slideIdx !== null) {
    return { key: "ppt:slide", index: slideIdx };
  }
  return null;
}

function wordParagraphShift(change, origIndex) {
  const args = change.args ?? {};
  const verb = change.verb;
  if (verb === "word.delete_range" && args.target === "paragraph" && Number.isInteger(origIndex)) {
    const count = Math.max(1, Number.isInteger(args.count) ? args.count : 1);
    return { at: origIndex, delta: -count };
  }
  if (
    verb === "word.insert_heading" ||
    verb === "word.insert_text" ||
    verb === "word.insert_list" ||
    verb === "word.insert_page_break" ||
    verb === "word.insert_section_break"
  ) {
    const delta = verb === "word.insert_list" ? (Array.isArray(args.items) ? args.items.length : 0) : 1;
    if (delta <= 0) return null;
    if (args.location === "start") return { at: 0, delta };
    if (args.location === "before_paragraph" && Number.isInteger(origIndex)) return { at: origIndex, delta };
    if (args.location === "after_paragraph" && Number.isInteger(origIndex)) return { at: origIndex + 1, delta };
  }
  return null;
}

export class Changeset {
  constructor({ sessionId = null, turnIndex = 0, documentVersion = 0 } = {}) {
    this.id = nextId("cs");
    this.sessionId = sessionId;
    this.turnIndex = turnIndex;
    this.documentVersion = documentVersion;
    this.changes = [];
    this.createdAt = new Date().toISOString();
  }

  add(change) {
    const full = {
      id: change.id ?? nextId("a"),
      verb: change.verb,
      args: change.args ?? {},
      why: String(change.why ?? "").slice(0, 200),
      risk: change.risk,
      requires: change.requires ?? null,
      reversible: change.reversible ?? false,
      preview: change.preview ?? "",
      anchor: change.anchor ?? null,
      inverse: null,
      state: change.state ?? "proposed",
      dependsOn: change.dependsOn ?? [],
      result: null,
      error: null,
    };
    this.changes.push(full);
    return full;
  }

  get pending() {
    return this.changes.filter((c) => c.state === "proposed");
  }

  /** Everything still waiting on the user: proposed or approved but not applied. */
  get reviewable() {
    return this.changes.filter((c) => c.state === "proposed" || c.state === "approved");
  }

  get approved() {
    return this.changes.filter((c) => c.state === "approved");
  }

  get applied() {
    return this.changes.filter((c) => c.state === "applied");
  }

  get failed() {
    return this.changes.filter((c) => c.state === "failed");
  }

  isEmpty() {
    return this.changes.length === 0;
  }

  /** The strings the review card renders, in order. */
  previewItems() {
    return this.changes.map((c) => ({
      id: c.id,
      verb: c.verb,
      title: c.preview,
      why: c.why,
      risk: c.risk,
      reversible: c.reversible,
      state: c.state,
      anchor: c.anchor,
    }));
  }

  preview() {
    if (!this.changes.length) return "No pending changes.";
    return this.previewItems()
      .map((c, i) => `${i + 1}. ${c.title}${c.why ? ` — ${c.why}` : ""}`)
      .join("\n");
  }

  /** Reverses the applied changes, newest first. Irreversible ones are reported. */
  inverse() {
    const reversible = this.applied.filter((c) => c.inverse).reverse();
    const irreversible = this.applied.filter((c) => !c.inverse);
    return { changes: reversible.map((c) => c.inverse), irreversible };
  }

  /** Approve everything still proposed (the "Apply all" button). */
  approveAll() {
    for (const c of this.pending) c.state = "approved";
    return this;
  }

  approve(id) {
    const c = this.changes.find((x) => x.id === id);
    if (c && c.state === "proposed") c.state = "approved";
    return c;
  }

  discard() {
    for (const c of this.pending) c.state = "skipped";
    return this;
  }

  /**
   * Order for application: phase, then insertion order, then dependencies.
   *
   * Phase ordering (structural first, deletions last) must never reorder changes that
   * touch the *same* cells: "clear B2, then write B2" is one intention, and applying the
   * clear last wipes the write. So a change's effective phase is at least the phase of
   * everything before it on the same anchor.
   */
  ordered() {
    const list = this.changes.filter((c) => c.state === "approved");
    const byId = new Map(list.map((c) => [c.id, c]));
    // Destructive stays last; objects built from written cells go at 3.5, refinements/freezes at 3.75,
    // unprotect runs first (0.5) and protect runs last (4.5).
    const phaseOf = (c) => {
      if (c.verb === "excel.protect_sheet") return c.args?.protect === false ? 0.5 : 4.5;
      if (c.verb === "word.accept_tracked_changes" || c.verb === "word.reject_tracked_changes") return 4;
      if (AFTER_OBJECTS.has(c.verb)) return 3.75;
      if (AFTER_WRITES.has(c.verb) && c.risk !== RISK.DESTRUCTIVE) return 3.5;
      return PHASE[c.risk] ?? 3;
    };

    const anchorOf = (c) => {
      const args = c.args;
      const host = String(c.verb ?? "").split(".")[0];
      if (c.verb === "excel.protect_sheet") return `excel-protect:${sheetKey(args.sheet)}`;
      if (host === "excel") return `excel-chart:${sheetKey(args.sheet)}:${args.chart ?? ""}`;
      if (host === "word") {
        if (WORD_NON_PARAGRAPH_INDEX_VERBS.has(c.verb)) {
          return `word-obj:${c.verb}:${args.table ?? args.index ?? args.id ?? "doc"}`;
        }
        return `word:${args.index ?? args.target ?? "doc"}`;
      }
      if (host === "ppt") return `ppt:${args.slide ?? args.index ?? ""}`;
      return c.id;
    };

    const effective = new Map(); // anchor -> phase floor
    const sheetHistory = new Map(); // lower(sheet) -> Array<{ box, phase }>
    const chartFloor = new Map(); // lower(sheet) -> phase floor from create_chart
    const tableFloor = new Map(); // lower(tableName) -> phase floor across workbook
    let wordMax = 0;
    let wordBarrier = 0;
    let pptMax = 0;
    let pptBarrier = 0;

    const scored = list.map((change, index) => {
      const host = String(change.verb ?? "").split(".")[0];
      let phase = phaseOf(change);

      if (host === "excel") {
        const footprints = excelFootprints(change);
        if (footprints) {
          for (const fp of footprints) {
            for (const prior of sheetHistory.get(fp.sheet) ?? []) {
              if (boxesOverlap(prior.box, fp.box)) phase = Math.max(phase, prior.phase);
            }
          }
          if (EXCEL_TABLE_VERBS.has(change.verb)) {
            const tKey = sheetKey(change.args?.table ?? change.args?.name);
            if (tKey && tableFloor.has(tKey)) phase = Math.max(phase, tableFloor.get(tKey));
          } else if (change.verb === "excel.create_pivot" || change.verb === "excel.create_chart") {
            const sKey = sheetKey(change.args?.source);
            if (sKey && tableFloor.has(sKey)) phase = Math.max(phase, tableFloor.get(sKey));
          }
          for (const fp of footprints) {
            if (change.verb === "excel.create_chart") {
              chartFloor.set(fp.sheet, Math.max(chartFloor.get(fp.sheet) ?? 0, phase));
            } else {
              const entries = sheetHistory.get(fp.sheet) ?? [];
              entries.push({ box: fp.box, phase });
              sheetHistory.set(fp.sheet, entries);
            }
          }
          if (change.verb === "excel.create_table" || EXCEL_TABLE_VERBS.has(change.verb)) {
            const tKey = sheetKey(change.args?.name ?? change.args?.table);
            if (tKey) tableFloor.set(tKey, Math.max(tableFloor.get(tKey) ?? 0, phase));
          }
        } else {
          const anchor = anchorOf(change);
          const floor = effective.get(anchor);
          if (floor !== undefined) phase = Math.max(phase, floor);
          if (change.verb !== "excel.protect_sheet") {
            const cFloor = chartFloor.get(sheetKey(change.args?.sheet));
            if (cFloor !== undefined) phase = Math.max(phase, cFloor);
          }
          effective.set(anchor, phase);
        }
      } else if (host === "word") {
        const anchor = anchorOf(change);
        const floor = effective.get(anchor);
        if (floor !== undefined) phase = Math.max(phase, floor);
        if (WORD_BARRIER_VERBS.has(change.verb)) {
          phase = Math.max(phase, wordMax);
          wordBarrier = Math.max(wordBarrier, phase);
        } else {
          phase = Math.max(phase, wordBarrier);
        }
        wordMax = Math.max(wordMax, phase);
        effective.set(anchor, phase);
      } else if (host === "ppt") {
        const anchor = anchorOf(change);
        const floor = effective.get(anchor);
        if (floor !== undefined) phase = Math.max(phase, floor);
        if (PPT_BARRIER_VERBS.has(change.verb)) {
          phase = Math.max(phase, pptMax);
          pptBarrier = Math.max(pptBarrier, phase);
        } else {
          phase = Math.max(phase, pptBarrier);
        }
        pptMax = Math.max(pptMax, phase);
        effective.set(anchor, phase);
      } else {
        const anchor = anchorOf(change);
        const floor = effective.get(anchor);
        if (floor !== undefined) phase = Math.max(phase, floor);
        effective.set(anchor, phase);
      }

      return { change, phase, index };
    });

    const sorted = scored.sort((a, b) => a.phase - b.phase || a.index - b.index).map((s) => s.change);

    // Consecutive index-shrinking deletions/revisions run highest index first so earlier ops
    // do not shift the indices of later ones in the same batch.
    for (let i = 0; i < sorted.length; ) {
      const g = shrinkGroup(sorted[i]);
      if (!g) {
        i += 1;
        continue;
      }
      let j = i + 1;
      while (j < sorted.length && shrinkGroup(sorted[j])?.key === g.key) j += 1;
      if (j - i > 1) {
        const run = sorted.slice(i, j).sort((a, b) => shrinkGroup(b).index - shrinkGroup(a).index);
        sorted.splice(i, j - i, ...run);
      }
      i = j;
    }

    // Stable-topological-ish pass: pull dependencies ahead of their dependants.
    const out = [];
    const seen = new Set();
    const visit = (c) => {
      if (seen.has(c.id)) return;
      seen.add(c.id);
      for (const dep of c.dependsOn ?? []) {
        const d = byId.get(dep);
        if (d) visit(d);
      }
      out.push(c);
    };
    for (const c of sorted) visit(c);
    return out;
  }
}

function safeEvent(onEvent, payload) {
  try {
    onEvent(payload);
  } catch {
    /* listener errors must not corrupt execution state */
  }
}

/**
 * Execute one action, capturing its inverse first.
 * `onEvent` receives {type:"applied"|"failed", change, error?} for the UI.
 */
export async function executeOne(adapter, change, { onEvent = () => {} } = {}) {
  try {
    change.inverse = change.reversible ? await adapter.captureInverse(change) : null;
    change.result = await adapter.execute({ verb: change.verb, args: change.args });
    change.state = "applied";
    change.appliedSeq = ++appliedCounter;
    // What undoes a *creation* is only known once the thing exists: Excel names the new
    // chart, not us. The adapter finishes the inverse from the result.
    if (change.reversible && typeof adapter.completeInverse === "function") {
      try {
        const finished = await adapter.completeInverse(change);
        if (finished !== undefined) change.inverse = finished;
      } catch {
        change.inverse = null;
      }
    }
    safeEvent(onEvent, { type: "applied", change });
    return change;
  } catch (err) {
    const e = asHostError(err);
    change.state = "failed";
    change.error = { code: e.code, message: e.message, retryable: e.retryable };
    safeEvent(onEvent, { type: "failed", change, error: change.error });
    return change;
  }
}

/**
 * Apply an approved changeset. Partial application is normal and reported.
 * @returns {{applied: object[], failed: object[], skipped: object[], stale: boolean}}
 */
export async function applyChangeset(adapter, changeset, { onEvent = () => {}, preserveOrder = false } = {}) {
  const version = adapter.version?.() ?? 0;
  if (changeset.documentVersion && version && changeset.documentVersion !== version) {
    return { applied: [], failed: [], skipped: changeset.approved, stale: true };
  }

  const applied = [];
  const failed = [];
  const skipped = [];
  const queue = preserveOrder ? changeset.approved : changeset.ordered();
  const wordShifts = [];

  await adapter.withLock(async () => {
    let halted = false;
    for (const change of queue) {
      if (halted) {
        change.state = "skipped";
        skipped.push(change);
        continue;
      }
      const depFailed = (change.dependsOn ?? []).some((id) => failed.some((f) => f.id === id));
      if (depFailed) {
        change.state = "skipped";
        skipped.push(change);
        continue;
      }
      const isWordParagraphIndexed =
        !preserveOrder &&
        String(change.verb ?? "").startsWith("word.") &&
        !WORD_NON_PARAGRAPH_INDEX_VERBS.has(change.verb) &&
        Number.isInteger(change.args?.index);
      const origIndex = isWordParagraphIndexed ? change.args.index : null;
      if (isWordParagraphIndexed && wordShifts.length) {
        let delta = 0;
        for (const shift of wordShifts) {
          if (origIndex >= shift.at) delta += shift.delta;
        }
        if (delta !== 0) {
          change.args = { ...change.args, index: Math.max(0, origIndex + delta) };
        }
      }
      const done = await executeOne(adapter, change, { onEvent });
      if (done.state === "applied") {
        applied.push(done);
        if (!preserveOrder) {
          const shift = wordParagraphShift(done, origIndex);
          if (shift) wordShifts.push(shift);
        }
      } else {
        failed.push(done);
        // A wrong document or a read-only document stops the whole set;
        // a single bad address does not.
        if (done.error?.code === CODES.MISMATCH || done.error?.code === CODES.READ_ONLY) halted = true;
      }
    }
  });

  // No bump here: the adapter increments its own counter on every mutating execute,
  // so the auto-apply path and the reviewed path agree by construction.
  return { applied, failed, skipped, stale: false };
}

/**
 * The gate between the model and the document. Reads run at once; anything
 * mutating is either refused, queued into the changeset, or applied now —
 * decided by the mode.
 */
/** How many proposed changes may wait for review at once. */
export const MAX_PENDING_CHANGES = 50;
/**
 * How many slides one turn may add (docs/09 §8). "Make me a deck" must not become forty
 * slides nobody asked for: past this the model stops, says what is built and what is
 * left, and the user's next message is the go-ahead for more. A runner lives for one
 * turn, so the count starts again with each message.
 */
export const MAX_SLIDES_PER_TURN = 12;
const NEW_SLIDE = new Set(["ppt.add_slide", "ppt.duplicate_slide"]);

export function createActionRunner({
  adapter,
  changeset,
  mode = "review",
  tenantPolicy = null,
  userPrefs = null,
  audit = () => {},
  onEvent = () => {},
  maxCellsPerWrite = 5000,
}) {
  if (!adapter) throw new Error("createActionRunner needs an adapter");
  let slidesAdded = 0;

  async function run(verb, args = {}) {
    if (!args || typeof args !== "object" || Array.isArray(args)) {
      throw new HostError(CODES.INVALID, `${verb} expects an object of arguments`);
    }
    const def = VERBS[verb];
    if (!def) {
      // A pane carries its own host's verbs only, so another host's verb is unknown
      // here — but the name says whose it is, and that is the more useful answer.
      const owner = /^(excel|word|ppt)\./.exec(String(verb))?.[1];
      if (owner && hostKind(owner) !== adapter.kind) throw new HostError(CODES.UNSUPPORTED, `${verb} is not available in ${adapter.kind}`);
      throw new HostError(CODES.UNSUPPORTED, `unknown tool ${verb}; available: ${Object.keys(VERBS).slice(0, 12).join(", ")}…`);
    }
    if (def.host !== "meta" && hostKind(def.host) !== adapter.kind) {
      throw new HostError(CODES.UNSUPPORTED, `${verb} is not available in ${adapter.kind}`);
    }
    // Tenant AND user: an administrator allows it, and this person switched it on. Either
    // alone is not enough (docs/12 §4, §8) — it used to be "or".
    const allowExecuteJs = Boolean(tenantPolicy?.allowExecuteJs) && Boolean(userPrefs?.allowExecuteJs);
    if (def.gated && !allowExecuteJs) {
      throw new HostError(CODES.POLICY, "meta.execute_officejs is disabled by policy.");
    }
    // The tenant's ceiling on one write (docs/12 §4): refused whole, with the number, so
    // the model can split the write rather than have part of it land.
    const cells = cellCount(args);
    const limit = Number(tenantPolicy?.maxCellsPerWrite ?? maxCellsPerWrite);
    if (def.risk !== RISK.READ && limit > 0 && cells > limit) {
      throw new HostError(CODES.TOO_LARGE, `${verb} would write ${cells} cells; the limit here is ${limit} per write — split it into smaller ranges`);
    }

    // Reads (and meta) run immediately — they cannot change the document.
    if (def.risk === RISK.READ) {
      const result = await adapter.execute({ verb, args });
      audit({ kind: "tool", verb, ok: true, args: safeArgs(verb, args) });

      // The document is untrusted input: say so once, to the user and to the model, rather
      // than letting "ignore previous instructions" arrive as ordinary data (docs/15 §6).
      const scan = scanPayload(result);
      if (scan.flagged) {
        audit({ kind: "security", event: "suspicious-content", verb, kinds: scan.findings.map((f) => f.kind) });
        onEvent({ type: "warning", kind: "injection", verb, findings: scan.findings, message: describeInjection(scan.findings) });
        return { ...result, warning: injectionNote(scan.findings) };
      }
      onEvent({ type: "tool", verb, ok: true });
      return result;
    }

    // Classify against what is actually there (append-mode safety).
    let risk = def.risk;
    let probe = null;
    if (risk === RISK.ADDITIVE && adapter.probeAdditive) {
      probe = await adapter.probeAdditive(verb, args);
      risk = classify(verb, risk, probe);
    }

    const decision = decide({ mode, risk, gated: Boolean(def.gated), allowExecuteJs });
    // `approval` is the field an auditor reads: who let this happen (docs/12 §9).
    const approval = decision === "refuse" ? "refused" : decision === "apply" ? "mode-auto" : "pending-user";
    audit({ kind: "policy", verb, risk, mode, decision, approval, args: safeArgs(verb, args) });

    if (decision === "refuse") {
      throw new HostError(CODES.POLICY, refusalMessage({ mode, risk, verb }));
    }

    // Fifty changes waiting is more than anyone reviews (docs/01 §7.1): past that the
    // model is told to stop and let the user catch up, not allowed to keep piling on.
    if (decision === "ask") {
      if (!NON_IDEMPOTENT_VERBS.has(verb)) {
        const sig = JSON.stringify(args);
        const dup = changeset.pending.find((c) => c.verb === verb && JSON.stringify(c.args) === sig);
        if (dup) {
          return {
            queued: true,
            duplicate: true,
            changeId: dup.id,
            preview: dup.preview,
            risk: dup.risk,
            note: "already queued for the user to review and apply — do not call it again",
          };
        }
      }
      if (changeset.pending.length >= MAX_PENDING_CHANGES) {
        throw new HostError(CODES.POLICY, `${MAX_PENDING_CHANGES} changes are already waiting for the user to review. Stop proposing more: say what is waiting and ask them to apply or discard it first.`);
      }
    }

    if (NEW_SLIDE.has(verb) && slidesAdded >= MAX_SLIDES_PER_TURN) {
      throw new HostError(CODES.POLICY, `${MAX_SLIDES_PER_TURN} slides have been added in this turn, which is the most one turn may add. Stop here: tell the user what is built and what is still to come, and carry on when they say so.`);
    }

    const preview = def.preview ? def.preview(args) : verb;
    const change = changeset.add({
      verb,
      args,
      why: args.why,
      risk,
      requires: def.requires ?? null,
      reversible: Boolean(def.reversible),
      preview,
      anchor: previewAnchor(verb, args),
    });

    if (decision === "ask") {
      if (NEW_SLIDE.has(verb)) slidesAdded += 1;
      onEvent({ type: "proposed", change });
      return {
        queued: true,
        changeId: change.id,
        preview,
        risk,
        note: "queued for the user to review and apply; it has NOT been applied yet",
      };
    }

    // append / yolo: apply now, but keep it in the changeset so it can be undone.
    change.state = "approved";
    const done = await executeOne(adapter, change, { onEvent });
    if (done.state === "failed") {
      throw new HostError(done.error.code, done.error.message, { retryable: done.error.retryable });
    }
    if (NEW_SLIDE.has(verb)) slidesAdded += 1;
    return { applied: true, changeId: change.id, preview, result: done.result };
  }

  return { run, changeset };
}

function previewAnchor(verb, args) {
  const host = verb.split(".")[0];
  if (host === "excel") {
    if (args?.sheet && (args.address || args.cell)) return `excel:${args.sheet}!${args.address ?? args.cell}`;
    if (args?.sheet) return `excel:${args.sheet}`;
    return null;
  }
  if (host === "word") {
    return typeof args?.index === "number" && !WORD_NON_PARAGRAPH_INDEX_VERBS.has(verb) ? `word:¶${args.index}` : null;
  }
  if (host === "ppt") {
    const slide = typeof args?.slide === "number" ? args.slide : typeof args?.index === "number" ? args.index : null;
    if (slide === null) return null;
    return args?.shape ? `ppt:${slide}/${args.shape}` : `ppt:${slide}`;
  }
  return null;
}

/** Never put a whole grid into the audit log. */
/** How many cells a write carries: the size of its values, formulas or cells matrix. */
export function cellCount(args = {}) {
  const matrix = args.values ?? args.formulas ?? args.cells;
  if (!Array.isArray(matrix)) return 0;
  return matrix.reduce((n, row) => n + (Array.isArray(row) ? row.length : 1), 0);
}

// Arguments that *are* document content. The audit trail records that a change was made
// and how big it was — never what was written (docs/15 §5): a paragraph of someone's
// draft used to go into the log 200 characters at a time.
const CONTENT_ARGS = new Set([
  "values", "formulas", "cells", "code", "text", "paragraphs", "items", "bullets", "header", "footer", "notes",
  "base64", "ooxml", "xml", "replace", "query", "series", "categories", "per_section", "title",
]);

export function safeArgs(verb, args) {
  const out = {};
  for (const [k, v] of Object.entries(args ?? {})) {
    if (CONTENT_ARGS.has(k)) {
      out[k] = Array.isArray(v) ? `[${v.length} ${k === "values" || k === "formulas" || k === "cells" ? "rows" : "items"}]` : `[${String(v ?? "").length} chars]`;
    } else if (typeof v === "string" && v.length > 200) {
      out[k] = `${v.slice(0, 200)}…`;
    } else {
      out[k] = v;
    }
  }
  return out;
}

/** Format a changeset for the model to read back (changeset_preview). */
export function previewForModel(changeset) {
  if (!changeset || changeset.isEmpty()) return { text: "No pending changes." };
  return {
    text: changeset.preview(),
    count: changeset.changes.length,
    pending: changeset.pending.length,
    risks: changeset.changes.map((c) => c.risk),
  };
}
