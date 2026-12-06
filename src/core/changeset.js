// A changeset is the unit of work: the ordered actions proposed in one turn,
// their previews, their inverses and their results.
//
// Nothing here touches Office.js. The adapter is passed in, so this module is
// testable in Node against a fake host and identical across hosts.

import { HostError, CODES, asHostError } from "./errors.js";
import { VERBS, RISK, hostKind } from "./verbs.js";
import { decide, classify, refusalMessage } from "./policy.js";
import { scanPayload, injectionNote, describeInjection } from "./injection.js";

let seq = 0;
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
    // Destructive stays last; what is built from written cells goes just before it.
    const phaseOf = (c) => (AFTER_WRITES.has(c.verb) && c.risk !== RISK.DESTRUCTIVE ? 3.5 : PHASE[c.risk] ?? 3);

    const anchorOf = (c) => {
      const args = c.args ?? {};
      const host = String(c.verb ?? "").split(".")[0];
      if (host === "excel") return `excel:${args.sheet ?? args.dest_sheet ?? ""}!${args.address ?? args.cell ?? args.dest ?? args.source ?? ""}`;
      if (host === "word") return `word:${args.index ?? args.target ?? "doc"}`;
      if (host === "ppt") return `ppt:${args.slide ?? args.index ?? ""}/${args.shape ?? ""}`;
      return c.id;
    };

    const effective = new Map(); // anchor -> phase floor
    const scored = list.map((change, index) => {
      const anchor = anchorOf(change);
      const floor = effective.get(anchor);
      const phase = floor === undefined ? phaseOf(change) : Math.max(phaseOf(change), floor);
      effective.set(anchor, phase);
      return { change, phase, index };
    });

    const sorted = scored.sort((a, b) => a.phase - b.phase || a.index - b.index).map((s) => s.change);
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

/**
 * Execute one action, capturing its inverse first.
 * `onEvent` receives {type:"applied"|"failed", change, error?} for the UI.
 */
export async function executeOne(adapter, change, { onEvent = () => {} } = {}) {
  try {
    change.inverse = change.reversible ? await adapter.captureInverse(change) : null;
    change.result = await adapter.execute({ verb: change.verb, args: change.args });
    // What undoes a *creation* is only known once the thing exists: Excel names the new
    // chart, not us. The adapter finishes the inverse from the result.
    if (change.reversible && typeof adapter.completeInverse === "function") {
      const finished = adapter.completeInverse(change);
      if (finished !== undefined) change.inverse = finished;
    }
    change.state = "applied";
    onEvent({ type: "applied", change });
    return change;
  } catch (err) {
    const e = asHostError(err);
    change.state = "failed";
    change.error = { code: e.code, message: e.message, retryable: e.retryable };
    onEvent({ type: "failed", change, error: change.error });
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
    return { applied: [], failed: [], skipped: changeset.pending, stale: true };
  }

  const applied = [];
  const failed = [];
  const skipped = [];
  const queue = preserveOrder ? changeset.approved : changeset.ordered();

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
      const done = await executeOne(adapter, change, { onEvent });
      if (done.state === "applied") applied.push(done);
      else {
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
      if (changeset.pending.length >= MAX_PENDING_CHANGES) {
        throw new HostError(CODES.POLICY, `${MAX_PENDING_CHANGES} changes are already waiting for the user to review. Stop proposing more: say what is waiting and ask them to apply or discard it first.`);
      }
    }

    if (NEW_SLIDE.has(verb)) {
      if (slidesAdded >= MAX_SLIDES_PER_TURN) {
        throw new HostError(CODES.POLICY, `${MAX_SLIDES_PER_TURN} slides have been added in this turn, which is the most one turn may add. Stop here: tell the user what is built and what is still to come, and carry on when they say so.`);
      }
      slidesAdded += 1;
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
      anchor: previewAnchor(args),
    });

    if (decision === "ask") {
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
    return { applied: true, changeId: change.id, preview, result: done.result };
  }

  return { run, changeset };
}

function previewAnchor(args) {
  if (args?.sheet && (args.address || args.cell)) return `excel:${args.sheet}!${args.address ?? args.cell}`;
  if (args?.sheet) return `excel:${args.sheet}`;
  if (typeof args?.index === "number") return `word:¶${args.index}`;
  if (typeof args?.slide === "number") return `ppt:${args.slide}/${args.shape ?? ""}`;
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
