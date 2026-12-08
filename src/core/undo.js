// Per-change undo.
//
// A changeset is not the unit a person thinks in: after ten auto-applied changes
// they want to keep the first and reverse the other nine. That needs a journal of
// every *applied change*, in order, each carrying the inverse captured before it ran.
//
// Two rules keep this honest:
//   · reversals run newest-first, because a later change may depend on an earlier one;
//   · if any change in the planned range cannot be inverted, the whole plan is
//     refused and the offenders are named — partially undoing a dependent chain is
//     how you get a document that is wrong in a way nobody can explain.

import { VERBS } from "./verbs.js";

/**
 * One journal entry per applied change. Built from the change itself, so the
 * inverse is the one captured at apply time, not a re-derivation.
 */
export function journalEntry(change, { setId = null, turnIndex = 0, at = new Date().toISOString() } = {}) {
  return {
    changeId: change.id,
    setId,
    turnIndex,
    verb: change.verb,
    preview: change.preview,
    why: change.why ?? "",
    risk: change.risk,
    inverse: change.inverse ?? null,
    // Made as a tracked change in Word: undone there (reject the revision), not here.
    tracked: Boolean(change.result?.result?.tracked ?? change.result?.tracked),
    // The forward change is kept in memory only (it carries grids), so redo works
    // within the session and says so plainly after a reopen. See journalForStorage.
    forward: { verb: change.verb, args: change.args ?? {} },
    at,
    reverted: false,
  };
}

/** Append every applied change of a changeset, in true execution order (oldest first). */
export function appendToJournal(journal, changeset, { turnIndex = 0, applied = null } = {}) {
  const list = Array.isArray(applied)
    ? applied.filter((c) => c.state === "applied" && !c.journaled)
    : changeset.changes
        .filter((c) => c.state === "applied" && !c.journaled)
        .sort((a, b) => (a.appliedSeq ?? Infinity) - (b.appliedSeq ?? Infinity));
  const entries = list.map((change) => {
    change.journaled = true;
    return journalEntry(change, { setId: changeset.id, turnIndex });
  });
  return [...journal, ...entries];
}

/**
 * Which changes a request would reverse.
 *
 * @param {{journal: Array, kind: "one"|"after"|"all", changeId?: string}} opts
 * @returns {{ok: boolean, entries: Array, inverseChanges: Array, blocked: Array, reason: string}}
 */
export function planUndo({ journal = [], kind = "all", changeId = null } = {}) {
  const live = journal.filter((entry) => !entry.reverted);
  if (!live.length) {
    return { ok: false, entries: [], inverseChanges: [], blocked: [], reason: "Nothing has been applied in this session." };
  }

  let target;
  if (kind === "all") {
    target = live;
  } else {
    const index = live.findIndex((entry) => entry.changeId === changeId);
    if (index === -1) {
      return { ok: false, entries: [], inverseChanges: [], blocked: [], reason: "That change is no longer in the journal." };
    }
    target = kind === "one" ? [live[index]] : live.slice(index + 1);
  }

  if (!target.length) {
    return { ok: false, entries: [], inverseChanges: [], blocked: [], reason: "Nothing was applied after that change." };
  }

  const blocked = target.filter((entry) => !entry.inverse).map((entry) => ({
    changeId: entry.changeId,
    verb: entry.verb,
    preview: entry.preview,
    risk: entry.risk,
    tracked: Boolean(entry.tracked),
  }));
  if (blocked.length) {
    const names = blocked.map((b) => b.preview || b.verb).slice(0, 3).join("; ");
    const allTracked = blocked.every((b) => b.tracked);
    const reason = allTracked
      ? `${blocked.length} change${blocked.length === 1 ? "" : "s"} ${blocked.length === 1 ? "was" : "were"} recorded with Track Changes (${names}). Reject ${blocked.length === 1 ? "the revision" : "those revisions"} in Word's Review tab or ask the assistant to reject ${blocked.length === 1 ? "it" : "them"}.`
      : `${blocked.length} change${blocked.length === 1 ? "" : "s"} cannot be undone (${names}). Ask the assistant to redo the rest, or use the app's own undo.`;
    return {
      ok: false,
      entries: [],
      considered: target,
      inverseChanges: [],
      blocked,
      reason,
    };
  }

  // Newest first: a later change may depend on an earlier one.
  const ordered = [...target].reverse();
  const inverseChanges = ordered.map((entry) => ({
    id: `undo_${entry.changeId}`,
    verb: entry.inverse.verb,
    args: entry.inverse.args ?? {},
    risk: VERBS[entry.inverse.verb]?.risk ?? "overwrite",
    reversible: false,
    preview: `Undo: ${entry.preview}`,
    undoOf: entry.changeId,
    state: "approved",
  }));

  return {
    ok: true,
    entries: ordered,
    inverseChanges,
    blocked: [],
    reason: `Undo ${ordered.length} change${ordered.length === 1 ? "" : "s"}?`,
  };
}

/**
 * Which reverted changes a redo would re-apply.
 *
 * The mirror of planUndo: redo runs **oldest-first**, because a change may depend on
 * one applied before it. A change whose forward operation was not kept (it came from
 * a stored session, which never carries grids) cannot be redone, and says so.
 *
 * @param {{journal: Array, kind: "one"|"all", changeId?: string}} opts
 */
export function planRedo({ journal = [], kind = "one", changeId = null } = {}) {
  const reverted = journal.filter((entry) => entry.reverted);
  if (!reverted.length) {
    return { ok: false, entries: [], changes: [], blocked: [], reason: "Nothing has been undone in this session." };
  }

  let target;
  if (kind === "all") {
    target = reverted;
  } else {
    const index = reverted.findIndex((entry) => entry.changeId === changeId);
    if (index === -1) {
      return { ok: false, entries: [], changes: [], blocked: [], reason: "That change is not in the undone list." };
    }
    target = [reverted[index]];
  }

  const blocked = target
    .filter((entry) => !entry.forward || !entry.forward.verb)
    .map((entry) => ({ changeId: entry.changeId, verb: entry.verb, preview: entry.preview }));
  if (blocked.length) {
    return {
      ok: false,
      entries: [],
      considered: target,
      changes: [],
      blocked,
      reason: `${blocked.length} change${blocked.length === 1 ? "" : "s"} cannot be redone after reopening the file — ask the assistant to repeat it.`,
    };
  }

  const ordered = [...target].sort((a, b) => (a.at < b.at ? -1 : a.at > b.at ? 1 : 0));
  const changes = ordered.map((entry) => ({
    id: `redo_${entry.changeId}`,
    verb: entry.forward.verb,
    args: entry.forward.args ?? {},
    risk: VERBS[entry.forward.verb]?.risk ?? "overwrite",
    reversible: Boolean(VERBS[entry.forward.verb]?.reversible),
    preview: entry.preview,
    redoOf: entry.changeId,
    state: "approved",
  }));

  return {
    ok: true,
    entries: ordered,
    changes,
    blocked: [],
    reason: `Redo ${ordered.length} change${ordered.length === 1 ? "" : "s"}?`,
  };
}

/** Put redone entries back in the live set, refreshing inverses from newly applied changes when provided. */
export function markRedone(journal, entries, appliedChanges = null) {
  const ids = new Set(entries.map((entry) => entry.changeId));
  const refreshed = new Map();
  for (const c of appliedChanges ?? []) {
    const origId = c.redoOf ?? String(c.id ?? "").replace(/^redo_/, "");
    if (origId && c.inverse !== undefined) refreshed.set(origId, c.inverse);
  }
  return journal.map((entry) => {
    if (!ids.has(entry.changeId)) return entry;
    return {
      ...entry,
      reverted: false,
      revertedAt: null,
      ...(refreshed.has(entry.changeId) ? { inverse: refreshed.get(entry.changeId) } : {}),
    };
  });
}

/** Mark the planned entries reverted once their inverses have been applied. */
export function markReverted(journal, entries) {
  const ids = new Set(entries.map((entry) => entry.changeId));
  return journal.map((entry) => (ids.has(entry.changeId) ? { ...entry, reverted: true, revertedAt: new Date().toISOString() } : entry));
}

/** What the pane shows above the buttons. */
export function describeUndo(plan) {
  if (!plan.ok) return plan.reason;
  const first = plan.entries.at(-1);
  const last = plan.entries[0];
  if (plan.entries.length === 1) return `Undo “${first.preview}”?`;
  return `Undo ${plan.entries.length} changes, from “${last.preview}” back to “${first.preview}”?`;
}

/** The journal as the session stores it: small, and never the before/after grids. */
export function journalForStorage(journal, max = 40) {
  return journal.slice(-max).map((entry) => ({
    changeId: entry.changeId,
    setId: entry.setId ?? null,
    turnIndex: entry.turnIndex ?? 0,
    verb: entry.verb,
    preview: entry.preview,
    why: entry.why ?? "",
    risk: entry.risk,
    tracked: Boolean(entry.tracked),
    inverse: entry.inverse,
    at: entry.at,
    reverted: Boolean(entry.reverted),
    // `forward` is deliberately absent: it holds cell grids. A restored journal can
    // therefore undo but not redo, and planRedo says so instead of guessing.
  }));
}
