// Rewinding a conversation and the document together (docs/12 §7).
//
// A restore point records the turn it belongs to and the ids of the changes applied
// up to that moment. Restoring means: truncate the transcript, then invert every
// change applied *after* the point — in reverse order — and tell the user exactly
// which ones cannot be undone rather than pretending the rewind was complete.

let restoreSeq = 0;

/**
 * @param {{messages: Array, restorePoint: object, applied: Array, currentVersion?: number}} opts
 *   restorePoint: {id, turnIndex, messageCount, changeIds[], documentVersion}
 *   applied:      applied changes, oldest first, each {id, verb, preview, inverse, risk}
 * @returns {{messages, undo: object[], irreversible: object[], stale: boolean}}
 */
export function planRestore({ messages = [], restorePoint, applied = [], currentVersion = null } = {}) {
  if (!restorePoint) throw new Error("planRestore needs a restore point");
  const keep = new Set(restorePoint.changeIds ?? []);
  const after = applied.filter((c) => !keep.has(c.id));

  const undo = [];
  const irreversible = [];
  let hitBarrier = false;
  for (const change of [...after].reverse()) {
    if (!hitBarrier && change.inverse) {
      undo.push(change.inverse);
    } else {
      hitBarrier = true;
      irreversible.push({ id: change.id, verb: change.verb, preview: change.preview, risk: change.risk });
    }
  }

  const stale = Boolean(
    restorePoint.documentVersion != null &&
      currentVersion != null &&
      restorePoint.documentVersion !== currentVersion,
  );

  return {
    messages: messages.slice(0, restorePoint.messageCount ?? messages.length),
    undo,
    irreversible,
    stale,
  };
}

/** A restore point for the conversation as it stands now. */
export function makeRestorePoint({ id, turnIndex = 0, messages = [], applied = [], documentVersion = 0 }) {
  return {
    id: id ?? `rp_${Date.now().toString(36)}_${(++restoreSeq).toString(36)}`,
    at: new Date().toISOString(),
    turnIndex,
    messageCount: messages.length,
    changeIds: applied.map((c) => c.id),
    documentVersion,
  };
}

/**
 * The sentence the UI shows before a rewind. Never say "undo everything" without
 * naming what it cannot undo.
 */
export function describeRestore(plan) {
  const parts = [];
  if (plan.undo.length) parts.push(`undo ${plan.undo.length} change${plan.undo.length === 1 ? "" : "s"}`);
  if (plan.irreversible.length) {
    const names = plan.irreversible.map((c) => c.preview ?? c.verb).slice(0, 3).join("; ");
    parts.push(`leave ${plan.irreversible.length} that cannot be undone (${names})`);
  }
  if (!parts.length) return "Nothing has been applied since this point.";
  const base = `This will ${parts.join(" and ")}.`;
  return plan.stale ? `${base} The document has changed since; the diff will be recomputed.` : base;
}
