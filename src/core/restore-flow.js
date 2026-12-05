// Restoring the conversation *and* the document to an earlier point (docs/12 §7).
//
// The pane records a restore point whenever a changeset is applied. Restoring means:
// invert every change applied since then, newest first, truncate the transcript to that
// turn, and tell the user exactly what could not be rewound.
//
// This module is the flow, not the decision: `planRestore` decides, this applies.

import { planRestore, describeRestore } from "./restore.js";
import { Changeset, applyChangeset } from "./changeset.js";

/**
 * @param {object} opts
 * @param {object} opts.adapter
 * @param {Array}  opts.journal      applied entries, oldest first (core/undo.js shape)
 * @param {Array}  opts.messages     the transcript
 * @param {object} opts.point        the restore point to go back to
 * @param {boolean} [opts.externalChange]  did the document move *outside* our own history?
 * @returns {Promise<{ok: boolean, message: string, applied?: number, irreversible?: number, messages?: Array}>}
 */
export async function restoreToPoint({ adapter, journal = [], messages = [], point, externalChange = false } = {}) {
  if (!adapter) throw new Error("restoreToPoint needs an adapter");
  // `planRestore` speaks in change ids; the journal stores them as `changeId`.
  const appliedEntries = journal
    .filter((entry) => !entry.reverted)
    .map((entry) => ({
      id: entry.changeId,
      verb: entry.verb,
      preview: entry.preview,
      risk: entry.risk,
      inverse: entry.inverse ? { ...entry.inverse, id: entry.changeId } : null,
    }));
  const plan = planRestore({ messages, restorePoint: point, applied: appliedEntries, currentVersion: adapter.version?.() ?? null });

  // A version difference alone is *not* a reason to refuse: our own later turns move it
  // too, and the journal is exactly the record of those. Only a change that did not come
  // from us makes the inverses unsafe.
  if (plan.stale && externalChange) {
    return {
      ok: false,
      message: `the document changed outside this session since that point (${plan.undo.length} change(s) would have been rewound); nothing was touched — ask again so the inverses can be re-planned`,
    };
  }
  if (!plan.undo.length && plan.irreversible.length) {
    return {
      ok: false,
      message: `Nothing can be rewound: ${plan.irreversible.length} change(s) since that point cannot be undone.`,
      irreversible: plan.irreversible.length,
    };
  }
  if (!plan.undo.length) {
    return { ok: true, applied: 0, irreversible: 0, revertedIds: [], messages: plan.messages, message: "Already at that point." };
  }

  const undo = new Changeset({ documentVersion: adapter.version?.() ?? 0 });
  for (const change of plan.undo) undo.add({ ...change, state: "approved" });
  undo.approveAll();
  const result = await applyChangeset(adapter, undo, { preserveOrder: true });

  const failed = result.failed.length;
  const applied = result.applied.length;
  const irreversible = plan.irreversible.length;
  const revertedIds = plan.undo.slice(0, applied).map((c) => c.id).filter(Boolean);
  const message = failed
    ? `Rewound ${applied} change(s); ${failed} could not be reversed.`
    : `Rewound ${applied} change(s)${irreversible ? `; ${irreversible} could not be undone` : ""}.`;

  return { ok: failed === 0, applied, irreversible, failed, revertedIds, messages: plan.messages, message };
}
