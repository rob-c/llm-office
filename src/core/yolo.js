// YOLO is the mode that auto-applies everything, so it must expire (docs/12 §3.1).
//
// Auto-apply mode expires automatically, narrowed to a UI that shows a countdown:
//   · 30 minutes of *inactivity*, re-armed by each turn that applies something;
//   · the session ending (a new session starts in review);
//   · the document changing underneath it.
//
// All timestamps are passed in, so the behaviour is testable without waiting.

export const YOLO_TTL_MS = 30 * 60 * 1000;
export const YOLO_WARN_MS = 60 * 1000;

/**
 * Arm the timer. Called when yolo is chosen and after each turn that applied something.
 *
 * "The document changing underneath it" is not judged here: the pane's own writes move
 * the adapter's version too, so a version number cannot tell an outside edit from ours.
 * The pane knows an outside edit from the document's fingerprint (core/document-state.js)
 * and ends yolo itself, with endedBecause() for the wording.
 */
export function armYolo({ now = Date.now(), ttlMs = YOLO_TTL_MS } = {}) {
  return { expiresAt: now + ttlMs, documentVersion: null, ttlMs };
}

/** The notice for a yolo that was ended from outside the clock. */
export const endedBecause = (reason) => `Auto mode ended (${reason}) — back to review mode.`;

/**
 * @param {{armed: {expiresAt: number, documentVersion?: number}|null, now: number, documentVersion?: number, ttlMs?: number}} opts
 * @returns {{active: boolean, expired: boolean, remainingMs: number, warn: boolean, reason: string}}
 */
export function yoloState({ armed = null, now = Date.now(), documentVersion = null, ttlMs = YOLO_TTL_MS } = {}) {
  if (!armed) {
    return { active: false, expired: false, remainingMs: 0, warn: false, reason: "not armed" };
  }
  if (armed.documentVersion != null && documentVersion != null && armed.documentVersion !== documentVersion) {
    return { active: false, expired: true, remainingMs: 0, warn: false, reason: "the document changed" };
  }
  const effectiveTtl = armed.ttlMs ?? ttlMs;
  const remainingMs = Math.max(0, armed.expiresAt - now);
  if (remainingMs === 0) {
    return { active: false, expired: true, remainingMs: 0, warn: false, reason: `no activity for ${Math.round(effectiveTtl / 60000)} minutes` };
  }
  return { active: true, expired: false, remainingMs, warn: remainingMs <= YOLO_WARN_MS, reason: "armed" };
}

/** "27:14" for the mode pill. */
export function formatRemaining(ms) {
  const safeMs = Number.isFinite(ms) ? ms : 0;
  const total = Math.max(0, Math.ceil(safeMs / 1000));
  const m = Math.floor(total / 60);
  const s = total % 60;
  return `${m}:${String(s).padStart(2, "0")}`;
}

/**
 * What to do on a tick. Returning the *reason* is what lets the pane say why yolo
 * turned itself off — a silent downgrade looks like a bug.
 */
export function tickYolo({ armed, now = Date.now(), documentVersion = null } = {}) {
  const state = yoloState({ armed, now, documentVersion });
  if (state.expired) {
    return { mode: "review", drop: true, notice: `Auto mode ended (${state.reason}) — back to review mode.`, remainingMs: 0 };
  }
  if (!state.active) return { mode: null, drop: false, notice: null, remainingMs: 0 };
  return { mode: "yolo", drop: false, notice: state.warn ? "Auto mode ends in under a minute." : null, remainingMs: state.remainingMs };
}
