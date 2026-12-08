// One document, three views — and the rule that keeps them the same.
//
// Office owns the truth. The plugin holds a *fingerprint* of what it last saw; the
// model holds a snapshot taken at the top of a turn. Ambiguity appears the moment those
// drift, so this module makes drift detectable and describable:
//
//   · `fingerprintOf(facts)` — a cheap, stable hash of the few things that change when
//     a document changes (sheets and their used ranges, paragraph count, slide titles)
//   · `documentState.sync()` — compares the fingerprints and says whether the document
//     moved *underneath* us (an external edit, another pane, the user typing)
//   · `describeDelta()` — the sentence the model is given, because a model acting on a
//     stale picture is the actual failure this prevents
//
// Nothing here touches Office.js: the adapter supplies the facts.

/** FNV-1a over a canonical string. Stable across runs, cheap over a few hundred bytes. */
export function hashText(text) {
  let h = 0x811c9dc5;
  const s = String(text ?? "");
  for (let i = 0; i < s.length; i++) {
    h ^= s.charCodeAt(i);
    h = Math.imul(h, 0x01000193) >>> 0;
  }
  return h.toString(16).padStart(8, "0");
}

/**
 * A fingerprint of the document's shape. Deliberately coarse: it changes when a sheet
 * is added, renamed or its used range grows, and it does *not* change when a cell value
 * changes inside the used range — a per-cell hash would cost a full read every turn.
 * Values are covered by the model's own reads and by the changeset's preflight.
 */
export function fingerprintOf(facts = {}) {
  const parts = [];
  const sheets = facts.sheetShapes ?? facts.sheets;
  if (Array.isArray(sheets)) {
    for (const sheet of sheets) parts.push(`s:${sheet.name ?? sheet}:${sheet.used ?? ""}`);
  }
  if (typeof facts.paragraphs === "number") parts.push(`p:${facts.paragraphs}`);
  if (typeof facts.slides === "number") parts.push(`l:${facts.slides}`);
  if (Array.isArray(facts.slideTitles)) parts.push(`t:${facts.slideTitles.join("|")}`);
  if (typeof facts.words === "number") parts.push(`w:${facts.words}`);
  return hashText(parts.join("\n"));
}

/** Human sentence for the model: what changed while it was not looking. */
export function describeDelta(before = {}, after = {}) {
  const lines = [];

  const beforeSheets = new Map((before.sheetShapes ?? before.sheets ?? []).map((s) => [s.name ?? s, s.used ?? ""]));
  const afterSheets = new Map((after.sheetShapes ?? after.sheets ?? []).map((s) => [s.name ?? s, s.used ?? ""]));

  for (const [name, used] of afterSheets) {
    if (!beforeSheets.has(name)) lines.push(`sheet “${name}” was created`);
    else if (beforeSheets.get(name) !== used) lines.push(`sheet “${name}” used range moved from ${beforeSheets.get(name) || "empty"} to ${used || "empty"}`);
  }
  for (const name of beforeSheets.keys()) {
    if (!afterSheets.has(name)) lines.push(`sheet “${name}” is gone`);
  }
  const beforeOrder = [...beforeSheets.keys()].filter((name) => afterSheets.has(name));
  const afterOrder = [...afterSheets.keys()].filter((name) => beforeSheets.has(name));
  if (beforeOrder.length > 1 && beforeOrder.some((name, i) => afterOrder[i] !== name)) {
    lines.push("sheets were reordered");
  }

  if (typeof before.paragraphs === "number" && typeof after.paragraphs === "number" && before.paragraphs !== after.paragraphs) {
    lines.push(`the document went from ${before.paragraphs} to ${after.paragraphs} paragraphs`);
  }
  if (typeof before.words === "number" && typeof after.words === "number" && before.words !== after.words) {
    lines.push(`the document went from ${before.words} to ${after.words} words`);
  }
  if (typeof before.slides === "number" && typeof after.slides === "number" && before.slides !== after.slides) {
    lines.push(`the deck went from ${before.slides} to ${after.slides} slides`);
  }
  if (Array.isArray(before.slideTitles) && Array.isArray(after.slideTitles) && before.slideTitles.length === after.slideTitles.length) {
    const changed = after.slideTitles.filter((title, i) => before.slideTitles[i] !== title);
    if (changed.length) lines.push(`${changed.length} slide title${changed.length === 1 ? "" : "s"} changed`);
  }

  return lines.length ? lines.join("; ") : "the document changed in a way the fingerprint detects but cannot describe";
}

/**
 * The plugin's view of the document, kept honest by comparing fingerprints.
 *
 * @param {{adapter: object, now?: () => number}} opts
 */
export function createDocumentState({ adapter, now = () => Date.now() } = {}) {
  let facts = null;
  let fingerprint = null;
  let version = adapter?.version?.() ?? 1;
  let observedAt = null;

  /** Read the document's shape and compare it with what we last saw. */
  async function sync() {
    const next = (await adapter?.facts?.()) ?? {};
    const nextPrint = fingerprintOf(next);
    const changed = fingerprint !== null && nextPrint !== fingerprint;
    const external = changed && (adapter?.version?.() ?? version) === version;
    // `changed` is only true once a picture exists, so `facts` is non-null here.
    const delta = changed ? describeDelta(facts, next) : "";

    if (external) {
      // The document moved without us: our version counter is behind reality.
      adapter?.bumpVersion?.();
    }
    facts = next;
    fingerprint = nextPrint;
    version = adapter?.version?.() ?? version;
    observedAt = now();
    return { changed, external, delta, fingerprint: nextPrint, version, facts: next };
  }

  /**
   * Record that a change was ours. Deliberately does **not** touch `version`: the
   * comparison in `sync()` is "has the adapter's counter moved since the picture I am
   * holding?", and the adapter bumps on apply, so recording the new version here would
   * make our own write indistinguishable from an external one. Pane code calls
   * `sync()` after applying, which updates the picture properly.
   */
  function markApplied() {
    observedAt = now();
  }

  return {
    sync,
    markApplied,
    get facts() {
      return facts;
    },
    get fingerprint() {
      return fingerprint;
    },
    get version() {
      return version;
    },
    get observedAt() {
      return observedAt;
    },
    /** True when we have no picture at all — the first turn. */
    get unknown() {
      return fingerprint === null;
    },
  };
}

/**
 * The note the model is given when the document moved without it. Kept as its own
 * message so it is visible in the transcript, not buried in the system prompt.
 */
export function externalChangeNote(delta) {
  return {
    role: "system",
    content: `DOCUMENT CHANGED since you last looked: ${delta}. Re-read before relying on anything you saw earlier; your previous snapshot is out of date.`,
  };
}

/**
 * The note written when the user interrupts. The model must know that its plan was
 * stopped part-way, or the next turn will assume the document matches its intention.
 */
export function interruptionNote({ applied = 0, queued = 0, pending = 0, stage = "unknown" } = {}) {
  const parts = [`The user interrupted you at the ${stage} stage.`];
  if (applied) parts.push(`${applied} change${applied === 1 ? "" : "s"} had already been applied.`);
  if (queued) parts.push(`${queued} change${queued === 1 ? "" : "s"} were queued but not applied.`);
  if (pending) parts.push(`${pending} change${pending === 1 ? "" : "s"} were still being prepared.`);
  parts.push("Do not assume your previous plan completed; check the document before continuing.");
  return { role: "system", content: parts.join(" ") };
}
