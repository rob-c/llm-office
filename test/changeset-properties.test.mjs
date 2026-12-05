// The changeset, under generated input.
//
// A changeset is the unit of work: what was proposed, what the person approved, what ran, what the
// audit trail keeps. Three properties have to survive any batch a model produces — the order is a
// permutation of what was approved (never a drop, never a duplicate), the books balance after
// applying (every change is applied, failed or skipped, exactly once), and nothing written into the
// audit log is document content.

import assert from "node:assert/strict";
import test from "node:test";
import "../src/core/catalogue.js";
import {
  Changeset,
  MAX_PENDING_CHANGES,
  applyChangeset,
  previewForModel,
  safeArgs,
} from "../src/core/changeset.js";
import { presentChanges } from "../src/core/present.js";
import { VERBS, VERB_NAMES } from "../src/core/catalogue.js";
import { RISK } from "../src/core/verbs.js";

/** mulberry32: the same sequence every run. */
function seeded(seed) {
  let state = seed >>> 0;
  return () => {
    state = (state + 0x6d2b79f5) >>> 0;
    let t = state;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}
const random = seeded(0xc5e7ed);
const pick = (list) => list[Math.floor(random() * list.length)];
const between = (lo, hi) => lo + Math.floor(random() * (hi - lo + 1));
const repeat = (n, make) => Array.from({ length: n }, (_, i) => make(i));

/** A host verb of a given risk, or any mutating verb when the risk does not matter. */
const mutating = VERB_NAMES.filter((name) => VERBS[name].host !== "meta" && VERBS[name].risk !== RISK.READ);
const verbOfRisk = (risk) => mutating.find((name) => VERBS[name].risk === risk) ?? "excel.write_range";

/** A changeset of `count` changes, half of them approved. */
function changesetOf(count, { approveAll = false } = {}) {
  const set = new Changeset();
  const made = repeat(count, (i) =>
    set.add({
      verb: VERBS[mutating[i % mutating.length]] ? mutating[i % mutating.length] : "excel.write_range",
      args: { sheet: `Sheet${between(1, 3)}`, address: `A${i + 1}` },
      risk: pick([RISK.ADDITIVE, RISK.OVERWRITE, RISK.STRUCTURAL, RISK.DESTRUCTIVE]),
      preview: `change ${i}`,
    }),
  );
  if (approveAll) set.approveAll();
  else for (const change of made) if (random() < 0.5) set.approve(change.id);
  return { set, made };
}

const SETS = repeat(20, () => changesetOf(between(1, 9), { approveAll: random() < 0.5 }));

// ─────────────────────────────────────────────────────── the order is a permutation

for (const [index, { set }] of SETS.entries()) {
  test(`ordering #${index + 1} returns each approved change exactly once`, () => {
    const approved = set.approved.map((c) => c.id).sort();
    const ordered = set.ordered().map((c) => c.id).sort();
    assert.deepEqual(ordered, approved);
  });
}

for (const [index, { set }] of SETS.entries()) {
  test(`ordering #${index + 1} never puts a change in front of one it depends on`, () => {
    const order = set.ordered();
    const position = new Map(order.map((c, i) => [c.id, i]));
    for (const change of order) {
      for (const dep of change.dependsOn ?? []) {
        if (position.has(dep)) assert.ok(position.get(dep) < position.get(change.id), `${change.id} ran before ${dep}`);
      }
    }
  });
}

for (const [index, { set }] of SETS.entries()) {
  test(`ordering #${index + 1} keeps a deletion after the writes to the same cells`, () => {
    const order = set.ordered();
    const anchorOf = (c) => `${c.args?.sheet ?? ""}!${c.args?.address ?? ""}`;
    for (let i = 0; i < order.length; i += 1) {
      for (let j = i + 1; j < order.length; j += 1) {
        if (anchorOf(order[i]) !== anchorOf(order[j])) continue;
        if (order[j].risk === RISK.DESTRUCTIVE) continue;
        assert.notEqual(order[i].risk, RISK.DESTRUCTIVE, `${order[i].id} (destructive) ran before ${order[j].id} on the same cells`);
      }
    }
  });
}

// ─────────────────────────────────────────────────────── the books balance

const FAILING = [null, "excel.write_range", "excel.add_sheet"];

for (const [index, { set }] of SETS.entries()) {
  test(`applying #${index + 1} accounts for every approved change exactly once`, async () => {
    const failingVerb = pick(FAILING);
    const adapter = {
      version: () => 1,
      withLock: async (fn) => fn(),
      captureInverse: async () => null,
      completeInverse: () => undefined,
      execute: async ({ verb }) => {
        if (verb === failingVerb) throw new Error("the host said no");
        return { ok: true };
      },
    };
    const approved = set.approved.length;
    const result = await applyChangeset(adapter, set);
    assert.equal(result.applied.length + result.failed.length + result.skipped.length, approved);
    const ids = [...result.applied, ...result.failed, ...result.skipped].map((c) => c.id);
    assert.equal(new Set(ids).size, ids.length, "a change was accounted for twice");
  });
}

for (const [index, { set }] of SETS.entries()) {
  test(`applying #${index + 1} leaves every change in a state the pane can draw`, async () => {
    const adapter = { version: () => 1, withLock: async (fn) => fn(), captureInverse: async () => null, execute: async () => ({}) };
    await applyChangeset(adapter, set);
    for (const change of set.changes) {
      assert.ok(["proposed", "approved", "applied", "failed", "skipped"].includes(change.state), change.state);
    }
  });
}

for (const [index, { set }] of SETS.slice(0, 10).entries()) {
  test(`applying #${index + 1} refuses a set built against another document version`, async () => {
    const stale = new Changeset({ documentVersion: 2 });
    stale.add({ verb: "excel.write_range", risk: RISK.ADDITIVE, args: {}, preview: "p" });
    stale.approveAll();
    const adapter = { version: () => 9, withLock: async (fn) => fn(), captureInverse: async () => null, execute: async () => ({}) };
    const result = await applyChangeset(adapter, stale);
    assert.equal(result.stale, true);
    assert.equal(result.applied.length, 0);
    void set;
  });
}

// ─────────────────────────────────────────────────────── what the audit trail keeps

const CONTENT_KEYS = ["values", "formulas", "cells", "code", "text", "paragraphs", "items", "bullets", "header", "footer", "notes", "base64", "ooxml", "xml", "replace", "query", "series", "categories", "per_section", "title"];
const ARG_TREES = repeat(30, () => {
  const args = { why: "because", sheet: pick(["Sales", "Q1 Sales"]), address: pick(["A1", "A1:B2"]) };
  for (const key of repeat(between(1, 4), () => pick(CONTENT_KEYS))) {
    args[key] = pick([[[1, 2], [3, 4]], "a paragraph of somebody's draft", ["one", "two"], { a: 1 }, "x".repeat(500)]);
  }
  return args;
});

for (const [index, args] of ARG_TREES.entries()) {
  test(`audit log #${index + 1} records that content was sent, never the content`, () => {
    const logged = safeArgs("excel.write_range", args);
    const text = JSON.stringify(logged);
    assert.equal(text.includes("a paragraph of somebody's draft"), false, text.slice(0, 120));
    assert.equal(text.length < 4000, true);
    assert.doesNotThrow(() => JSON.parse(text));
  });
}

for (const [index, args] of ARG_TREES.entries()) {
  test(`audit log #${index + 1} keeps the harmless arguments as they were`, () => {
    const logged = safeArgs("excel.write_range", args);
    assert.equal(logged.why, args.why);
    assert.equal(logged.sheet, args.sheet);
    assert.equal(logged.address, args.address);
  });
}

// ─────────────────────────────────────────────────────── what the model reads back

for (const [index, { set }] of SETS.entries()) {
  test(`the queue summary #${index + 1} counts what is really there`, () => {
    const summary = previewForModel(set);
    assert.equal(summary.count, set.changes.length);
    assert.equal(summary.pending, set.pending.length);
    assert.equal(summary.risks.length, set.changes.length);
    for (const risk of summary.risks) assert.ok(Object.values(RISK).includes(risk), risk);
  });
}

for (const [index, { set }] of SETS.entries()) {
  test(`every change #${index + 1} has a sentence a person can approve`, () => {
    for (const item of set.previewItems()) {
      assert.ok(item.title.length > 0, item.id);
      assert.ok(item.title.length <= 200, item.title);
    }
    assert.match(set.preview(), /^\d+\. /);
  });
}

// ─────────────────────────────────────────────────────── how the pane groups them

for (const [index, { set }] of SETS.entries()) {
  test(`presentation #${index + 1} shows every live change exactly once`, () => {
    const presented = presentChanges(set.changes);
    const live = set.changes.filter((c) => c.state !== "skipped");
    assert.equal(presented.count, live.length);
    if (presented.mode === "individual") assert.equal(presented.groups.length, live.length);
    if (presented.mode === "grouped") {
      const shown = presented.groups.flatMap((group) => group.changes).map((c) => c.id);
      assert.deepEqual([...shown].sort(), live.map((c) => c.id).sort());
    }
    if (presented.mode === "bulk") assert.equal(presented.groups.length, 0);
  });
}

test("a changeset never holds more than the queue allows before it stops the model", () => {
  const set = new Changeset();
  for (let i = 0; i < MAX_PENDING_CHANGES; i += 1) set.add({ verb: verbOfRisk(RISK.OVERWRITE), risk: RISK.OVERWRITE });
  assert.equal(set.pending.length, MAX_PENDING_CHANGES);
});
