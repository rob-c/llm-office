// Every mutating verb, in the two modes that apply without asking.
//
// `test/verb-contract.test.mjs` proves each verb is *queued* correctly in review mode. This file
// proves the other half: in yolo the change really runs, and in append it runs only when it adds
// something. Those are the two paths where a bug changes a document without a person reading a card
// first, so each verb is checked individually rather than by risk class alone.

import assert from "node:assert/strict";
import test from "node:test";
import "../src/core/catalogue.js";
import { Changeset, createActionRunner } from "../src/core/changeset.js";
import { VERBS, VERB_NAMES } from "../src/core/catalogue.js";
import { RISK, hostKind } from "../src/core/verbs.js";

/** Plausible arguments for a verb, from its own schema. */
function sample(spec) {
  if (!spec) return "Sheet1";
  if (spec.enum) return spec.enum[0];
  switch (spec.type) {
    case "integer":
    case "number":
      return 1;
    case "boolean":
      return true;
    case "array":
      return [["a", 1]];
    case "object":
      return {};
    default:
      return "Sheet1";
  }
}
const argsFor = (verb) =>
  Object.fromEntries(Object.entries(VERBS[verb].parameters ?? {}).map(([key, spec]) => [key, sample(spec)]));

/** A host that records the calls it receives, and can say whether cells look occupied. */
function host(kind, { probe = { empty: true } } = {}) {
  const executed = [];
  let version = 1;
  return {
    kind,
    executed,
    version: () => version,
    withLock: async (fn) => fn(),
    probeAdditive: async () => probe,
    captureInverse: async (change) => (change.reversible ? { verb: change.verb, args: {} } : null),
    completeInverse: (change) => change.inverse,
    execute: async ({ verb, args }) => {
      executed.push(verb);
      if (VERBS[verb]?.risk !== "read") version += 1;
      return { ok: true };
    },
  };
}

const run = (mode, verb, options) => {
  const adapter = host(hostKind(VERBS[verb].host), options);
  const changeset = new Changeset();
  const runner = createActionRunner({ adapter, changeset, mode });
  return { adapter, changeset, result: runner.run(verb, { ...argsFor(verb), why: "because" }) };
};

const MUTATING = VERB_NAMES.filter((name) => VERBS[name].host !== "meta" && VERBS[name].risk !== RISK.READ);

// ─────────────────────────────────────────────────────── yolo: it applies unless it destroys

for (const name of MUTATING) {
  const survives = VERBS[name].risk !== RISK.DESTRUCTIVE;
  test(`yolo: ${name} ${survives ? "is applied" : "still asks, because it destroys"}`, async () => {
    const { adapter, changeset, result } = run("yolo", name);
    const done = await result;
    if (survives) {
      assert.equal(done.applied, true, "yolo applies it");
      assert.deepEqual(adapter.executed, [name], "and it reached the document exactly once");
      assert.equal(changeset.applied.length, 1, "it stays in the changeset so it can be undone");
      assert.equal(changeset.pending.length, 0);
    } else {
      assert.equal(done.queued, true, "an irreversible loss is never automatic");
      assert.deepEqual(adapter.executed, [], "nothing was written");
      assert.equal(changeset.pending.length, 1);
    }
  });
}

// ─────────────────────────────────────────────────────── append: it adds, and asks about replacing

for (const name of MUTATING) {
  const additive = VERBS[name].risk === RISK.ADDITIVE;
  test(`append: ${name} ${additive ? "is applied, because it adds" : "is queued, because it replaces or removes"}`, async () => {
    const { adapter, changeset, result } = run("append", name);
    const done = await result;
    if (additive) {
      assert.equal(done.applied, true);
      assert.deepEqual(adapter.executed, [name]);
    } else {
      assert.equal(done.queued, true);
      assert.deepEqual(adapter.executed, []);
      assert.equal(changeset.pending.length, 1);
    }
  });
}

// ─────────────────────────────────────────────────────── an additive verb that lands on content

test("an additive verb aimed at occupied cells is queued in append mode, not applied", async () => {
  const additive = MUTATING.filter((name) => VERBS[name].risk === RISK.ADDITIVE);
  assert.ok(additive.length > 0, "there are additive verbs to check");
  for (const name of additive) {
    const { adapter, result } = run("append", name, { probe: { empty: false } });
    const done = await result;
    assert.equal(done.queued, true, name);
    assert.equal(done.risk, RISK.OVERWRITE, `${name} became an overwrite`);
    assert.deepEqual(adapter.executed, [], name);
  }
});

// ─────────────────────────────────────────────────────── the same verbs never bypass the fence

test("an applied change still carries its preview and its reason, so the transcript can show it", async () => {
  for (const name of MUTATING.filter((n) => VERBS[n].risk !== RISK.DESTRUCTIVE)) {
    const { changeset, result } = run("yolo", name);
    await result;
    const change = changeset.applied[0];
    assert.ok(change, name);
    assert.equal(change.preview, VERBS[name].preview({ ...argsFor(name), why: "because" }), name);
    assert.equal(change.why, "because", name);
    assert.equal(change.state, "applied", name);
  }
});

test("a queued destructive change in yolo keeps its inverse for the undo journal", async () => {
  for (const name of MUTATING.filter((n) => VERBS[n].risk === RISK.DESTRUCTIVE)) {
    const { changeset, result } = run("yolo", name);
    await result;
    assert.equal(changeset.pending[0].risk, RISK.DESTRUCTIVE, name);
    assert.equal(changeset.pending[0].reversible, Boolean(VERBS[name].reversible), name);
  }
});
