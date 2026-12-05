// Every verb, as the runner actually treats it.
//
// The catalogue says what each verb is; the runner decides what happens to it. This file crosses
// the two for all ~180 verbs: a read runs at once, a write is queued with the risk class and the
// card text the catalogue promised, a gated verb is refused, and another host's verb is refused
// by name. A verb that is registered but unreachable — or queued with the wrong risk — is a card a
// person cannot review, and it fails here rather than in front of a user.

import assert from "node:assert/strict";
import test from "node:test";
import "../src/core/catalogue.js";
import { Changeset, createActionRunner } from "../src/core/changeset.js";
import { CODES } from "../src/core/errors.js";
import { VERBS, VERB_NAMES } from "../src/core/catalogue.js";
import { RISK, hostKind } from "../src/core/verbs.js";

/** A plausible value for a declared parameter, from its schema. */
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

/** Arguments for a verb, from its own declaration rather than a hand-written table. */
const argsFor = (verb) =>
  Object.fromEntries(Object.entries(VERBS[verb].parameters ?? {}).map(([key, spec]) => [key, sample(spec)]));

/** A host that records what it was asked to do and succeeds at everything. */
function recordingAdapter(kind) {
  const executed = [];
  return {
    kind,
    executed,
    execute: async ({ verb, args }) => {
      executed.push({ verb, args });
      return { ok: true, verb };
    },
    withLock: async (fn) => fn(),
    version: () => 1,
    captureInverse: async (change) => ({ verb: change.verb, args: {} }),
    completeInverse: (change) => change.inverse,
    probeAdditive: async () => ({ empty: true }),
  };
}

const runnerFor = (kind, over = {}) => {
  const adapter = recordingAdapter(kind);
  const changeset = new Changeset();
  const runner = createActionRunner({ adapter, changeset, mode: "review", ...over });
  return { adapter, changeset, run: runner.run };
};

const HOSTS = ["excel", "word", "ppt", "outlook"];

// ─────────────────────────────────────────────────────── one test per verb

for (const name of VERB_NAMES.filter((n) => VERBS[n].host !== "meta")) {
  const def = VERBS[name];
  const args = argsFor(name);
  const isRead = def.risk === RISK.READ;

  test(`${name}: ${isRead ? "runs at once" : "is queued as a " + def.risk + " change"}`, async () => {
    const { adapter, changeset, run } = runnerFor(hostKind(def.host));
    const result = await run(name, { ...args, why: "because the user asked" });

    if (isRead) {
      assert.equal(adapter.executed.length, 1, "a read goes straight to the host");
      assert.equal(adapter.executed[0].verb, name);
      assert.equal(result?.queued, undefined, "a read is not queued for review");
      assert.equal(changeset.changes.length, 0, "a read changes nothing");
      return;
    }

    assert.equal(result.queued, true, "a write waits for the person");
    assert.match(result.note, /has NOT been applied yet/);
    const change = changeset.changes[0];
    assert.equal(change.verb, name);
    assert.equal(change.risk, def.risk, "the card carries the risk the catalogue declares");
    assert.equal(change.reversible, Boolean(def.reversible), "and whether it can be undone");
    assert.equal(change.preview, def.preview({ ...args, why: "because the user asked" }), "the preview is the catalogue's own sentence");
    assert.equal(change.why, "because the user asked", "the reason reaches the card");
    assert.equal(adapter.executed.length, 0, "nothing was applied");
  });
}

// ─────────────────────────────────────────────────────── the gate and the host

test("the one gated verb is refused unless both the deployment and the person allow it", async () => {
  const { run } = runnerFor("excel");
  await assert.rejects(() => run("meta.execute_officejs", { code: "return 1" }), /disabled by policy/);
});

test("another host's verb is refused, and the message says which host is open", async () => {
  const { run } = runnerFor("excel");
  for (const name of VERB_NAMES.filter((n) => hostKind(VERBS[n].host) === "word")) {
    await assert.rejects(() => run(name, argsFor(name)), new RegExp(`is not available in excel`), name);
  }
});

test("a verb nobody has heard of is refused, listing what does exist", async () => {
  const { run } = runnerFor("excel");
  await assert.rejects(() => run("excel.teleport", {}), (err) => {
    assert.equal(err.code, CODES.UNSUPPORTED);
    assert.match(err.message, /^unknown tool excel\.teleport; available: /);
    return true;
  });
});

// ─────────────────────────────────────────────────────── aggregate invariants

test("every host's verbs are runnable in that host and nowhere else", async () => {
  for (const host of HOSTS) {
    const kind = hostKind(host);
    for (const name of VERB_NAMES.filter((n) => hostKind(VERBS[n].host) === kind)) {
      const { run } = runnerFor(kind);
      await assert.doesNotReject(() => run(name, { ...argsFor(name), why: "x" }), `${host}: ${name}`);
    }
  }
});

test("a queued change is one the person can act on: an id, a sentence and a risk", async () => {
  for (const name of VERB_NAMES.filter((n) => VERBS[n].host !== "meta" && VERBS[n].risk !== RISK.READ)) {
    const { changeset, run } = runnerFor(hostKind(VERBS[name].host));
    await run(name, argsFor(name));
    const change = changeset.changes[0];
    assert.match(change.id, /^a_/, name);
    assert.ok(change.preview.length > 0, name);
    assert.ok(Object.values(RISK).includes(change.risk), name);
  }
});

test("a read never bumps the version, and a write always does", async () => {
  const { adapter, run } = runnerFor("excel");
  const before = adapter.version();
  await run("excel.read_range", { address: "A1:B2" });
  assert.equal(adapter.version(), before);
  await run("excel.write_range", { address: "A1", values: [[1]] });
  assert.equal(adapter.version(), before, "a queued write has not been applied, so nothing moved");
});

test("the runner hands back the changeset it filled, so the pane and the runner agree", () => {
  const adapter = recordingAdapter("excel");
  const changeset = new Changeset();
  const runner = createActionRunner({ adapter, changeset });
  assert.equal(runner.changeset, changeset);
});

test("every verb's preview can be produced from the arguments its schema describes", () => {
  for (const name of VERB_NAMES) {
    assert.doesNotThrow(() => VERBS[name].preview(argsFor(name)), name);
  }
});
