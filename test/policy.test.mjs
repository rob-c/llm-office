// The policy engine: what happens to one action, given its risk class and the mode.
//
// docs/12-changeset-modes-and-policy.md is the specification; this file is the part of
// it a machine can check. The invariants named at the top of core/policy.js are each a
// test here, because each one is a promise the product makes to somebody who is about to
// let a model touch their document.

import assert from "node:assert/strict";
import test from "node:test";
import {
  DEFAULT_MODE,
  DEFAULT_TENANT_POLICY,
  MODES,
  atLeast,
  classify,
  decide,
  effectiveMode,
  isMode,
  mergePolicy,
  modeSummary,
  refusalMessage,
  stricter,
  validatePolicy,
} from "../src/core/policy.js";
import { RISK } from "../src/core/verbs.js";

const RISKS = [RISK.READ, RISK.ADDITIVE, RISK.OVERWRITE, RISK.STRUCTURAL, RISK.DESTRUCTIVE];

// The whole decision table, one row at a time: 4 modes × 5 risk classes.
const TABLE = {
  "read-only": { read: "apply", additive: "refuse", overwrite: "refuse", structural: "refuse", destructive: "refuse" },
  review: { read: "apply", additive: "ask", overwrite: "ask", structural: "ask", destructive: "ask" },
  append: { read: "apply", additive: "apply", overwrite: "ask", structural: "ask", destructive: "ask" },
  yolo: { read: "apply", additive: "apply", overwrite: "apply", structural: "apply", destructive: "ask" },
};

for (const mode of MODES) {
  for (const risk of RISKS) {
    const expected = TABLE[mode][risk];
    test(`${mode} mode: a ${risk} action is ${expected}`, () => {
      assert.equal(decide({ mode, risk }), expected);
    });
  }
}

test("the default mode is review, and review asks before anything is written", () => {
  assert.equal(DEFAULT_MODE, "review");
  assert.equal(decide({ risk: RISK.OVERWRITE }), "ask");
});

test("destructive always asks — even in yolo, which is the whole point of yolo", () => {
  assert.equal(decide({ mode: "yolo", risk: RISK.DESTRUCTIVE }), "ask");
  assert.equal(decide({ mode: "append", risk: RISK.DESTRUCTIVE }), "ask");
});

test("a gated verb is refused unless the escape hatch is allowed", () => {
  assert.equal(decide({ mode: "yolo", risk: RISK.DESTRUCTIVE, gated: true }), "refuse");
  assert.equal(decide({ mode: "yolo", risk: RISK.DESTRUCTIVE, gated: true, allowExecuteJs: true }), "ask");
});

test("the escape hatch is never offered in read-only or append, even when allowed", () => {
  for (const mode of ["read-only", "append"]) {
    assert.equal(decide({ mode, risk: RISK.DESTRUCTIVE, gated: true, allowExecuteJs: true }), "refuse", mode);
  }
});

test("isMode accepts exactly the four modes", () => {
  for (const mode of MODES) assert.equal(isMode(mode), true, mode);
  for (const bad of ["", "YOLO", "auto", null, undefined, 0, {}]) {
    assert.equal(isMode(bad), false, String(bad));
  }
});

test("stricter picks the safer of two modes, in either order", () => {
  assert.equal(stricter("yolo", "review"), "review");
  assert.equal(stricter("review", "yolo"), "review");
  assert.equal(stricter("read-only", "append"), "read-only");
  assert.equal(stricter("append", "append"), "append");
});

test("stricter treats an unknown mode as read-only, the strictest there is", () => {
  assert.equal(stricter("nonsense", "yolo"), "read-only");
  assert.equal(stricter(undefined, "review"), "read-only");
});

test("atLeast compares a mode with a floor", () => {
  assert.equal(atLeast("yolo", "review"), true);
  assert.equal(atLeast("review", "review"), true);
  assert.equal(atLeast("read-only", "review"), false);
  assert.equal(atLeast("append", "review"), true);
});

test("classify keeps a declared risk unless an additive write lands on content", () => {
  assert.equal(classify("excel.write_range", RISK.ADDITIVE, { empty: true }), RISK.ADDITIVE);
  assert.equal(classify("excel.write_range", RISK.ADDITIVE, { empty: false }), RISK.OVERWRITE);
});

test("classify leaves an additive verb additive when nothing could be probed", () => {
  assert.equal(classify("excel.write_range", RISK.ADDITIVE, null), RISK.ADDITIVE);
  assert.equal(classify("excel.write_range", RISK.ADDITIVE, undefined), RISK.ADDITIVE);
});

test("classify never downgrades a risk that was declared higher", () => {
  assert.equal(classify("excel.clear_range", RISK.DESTRUCTIVE, { empty: true }), RISK.DESTRUCTIVE);
  assert.equal(classify("excel.delete_sheet", RISK.STRUCTURAL, { empty: false }), RISK.STRUCTURAL);
});

test("the default tenant policy is permissive on mode and strict on the escape hatch", () => {
  assert.equal(DEFAULT_TENANT_POLICY.maxMode, "yolo");
  assert.equal(DEFAULT_TENANT_POLICY.allowExecuteJs, false);
  assert.equal(DEFAULT_TENANT_POLICY.destructiveRequiresTypedConfirm, true);
  assert.deepEqual(DEFAULT_TENANT_POLICY.allowedModels, []);
});

test("validatePolicy fills in the defaults for an absent policy", () => {
  assert.deepEqual(validatePolicy(null), { ...DEFAULT_TENANT_POLICY });
  assert.deepEqual(validatePolicy(undefined), { ...DEFAULT_TENANT_POLICY });
});

test("validatePolicy refuses a policy that is not an object", () => {
  for (const bad of ["policy", 5, [], true]) {
    assert.throws(() => validatePolicy(bad), /policy must be an object/);
  }
});

test("validatePolicy refuses an unknown key, so a typo is not a silent no-op", () => {
  assert.throws(() => validatePolicy({ maxmode: "review" }), /unknown key "maxmode"/);
});

test("validatePolicy refuses a maxMode that is not a mode", () => {
  assert.throws(() => validatePolicy({ maxMode: "auto" }), /policy\.maxMode must be one of/);
});

test("validatePolicy refuses allowedModels that is not an array", () => {
  assert.throws(() => validatePolicy({ allowedModels: "gpt-4" }), /allowedModels must be an array/);
});

test("validatePolicy keeps the audit defaults and merges what was given", () => {
  const policy = validatePolicy({ audit: { values: true } });
  assert.deepEqual(policy.audit, { values: true, prompts: false });
});

test("validatePolicy returns a copy, so the defaults cannot be edited through it", () => {
  const policy = validatePolicy(null);
  policy.maxMode = "read-only";
  assert.equal(DEFAULT_TENANT_POLICY.maxMode, "yolo");
});

test("a user setting can only narrow the tenant's mode, never widen it", () => {
  assert.equal(mergePolicy({ maxMode: "review" }, { maxMode: "yolo" }).maxMode, "review");
  assert.equal(mergePolicy({ maxMode: "yolo" }, { maxMode: "review" }).maxMode, "review");
  assert.equal(mergePolicy({ maxMode: "yolo" }, {}).maxMode, "yolo");
});

test("a user policy that says nothing about the escape hatch leaves the tenant's answer", () => {
  assert.equal(mergePolicy({ allowExecuteJs: true }, {}).allowExecuteJs, true);
  assert.equal(mergePolicy({ allowExecuteJs: true }, { allowExecuteJs: false }).allowExecuteJs, false);
  assert.equal(mergePolicy({ allowExecuteJs: false }, { allowExecuteJs: true }).allowExecuteJs, false);
});

test("typed confirmation can be required by either side, never waived by a user alone", () => {
  assert.equal(mergePolicy({ destructiveRequiresTypedConfirm: true }, {}).destructiveRequiresTypedConfirm, true);
  assert.equal(mergePolicy({ destructiveRequiresTypedConfirm: false }, { destructiveRequiresTypedConfirm: true }).destructiveRequiresTypedConfirm, true);
});

test("allowed models narrow to the intersection the tenant already allowed", () => {
  assert.deepEqual(mergePolicy({ allowedModels: ["a", "b"] }, { allowedModels: ["b", "c"] }).allowedModels, ["b"]);
});

test("an intersection that would empty the list keeps the tenant's list instead", () => {
  assert.deepEqual(mergePolicy({ allowedModels: ["a", "b"] }, { allowedModels: ["z"] }).allowedModels, ["a", "b"]);
});

test("an empty tenant model list lets the user narrow to specific models", () => {
  assert.deepEqual(mergePolicy({ allowedModels: [] }, { allowedModels: ["a"] }).allowedModels, ["a"]);
});

test("hosts are narrowed to the ones the tenant allows", () => {
  assert.deepEqual(mergePolicy({ hosts: ["excel", "word"] }, { hosts: ["word"] }).hosts, ["word"]);
  assert.deepEqual(mergePolicy({ hosts: ["excel", "word"] }, {}).hosts, ["excel", "word"]);
});

test("session retention can only be shortened", () => {
  assert.equal(mergePolicy({ sessionRetentionDays: 90 }, { sessionRetentionDays: 200 }).sessionRetentionDays, 90);
  assert.equal(mergePolicy({ sessionRetentionDays: 90 }, { sessionRetentionDays: 7 }).sessionRetentionDays, 7);
});

test("audit flags are the union: a user cannot turn logging off", () => {
  assert.deepEqual(mergePolicy({ audit: { values: true } }, { audit: { prompts: true } }).audit, {
    values: true,
    prompts: true,
  });
  assert.deepEqual(mergePolicy({ audit: { values: true } }, { audit: { values: false } }).audit, {
    values: true,
    prompts: false,
  });
});

test("mergePolicy validates the tenant policy it is given", () => {
  assert.throws(() => mergePolicy({ nonsense: 1 }), /unknown key "nonsense"/);
});

test("effectiveMode caps the requested mode at the tenant's ceiling", () => {
  assert.equal(effectiveMode({ tenantPolicy: { maxMode: "review" }, requested: "yolo" }), "review");
  assert.equal(effectiveMode({ tenantPolicy: { maxMode: "yolo" }, requested: "append" }), "append");
});

test("effectiveMode falls back to review for a request that is not a mode", () => {
  assert.equal(effectiveMode({ requested: "warp-speed" }), "review");
  assert.equal(effectiveMode({}), "review");
});

test("read-only mode's refusal tells the model what to do instead", () => {
  const message = refusalMessage({ mode: "read-only", risk: RISK.OVERWRITE, verb: "excel.write_range" });
  assert.match(message, /excel\.write_range changes the document/);
  assert.match(message, /Ask the user to switch the mode to review/);
});

test("every other refusal names the verb, its risk and the mode", () => {
  const message = refusalMessage({ mode: "append", risk: RISK.DESTRUCTIVE, verb: "excel.clear_range" });
  assert.match(message, /excel\.clear_range \(destructive\) is not permitted in append mode/);
});

test("each mode has one sentence for the person, and an unknown mode has none", () => {
  for (const mode of MODES) {
    assert.equal(typeof modeSummary(mode), "string");
    assert.ok(modeSummary(mode).length > 20, mode);
  }
  assert.equal(modeSummary("nonsense"), "");
});

test("the yolo summary says deletions still ask, because they do", () => {
  assert.match(modeSummary("yolo"), /Deletions still ask/);
});
