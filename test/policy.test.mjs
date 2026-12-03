// The safety stack's decision layer: which mode, what may happen, and what the model is told
// when something is refused.
//
// Four modes narrow to one direction — read-only, review, append, yolo — and a tenant policy can
// only ever narrow what a user asks for, never widen it. These tests are about that direction:
// every pair of modes, every risk class, and the two escape hatches (gated verbs and the JS
// evaluator) that exist only where everything is reviewed or everything is allowed.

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

// ───────────────────────────────────────────────────────────────── the modes

test("the four modes are recognised, and anything else is not a mode", () => {
  for (const mode of MODES) assert.equal(isMode(mode), true, mode);
  for (const bad of ["", "READ-ONLY", "yolo ", null, undefined, 3, {}]) assert.equal(isMode(bad), false, JSON.stringify(bad));
  assert.equal(DEFAULT_MODE, "review");
});

test("the stricter of two modes is the narrower one, and an unknown value is the strictest", () => {
  assert.equal(stricter("yolo", "read-only"), "read-only");
  assert.equal(stricter("append", "review"), "review");
  assert.equal(stricter("review", "review"), "review");
  assert.equal(stricter("nonsense", "yolo"), "read-only", "an unknown mode is treated as the strictest");
  assert.equal(stricter("yolo", "nonsense"), "read-only");
  assert.equal(stricter(undefined, undefined), "read-only");
});

test("atLeast says whether a mode is at least as permissive as a minimum", () => {
  assert.equal(atLeast("yolo", "review"), true);
  assert.equal(atLeast("review", "append"), false);
  assert.equal(atLeast("append", "append"), true);
  // RANK maps the four modes; an unknown value ranks 0, which is read-only's rank — so it is
  // "at least read-only" and nothing more.
  assert.equal(atLeast("nonsense", "read-only"), true);
  assert.equal(atLeast("nonsense", "review"), false);
  assert.equal(atLeast("read-only", "nonsense"), true);
});

// ──────────────────────────────────────────────────────────── what happens

test("a read always applies, in every mode, and a change follows the mode", () => {
  for (const mode of MODES) assert.equal(decide({ mode, risk: RISK.READ }), "apply", `${mode} reads`);
  assert.equal(decide({ mode: "read-only", risk: RISK.ADDITIVE }), "refuse");
  assert.equal(decide({ mode: "read-only", risk: RISK.OVERWRITE }), "refuse");
  assert.equal(decide({ mode: "read-only", risk: RISK.DESTRUCTIVE }), "refuse");
  assert.equal(decide({ mode: "review", risk: RISK.ADDITIVE }), "ask");
  assert.equal(decide({ mode: "review", risk: RISK.OVERWRITE }), "ask");
  assert.equal(decide({ mode: "append", risk: RISK.ADDITIVE }), "apply");
  assert.equal(decide({ mode: "append", risk: RISK.OVERWRITE }), "ask", "append is new content only");
  assert.equal(decide({ mode: "yolo", risk: RISK.ADDITIVE }), "apply");
  assert.equal(decide({ mode: "yolo", risk: RISK.OVERWRITE }), "apply");
});

test("irreversible loss always asks, whatever the mode — yolo included", () => {
  for (const mode of ["review", "append", "yolo"]) {
    assert.equal(decide({ mode, risk: RISK.DESTRUCTIVE }), "ask", `${mode} asks before deleting`);
  }
  // The default mode is review, so a caller who says nothing gets asked.
  assert.equal(decide({ risk: RISK.ADDITIVE }), "ask");
});

test("the JS evaluator exists only where everything is reviewed or everything is allowed", () => {
  assert.equal(decide({ mode: "review", risk: RISK.READ, gated: true, allowExecuteJs: false }), "refuse");
  assert.equal(decide({ mode: "yolo", risk: RISK.ADDITIVE, gated: true, allowExecuteJs: false }), "refuse");
  assert.equal(decide({ mode: "review", risk: RISK.ADDITIVE, gated: true, allowExecuteJs: true }), "ask", "reviewed, so it is shown first");
  assert.equal(decide({ mode: "yolo", risk: RISK.ADDITIVE, gated: true, allowExecuteJs: true }), "apply");
  assert.equal(decide({ mode: "read-only", risk: RISK.ADDITIVE, gated: true, allowExecuteJs: true }), "refuse");
  assert.equal(decide({ mode: "append", risk: RISK.ADDITIVE, gated: true, allowExecuteJs: true }), "refuse", "never in append: it could do anything");
});

test("a verb declared additive is an overwrite when the cells already hold something", () => {
  assert.equal(classify("excel.write_range", RISK.ADDITIVE, { empty: true }), RISK.ADDITIVE);
  assert.equal(classify("excel.write_range", RISK.ADDITIVE, { empty: false }), RISK.OVERWRITE);
  assert.equal(classify("excel.write_range", RISK.ADDITIVE, null), RISK.ADDITIVE, "no probe means no reason to think otherwise");
  assert.equal(classify("excel.delete_range", RISK.DESTRUCTIVE, { empty: true }), RISK.DESTRUCTIVE, "only an additive verb is reclassified");
});

// ──────────────────────────────────────────────────────────── the tenant policy

test("a tenant policy is validated field by field, and its defaults are a policy", () => {
  assert.deepEqual(validatePolicy(null), { ...DEFAULT_TENANT_POLICY });
  assert.deepEqual(validatePolicy(undefined), { ...DEFAULT_TENANT_POLICY });
  assert.deepEqual(validatePolicy({ maxMode: "append" }).maxMode, "append");
  assert.deepEqual(validatePolicy({}).audit, DEFAULT_TENANT_POLICY.audit, "audit defaults are filled in");
  assert.deepEqual(validatePolicy({ audit: { prompts: true } }).audit, { values: false, prompts: true });

  assert.throws(() => validatePolicy("nope"), /policy must be an object/);
  assert.throws(() => validatePolicy([]), /policy must be an object/);
  assert.throws(() => validatePolicy({ frobnicate: 1 }), /policy: unknown key "frobnicate"/);
  assert.throws(() => validatePolicy({ maxMode: "yes" }), /policy\.maxMode must be one of read-only, review, append, yolo/);
  assert.throws(() => validatePolicy({ allowedModels: "gpt" }), /policy\.allowedModels must be an array/);
});

test("a user's preferences may narrow the tenant policy and never widen it", () => {
  const tenant = validatePolicy({ maxMode: "append", allowExecuteJs: true, allowedModels: ["qwen", "llama"], hosts: ["excel", "word"] });

  // A wider request is ignored; a narrower one is taken.
  assert.equal(mergePolicy(tenant, { maxMode: "yolo" }).maxMode, "append");
  assert.equal(mergePolicy(tenant, { maxMode: "review" }).maxMode, "review");
  assert.equal(mergePolicy(tenant, {}).maxMode, "append", "saying nothing changes nothing");
  assert.equal(mergePolicy(tenant, { maxMode: "nonsense" }).maxMode, "append");

  // execute_officejs: only an explicit false narrows it.
  assert.equal(mergePolicy(tenant, {}).allowExecuteJs, true);
  assert.equal(mergePolicy(tenant, { allowExecuteJs: undefined }).allowExecuteJs, true);
  assert.equal(mergePolicy(tenant, { allowExecuteJs: false }).allowExecuteJs, false);
  assert.equal(mergePolicy(validatePolicy({ allowExecuteJs: false }), { allowExecuteJs: true }).allowExecuteJs, false, "a user cannot grant it");

  // A destructive confirm may be added by either side.
  assert.equal(mergePolicy(tenant, { destructiveRequiresTypedConfirm: true }).destructiveRequiresTypedConfirm, true);

  // Allowed models: the user's list narrows the tenant's, and an empty intersection keeps the tenant's.
  assert.deepEqual(mergePolicy(tenant, { allowedModels: ["llama"] }).allowedModels, ["llama"]);
  assert.deepEqual(mergePolicy(tenant, { allowedModels: ["something-else"] }).allowedModels, ["qwen", "llama"]);
  assert.deepEqual(mergePolicy(tenant, { allowedModels: [] }).allowedModels, ["qwen", "llama"]);
  assert.deepEqual(mergePolicy(tenant, {}).allowedModels, ["qwen", "llama"]);
  // A tenant that names no models allows any, and a user cannot narrow to nothing.
  assert.deepEqual(mergePolicy(validatePolicy({}), { allowedModels: ["x"] }).allowedModels, []);

  // Hosts and retention behave the same way: narrow only.
  assert.deepEqual(mergePolicy(tenant, { hosts: ["word"] }).hosts, ["word"]);
  assert.deepEqual(mergePolicy(tenant, { hosts: [] }).hosts, ["excel", "word"]);
  assert.equal(mergePolicy(tenant, { sessionRetentionDays: 2 }).sessionRetentionDays, 2);
  assert.equal(mergePolicy(validatePolicy({ sessionRetentionDays: 3 }), { sessionRetentionDays: 30 }).sessionRetentionDays, 3);
  assert.equal(mergePolicy(validatePolicy({}), { sessionRetentionDays: 7 }).sessionRetentionDays, 7, "no tenant limit means the user's own");

  // Audit flags are additive: either side turning one on turns it on.
  assert.deepEqual(mergePolicy(tenant, { audit: { values: true } }).audit, { values: true, prompts: false });
});

test("the effective mode is the stricter of what the policy allows and what was asked for", () => {
  assert.equal(effectiveMode({ tenantPolicy: { maxMode: "append" }, requested: "yolo" }), "append");
  assert.equal(effectiveMode({ tenantPolicy: { maxMode: "yolo" }, requested: "read-only" }), "read-only");
  assert.equal(effectiveMode({ tenantPolicy: null, requested: "yolo" }), "yolo", "no policy means no cap");
  assert.equal(effectiveMode({ tenantPolicy: {}, requested: "nonsense" }), "review", "an unknown request falls back to the default");
  assert.equal(effectiveMode({}), "review");
});

// ───────────────────────────────────────────────────────────── what a person reads

test("a refusal names the mode and the verb, and read-only says how to get further", () => {
  const readOnly = refusalMessage({ mode: "read-only", risk: RISK.OVERWRITE, verb: "excel.write_range" });
  assert.match(readOnly, /^excel\.write_range changes the document and editing is switched off/);
  assert.match(readOnly, /switch the mode to review/);
  const other = refusalMessage({ mode: "append", risk: RISK.OVERWRITE, verb: "excel.delete_range" });
  assert.equal(other, "excel.delete_range (overwrite) is not permitted in append mode.");
});

test("each mode has one sentence, and an unknown mode has none", () => {
  assert.match(modeSummary("read-only"), /Reading only/);
  assert.match(modeSummary("review"), /shown for approval/);
  assert.match(modeSummary("append"), /New content applies immediately/);
  assert.match(modeSummary("yolo"), /This session only/);
  assert.equal(modeSummary("nonsense"), "");
});
