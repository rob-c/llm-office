import assert from "node:assert/strict";
import test from "node:test";
import { CODES, HostError } from "../src/core/errors.js";
import { normalisePlan, planGate, planSummary } from "../src/core/plan.js";

test("normalisePlan refuses empty or malformed steps with HostError(INVALID_ARGUMENT)", () => {
  for (const bad of [undefined, {}, { steps: [] }, { steps: "read" }]) {
    assert.throws(
      () => normalisePlan(bad),
      (err) => err instanceof HostError && err.code === CODES.INVALID && /non-empty steps/.test(err.message),
    );
  }
  assert.throws(
    () => normalisePlan({ steps: [{ what: "Read A1:B5" }, { verb: "excel.write_range" }] }),
    (err) => err instanceof HostError && err.code === CODES.INVALID && /Step 2/.test(err.message),
  );
  assert.throws(
    () => normalisePlan({ steps: [null] }),
    (err) => err instanceof HostError && err.code === CODES.INVALID && /Step 1/.test(err.message),
  );
  const minimal = normalisePlan({ steps: [{ what: "Check totals" }] });
  assert.deepEqual(minimal.assumptions, []);
  assert.deepEqual(minimal.risks, []);
});

test("normalisePlan preserves steps verbatim and cleans optional arrays", () => {
  const plan = normalisePlan({
    steps: [
      { what: "Read Sales!A1:F40 to find the columns", verb: "excel.read_range", where: "Sales!A1:F40", estimate: "read" },
      { what: "Write the total in F2:F40 as a formula", estimate: "39 cells" },
    ],
    assumptions: ["Header row is 1", "  ", null],
    risks: ["Overwrites F2:F40"],
  });
  assert.equal(plan.steps.length, 2);
  assert.equal(plan.steps[0].what, "Read Sales!A1:F40 to find the columns");
  assert.equal(plan.steps[0].verb, "excel.read_range");
  assert.equal(plan.steps[0].where, "Sales!A1:F40");
  assert.equal(plan.steps[0].estimate, "read");
  assert.equal(plan.steps[1].verb, "");
  assert.equal(plan.steps[1].where, "");
  assert.deepEqual(plan.assumptions, ["Header row is 1"]);
  assert.deepEqual(plan.risks, ["Overwrites F2:F40"]);
  assert.equal(plan.problem, "");
});

test("planGate waits in review and append, uses a 2s grace in yolo, and skips read-only", () => {
  const twoSteps = { steps: [{ what: "a" }, { what: "b" }] };
  const oneStep = { steps: [{ what: "a" }] };

  const review = planGate({ plan: twoSteps, mode: "review" });
  assert.equal(review.wait, true);
  assert.equal(review.graceMs, 0);
  assert.match(review.note, /2-step plan/);

  const append = planGate({ plan: twoSteps, mode: "append" });
  assert.equal(append.wait, true);
  assert.equal(append.graceMs, 0);

  const yolo = planGate({ plan: twoSteps, mode: "yolo" });
  assert.equal(yolo.wait, false);
  assert.equal(yolo.graceMs, 2000);
  assert.match(yolo.note, /2 planned steps/);

  const yoloOne = planGate({ plan: oneStep, mode: "yolo" });
  assert.match(yoloOne.note, /1 planned step /);

  const readOnly = planGate({ plan: twoSteps, mode: "read-only" });
  assert.equal(readOnly.wait, false);
  assert.equal(readOnly.graceMs, 0);

  assert.equal(planGate().wait, true);
});

test("planSummary names the count and mode", () => {
  assert.equal(planSummary({ plan: { steps: [{ what: "a" }] }, mode: "review" }), "Plan: 1 step (review)");
  assert.equal(planSummary({ plan: { steps: [{ what: "a" }, { what: "b" }, { what: "c" }] }, mode: "yolo" }), "Plan: 3 steps (yolo)");
  assert.equal(planSummary(), "Plan: 0 steps (review)");
});
