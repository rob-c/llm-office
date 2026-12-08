import assert from "node:assert/strict";
import test from "node:test";
import { nextStep, onboardingComplete, onboardingSteps, providerExamples } from "../src/core/onboarding.js";

test("providerExamples returns three plain strings, all loopback or RFC 2606 example domains", () => {
  const examples = providerExamples();
  assert.equal(examples.length, 3);
  for (const item of examples) {
    assert.equal(typeof item.label, "string");
    assert.equal(typeof item.baseUrl, "string");
    assert.equal(typeof item.note, "string");
    assert.ok(!item.baseUrl.includes("<a"), "plain string, never HTML link");
    const url = new URL(item.baseUrl);
    assert.ok(
      url.hostname === "127.0.0.1" || url.hostname === "localhost" || url.hostname.endsWith(".example"),
      `unexpected example host: ${url.hostname}`,
    );
  }
  assert.equal(examples[0].baseUrl, "http://127.0.0.1:11434/v1");
  assert.equal(examples[1].baseUrl, "http://127.0.0.1:1234/v1");
  assert.equal(examples[2].baseUrl, "https://api.example/v1");
});

test("onboardingComplete is false until onboardedAt is a non-empty timestamp", () => {
  assert.equal(onboardingComplete(null), false);
  assert.equal(onboardingComplete({}), false);
  assert.equal(onboardingComplete({ onboardedAt: "   " }), false);
  assert.equal(onboardingComplete({ onboardedAt: "2026-12-05T00:00:00.000Z" }), true);
});

test("onboardingSteps builds four host-aware steps for every Office host and generic", () => {
  for (const host of ["excel", "word", "powerpoint", "ppt", "outlook", "generic", "other"]) {
    const steps = onboardingSteps({ host, settings: {} });
    assert.equal(steps.length, 4, `${host}: 4 steps`);
    assert.deepEqual(
      steps.map((s) => s.id),
      ["intro", "model", "permissions", "try"],
    );
    assert.equal(steps[1].examples.length, 3);
    assert.equal(steps[3].examples.length, 3);
  }
  assert.match(onboardingSteps({ host: "excel" })[3].examples.join(" "), /cells|formula/i);
  assert.match(onboardingSteps({ host: "word" })[3].examples.join(" "), /paragraph|styles/i);
  assert.match(onboardingSteps({ host: "powerpoint" })[3].examples.join(" "), /slide|deck/i);
  assert.match(onboardingSteps({ host: "outlook" })[3].examples.join(" "), /email|draft/i);
});

test("nextStep resumes at the first unfinished step and falls back to the last when done", () => {
  assert.equal(nextStep(), "intro");
  assert.equal(onboardingSteps()[0].id, "intro");
  assert.equal(onboardingSteps({ host: null, settings: null })[0].done(), false);
  assert.equal(nextStep({ host: "excel", settings: {}, done: null }), "intro");
  assert.equal(nextStep({ host: "excel", settings: {}, done: { intro: true } }), "model");
  assert.equal(
    nextStep({ host: "excel", settings: { baseUrl: "http://127.0.0.1:11434/v1" } }),
    "model",
    "baseUrl without model still requires completing the model step",
  );
  assert.equal(
    nextStep({ host: "excel", settings: { baseUrl: "http://127.0.0.1:11434/v1", model: "qwen" } }),
    "permissions",
    "a configured profile with baseUrl and model resumes on step 3 (permissions)",
  );
  assert.equal(
    nextStep({ host: "word", settings: { baseUrl: "http://127.0.0.1:11434/v1", model: "qwen" }, done: { permissions: true } }),
    "try",
  );
  assert.equal(
    nextStep({
      host: "excel",
      settings: { baseUrl: "http://127.0.0.1:11434/v1", model: "qwen", onboardedAt: "2026-12-05T00:00:00.000Z" },
    }),
    "try",
  );
});
