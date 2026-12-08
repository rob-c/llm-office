// Scenario: a half-configured profile resumes onboarding on step 3 (permissions),
// and clicking a starter example on step 4 lands on chat with the prompt loaded.

import assert from "node:assert/strict";

import { openPage, startPane, textOf, waitFor } from "./harness.mjs";

const page = openPage({
  settings: {
    baseUrl: "http://127.0.0.1:11434/v1",
    model: "llama3.2",
    authKind: "none",
    onboardedAt: "",
  },
});
const { document, storage } = page;
await startPane(document);

const app = () => document.getElementById("app");
assert.equal(app().dataset.view, "welcome");
assert.match(textOf(app()), /Step 3 of 4/, "half-configured profile resumes on step 3");
assert.match(textOf(app()), /Choose what it may do/);

// Advance to step 4 and click a starter example prompt.
document.getElementById("onboard-next").click();
assert.match(textOf(app()), /Step 4 of 4/);
const starter = document.querySelectorAll(".starter-grid button")[0];
assert.ok(starter, "step 4 lists starter prompts");
const promptText = textOf(starter);
starter.click();

await waitFor(() => app().dataset.view === "chat", "chat view after picking starter");
assert.equal(document.getElementById("input").value, promptText, "starter prompt loaded into composer");
const saved = JSON.parse(storage.getItem("llm-office.settings.v1"));
assert.ok(saved.onboardedAt, "onboardedAt stored");

// Skip button coverage via settings replay
const gear = document.querySelectorAll(".topbar-actions .icon-button").find((b) => b.textContent === "⚙");
gear.click();
document.getElementById("replay-onboarding").click();
document.getElementById("onboard-skip").click();
assert.equal(app().dataset.view, "chat");

process.exit(0);
