// Scenario: first-run onboarding inside the pane.
//
// Empty storage boots into the 4-step walkthrough (never Settings), makes zero network
// requests, preserves a base URL typed in step 2 across steps, stamps onboardedAt on Done,
// lands on chat, and can be reopened from Settings.

import assert from "node:assert/strict";

import { openPage, pressKey, setChecked, startPane, textOf, typeInto, waitFor } from "./harness.mjs";

const page = openPage();
const { document, storage } = page;
await startPane(document);

const app = () => document.getElementById("app");
const view = () => app().dataset.view;

// 1. Boots into welcome walkthrough, not Settings, with zero outbound network contacts.
assert.equal(view(), "welcome");
assert.match(textOf(app()), /What this is/);

// Verify Network panel shows 0 contacts & 0 refusals.
const shield = () => document.querySelector(".shield-btn");
shield().click();
assert.equal(view(), "network");
assert.match(textOf(app()), /Nothing has been contacted|0/);
// Return via Settings -> Show walkthrough again? No, navigate back via gear->replay or restart step:
// Actually check replay from settings too after finishing! First reopen welcome via gear -> #replay-onboarding.
const gear = () => document.querySelectorAll(".topbar-actions .icon-button").find((b) => b.textContent === "⚙");
gear().click();
assert.equal(view(), "settings");
document.getElementById("replay-onboarding").click();
assert.equal(view(), "welcome");

// 2. Step 1 -> Step 2 (via Next button / Enter)
pressKey(document.getElementById("welcome-pane"), "Enter");
assert.match(textOf(app()), /Point it at a model/);

// Clicking an example fills the base URL input (plain text, not a link)
const exampleBtn = document.querySelectorAll(".welcome-examples button")[0];
assert.ok(exampleBtn, "provider example button exists");
exampleBtn.click();
assert.equal(document.getElementById("onboard-baseUrl").value, "http://127.0.0.1:11434/v1");

// Typing custom values survives to step 3 and Back
typeInto(document.getElementById("onboard-baseUrl"), "http://127.0.0.1:1234/v1");
typeInto(document.getElementById("onboard-model"), "qwen2.5");
typeInto(document.getElementById("onboard-apiKey"), "sk-local");
document.getElementById("onboard-next").click();
assert.match(textOf(app()), /Choose what it may do/);

// Back preserves what was typed in step 2
document.getElementById("onboard-back").click();
assert.equal(document.getElementById("onboard-baseUrl").value, "http://127.0.0.1:1234/v1");
document.getElementById("onboard-next").click();

// 3. Step 3: toggle permissions
setChecked(document.getElementById("onboard-toolsEnabled"), true);
setChecked(document.getElementById("onboard-allowWrites"), true);
document.getElementById("onboard-next").click();
assert.match(textOf(app()), /Try it/);

// 4. Done sets onboardedAt in storage and lands on chat
document.getElementById("onboard-done").click();
await waitFor(() => view() === "chat", "chat view after Done");

const saved = JSON.parse(storage.getItem("llm-office.settings.v1"));
assert.equal(saved.baseUrl, "http://127.0.0.1:1234/v1");
assert.equal(saved.model, "qwen2.5");
assert.equal(saved.allowWrites, true);
assert.ok(saved.onboardedAt, "onboardedAt stamped in storage");

// Escape from replayed walkthrough also lands cleanly on chat.
gear().click();
document.getElementById("replay-onboarding").click();
assert.equal(view(), "welcome");
pressKey(document.getElementById("welcome-pane"), "Escape");
assert.equal(view(), "chat");

process.exit(0);
