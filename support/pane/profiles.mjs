// Scenario: switching model server from the header, and managing the list.
//
// Two profiles are already saved, so the model pill grows a caret and opens a popover instead of
// the settings screen. This drives the popover: the active profile is marked, choosing another
// one saves it and closes the menu, and the last item goes to the screen where profiles live.

import assert from "node:assert/strict";

import { openPage, startPane, textOf, waitFor } from "./harness.mjs";

const LOCAL = { id: "p-local", name: "Local", baseUrl: "http://127.0.0.1:9/v1", model: "stub-small", apiKey: "sk-local" };
const HOSTED = { id: "p-hosted", name: "Hosted", baseUrl: "https://api.example.test/v1", model: "big-model", apiKey: "sk-hosted" };

const page = openPage({ settings: { ...LOCAL, authKind: "bearer", toolsEnabled: true, allowWrites: true, profiles: [LOCAL, HOSTED] } });
const { document, storage } = page;
await startPane(document);

const app = () => document.getElementById("app");
const pill = () => document.getElementById("model-pill");
const popover = () => document.getElementById("profile-popover");

// ── the pill carries a caret, because there is somewhere to go

await waitFor(() => pill(), "the model pill");
assert.match(textOf(pill()), /▾/, "a saved profile means the pill has a menu behind it");
assert.equal(popover(), null, "and it starts closed");

pill().click();
await waitFor(() => popover(), "the popover to open");
const menu = popover();
assert.match(textOf(menu), /Switch model server/, "the menu says what it switches");
assert.match(textOf(menu), /● Local/, "the active profile is marked");
assert.match(textOf(menu), /Hosted/, "and the other one is offered");
assert.match(textOf(menu), /Manage profiles & settings/, "with a way through to the screen");

// ── choosing the other profile saves it, and closes the menu

const hosted = menu.querySelectorAll(".popover-item").find((item) => /Hosted/.test(item.textContent));
assert.ok(hosted, `no Hosted row — the menu drew: ${textOf(menu)}`);
hosted.click();
await waitFor(() => JSON.parse(storage.getItem("llm-office.settings.v1")).model === "big-model", "the switch to be saved");
assert.equal(popover(), null, "and the menu closes behind it");
assert.match(textOf(pill()), /big-model|big/, "the pill now shows the profile that was chosen");

// ── the menu goes to the settings screen, and closes as it does

pill().click();
await waitFor(() => popover(), "the popover to open again");
popover().querySelectorAll(".popover-item").find((item) => /Manage/.test(item.textContent)).click();
await waitFor(() => app().dataset.view === "settings", "the settings screen");
assert.equal(popover(), null, "and the menu is gone with it");
assert.match(app().textContent, /Local/, "where both profiles are listed");

process.exit(0);
