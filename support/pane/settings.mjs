// Scenario: a first run with no Office and nothing stored.
//
// The pane opens on Settings, because there is nowhere else to go. This drives the settings
// screen — every auth kind, a save that the browser's storage refuses, a save with errors,
// listing models from servers that answer with models, with none, with a refusal and with a
// fault, saving a profile, and clearing everything — and then the two views it can reach with
// nothing configured: an empty chat, and the network panel's account of a session that has
// made no request.

import assert from "node:assert/strict";

import {
  choose,
  el,
  openPage,
  setChecked,
  startPane,
  startStatusServer,
  submit,
  textOf,
  typeInto,
  waitFor,
} from "./harness.mjs";

const page = openPage();
const { document, storage } = page;
await startPane(document);

const view = () => document.getElementById("app").dataset.view;
const app = () => document.getElementById("app");
const status = () => textOf(document.getElementById("form-status"));
const buttonSaying = (saying) => {
  const found = document.querySelectorAll("button").find((button) => button.textContent === saying);
  assert.ok(found, `there is no button saying ${JSON.stringify(saying)} — the pane drew: ${app().textContent}`);
  return found;
};
const settingsButton = () => document.querySelectorAll(".topbar-actions .icon-button").find((button) => button.textContent === "⚙");
const shieldButton = () => document.getElementById("app").querySelector(".shield-btn");

// ── first run opens on the welcome walkthrough, and ⚙ opens Settings

assert.equal(view(), "welcome");
settingsButton().click();
assert.equal(view(), "settings");
assert.match(app().textContent, /Kept in this browser's local storage/);

const groups = [...document.querySelectorAll(".auth-fields")];
assert.equal(groups.length, 3, "bearer, basic and header each have their own fields");
assert.deepEqual(groups.map((group) => group.hidden), [false, true, true]);

choose(el(document, "field-authKind"), "basic");
assert.deepEqual(groups.map((group) => group.hidden), [true, false, true]);
choose(el(document, "field-authKind"), "header");
assert.deepEqual(groups.map((group) => group.hidden), [true, true, false]);
choose(el(document, "field-authKind"), "none");
assert.deepEqual(groups.map((group) => group.hidden), [true, true, true], "no auth means no credential fields");
choose(el(document, "field-authKind"), "bearer");

// ── what is merely odd is said at once; what is wrong waits to be asked

typeInto(el(document, "field-baseUrl"), "http://127.0.0.1:9/v1");
assert.match(status(), /No key: the request goes out with no Authorization header/, "a missing key is a warning, not an error");

choose(el(document, "field-authKind"), "basic");
submit(document.querySelector("form"));
assert.equal(view(), "settings", "a form with no model does not save");
assert.match(status(), /Type a model id/);
assert.match(status(), /Basic auth needs a username/, "the fields for the chosen kind are checked");
choose(el(document, "field-authKind"), "header");
typeInto(el(document, "field-headerName"), "bad header");
submit(document.querySelector("form"));
assert.match(status(), /That is not a valid header name/, "a header name with a space is refused");
typeInto(el(document, "field-headerName"), "api-key");
submit(document.querySelector("form"));
assert.match(status(), /Give the header's value/);
choose(el(document, "field-authKind"), "bearer");

// ── the network panel of a session that has made no request at all

shieldButton().click();
assert.equal(view(), "network");
assert.match(app().textContent, /a local file|Where this page was downloaded from/);
assert.match(app().textContent, /What this pane contacts/);
shieldButton().click();
assert.equal(view(), "chat", "the shield toggles back to the chat");
assert.match(app().textContent, /Connect your model server/, "the empty chat says what is missing");
assert.equal(document.getElementById("input").getAttribute("placeholder"), "Configure a model server first");

settingsButton().click();
assert.equal(view(), "settings");

// ── listing the server's models

const good = await startStatusServer(200, { body: { object: "list", data: [{ id: "stub-small" }, { id: "stub-large", name: "Large, 70B" }] } });
const empty = await startStatusServer(200, { body: { data: [] } });
const refused = await startStatusServer(401, { body: { error: { message: "invalid api key" } } });
const broken = await startStatusServer(500, { body: { error: { message: "the model failed to load" } } });

choose(el(document, "field-authKind"), "bearer");
typeInto(el(document, "field-baseUrl"), good.url);

const listButton = el(document, "list-models");
listButton.click();
assert.equal(listButton.disabled, true, "the button says it is asking");

await waitFor(() => textOf(document.getElementById("form-status")).includes("models offered"), "the model list");
assert.deepEqual(
  [...document.querySelectorAll("#model-options option")].map((option) => option.getAttribute("value")),
  ["stub-small", "stub-large"],
);
assert.deepEqual(
  [...document.querySelectorAll("#model-options option")].map((option) => option.textContent),
  ["", "Large, 70B"],
  "a model with a name of its own shows the name; one without shows nothing extra",
);
assert.equal(el(document, "list-models").disabled, false, "and the button is usable again");

typeInto(el(document, "field-model"), "stub-large");
listButton.click();
await waitFor(() => textOf(document.getElementById("form-status")).includes("2 models offered"), "the second listing");
assert.equal(document.getElementById("field-model").value, "stub-large", "a model already chosen is left alone");

typeInto(el(document, "field-baseUrl"), empty.url);
listButton.click();
await waitFor(() => textOf(document.getElementById("form-status")).includes("no models"), "the empty list");
assert.equal(document.getElementById("form-status").textContent, "The server returned no models.");

typeInto(el(document, "field-baseUrl"), refused.url);
typeInto(el(document, "field-apiKey"), "sk-refused");
listButton.click();
await waitFor(() => textOf(document.getElementById("form-status")).includes("401"), "the refusal");
assert.match(status(), /The server refused the credential/, "a refusal comes with the reason and the remedy");

typeInto(el(document, "field-baseUrl"), broken.url);
listButton.click();
await waitFor(() => textOf(document.getElementById("form-status")).includes("500"), "the server error");
assert.ok(!status().includes("null"), `an error with no hint printed "null": ${status()}`);

// ── a save that is kept, and one the browser refuses to keep

typeInto(el(document, "field-baseUrl"), good.url);
typeInto(el(document, "field-model"), "stub-small");
typeInto(el(document, "field-apiKey"), "sk-kept");

// A focus that fails is not a failure to draw: the pane still comes up.
document.onFocus = () => {
  throw new Error("the window is not focusable right now");
};
submit(document.querySelector("form"));
document.onFocus = null;
assert.equal(view(), "chat", "a valid form saves and goes to the chat");
assert.match(textOf(document.getElementById("model-pill")), /stub-small|Configure/, "the header names the model");
assert.equal(storage.getItem("llm-office.settings.v1").includes("sk-kept"), true, "the settings were stored");

settingsButton().click();
assert.equal(view(), "settings");
storage.blocked = true;
submit(document.querySelector("form"));
assert.equal(view(), "chat");
assert.match(app().textContent, /would not store the settings|last until the pane closes/, "a partitioned browser is told plainly");
storage.blocked = false;

// ── a profile can be saved from the screen, and used from the header

settingsButton().click();
typeInto(document.querySelectorAll(".profiles-card input")[0], "Local");
buttonSaying("Save profile").click();
assert.match(app().textContent, /Local/, "the profile chip is drawn");
assert.equal(readProfiles(storage).length, 1, "and it is remembered");

const chip = document.querySelectorAll(".profile-chip")[0];
assert.ok(chip, "the profile has a chip");
const useChip = chip.querySelectorAll("button")[0];
useChip.click();
assert.equal(view(), "settings", "using a profile redraws the same view");
assert.equal(readProfiles(storage).length, 1);

// The chip's delete button removes it.
const deleteChip = chip.querySelectorAll("button")[1];
assert.equal(deleteChip.textContent, "×");
deleteChip.click();
assert.equal(readProfiles(storage).length, 0, "the profile is gone");

// ── clearing everything

buttonSaying("Clear all").click();
assert.match(status(), /Settings, profiles, and credentials removed/);
buttonSaying("Clear all").click();
assert.match(status(), /There was nothing stored/);
assert.equal(storage.getItem("llm-office.settings.v1"), null);

buttonSaying("Cancel").click();
assert.equal(view(), "chat");

for (const server of [good, empty, refused, broken]) await server.close();

// The pane keeps a five-second ticker running, as a page does. A page outlives the tab; this
// process does not need to, so it says it is done rather than waiting for an empty event loop.
process.exit(0);
void setChecked;

/** What the profiles in storage say, as a list. */
function readProfiles(store) {
  const raw = store.getItem("llm-office.settings.v1");
  if (!raw) return [];
  return JSON.parse(raw).profiles ?? [];
}
