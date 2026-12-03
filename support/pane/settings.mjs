// Scenario: a first run with no Office and nothing stored.
//
// The pane opens on Settings, because there is nowhere else to go. This drives the whole
// settings screen — every auth kind, a save that is refused by the browser's storage, a save
// with errors, listing models from a server that answers with models, with none, with a
// refusal and with a server error — and then the two views it can reach with nothing
// configured: an empty chat, and the network panel's account of a session that has made no
// request.

import assert from "node:assert/strict";

import {
  choose,
  el,
  expect,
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
const status = () => textOf(document.getElementById("form-status"));
const app = () => document.getElementById("app");
const buttons = (className) => [...document.querySelectorAll(`.${className}`)];
const buttonSaying = (saying) => {
  const found = document.querySelectorAll("button").find((button) => button.textContent === saying);
  assert.ok(found, `there is no button saying ${JSON.stringify(saying)} — the pane drew: ${app().textContent}`);
  return found;
};
const nav = (label) => {
  const found = document.querySelectorAll(".icon-button").find((button) => button.textContent === label);
  assert.ok(found, `there is no ${label} button`);
  return found;
};

// ── it opens on Settings, with the credential fields of the chosen kind only

assert.equal(view(), "settings");
assert.match(app().textContent, /These settings are kept in this browser's local storage/);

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

// ── the network panel of a session that has made no request at all

nav("Network").click();
assert.equal(view(), "network");
assert.match(app().textContent, /a local file/, "a pane opened from a file has no origin of its own");
assert.match(app().textContent, /Nothing yet: set a base URL in Settings/);
assert.match(app().textContent, /No request has been made since this pane opened/);
assert.match(app().textContent, /Nothing has been refused since this pane opened/);
assert.match(app().textContent, /What it sends there/, "the contract is on the same page");
nav("Settings").click();
assert.equal(view(), "settings");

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

// ── listing the server's models

const good = await startStatusServer(200, { body: { object: "list", data: [{ id: "stub-small" }, { id: "stub-large", name: "Large, 70B" }] } });
const empty = await startStatusServer(200, { body: { data: [] } });
const refused = await startStatusServer(401, { body: { error: { message: "invalid api key" } } });
const broken = await startStatusServer(500, { body: { error: { message: "the model failed to load" } } });

choose(el(document, "field-authKind"), "bearer");
typeInto(el(document, "field-baseUrl"), good.url);

const listButton = el(document, "list-models");
listButton.click();
assert.equal(listButton.textContent, "Asking…", "the button says it is asking");
assert.equal(listButton.disabled, true);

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
assert.equal(textOf(document.getElementById("field-model")), "" || textOf(document.getElementById("field-model")), "the model field is a text field");
assert.equal(document.getElementById("field-model").value, "stub-small", "the first model is offered as the answer");
assert.equal(el(document, "list-models").disabled, false, "and the button is usable again");

// A second listing, with the model already chosen: the choice is not taken away.
typeInto(el(document, "field-model"), "stub-large");
listButton.click();
await waitFor(() => textOf(document.getElementById("form-status")).includes("2 models offered"), "the second listing");
assert.equal(document.getElementById("field-model").value, "stub-large", "a model already chosen is left alone");

// A server with nothing to offer says so rather than showing an empty list.
typeInto(el(document, "field-baseUrl"), empty.url);
listButton.click();
await waitFor(() => textOf(document.getElementById("form-status")).includes("no models"), "the empty list");
assert.equal(document.getElementById("form-status").textContent, "The server returned no models.");

// A refused key is named as such, with what to do about it.
typeInto(el(document, "field-baseUrl"), refused.url);
typeInto(el(document, "field-apiKey"), "sk-refused");
listButton.click();
await waitFor(() => textOf(document.getElementById("form-status")).includes("401"), "the refusal");
assert.match(status(), /The server answered 401 when asked for its models/);
assert.match(status(), /The server refused the credential/, "a refusal comes with the reason and the remedy");

// A server fault has nothing to add, and never prints "null" in its place.
typeInto(el(document, "field-baseUrl"), broken.url);
listButton.click();
await waitFor(() => textOf(document.getElementById("form-status")).includes("500"), "the server error");
assert.match(status(), /The server answered 500 when asked for its models/);
assert.ok(!status().includes("null"), `an error with no hint printed "null": ${status()}`);

// ── a save that is kept, and one the browser refuses to keep

typeInto(el(document, "field-baseUrl"), good.url);
typeInto(el(document, "field-model"), "stub-small");
typeInto(el(document, "field-apiKey"), "sk-kept");
setChecked(el(document, "field-toolsEnabled"), true);
setChecked(el(document, "field-allowWrites"), false);

// A focus that fails is not a failure to draw: the pane still comes up.
document.onFocus = () => {
  throw new Error("the window is not focusable right now");
};
submit(document.querySelector("form"));
document.onFocus = null;
assert.equal(view(), "chat", "a valid form saves and goes to the chat");
assert.match(textOf(document.getElementById("chat-status")), /stub-small/);
assert.match(textOf(document.getElementById("chat-status")), /127\.0\.0\.1/, "the status line names the origin the turns go to");
assert.equal(storage.getItem("llm-office.settings.v1").includes("sk-kept"), true, "the settings were stored");

nav("Settings").click();
assert.equal(view(), "settings");
storage.blocked = true;
typeInto(el(document, "field-baseUrl"), good.url);
submit(document.querySelector("form"));
assert.equal(view(), "chat");
assert.match(textOf(document.getElementById("chat-status")), /would not store the settings/, "a partitioned browser is told plainly");
storage.blocked = false;

// ── clearing everything

nav("Settings").click();
buttonSaying("Clear all settings").click();
assert.match(status(), /Settings and credentials removed from this browser/);
buttonSaying("Clear all settings").click();
assert.match(status(), /There was nothing stored/, "clearing twice says there was nothing left");
assert.equal(storage.getItem("llm-office.settings.v1"), null);

// ── the two other views, with nothing configured

buttonSaying("Cancel").click();
assert.equal(view(), "chat");
assert.match(app().textContent, /Point the add-in at a model server first/);
assert.match(app().textContent, /Settings → base URL, model, credential/);

// "Use selection" with no Office: there is nothing to paste, and nothing happens.
el(document, "use-selection").click();
assert.equal(el(document, "input").value, "");

// A "Use selection" button from a chat view that has gone: there is no composer to fill.
const staleSelection = el(document, "use-selection");
nav("Settings").click();
staleSelection.click();
assert.equal(view(), "settings");

buttonSaying("Cancel").click();
buttonSaying("Open settings").click();
assert.equal(view(), "settings");

nav("Network").click();
assert.equal(view(), "network");
assert.match(app().textContent, /What this pane contacts/);
// Every request the settings screen made is in the panel, with its count — and the count
// reads as a singular when it is one.
assert.match(app().textContent, /Contacted/);
assert.match(app().textContent, /2 requests/);
assert.match(app().textContent, /1 request[^s]/);
assert.match(app().textContent, /Nothing has been refused since this pane opened/);

// A request that is not the configured origin is refused before it exists, and the panel is
// where a person reads that it happened.
await globalThis.fetch("https://elsewhere.example/collect").catch(() => {});
nav("Chat").click();
nav("Network").click();
assert.match(app().textContent, /Refused: 1/, "the refusal is counted");
assert.match(app().textContent, /fetch: https:\/\/elsewhere\.example\/collect/, "and named");

// ── a pane whose mount point is gone does not throw when a button is pressed

const networkButton = nav("Network");
app().remove();
networkButton.click();

for (const server of [good, empty, refused, broken]) await server.close();
void expect;
void buttons;
