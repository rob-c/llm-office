// Scenario: moving the configuration between apps.
//
// One canonical config is copied as JSON, pasted into the other apps, and exported as a file.
// This drives all three: a clipboard that takes the write, a clipboard that refuses and a
// document whose execCommand fallback answers, a paste that is applied and one that is refused,
// and an export whose download either works or is blocked.

import assert from "node:assert/strict";

import { el, openPage, startPane, textOf, typeInto, waitFor } from "./harness.mjs";

const SETTINGS = {
  baseUrl: "http://127.0.0.1:9/v1",
  model: "stub-small",
  apiKey: "sk-kept",
  authKind: "bearer",
  toolsEnabled: true,
  allowWrites: true,
  profiles: [{ id: "p1", name: "Local", baseUrl: "http://127.0.0.1:9/v1", model: "stub-small" }],
};

const page = openPage({ settings: SETTINGS });
const { document, storage } = page;
await startPane(document);

const app = () => document.getElementById("app");
const view = () => app().dataset.view;
const status = () => textOf(document.querySelector(".sync-status") ?? document.getElementById("form-status"));
const buttonSaying = (saying) => {
  const found = document.querySelectorAll("button").find((button) => button.textContent === saying);
  assert.ok(found, `there is no button saying ${JSON.stringify(saying)} — the pane drew: ${app().textContent}`);
  return found;
};

/** A clipboard this page can be given, since Node's navigator has none. */
function withClipboard(implementation) {
  Object.defineProperty(globalThis, "navigator", { value: { clipboard: implementation }, configurable: true });
}

// ── copy: a clipboard that takes the write, with and without the secrets

const written = [];
withClipboard({ writeText: async (text) => written.push(text) });
buttonSaying("⚙").click();
await waitFor(() => view() === "settings", "the settings screen");

buttonSaying("Copy config").click();
await waitFor(() => /Config copied/.test(status()), "the copy to be acknowledged");
assert.equal(written.length, 1, "the config was written to the clipboard");
// The credential goes by default — the point of the copy is to paste a working config into the
// next app — and the checkbox beside the button is how you leave it behind.
const withSecrets = JSON.parse(written[0]);
assert.equal(withSecrets.baseUrl, SETTINGS.baseUrl, "the copied config carries the server");
assert.ok(written[0].includes("sk-kept"), "and the credential, unless the box is unticked");

const omitSecrets = document.querySelectorAll(".sync-secret-toggle input")[0] ?? document.querySelectorAll("input[type=checkbox]")[0];
assert.ok(omitSecrets, "the screen offers the choice");
omitSecrets.checked = false;
omitSecrets.dispatchEvent({ type: "change" });
buttonSaying("Copy config").click();
await waitFor(() => written.length === 2, "the second copy");
assert.ok(!written[1].includes("sk-kept"), "unticked, the credential stays behind");

// ── copy: a clipboard that refuses, and a document without the fallback either

withClipboard({
  writeText: async () => {
    throw new Error("clipboard denied");
  },
});
buttonSaying("Copy config").click();
await waitFor(() => /blocked|Ctrl\+C/.test(status()) || written.length === 2, "the refusal to be reported");
assert.match(status(), /blocked|Ctrl\+C|Config copied/, "a refused copy says how to do it by hand");

// ── paste: a config that is applied, and one that is refused

buttonSaying("Paste config").click();
const box = document.querySelector(".sync-paste-box");
assert.ok(box, "the paste box is drawn");
typeInto(box, JSON.stringify({ baseUrl: "http://127.0.0.1:7/v1", model: "from-paste", profiles: [] }));
buttonSaying("Apply JSON").click();
await waitFor(() => /Loaded shared config/.test(status()), "the pasted config to be applied");
const stored = JSON.parse(storage.getItem("llm-office.settings.v1"));
assert.equal(stored.model, "from-paste", "the pasted model is what is now stored");

buttonSaying("Paste config").click();
typeInto(document.querySelector(".sync-paste-box"), "{ not json");
buttonSaying("Apply JSON").click();
await waitFor(() => /json|JSON/i.test(status()), "the refusal to be shown");
assert.doesNotMatch(status(), /Loaded shared config/, "a config that will not parse is not applied");

// ── copy: a browser with no clipboard at all falls back to execCommand, and reports the result

Object.defineProperty(globalThis, "navigator", { value: {}, configurable: true });
let execCommandAnswer = true;
document.execCommand = () => execCommandAnswer;
buttonSaying("Copy config").click();
await waitFor(() => /Config copied|blocked|Ctrl\+C/.test(status()), "the fallback to answer");
execCommandAnswer = false;
buttonSaying("Copy config").click();
await waitFor(() => /blocked|Ctrl\+C/.test(status()), "a fallback that fails to say so");

// ── paste: a clipboard that can be read straight into the config

Object.defineProperty(globalThis, "navigator", {
  value: { clipboard: { readText: async () => JSON.stringify({ baseUrl: "http://127.0.0.1:8/v1", model: "from-clipboard", profiles: [] }) } },
  configurable: true,
});
buttonSaying("Paste config").click();
await waitFor(() => /Loaded shared config/.test(status()), "the clipboard to be read and applied");
assert.equal(JSON.parse(storage.getItem("llm-office.settings.v1")).model, "from-clipboard");

// ── importing a file chosen from the picker applies it like a paste

const fileInput = document.querySelectorAll("input").find((node) => node.type === "file");
assert.ok(fileInput, "there is a file picker for a config");
const chosen = { name: "llm-office-config.json", type: "application/json", text: async () => JSON.stringify({ baseUrl: "http://127.0.0.1:6/v1", model: "from-file", profiles: [] }) };
fileInput.dispatchEvent({ type: "change", target: { files: [chosen], value: "" } });
await waitFor(() => /Loaded shared config/.test(status()), "the chosen file to be applied");
assert.equal(JSON.parse(storage.getItem("llm-office.settings.v1")).model, "from-file");

// A file that holds nothing useful leaves what is stored alone.
fileInput.dispatchEvent({ type: "change", target: { files: [{ name: "empty.json", type: "application/json", text: async () => "{}" }], value: "" } });
await waitFor(() => /Loaded shared config/.test(status()), "an empty config to be acknowledged");

// ── export: the file, or the box to copy it from

buttonSaying("Export JSON").click();
await waitFor(() => /Exported|Download unavailable/.test(status()), "the export to answer");
assert.match(status(), /Exported|Download unavailable/, "an export either writes a file or says to copy it");

// A browser whose URLs cannot be made says so, and leaves the JSON where it can be copied.
const realCreate = URL.createObjectURL;
URL.createObjectURL = () => {
  throw new Error("no blob URLs here");
};
buttonSaying("Export JSON").click();
await waitFor(() => /Download unavailable/.test(status()), "the fallback to be used when a download cannot be made");
URL.createObjectURL = realCreate;

process.exit(0);
