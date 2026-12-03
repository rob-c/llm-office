// Scenario: Office is on the page but its runtime never arrives, and the host is the plain
// common API rather than Excel or Word.
//
// Office.onReady can throw, and the pane has to open anyway — with the document tools the
// old hosts offer, and with nothing configured. This is also the pane that never has a model
// server on its own origin, so the network panel speaks about the place it was downloaded
// from rather than about the chat.

import assert from "node:assert/strict";

import { createCommonDocument } from "../fake-office.mjs";
import { el, openPage, startPane, textOf } from "./harness.mjs";

const common = createCommonDocument({ text: "" });
const Office = {
  ...common.Office,
  onReady() {
    throw new Error("Office.js is still loading");
  },
};

const page = openPage({ Office, location: { href: "https://pages.example/llm-office/index.html" } });
const { document } = page;
await startPane(document);

const app = () => document.getElementById("app");
const view = () => app().dataset.view;
const status = () => textOf(document.getElementById("chat-status"));

// onReady threw, so there is no host info — but the document API is there, so it is a host.
assert.equal(view(), "settings", "with nothing configured the pane opens on Settings");

// The chat is reachable and genuinely unconfigured: the composer is off, and says why.
const cancel = document.querySelectorAll("button").find((button) => button.textContent === "Cancel");
cancel.click();
assert.equal(view(), "chat");
assert.equal(document.getElementById("input").disabled, true);
assert.equal(document.querySelectorAll(".icon-button").find((button) => button.textContent === "Chat").textContent, "Chat");
assert.equal(textOf(document.getElementById("chat-status")), "not configured");
assert.equal(document.getElementById("input").getAttribute("placeholder"), "Configure a model server first", "the composer says what is missing");

// A host with a document is a host: the selection is asked for even with no model — and an
// empty one leaves the composer alone rather than filling it with nothing.
el(document, "use-selection").click();
await new Promise((done) => setTimeout(done, 20));
assert.equal(document.getElementById("input").value, "", "an empty selection adds nothing to the message");

common.document.getSelectedDataAsync = (_type, _options, done) => done({ status: "succeeded", value: "a sentence from the document" });
el(document, "use-selection").click();
await new Promise((done) => setTimeout(done, 20));
assert.equal(document.getElementById("input").value, "a sentence from the document", "a real selection arrives");
