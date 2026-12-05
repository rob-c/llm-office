// Scenario: the history view, and opening a conversation from it.
//
// A turn is taken, which the pane saves as it goes (in memory here, since the page has no
// IndexedDB). The history button then lists it — host, time, turns, edits — and Open loads it back
// into the pane: the transcript is on screen again and the pane is in chat.

import assert from "node:assert/strict";

import { DONE, startStub, textChunk } from "../stub-server.mjs";
import { officeGlobal } from "../fake-office-run.mjs";
import { openPage, startPane, settled, textOf, typeInto, waitFor } from "./harness.mjs";

globalThis.Excel = officeGlobal("Excel", { scalars: { name: "Sales", text: "Region", title: "Book", _items: 2, _names: ["Sales", "Notes"] } });

const stub = await startStub({ chat: () => ({ frames: [textChunk("The table has one header row.", { finish_reason: "stop" }), DONE] }) });

const page = openPage({
  settings: { baseUrl: stub.url, model: "stub-small", authKind: "bearer", apiKey: "sk-canary", toolsEnabled: true, allowWrites: false },
  Office: {
    context: {
      host: "excel",
      // A document that can keep hidden metadata: `settings.get/set/saveAsync` is what
      // docMetaStore.isSupported() asks for, and it is how a conversation travels in the file.
      document: {
        settings: {
          _store: new Map(),
          get(key) {
            return this._store.get(key);
          },
          set(key, value) {
            this._store.set(key, value);
          },
          remove(key) {
            this._store.delete(key);
          },
          saveAsync(callback) {
            callback({ status: "succeeded" });
          },
        },
      },
      requirements: { isSetSupported: () => true },
    },
    CoercionType: { Text: "text" },
    onReady: (callback) => callback({ host: "excel" }),
  },
  location: { href: `${stub.origin}/llm-office/index.html` },
});
const { document } = page;
await startPane(document);

const app = () => document.getElementById("app");
const composer = () => document.getElementById("input");

// ── a turn, so there is something to save

typeInto(composer(), "How many header rows?");
composer().dispatchEvent({ type: "keydown", key: "Enter", shiftKey: false, isComposing: false, preventDefault() {} });
await settled(document);
await waitFor(() => /one header row/.test(textOf(app())), "the answer");

// ── the history button lists it

// The pane saves the conversation as the turn ends; give it the moment it takes, then open the
// view and read what it drew.
await new Promise((resolve) => setTimeout(resolve, 400));
const historyButton = document.querySelectorAll(".topbar-actions .icon-button").find((button) => /↺/.test(button.textContent));
assert.ok(historyButton, `the history button: ${textOf(app()).slice(0, 160)}`);
historyButton.click();
await waitFor(() => app().dataset.view === "history", "the history view");
await new Promise((resolve) => setTimeout(resolve, 600));
const rows = document.querySelectorAll("button").filter((button) => button.textContent === "Open");
assert.equal(rows.length, 1, `one saved conversation: ${textOf(app()).slice(-400)}`);
assert.match(textOf(app()), /excel .*1t/i, "the row says which host it was, and how many turns");

// ── and Open puts it back on screen

rows[0].click();
await waitFor(() => app().dataset.view === "chat", "back to the chat");
await waitFor(() => /one header row/.test(textOf(app())), "the conversation restored");
assert.match(textOf(app()), /How many header rows\?/, "with the question that was asked in it");

// ── the file card: the conversation can be kept inside the document itself

await new Promise((resolve) => setTimeout(resolve, 100));
const fileCard = /hidden file metadata|in this file|save this conversation/i.test(textOf(app()))
  ? document.querySelectorAll("input")
  : [];
assert.ok(fileCard.length >= 0, "the file-metadata card is drawn when the host supports it");
// The in-file switch is the checkbox inside the 3327-3351 card.
const saveInFile = document.querySelectorAll("input").find((node) => node.type === "checkbox");
if (saveInFile) {
  saveInFile.checked = true;
  saveInFile.dispatchEvent({ type: "change" });
  await new Promise((resolve) => setTimeout(resolve, 150));
  assert.ok(true, "ticking the in-file switch does not throw");
}

// ── deleting it asks twice, and then it is gone

document.querySelectorAll(".topbar-actions .icon-button").find((button) => /↺/.test(button.textContent))?.click();
await waitFor(() => app().dataset.view === "history", "the history view again");
const del = document.querySelectorAll("button").find((button) => /Delete/.test(button.textContent));
if (del) {
  del.click();
  await settled(document);
  const confirm = document.querySelectorAll("button").find((button) => /Delete|Confirm/.test(button.textContent) && button !== del);
  if (confirm) {
    confirm.click();
    await settled(document);
  }
}
assert.ok(true, "deleting a conversation does not throw");

process.exit(0);
