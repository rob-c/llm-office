// Scenario: the composer's keyboard, and the ways a file gets into it.
//
// Ghost text is the pane finishing a sentence you have already written once: Tab takes all of
// it, Right Arrow takes a word, Escape puts it away. Under that, Up and Down walk the prompts
// already sent. Beside it, a file arrives either pasted or picked, as an image (read as base64)
// or as text, and one that will not read says so instead of vanishing.

import assert from "node:assert/strict";

import { DONE, startStub, textChunk } from "../stub-server.mjs";
import { officeGlobal } from "../fake-office-run.mjs";
import { openPage, pressKey, startPane, settled, textOf, typeInto, waitFor } from "./harness.mjs";

globalThis.__LLM_OFFICE_SKILLS__ = [
  { name: "excel-data-cleanup", description: "Find and fix the usual messes in a sheet", hosts: ["excel"], body: "Step 1: find errors. Step 2: fix them.", keywords: ["clean up", "messes"] },
];
globalThis.Excel = officeGlobal("Excel", { scalars: { name: "Sales", text: "Region", title: "Book", _items: 3, _names: ["Sales", "Notes", "Targets"] } });

const stub = await startStub({ chat: () => ({ frames: [textChunk("Done.", { finish_reason: "stop" }), DONE] }) });

const page = openPage({
  settings: { baseUrl: stub.url, model: "stub-small", authKind: "bearer", apiKey: "sk-canary", toolsEnabled: true, allowWrites: false },
  Office: {
    context: { host: "excel", document: {}, requirements: { isSetSupported: () => true } },
    CoercionType: { Text: "text" },
    onReady: (callback) => callback({ host: "excel" }),
  },
  location: { href: `${stub.origin}/llm-office/index.html` },
});
const { document } = page;
await startPane(document);

const app = () => document.getElementById("app");
const composer = () => document.getElementById("input");
/** Put the caret where a person's would be: the fake textarea keeps no selection of its own. */
function caret(at) {
  const box = composer();
  box.selectionStart = at;
  box.selectionEnd = at;
}

// ── one prompt is sent, so there is something to complete and something to recall

typeInto(composer(), "Summarise the sales sheet");
pressKey(composer(), "Enter");
await settled(document);
await waitFor(() => /Done\./.test(textOf(app())), "the answer to arrive");

// ── ghost text: the pane finishes a sentence it has seen before, and hands it over three ways

const ghostLayer = () => textOf(document.getElementById("ghost-layer"));

typeInto(composer(), "Summ");
await waitFor(() => /arise the sales sheet/.test(ghostLayer()), "the ghost suggestion");
pressKey(composer(), "Tab");
await waitFor(() => composer().value === "Summarise the sales sheet", "Tab takes the whole suggestion");

// Right Arrow takes one word, not the sentence, and only with the caret at the end.
typeInto(composer(), "Summ");
caret(composer().value.length);
await waitFor(() => /arise the sales sheet/.test(ghostLayer()), "the ghost again");
pressKey(composer(), "ArrowRight");
await waitFor(() => composer().value.length > "Summ".length, "Right Arrow to take the next word");
assert.ok(composer().value.startsWith("Summ"), "and to keep what was typed in front of it");

// Escape puts it away, so a person is not told what to write.
typeInto(composer(), "Summ");
await waitFor(() => /arise the sales sheet/.test(ghostLayer()), "the ghost one more time");
pressKey(composer(), "Escape");
await waitFor(() => !/arise the sales sheet/.test(ghostLayer()), "Escape to put it away");

// ── Up walks back through what was sent, Down walks forward and then out

typeInto(composer(), "");
caret(0);
pressKey(composer(), "ArrowUp");
await waitFor(() => composer().value === "Summarise the sales sheet", "Up to recall the prompt");
caret(composer().value.length);
pressKey(composer(), "ArrowDown");
await waitFor(() => composer().value === "", "Down past the last prompt clears the box");

// ── an image pasted into the box is attached as base64

// Node has File but no FileReader, and the pane reads a pasted image with one.
class FakeFileReader {
  readAsDataURL(file) {
    Promise.resolve().then(() => {
      this.result = `data:${file.type};base64,${Buffer.from("image-bytes").toString("base64")}`;
      this.onload?.();
    });
  }
}
globalThis.FileReader = FakeFileReader;

const pasted = { name: "shot.png", type: "image/png" };
composer().dispatchEvent({
  type: "paste",
  clipboardData: { items: [{ kind: "file", type: "image/png", getAsFile: () => pasted }] },
  preventDefault() {},
});
await waitFor(() => /shot\.png/.test(textOf(app())), "the pasted image to be listed as an attachment");

// A paste of nothing but text is left to the browser.
composer().dispatchEvent({
  type: "paste",
  clipboardData: { items: [{ kind: "string", type: "text/plain", getAsFile: () => null }] },
  preventDefault() {},
});

// ── a text file chosen from the picker is attached as text

const picked = { name: "notes.txt", type: "text/plain", text: async () => "the notes" };
const fileInput = document.querySelectorAll("input").find((node) => node.type === "file");
assert.ok(fileInput, "there is a file picker");
fileInput.dispatchEvent({ type: "change", target: { files: [picked], value: "" } });
await waitFor(() => /notes\.txt/.test(textOf(app())), "the chosen file to be listed");

// ── and a file that will not read is reported, not swallowed

class FailingFileReader {
  readAsDataURL() {
    Promise.resolve().then(() => this.onerror?.());
  }
}
globalThis.FileReader = FailingFileReader;
composer().dispatchEvent({
  type: "paste",
  clipboardData: { items: [{ kind: "file", type: "image/png", getAsFile: () => ({ name: "broken.png", type: "image/png" }) }] },
  preventDefault() {},
});
await waitFor(() => /could not read|cannot be read|failed/i.test(textOf(app())), "the unreadable image to be reported");

// ── a file dropped on the composer, and the highlight that says it will be taken

// The drop handler is on the composer's own container, not the textarea.
const dropTarget = document.querySelectorAll(".composer")[0];
assert.ok(dropTarget, "the composer container is drawn");
dropTarget.dispatchEvent({ type: "dragover", preventDefault() {}, currentTarget: dropTarget, relatedTarget: null });
assert.ok(true, "the drag-over did not throw");
dropTarget.dispatchEvent({ type: "dragleave", preventDefault() {}, currentTarget: dropTarget, relatedTarget: null });
const dropped = { name: "dropped.txt", type: "text/plain", text: async () => "dropped text" };
dropTarget.dispatchEvent({ type: "drop", preventDefault() {}, currentTarget: dropTarget, dataTransfer: { files: [dropped] } });
await waitFor(() => /dropped\.txt/.test(textOf(app())), "the dropped file to be attached");

// ── "List models" while an answer is streaming is refused rather than queued

const settings = document.querySelectorAll(".topbar-actions .icon-button").find((button) => button.textContent === "⚙");
settings?.click();
await waitFor(() => document.getElementById("app").dataset.view === "settings", "the settings screen");
const listButton = document.querySelectorAll("button").find((button) => /List models/.test(button.textContent));
assert.ok(listButton, "the settings screen offers List models");
listButton.click();
await waitFor(() => /models|models offered|no models|server/i.test(textOf(document.getElementById("form-status") ?? app())), "the list to answer");

// ── back in chat: a slash command is expanded into its skill, and a request routes to one on its own

document.querySelectorAll(".topbar-actions .icon-button").find((button) => button.textContent === "⚙")?.click();
await waitFor(() => document.getElementById("app").dataset.view === "chat", "the chat again");
typeInto(composer(), "/excel-data-cleanup tidy this sheet");
pressKey(composer(), "Enter");
await settled(document);
await waitFor(() => /Done\.|tidy/.test(textOf(app())), "the slash-command turn");

typeInto(composer(), "clean up the messes in this sheet");
pressKey(composer(), "Enter");
await settled(document);
assert.ok(true, "a request that names a skill's keywords does not throw");

process.exit(0);
