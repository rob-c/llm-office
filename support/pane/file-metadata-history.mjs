// Scenario: hidden Office file metadata (boot restore, passphrase lock/unlock, scrub),
// encrypted history export/import, Markdown changelog copy fallbacks, filter tabs, and row actions.

import assert from "node:assert/strict";
import { DOC_SETTINGS_KEY, encryptEnvelope, exportHistoryJson, normaliseRecord } from "../../src/core/history.js";
import { DONE, startStub, textChunk, toolChunk } from "../stub-server.mjs";
import { officeGlobal } from "../fake-office-run.mjs";
import { openPage, startPane, settled, textOf, typeInto, waitFor } from "./harness.mjs";

const realSetTimeout = globalThis.setTimeout;
const revokeCallbacks = [];
globalThis.setTimeout = (fn, ms, ...rest) => {
  if (ms === 1000) revokeCallbacks.push(fn);
  return realSetTimeout(fn, ms, ...rest);
};

globalThis.Excel = officeGlobal("Excel", {
  scalars: { name: "Sheet1", address: "Sheet1!A1:B2", text: "Val", title: "Book", _items: 1, _names: ["Sheet1"] },
});

// Pre-seed an unlocked hidden file metadata envelope so boot() restores it automatically.
const seededRecord = normaliseRecord({
  id: "conv_seeded_file",
  title: "Seeded from file",
  host: "excel",
  docId: "doc_seeded",
  transcript: [
    { kind: "assistant", text: "Orphan assistant." },
    { kind: "assistant", text: "" },
    { kind: "user", text: "Initial file prompt" },
    { kind: "assistant", text: "Initial file answer." },
  ],
  journal: [
    { changeId: "j1", verb: "excel.write_range", preview: "Write A1", reverted: false, at: "2026-06-01T10:00:00Z" },
    { changeId: "j2", verb: "excel.write_range", preview: "Write A2", reverted: true, at: "2026-06-01T10:01:00Z" },
  ],
});
const seededEnvelope = await encryptEnvelope(seededRecord);

const docSettingsMap = new Map([[DOC_SETTINGS_KEY, JSON.stringify(seededEnvelope)]]);
let failSaveAsync = false;
let throwRawOnSet = false;
let throwRawOnGet = false;
let throwRawOnRemove = false;

const stub = await startStub({
  chat: (payload) => {
    const last = (payload?.messages ?? []).at(-1);
    if (last?.role === "tool") return { frames: [textChunk("Updated A1.", { finish_reason: "stop" }), DONE] };
    return {
      frames: [
        toolChunk(0, { id: "c1", name: "excel.write_range", args: JSON.stringify({ address: "A1", values: [[42]] }) }),
        textChunk("", { finish_reason: "tool_calls" }),
        DONE,
      ],
    };
  },
});

const page = openPage({
  settings: { baseUrl: stub.url, model: "stub-small", authKind: "bearer", apiKey: "sk-canary", toolsEnabled: true, allowWrites: true },
  Office: {
    context: {
      host: "excel",
      document: {
        settings: {
          get: (k) => {
            if (throwRawOnGet) {
              throwRawOnGet = false;
              throw {};
            }
            return docSettingsMap.get(k) ?? null;
          },
          set: (k, v) => {
            if (throwRawOnSet) {
              throwRawOnSet = false;
              throw {};
            }
            docSettingsMap.set(k, v);
          },
          remove: (k) => {
            if (throwRawOnRemove) {
              throwRawOnRemove = false;
              throw {};
            }
            docSettingsMap.delete(k);
          },
          saveAsync: (cb) =>
            cb(failSaveAsync ? { status: "failed", error: { message: "read-only file" } } : { status: "succeeded" }),
        },
      },
      requirements: { isSetSupported: () => true },
    },
    CoercionType: { Text: "text" },
    onReady: (cb) => cb({ host: "excel" }),
  },
  location: { href: `${stub.origin}/llm-office/index.html` },
});
const { document } = page;
await startPane(document);

const app = () => document.getElementById("app");
const openHistory = async () => {
  const btn = document.querySelectorAll(".topbar-actions .icon-button").find((b) => /↺/.test(b.textContent));
  assert.ok(btn, "history button exists");
  btn.click();
  await waitFor(() => app().dataset.view === "history", "history view");
};

// 1. Boot restored the hidden file metadata conversation automatically
await waitFor(() => /Initial file answer/.test(textOf(app())), "restored transcript from file metadata");

// 2. Open History view: active changelog card should show both applied and reverted entries
await openHistory();
assert.match(textOf(app()), /Active changelog \(2\)/);
assert.match(textOf(app()), /\(reverted\)/);

// Toggle History button while already in history view -> returns to chat, then reopen
document.querySelectorAll(".topbar-actions .icon-button").find((b) => /↺/.test(b.textContent)).click();
await waitFor(() => app().dataset.view === "chat", "toggled back to chat via history button");
await openHistory();

// 3. Filter buttons: "This file" and "All"
const allBtn = () => document.querySelectorAll("button").find((b) => /^All \(/.test(b.textContent));
const thisFileBtn = () => document.querySelectorAll("button").find((b) => b.textContent === "This file");
allBtn().click();
await waitFor(() => allBtn()?.classList.contains("on"), "All filter selected");
thisFileBtn().click();
await waitFor(() => thisFileBtn()?.classList.contains("on"), "This file filter selected");

// 4. Passphrase input + in-file save toggle (first with saveAsync failing, then succeeding with passphrase, then without passphrase)
const passInput = () => document.querySelectorAll("input").find((n) => n.type === "password");
const fileCheckbox = () => document.querySelectorAll("input").find((n) => n.type === "checkbox");

typeInto(passInput(), "secret-pass");
// Trigger save error with non-Error object (hits err?.message ?? err) and with Error
throwRawOnSet = true;
fileCheckbox().checked = true;
fileCheckbox().dispatchEvent({ type: "change", target: fileCheckbox() });
await waitFor(() => /Could not save hidden file metadata/.test(textOf(app())), "raw save error notice");

failSaveAsync = true;
fileCheckbox().checked = true;
fileCheckbox().dispatchEvent({ type: "change", target: fileCheckbox() });
await waitFor(() => /read-only file/.test(textOf(app())), "save error notice");

// Now succeed with passphrase -> locks file metadata -> Unlock button appears!
failSaveAsync = false;
fileCheckbox().checked = true;
fileCheckbox().dispatchEvent({ type: "change", target: fileCheckbox() });
await waitFor(() => /Saved passphrase-locked history/.test(textOf(app())), "passphrase-locked save notice");
await waitFor(() => document.querySelectorAll("button").some((b) => b.textContent === "Unlock from file"), "Unlock button appears");

// Try unlocking with non-Error throw -> fallback message
throwRawOnGet = true;
document.querySelectorAll("button").find((b) => b.textContent === "Unlock from file").click();
await waitFor(() => /Could not unlock hidden file metadata/.test(textOf(app())), "raw unlock error");

// Try unlocking with wrong passphrase -> error
typeInto(passInput(), "wrong-pass");
document.querySelectorAll("button").find((b) => b.textContent === "Unlock from file").click();
await waitFor(() => /Incorrect passphrase|could not/i.test(textOf(app())), "wrong passphrase error");

// Unlock with right passphrase -> returns to chat
typeInto(passInput(), "secret-pass");
document.querySelectorAll("button").find((b) => b.textContent === "Unlock from file").click();
await waitFor(() => app().dataset.view === "chat", "returned to chat after unlock");

// Back to history: save WITHOUT passphrase, then scrub (failing once, then succeeding)
await openHistory();
typeInto(passInput(), "");
fileCheckbox().checked = true;
fileCheckbox().dispatchEvent({ type: "change", target: fileCheckbox() });
await waitFor(() => /Saved encrypted history into hidden file metadata/.test(textOf(app())), "unencrypted-passphrase save notice");

// Uncheck checkbox (saveToFile = false)
fileCheckbox().checked = false;
fileCheckbox().dispatchEvent({ type: "change", target: fileCheckbox() });
await new Promise((r) => setTimeout(r, 30));

// Scrub error paths (raw non-Error + Error)
throwRawOnRemove = true;
document.querySelectorAll("button").find((b) => b.textContent === "Scrub from file").click();
await waitFor(() => /Could not scrub file metadata/.test(textOf(app())), "raw scrub error notice");

failSaveAsync = true;
document.querySelectorAll("button").find((b) => b.textContent === "Scrub from file").click();
await waitFor(() => /read-only file/.test(textOf(app())), "scrub error notice");

// Scrub success path
failSaveAsync = false;
document.querySelectorAll("button").find((b) => b.textContent === "Scrub from file").click();
await waitFor(() => /Scrubbed hidden history/.test(textOf(app())), "scrubbed notice");

// 5. Copy changelog: (a) via navigator.clipboard, (b) via document.execCommand fallback, (c) blocked/throwing
let copiedText = "";
Object.defineProperty(globalThis, "navigator", {
  value: { clipboard: { writeText: async (t) => { copiedText = t; } } },
  configurable: true,
});
const copyBtn = () => document.querySelectorAll("button").find((b) => b.textContent === "Copy changelog");
copyBtn().click();
await waitFor(() => /Copied Markdown changelog/.test(textOf(app())), "copied via clipboard");
assert.match(copiedText, /Initial file prompt/);

// Fallback via document.execCommand
Object.defineProperty(globalThis, "navigator", { value: {}, configurable: true });
let execCalled = false;
document.execCommand = () => {
  execCalled = true;
  return true;
};
copyBtn().click();
await waitFor(() => execCalled, "copied via execCommand");

// Blocked clipboard -> error message
document.execCommand = () => {
  throw new Error("blocked");
};
copyBtn().click();
await waitFor(() => /Clipboard copy was blocked/.test(textOf(app())), "clipboard blocked notice");

// 6. Export encrypted JSON: without passphrase, with passphrase, and URL.createObjectURL error
const origCreate = URL.createObjectURL;
const origRevoke = URL.revokeObjectURL;
URL.createObjectURL = () => "blob:test-archive";
URL.revokeObjectURL = () => {};
const exportBtn = () => document.querySelectorAll("button").find((b) => b.textContent === "Export encrypted JSON");
exportBtn().click();
await waitFor(() => /Exported encrypted/.test(textOf(app())), "exported without passphrase");

typeInto(passInput(), "exp-pw");
exportBtn().click();
await waitFor(() => /Exported passphrase-encrypted/.test(textOf(app())), "exported with passphrase");
for (const fn of revokeCallbacks.splice(0)) fn();

URL.createObjectURL = () => {
  throw {};
};
exportBtn().click();
await waitFor(() => /Could not export conversation archive/.test(textOf(app())), "raw export error notice");

URL.createObjectURL = () => {
  throw new Error("blob blocked");
};
exportBtn().click();
await waitFor(() => /blob blocked/.test(textOf(app())), "export error notice");
URL.createObjectURL = origCreate;
URL.revokeObjectURL = origRevoke;

// Click "Import JSON" button to trigger hidden file input click
document.querySelectorAll("button").find((b) => b.textContent === "Import JSON").click();

// 7. Import JSON via file input: empty files, locked archive -> PASSPHRASE_REQUIRED, corrupt JSON, non-Error throw, valid 1-edit & 2-edit archives
const fileInput = () => document.querySelectorAll("input").find((n) => n.type === "file");
const triggerFile = (file) => {
  const inp = fileInput();
  inp.dispatchEvent({ type: "change", target: { files: file ? [file] : [], value: "" } });
};

triggerFile(null); // empty -> early return

const lockedJson = await exportHistoryJson(normaliseRecord({ id: "conv_imp_locked", title: "Locked Imp", journal: [{ verb: "excel.write_range", preview: "x" }] }), { passphrase: "unlock-me" });
const multiEditJson = await exportHistoryJson(
  normaliseRecord({
    id: "conv_imp_multi",
    title: "Multi Imp",
    journal: [
      { verb: "excel.write_range", preview: "a" },
      { verb: "excel.write_range", preview: "b" },
    ],
  }),
);
typeInto(passInput(), "");
triggerFile({ text: async () => lockedJson });
await waitFor(() => /That archive is locked/.test(textOf(app())), "locked import error");

triggerFile({ text: async () => "{corrupt" });
await waitFor(() => /not valid JSON/i.test(textOf(app())), "corrupt import error");

triggerFile({ text: async () => { throw "plain string import fail"; } });
await waitFor(() => /plain string import fail/.test(textOf(app())), "string import error");

// Valid import with 2 edits (plural "edits")
triggerFile({ text: async () => multiEditJson });
await waitFor(() => app().dataset.view === "chat", "imported 2-edit archive returns to chat");
await openHistory();

// Valid import with 1 edit (singular "edit") & passphrase -> loads & returns to chat
typeInto(passInput(), "unlock-me");
triggerFile({ text: async () => lockedJson });
await waitFor(() => app().dataset.view === "chat", "imported archive returns to chat");

// 8. Back to History -> row Export, stale Open (null rec), row Delete (×), and checkbox on empty chat
await openHistory();
allBtn().click();
await waitFor(() => document.querySelectorAll("button").some((b) => b.textContent === "Export"), "saved row Export button");
URL.createObjectURL = () => "blob:row-export";
URL.revokeObjectURL = () => {};
document.querySelectorAll("button").find((b) => b.textContent === "Export").click();
await waitFor(() => /Exported/.test(textOf(app())), "row export completed");

const staleOpenBtn = document.querySelectorAll("button").find((b) => b.textContent === "Open");
// Delete every saved conversation via × button
for (;;) {
  const delBtn = document.querySelectorAll("button").find((b) => b.textContent === "×");
  if (!delBtn) break;
  delBtn.click();
  await new Promise((r) => setTimeout(r, 40));
}
await waitFor(() => /No saved conversations yet/.test(textOf(app())), "empty history list after deletes");
// Click stale Open button after item was removed -> historyStore.load returns null -> early return
staleOpenBtn.click();
await new Promise((r) => setTimeout(r, 30));

// Back to chat -> New chat (empty transcript & journal) -> open History -> toggle saveToFile checkbox when empty
document.querySelectorAll("button").find((b) => b.textContent === "Back to chat").click();
await waitFor(() => app().dataset.view === "chat", "back to chat");
document.querySelectorAll(".topbar-actions .icon-button").find((b) => b.textContent === "+")?.click();
await waitFor(() => !document.querySelectorAll(".topbar-actions .icon-button").some((b) => b.textContent === "+"), "new empty chat");
await openHistory();
fileCheckbox().checked = true;
fileCheckbox().dispatchEvent({ type: "change", target: fileCheckbox() });
await new Promise((r) => setTimeout(r, 30));

process.exit(0);
