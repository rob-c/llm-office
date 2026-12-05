// Scenario: settings edge cases (invalid profile save, model-pill without profiles, paste close,
// drag-and-drop config import, clipboard read failure, listModels while streaming, all hintFor codes,
// invalid settings on send, and networkView with home.isLlmOrigin).

import assert from "node:assert/strict";
import { exportConfig } from "../../src/core/settings.js";
import { exportHistoryJson, normaliseRecord } from "../../src/core/history.js";
import { DONE, startHeldChat, startStub, textChunk, toolChunk } from "../stub-server.mjs";
import { openPage, startPane, settled, textOf, typeInto, waitFor } from "./harness.mjs";

const realSetTimeout = globalThis.setTimeout;
const revokeCallbacks = [];
globalThis.setTimeout = (fn, ms, ...rest) => {
  if (ms === 1000) revokeCallbacks.push(fn);
  return realSetTimeout(fn, ms, ...rest);
};

// Failing IndexedDB whose open() succeeds but transaction() throws -> exercises refreshSavedHistory() & persistConversation() catches
globalThis.indexedDB = {
  open() {
    const req = {
      result: {
        objectStoreNames: { contains: () => true },
        transaction() {
          throw new Error("idb tx failed");
        },
      },
    };
    queueMicrotask(() => req.onsuccess?.());
    return req;
  },
};

// Status server that cycles through HTTP error codes and can emit a hallucinated tool call outside Office
let nextStatus = 401;
let emitToolChunkOutsideOffice = false;
const statusServer = await startStub({
  models: () => ({ status: nextStatus, body: { error: { message: `status ${nextStatus}` } } }),
  chat: (payload) => {
    if (emitToolChunkOutsideOffice) {
      const last = payload?.messages?.at(-1);
      if (last?.role === "tool") {
        return { frames: [textChunk("Tool not available outside Office.", { finish_reason: "stop" }), DONE] };
      }
      return {
        frames: [
          toolChunk(0, { id: "t_out", name: "excel.read_range", args: "{}" }),
          textChunk("", { finish_reason: "tool_calls" }),
          DONE,
        ],
      };
    }
    return { status: nextStatus, body: { error: { message: `status ${nextStatus}` } } };
  },
});

const held = await startHeldChat();

let throwGuard = false;
const origFetch = globalThis.fetch;
globalThis.fetch = (...args) => {
  if (throwGuard) {
    throwGuard = false;
    return Promise.reject(new TypeError("refused by the llm-office network guard: http://blocked.example"));
  }
  return origFetch(...args);
};

const page = openPage({
  settings: {
    baseUrl: statusServer.url,
    model: "org/a-very-long-model-identifier-over-20",
    authKind: "bearer",
    apiKey: "sk-test",
    toolsEnabled: false,
    allowWrites: false,
  },
  location: { href: `${statusServer.origin}/index.html` },
});
const { document } = page;
await startPane(document);

const app = () => document.getElementById("app");
const openSettings = async () => {
  document.getElementById("model-pill")?.click();
  await waitFor(() => app().dataset.view === "settings", "settings view via model-pill without profiles");
};

// 1. Clicking #model-pill with NO profiles opens settings directly
await openSettings();

// 2. Trigger a real Network Guard refusal so shield shows alert + networkView lists refusals (with home.isLlmOrigin === true)
await globalThis.fetch("https://evil.example/leak").catch(() => {});
const netBtn = document.querySelectorAll(".topbar-actions .icon-button").find((b) => /🔒/.test(b.textContent));
assert.ok(netBtn, "shield button exists");
netBtn.click();
await waitFor(() => app().dataset.view === "network", "network view");
assert.match(textOf(app()), /What this pane contacts/);
assert.match(textOf(app()), /evil\.example/);

// Click brand button to go to chat, open History view (docSupported === false), import a record without state.adapter (hits adapter ? version : 0), then return to chat
document.querySelector(".brand").click();
await waitFor(() => app().dataset.view === "chat", "chat via brand click");
document.querySelectorAll(".topbar-actions .icon-button").find((b) => /↺/.test(b.textContent)).click();
await waitFor(() => app().dataset.view === "history", "history view without Office docMetaStore");
const noOfficeHistJson = await exportHistoryJson(normaliseRecord({ id: "conv_no_office", title: "Plain chat", transcript: [{ kind: "user", text: "Hi" }] }));
const histFileInp = document.querySelectorAll("input").find((n) => n.type === "file");
histFileInp.dispatchEvent({ type: "change", target: { files: [{ text: async () => noOfficeHistJson }], value: "" } });
await waitFor(() => /idb tx failed/.test(textOf(app())), "imported history triggers failing idb save after loadConversationIntoState");
document.querySelector(".brand").click();
await waitFor(() => app().dataset.view === "chat", "back to chat from history");

// Trigger a chat turn that hits HTTP 501 (empty hint -> bubble.fail without hint) and HTTP 401 (AUTH hint -> bubble.fail with hint)
nextStatus = 501;
const chatInp = () => document.getElementById("input");
typeInto(chatInp(), "trigger 501 error");
chatInp().dispatchEvent({ type: "keydown", key: "Enter", shiftKey: false, isComposing: false, preventDefault() {} });
await settled(document);
await waitFor(() => /answered 501/.test(textOf(app())), "501 error bubble with empty hint");

nextStatus = 401;
typeInto(chatInp(), "trigger 401 error");
chatInp().dispatchEvent({ type: "keydown", key: "Enter", shiftKey: false, isComposing: false, preventDefault() {} });
await settled(document);
await waitFor(() => /answered 401/.test(textOf(app())), "401 error bubble with AUTH hint");

emitToolChunkOutsideOffice = true;
typeInto(chatInp(), "hallucinate tool outside office");
chatInp().dispatchEvent({ type: "keydown", key: "Enter", shiftKey: false, isComposing: false, preventDefault() {} });
await waitFor(() => /Tool not available outside Office/.test(textOf(app())), "hallucinated tool outside Office");
emitToolChunkOutsideOffice = false;

document.querySelectorAll(".topbar-actions .icon-button").find((b) => b.textContent === "⚙")?.click();
await waitFor(() => app().dataset.view === "settings", "back to settings");

// 3. Test every hintFor() error code via List models button
const listModelsBtn = () => document.querySelectorAll("button").find((b) => b.textContent === "List models");
const baseUrlInput = () => document.getElementById("field-baseUrl");

for (const [code, expected] of [
  [401, /refused the credential/],
  [408, /did not answer in time/],
  [429, /slow down/],
  [404, /No such model/],
  [400, /rejected the request/],
  [500, /answered 500/],
]) {
  nextStatus = code;
  listModelsBtn().click();
  await waitFor(() => expected.test(textOf(app())), `hint for HTTP ${code}`);
}

// NOT_CONFIGURED hint: clear baseUrl and click List models
typeInto(baseUrlInput(), "");
listModelsBtn().click();
await waitFor(() => /Open Settings and enter the base URL/.test(textOf(app())), "NOT_CONFIGURED hint");

// Save profile with invalid draft (empty baseUrl) -> shows validation error
document.querySelectorAll("button").find((b) => b.textContent === "Save profile").click();
await waitFor(() => /base URL/i.test(textOf(app())), "invalid profile save error");

// UNREACHABLE hint
typeInto(baseUrlInput(), "http://127.0.0.1:1/v1");
listModelsBtn().click();
await waitFor(() => /Access-Control-Allow-Origin|could not be reached/i.test(textOf(app())), "UNREACHABLE hint");

// BLOCKED hint: guard throws GuardError during fetch
typeInto(baseUrlInput(), statusServer.url);
throwGuard = true;
listModelsBtn().click();
await waitFor(() => /guard refused that address/.test(textOf(app())), "BLOCKED hint");

// 4. Shared config card: Paste close button, clipboard.readText throwing, fileInput empty & failing, dragover/dragleave/drop
Object.defineProperty(globalThis, "navigator", {
  value: {
    clipboard: {
      readText: async () => {
        throw new Error("clipboard denied");
      },
    },
  },
  configurable: true,
});
const pasteBtn = () => document.querySelectorAll("button").find((b) => /Paste config/i.test(b.textContent));
pasteBtn().click();
await waitFor(() => {
  const wrap = document.querySelector(".sync-paste-wrap");
  return wrap && wrap.hidden === false;
}, "paste box opens after clipboard error");
// Close paste box
document.querySelectorAll("button").find((b) => b.textContent === "Close").click();
await waitFor(() => document.querySelector(".sync-paste-wrap")?.hidden === true, "paste box closes");

// File input empty & error
const cfgFileInput = () => document.querySelectorAll("input").find((n) => n.type === "file");
cfgFileInput().dispatchEvent({ type: "change", target: { files: [], value: "" } });
cfgFileInput().dispatchEvent({
  type: "change",
  target: {
    files: [{ text: async () => { throw new Error("disk error"); } }],
    value: "",
  },
});
await waitFor(() => /disk error/.test(textOf(app())), "config file read error");

// Export JSON + fire URL.revokeObjectURL callback, and click Import JSON button
const origCreate = URL.createObjectURL;
const origRevoke = URL.revokeObjectURL;
URL.createObjectURL = () => "blob:cfg-export";
URL.revokeObjectURL = () => {};
document.querySelectorAll("button").find((b) => b.textContent === "Export JSON").click();
await waitFor(() => /Exported llm-office-config\.json/.test(textOf(app())), "exported config json");
for (const fn of revokeCallbacks.splice(0)) fn();
URL.createObjectURL = origCreate;
URL.revokeObjectURL = origRevoke;
document.querySelectorAll("button").find((b) => b.textContent === "Import JSON").click();

// Add a custom skill with default "all" host (covers hosts: [] and skill chip without host suffix)
const skillCmdInp = document.querySelectorAll(".skills-card input")[0];
const skillPromptTa = document.querySelectorAll(".skills-card textarea")[0];
typeInto(skillCmdInp, "quick-summary");
typeInto(skillPromptTa, "Summarize in 3 bullets.");
document.querySelectorAll(".skills-card button").find((b) => b.textContent === "Add / skill").click();
await waitFor(() => /\/quick-summary/.test(textOf(app())), "all-host custom skill added");

// Drag & drop on sharedConfigCard: dragover, dragleave, empty drop, non-Error drop, failing drop, partial-model + 1/2 profiles drop, valid drop
const card = () => document.querySelector(".sync-card");
card().dispatchEvent({ type: "dragover", currentTarget: card(), preventDefault() {} });
assert.equal(card().classList.contains("drag-over"), true);
card().dispatchEvent({ type: "dragleave", currentTarget: card() });
assert.equal(card().classList.contains("drag-over"), false);
card().dispatchEvent({ type: "drop", currentTarget: card(), dataTransfer: { files: [] }, preventDefault() {} });
card().dispatchEvent({
  type: "drop",
  currentTarget: card(),
  dataTransfer: { files: [{ text: async () => { throw {}; } }] },
  preventDefault() {},
});
await waitFor(() => /Could not read dropped file/.test(textOf(app())), "dropped raw error fallback");
card().dispatchEvent({
  type: "drop",
  currentTarget: card(),
  dataTransfer: { files: [{ text: async () => { throw new Error("drop failed"); } }] },
  preventDefault() {},
});
await waitFor(() => /drop failed/.test(textOf(app())), "dropped file error");

// Clear first, then import config with empty model + 1 profile (singular) and 2 profiles (plural)
document.querySelectorAll("button").find((b) => /Clear/i.test(b.textContent))?.click();
await waitFor(() => /removed/.test(textOf(app())), "cleared before partial import");
const oneProfileNoModel = JSON.stringify({
  schema: "llm-office.config.v1",
  baseUrl: held.url,
  model: "",
  authKind: "none",
  profiles: [{ id: "p1", name: "P1", baseUrl: held.url, model: "m1", authKind: "none" }],
});
card().dispatchEvent({
  type: "drop",
  currentTarget: card(),
  dataTransfer: { files: [{ text: async () => oneProfileNoModel }] },
  preventDefault() {},
});
await waitFor(() => /server \+ 1 profile\)/.test(textOf(app())), "imported empty model + 1 profile");

const twoProfilesJson = JSON.stringify({
  schema: "llm-office.config.v1",
  baseUrl: held.url,
  model: "held-model",
  authKind: "none",
  profiles: [
    { id: "p1", name: "P1", baseUrl: held.url, model: "m1", authKind: "none" },
    { id: "p2", name: "P2", baseUrl: held.url, model: "m2", authKind: "none" },
  ],
});
card().dispatchEvent({
  type: "drop",
  currentTarget: card(),
  dataTransfer: { files: [{ text: async () => twoProfilesJson }] },
  preventDefault() {},
});
await waitFor(() => /held-model \+ 2 profiles\)/.test(textOf(app())), "imported model + 2 profiles");

// 5. listModels while streaming + send() while streaming: go to chat, start held stream, try sending again while streaming, open settings, click List models
document.querySelectorAll(".topbar-actions .icon-button").find((b) => b.textContent === "⚙")?.click();
await waitFor(() => app().dataset.view === "chat", "chat view");
const input = document.getElementById("input");
typeInto(input, "hold this stream");
input.dispatchEvent({ type: "keydown", key: "Enter", shiftKey: false, isComposing: false, preventDefault() {} });
await waitFor(() => held.requests.some((r) => r.method === "POST"), "held stream request received");
await new Promise((r) => setTimeout(r, 40));

// Try sending while streaming -> hits `if (state.streaming) return;`
typeInto(input, "ignored while streaming");
input.dispatchEvent({ type: "keydown", key: "Enter", shiftKey: false, isComposing: false, preventDefault() {} });

document.querySelectorAll(".topbar-actions .icon-button").find((b) => b.textContent === "⚙")?.click();
await waitFor(() => app().dataset.view === "settings", "settings while streaming");
listModelsBtn().click();
await waitFor(() => /Wait for the current response to finish/.test(textOf(app())), "streaming warning on listModels");
held.release();
await waitFor(() => {
  // Wait for streaming to complete by checking status or toggling back
  return true;
}, "release");
document.querySelectorAll(".topbar-actions .icon-button").find((b) => b.textContent === "⚙")?.click();
await waitFor(() => app().dataset.view === "chat", "back to chat");
await waitFor(() => {
  const sendBtn = document.getElementById("send");
  return sendBtn && !sendBtn.disabled;
}, "held stream settled");

// 6. send() when settings become invalid + Open settings button on empty unconfigured view
document.querySelectorAll(".topbar-actions .icon-button").find((b) => b.textContent === "⚙")?.click();
await waitFor(() => app().dataset.view === "settings", "settings to clear");
document.querySelectorAll("button").find((b) => /Clear/i.test(b.textContent))?.click();
await waitFor(() => /removed/.test(textOf(app())), "settings cleared");
document.querySelectorAll(".topbar-actions .icon-button").find((b) => b.textContent === "⚙")?.click();
await waitFor(() => app().dataset.view === "chat", "chat view unconfigured");
const inp2 = document.getElementById("input");
assert.ok(inp2, "composer input exists");
typeInto(inp2, "try sending unconfigured");
inp2.dispatchEvent({ type: "keydown", key: "Enter", shiftKey: false, isComposing: false, preventDefault() {} });
await waitFor(() => app().dataset.view === "settings", "redirected to settings on invalid send");

// Start a new empty chat while unconfigured -> click "Open settings" button in emptyStateEl
document.querySelectorAll(".topbar-actions .icon-button").find((b) => b.textContent === "⚙")?.click();
await waitFor(() => app().dataset.view === "chat", "chat view for new chat");
document.querySelectorAll(".topbar-actions .icon-button").find((b) => b.textContent === "+")?.click();
await waitFor(() => document.querySelectorAll("button").some((b) => b.textContent === "Open settings"), "Open settings button appears");
document.querySelectorAll("button").find((b) => b.textContent === "Open settings").click();
await waitFor(() => app().dataset.view === "settings", "settings opened via Open settings button");

process.exit(0);
