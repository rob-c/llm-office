// Scenario: Word edge cases — isSetSupported throwing on boot, allowWrites: false ("Enable edits" link),
// non-warn Word insight chip (open comment -> tone "info"), empty Word selection (state.liveSelection = null),
// Word targetLabelOfCall without index (target / style / empty), and empty wordDiff (if (!ops.length) return null).

import assert from "node:assert/strict";
import { DONE, startStub, textChunk, toolChunk } from "../stub-server.mjs";
import { openPage, startPane, settled, textOf, typeInto, waitFor } from "./harness.mjs";

const makeWordContext = () => {
  const paragraphs = [{ text: "", style: "Normal", font: {}, insertText() {}, insertParagraph() {} }];
  const comments = [{ id: "c1", authorName: "Alice", content: "Check this", resolved: false, load() {} }];
  return {
    document: {
      body: {
        text: "",
        paragraphs: { items: paragraphs, load() {} },
        getComments: () => ({ items: comments, load() {} }),
        insertText() {},
        insertParagraph() {},
        load() {},
      },
      getSelection: () => ({
        text: "",
        style: "Normal",
        paragraphs: { getFirstOrNullObject: () => ({ isNullObject: true, text: "", load() {} }) },
        load() {},
      }),
      changeTrackingMode: "Off",
      load() {},
    },
    sync: async () => {},
  };
};

globalThis.Word = {
  ChangeTrackingMode: { off: "Off", trackAll: "TrackAll" },
  InsertLocation: { start: "Start", end: "End", replace: "Replace", before: "Before", after: "After" },
  run: async (cb) => cb(makeWordContext()),
};

const stub = await startStub({
  chat: (payload) => {
    const last = (payload?.messages ?? []).at(-1);
    if (last?.role === "tool") return { frames: [textChunk("Word review queued.", { finish_reason: "stop" }), DONE] };
    return {
      frames: [
        // word.replace_paragraph with before="" and after="" -> wordDiff returns [] (empty diffPreviewEl!)
        toolChunk(0, { id: "w1", name: "word.replace_paragraph", args: JSON.stringify({ index: 0 }) }),
        // word.replace_selection and word.apply_redline_diff -> prefetchDiffsForPending word diff branches
        toolChunk(1, { id: "w1b", name: "word.replace_selection", args: JSON.stringify({ text: "Selected replacement" }) }),
        toolChunk(2, { id: "w1d", name: "word.replace_selection", args: "{}" }),
        toolChunk(3, { id: "w1c", name: "word.apply_redline_diff", args: JSON.stringify({ index: 0, revised: "Revised text" }) }),
        toolChunk(4, { id: "w1e", name: "word.apply_redline_diff", args: JSON.stringify({ index: 0, new_text: "Surgical redline text" }) }),
        // non-paragraph-indexed Word verb (must NOT emit ¶ anchor/label)
        toolChunk(5, { id: "w1f", name: "word.accept_tracked_changes", args: JSON.stringify({ index: 0 }) }),
        // word.* calls without `index` to exercise targetLabelOfCall: args.target, args.style, and ""
        toolChunk(6, { id: "w2", name: "word.insert_text", args: JSON.stringify({ target: "end", text: "Hello" }) }),
        toolChunk(7, { id: "w3", name: "word.set_paragraph_style", args: JSON.stringify({ style: "Heading 1" }) }),
        toolChunk(8, { id: "w4", name: "word.snapshot", args: "{}" }),
        textChunk("", { finish_reason: "tool_calls" }),
        DONE,
      ],
    };
  },
});

const page = openPage({
  settings: {
    baseUrl: stub.url,
    model: "stub-small",
    authKind: "none",
    toolsEnabled: true,
    allowWrites: false,
  },
  Office: {
    context: {
      host: "word",
      document: {},
      requirements: {
        isSetSupported: () => {
          throw new Error("Word requirements check threw");
        },
      },
    },
    CoercionType: { Text: "text" },
    onReady: (cb) => cb({ host: "word" }),
  },
  location: { href: `${stub.origin}/llm-office/index.html` },
});
const { document } = page;
await startPane(document);

const app = () => document.getElementById("app");

// 1. Wait for Word info insight chip ("1 open comment") and "Enable edits" link in mode bar
await waitFor(() => document.querySelectorAll(".insight-chip").length > 0, "Word info insight chip");
// Clicking #selection-pill while liveSelection is null must be a safe no-op (never crash).
document.getElementById("selection-pill")?.click();
const enableEditsBtn = document.querySelectorAll("button").find((b) => b.textContent === "Enable edits");
assert.ok(enableEditsBtn, "Enable edits link appears when allowWrites is false");
enableEditsBtn.click();
await waitFor(() => app().dataset.view === "settings", "Enable edits opens settings");

// 2. Enable writes, save settings, return to chat, switch to Review mode
const allowWritesBox = document.getElementById("field-allowWrites");
allowWritesBox.checked = true;
allowWritesBox.dispatchEvent({ type: "change", target: allowWritesBox });
document.querySelector("form.settings").dispatchEvent({ type: "submit", preventDefault() {} });
await waitFor(() => app().dataset.view === "chat", "back to chat with writes enabled");

document.querySelectorAll("button").find((b) => b.textContent === "Review").click();
await new Promise((r) => setTimeout(r, 30));

// 3. Send prompt that queues empty-diff word.replace_paragraph + word calls without index
const input = document.getElementById("input");
typeInto(input, "update empty paragraph");
input.dispatchEvent({ type: "keydown", key: "Enter", shiftKey: false, isComposing: false, preventDefault() {} });
await settled(document);
await waitFor(() => document.getElementById("review-card"), "Word review card appears");
assert.match(textOf(document.getElementById("review-card")), /Surgical redline text/, "apply_redline_diff reads args.new_text for review diff");
// Verify non-paragraph verbs emit no ¶ jump chip while paragraph verbs do
const items = [...document.getElementById("review-card").querySelectorAll(".review-item")];
const trackedItem = items.find((el) => /Accept tracked change/.test(textOf(el)));
assert.ok(trackedItem, "tracked change item rendered");
assert.equal(trackedItem.querySelector(".cite"), null, "non-paragraph Word verb must not emit a ¶ jump chip");
const redlineItem = items.find((el) => /Surgical redline text/.test(textOf(el)));
assert.equal(textOf(redlineItem.querySelector(".cite")), "¶0", "paragraph Word verb emits ¶0 jump chip");

process.exit(0);
