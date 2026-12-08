// Scenario: PowerPoint edge cases — ppt.get_selection with 0 shapes, 1 shape, 2 shapes, and empty slides,
// ppt.snapshot error (toNull + missing slides), and ppt.* calls in anchorOfCall & targetLabelOfCall.

import assert from "node:assert/strict";
import { DONE, startStub, textChunk, toolChunk } from "../stub-server.mjs";
import { openPage, startPane, settled, textOf, typeInto, waitFor } from "./harness.mjs";

let selMode = 0; // 0: 1 slide + 0 shapes, 1: 1 slide + 1 shape, 2: 1 slide + 2 shapes, 3: empty slides
let failSnapshotCountdown = 7; // 1-2: facts(), 3: capabilities(), 4-5: mentionables(), 6: refreshLiveSelection(), 7: ppt.snapshot() in refreshDocumentHints()

const makeSlide = (id) => ({
  id,
  getImageAsBase64: () => ({ value: "iVBORw0KGgo=" }),
  shapes: {
    items: [
      { id: "s1", name: "Title", type: "Placeholder", textFrame: { textRange: { text: "Hello", load() {} }, hasText: true, load() {} }, load() {} },
      { id: "s2", name: "Body", type: "GeometricShape", textFrame: { textRange: { text: "World", load() {} }, hasText: true, load() {} }, load() {} },
    ],
    load() {},
  },
  load() {},
});

globalThis.PowerPoint = {
  Slide: class Slide {},
  run: async (cb) => {
    const slides = [makeSlide("slide_1"), makeSlide("slide_2")];
    let threwSnapshot = false;
    const ctx = {
      presentation: {
        slides: {
          items: slides,
          getCount: () => ({ value: slides.length, load() {} }),
          getItemAt: (idx) => slides[idx] ?? slides[0],
          load() {
            if (failSnapshotCountdown > 0) {
              failSnapshotCountdown -= 1;
              if (failSnapshotCountdown === 0) threwSnapshot = true;
            }
          },
        },
        getSelectedSlides: () => ({
          items: selMode === 3 ? [] : [slides[0]],
          load() {},
        }),
        getSelectedShapes: () => ({
          items:
            selMode === 0 || selMode === 3
              ? []
              : selMode === 1
                ? [{ name: "Title", type: "Placeholder" }]
                : [
                    { name: "Title", type: "Placeholder" },
                    { name: "Body", type: "GeometricShape" },
                  ],
          load() {},
        }),
        load() {},
      },
      sync: async () => {
        if (threwSnapshot) {
          threwSnapshot = false;
          throw new Error("ppt snapshot unavailable");
        }
      },
    };
    return cb(ctx);
  },
};

const stub = await startStub({
  chat: (payload) => {
    const msgs = payload?.messages ?? [];
    if (msgs.some((m) => m.role === "tool")) return { frames: [textChunk("Inspected slide.", { finish_reason: "stop" }), DONE] };
    return {
      frames: [
        toolChunk(0, { id: "p1", name: "ppt.read_slide", args: JSON.stringify({ slide: 0, shape: "Title" }) }),
        toolChunk(1, { id: "p2", name: "ppt.list_shapes", args: JSON.stringify({ slide: 0 }) }),
        toolChunk(2, { id: "p3", name: "ppt.snapshot", args: "{}" }),
        toolChunk(3, { id: "p4", name: "ppt.capture_slide", args: JSON.stringify({ index: 0, width: 640 }) }),
        toolChunk(4, { id: "p5", name: "ppt.capture_slide", args: JSON.stringify({ index: 1, width: 0 }) }),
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
    allowWrites: true,
    visionMode: "on",
  },
  Office: {
    context: {
      host: "powerpoint",
      document: {},
      requirements: { isSetSupported: () => true },
    },
    CoercionType: { Text: "text" },
    onReady: (cb) => cb({ host: "powerpoint" }),
  },
  location: { href: `${stub.origin}/llm-office/index.html` },
});
globalThis.__LLM_OFFICE_SKILLS__ = [
  { name: "ppt-speaker-notes", description: "Speaker notes", hosts: ["powerpoint"], body: "notes" },
  { name: "ppt-visual-polish", description: "Visual polish", hosts: ["powerpoint"], body: "polish" },
];
const { document } = page;
await startPane(document);

const app = () => document.getElementById("app");

// 1. Cycle through 0 shapes, 1 shape, 2 shapes, and empty slides via #use-selection button
await waitFor(() => /Slide 1/.test(textOf(app())), "initial 0-shape selection");

selMode = 1;
document.getElementById("use-selection").click();
await waitFor(() => /Slide 1 · 1 shape\b/.test(textOf(app())), "1-shape singular selection");

selMode = 2;
document.getElementById("use-selection").click();
await waitFor(() => /Slide 1 · 2 shapes/.test(textOf(app())), "2-shapes plural selection");

selMode = 3;
document.getElementById("use-selection").click();
await waitFor(() => document.getElementById("selection-pill")?.hidden === true, "empty selection hides pill");

// 2. Click PowerPoint's "Look" button (when visionMode is on) and verify the turn finishes
const lookPpt = document.getElementById("look-selection");
assert.ok(lookPpt, "Look button appears in PowerPoint when vision is on");
lookPpt.click();
await settled(document);
await waitFor(() => /Inspected slide/.test(textOf(app())), "ppt turn finished");
assert.ok(document.querySelector(".capture-preview img"), "captured slide preview thumbnail rendered in transcript");

process.exit(0);
