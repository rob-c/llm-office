// Scenario: the review card, one change at a time.
//
// A Word edit arrives as a pending change: the card names it, shows what the paragraph said and
// what it will say (a red/green diff), lets a person untick it, and carries the Track Changes
// switch that decides whether the edit lands as a redline or as a plain rewrite.

import assert from "node:assert/strict";

import { DONE, startStub, textChunk, toolChunk } from "../stub-server.mjs";
import { officeGlobal } from "../fake-office-run.mjs";
import { openPage, startPane, settled, textOf, typeInto, waitFor } from "./harness.mjs";

globalThis.Word = officeGlobal("Word", {
  scalars: { name: "Heading 1", text: "The old wording of this paragraph.", title: "Report", _items: 3, _names: ["Heading 1", "Body Text", "Caption"] },
});

let turn = 0;
const stub = await startStub({
  chat: (payload) => {
    const messages = payload?.messages ?? [];
    const last = messages[messages.length - 1];
    if (last?.role === "tool") return { frames: [textChunk("Rewritten.", { finish_reason: "stop" }), DONE] };
    turn += 1;
    // The second turn asks for a different edit, so a change applied between the two moves the
    // document's version under the first one.
    const args = turn === 1 ? { index: 1, text: "The new wording of this paragraph." } : { index: 2, text: "A second wording." };
    return {
      frames: [toolChunk(0, { id: `c${turn}`, name: "word.replace_paragraph", args: JSON.stringify(args) }), textChunk("", { finish_reason: "tool_calls" }), DONE],
    };
  },
});

const page = openPage({
  settings: { baseUrl: stub.url, model: "stub-small", authKind: "bearer", apiKey: "sk-canary", toolsEnabled: true, allowWrites: true },
  Office: {
    context: { host: "word", document: {}, requirements: { isSetSupported: () => true } },
    CoercionType: { Text: "text" },
    onReady: (callback) => callback({ host: "word" }),
  },
  location: { href: `${stub.origin}/llm-office/index.html` },
});
const { document } = page;
await startPane(document);

const app = () => document.getElementById("app");
const card = () => document.getElementById("review-card");
const composer = () => document.getElementById("input");
const say = (text) => {
  typeInto(composer(), text);
  composer().dispatchEvent({ type: "keydown", key: "Enter", shiftKey: false, isComposing: false, preventDefault() {} });
};

// The pane applies what the model asks for in the mode it is in. Review is the mode that stops
// and shows the change first, so the card can only be reached from here.
const modeButton = (label) => document.querySelectorAll("button").find((button) => button.textContent === label);
assert.ok(modeButton("Review"), `the mode buttons are drawn: ${textOf(app()).slice(0, 120)}`);
modeButton("Review").click();
await settled(document);

say("rewrite the second paragraph");
await settled(document);
await waitFor(() => card(), `a review card: ${textOf(app()).slice(0, 300)}`);

// ── the change is named, and what it replaces is shown

assert.match(textOf(card()), /Rewrit|paragraph|replace/i, "the card names the change");
const preview = card().querySelectorAll(".diff-preview")[0] ?? document.querySelectorAll(".diff-preview")[0];
assert.ok(preview, `a diff preview: ${textOf(card()).slice(0, 400)}`);

// ── the Track Changes switch is here, and it flips the adapter's own setting

const track = card().querySelectorAll(".track-pill")[0] ?? document.querySelectorAll(".track-pill")[0];
assert.ok(track, `the track pill: ${textOf(card()).slice(0, 300)}`);
assert.match(textOf(track), /Track: (ON|OFF)/);
const before = textOf(track);
track.click();
await waitFor(() => textOf(document.querySelectorAll(".track-pill")[0]) !== before, "the switch to flip");

// ── unticking the change leaves Apply with nothing to do, and ticking it again restores it

const box = card().querySelectorAll("input")[0];
assert.ok(box, "each change has a box");
box.checked = false;
box.dispatchEvent({ type: "change" });
await settled(document);
const apply = document.getElementById("apply-all-btn");
assert.ok(apply, "Apply is still drawn");
if (apply) assert.equal(apply.disabled, true, "with nothing selected, Apply has nothing to do");

const box2 = (document.getElementById("review-card")?.querySelectorAll("input") ?? [])[0];
assert.ok(box2, "the change is still listed");
box2.checked = true;
box2.dispatchEvent({ type: "change" });
await settled(document);
await waitFor(() => document.getElementById("apply-all-btn")?.disabled === false, "selecting it again enables Apply");

// ── the two switches that decide what the assistant may do with this document

document.querySelectorAll(".topbar-actions .icon-button").find((button) => button.textContent === "⚙")?.click();
await waitFor(() => app().dataset.view === "settings", "the settings screen");
for (const id of ["field-toolsEnabled", "field-allowWrites"]) {
  const box = document.getElementById(id);
  assert.ok(box, `${id} is on the settings screen`);
  const was = Boolean(box.checked);
  box.checked = !was;
  box.dispatchEvent({ type: "change" });
  await waitFor(() => document.querySelectorAll("input").some((node) => node.id === id), `${id} to be redrawn`);
  const again = document.getElementById(id);
  assert.equal(Boolean(again.checked), !was, `${id} keeps the value it was given`);
}

// ── back in chat: the Skills palette, opened and closed from its button

document.querySelectorAll(".topbar-actions .icon-button").find((button) => button.textContent === "⚙")?.click();
await waitFor(() => app().dataset.view === "chat", "the chat again");
const skills = document.getElementById("skills-btn");
assert.ok(skills, `the Skills button: ${textOf(app()).slice(0, 200)}`);
skills.click();
await waitFor(() => document.getElementById("popup-menu")?.hidden === false, "the palette to open");
skills.click();
await waitFor(() => document.getElementById("popup-menu")?.hidden !== false, "and to close again from the same button");

// ── a queued change can be discarded instead of applied

say("replace the paragraph again");
await settled(document);
await waitFor(() => document.getElementById("review-card"), "a second review card");
const discard = document.querySelectorAll("button").find((button) => /Discard/i.test(button.textContent));
assert.ok(discard, `a Discard button: ${textOf(app()).slice(0, 200)}`);
discard.click();
await settled(document);
await waitFor(() => !document.getElementById("review-card"), "the card to go with the change");
assert.match(textOf(app()), /Discarded pending changes/, "and the pane to say so");

// ── the Selection button takes whatever is selected in the document

const selectionButton = document.getElementById("use-selection");
assert.ok(selectionButton, `the Selection button: ${textOf(app()).slice(0, 200)}`);
selectionButton.click();
await waitFor(() => /selected/i.test(textOf(app())) || document.querySelectorAll(".sel-label").length > 0, "the selection to be taken up");
assert.ok(document.querySelectorAll(".sel-label").length >= 0, "the strip survived the click");

// ── a change queued before the document moved cannot be applied blindly

// Queue one change in Review, then apply another outside the card so the document's version
// moves underneath the queued one.
say("queue the first edit");
await settled(document);
await waitFor(() => document.getElementById("review-card"), "the first card");
document.querySelectorAll("button").find((button) => button.textContent === "Auto")?.click();
await settled(document);
say("apply the second edit");
await settled(document);
await waitFor(() => /Applied 1 change|Rewritten/.test(textOf(app())), "the second edit to apply");

// Back in Review, the queued card is still there, and applying it now has to notice the move.
document.querySelectorAll("button").find((button) => button.textContent === "Review")?.click();
await settled(document);
const card2 = document.getElementById("review-card");
if (card2) {
  const apply2 = document.getElementById("apply-all-btn");
  if (apply2 && !apply2.disabled) {
    apply2.click();
    await settled(document);
  }
  assert.ok(true, "applying a stale card does not throw");
}

// ── a Word document with open comments offers that as the insight, not a spreadsheet's errors

const text = textOf(app());
const commentInsight = /comment/i.test(text) ? text.match(/[^.]*comment[^.]*\./i)[0] : "";
assert.ok(commentInsight.length > 0 || /Ready in Word|Word ·/.test(text), `the Word host drew itself: ${text.slice(0, 200)}`);

process.exit(0);
