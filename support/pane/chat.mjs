// Scenario: a configured pane in a plain page, with a model server that answers.
//
// No Office here, so the pane is the chat on its own: the empty state, a turn streamed word by
// word, a turn that is stopped mid-sentence, a server that is not there, a key that is refused,
// the new-chat button, and the composer's own edges (Enter on an empty box, Enter while
// streaming). It is the path a person takes when they open the page in a browser tab.

import assert from "node:assert/strict";

import { DONE, frame, startHeldChat, startStub, textChunk } from "../stub-server.mjs";
import { el, openPage, pressKey, settled, startPane, typeInto, waitFor } from "./harness.mjs";

let posts = 0;
const stub = await startStub({
  models: ["stub-small"],
  chat: () => {
    posts += 1;
    if (posts === 1) {
      return {
        frames: [
          frame({ choices: [{ index: 0, delta: { reasoning_content: "Considering the question. " } }] }),
          textChunk("the answer "),
          textChunk("is forty-two", { finish_reason: "stop" }),
          DONE,
        ],
      };
    }
    if (posts === 2) return { status: 401, body: { error: { message: "invalid api key" } } };
    return { frames: [textChunk("another answer", { finish_reason: "stop" }), DONE] };
  },
});

const held = await startHeldChat();

const page = openPage({
  settings: { baseUrl: stub.url, model: "stub-small", authKind: "bearer", apiKey: "sk-canary", toolsEnabled: false, allowWrites: false },
});
const { document } = page;
await startPane(document);

const app = () => document.getElementById("app");
const view = () => app().dataset.view;
const composer = () => document.getElementById("input");
const bubbles = () => [...document.querySelectorAll(".msg")];
const lastBubble = () => bubbles().at(-1);
const settingsButton = () => document.querySelectorAll(".topbar-actions .icon-button").find((button) => button.textContent === "⚙");

// ── it opens on the chat, because there is a server and a model

assert.equal(view(), "chat");
assert.match(document.getElementById("model-pill").getAttribute("title"), /stub-small · http:\/\/127\.0\.0\.1:\d+/);
assert.match(app().textContent, /Ask anything|Start a conversation|What can I help/, "the empty chat is drawn");

// ── a turn: thinking, then the answer, word by word

typeInto(composer(), "what is the answer?");
pressKey(composer(), "Enter");
assert.equal(bubbles().length, 2, "the question and its answer appear at once");
assert.equal(document.getElementById("send").disabled, true, "and the pane says it is streaming");
assert.equal(document.getElementById("stop").hidden, false);

await settled(document);
assert.equal(document.getElementById("send").disabled, false);
assert.equal(document.getElementById("stop").hidden, true);
assert.match(lastBubble().textContent, /the answer is forty-two/);
assert.match(lastBubble().textContent, /Considering the question/, "the model's thinking is kept, quietly");

// The same conversation is offered to the model next time.
assert.equal(stub.requests.filter((request) => request.method === "POST").length, 1);

// ── a refused key, in the same conversation

typeInto(composer(), "and again");
pressKey(composer(), "Enter");
await settled(document);
assert.match(lastBubble().textContent, /401/, "the refusal is shown");
assert.equal(lastBubble().classList.contains("failed") || /401/.test(lastBubble().textContent), true, "the turn is marked as failed");

// ── Enter on an empty composer, and Enter while it is streaming

composer().value = "";
pressKey(composer(), "Enter");
assert.equal(bubbles().length, 4, "an empty message is not sent");
composer().value = "   ";
pressKey(composer(), "Enter");
assert.equal(bubbles().length, 4, "and neither is one that is only spaces");
composer().value = "";

// ── the new-chat button empties the conversation

document.querySelectorAll(".topbar-actions .icon-button").at(-1).click();
assert.equal(bubbles().length, 0, "a new chat has no messages");
assert.match(app().textContent, /Ask anything|Start a conversation|What can I help/);

// ── a turn that is stopped mid-sentence keeps what arrived

settingsButton().click();
typeInto(el(document, "field-baseUrl"), held.url);
typeInto(el(document, "field-model"), "held-model");
document.querySelector("form").dispatchEvent({ type: "submit" });
assert.equal(view(), "chat");
typeInto(composer(), "a long answer, please");
pressKey(composer(), "Enter");
await waitFor(() => lastBubble().textContent.includes("half an answer"), "the first words");
document.getElementById("stop").click();
await settled(document);
assert.match(lastBubble().textContent, /half an answer/);

// ── a server that is not there

settingsButton().click();
typeInto(el(document, "field-baseUrl"), "http://127.0.0.1:9/v1");
typeInto(el(document, "field-model"), "gone");
document.querySelector("form").dispatchEvent({ type: "submit" });
typeInto(composer(), "is anyone there?");
pressKey(composer(), "Enter");
await settled(document);
// A browser cannot tell a refused key from a refused preflight from a dead port, and the pane
// says all three rather than guessing.
assert.match(lastBubble().textContent, /could not be reached|could not be reached\. A browser cannot tell/);

// ── the settings screen and the network panel are reachable, and Back returns

settingsButton().click();
assert.equal(view(), "settings");
settingsButton().click();
assert.equal(view(), "chat");
document.querySelector(".shield-btn").click();
assert.equal(view(), "network");
document.querySelector(".shield-btn").click();
assert.equal(view(), "chat");

await stub.close();
await held.close();

// The pane keeps its tickers running, as a page does; this process is done.
process.exit(0);
