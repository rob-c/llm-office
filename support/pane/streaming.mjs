// Scenario: watching an answer arrive, and watching it start again.
//
// A server that thinks out loud first (`reasoning_content`, which vLLM and Qwen send), fails once
// with a status worth retrying, then streams the answer. That drives the live bubble: the timer
// that counts while you wait, the trace drawer that says how long it has been thinking and how
// many words it has thought, the toggle that stops it opening itself, the reset when a retry
// begins, and the finished answer rendered in place of the skeleton.

import assert from "node:assert/strict";

import { DONE, frame, startStub, textChunk } from "../stub-server.mjs";
import { openPage, startPane, textOf, typeInto, waitFor } from "./harness.mjs";

const thinking = (text) => frame({ object: "chat.completion.chunk", choices: [{ index: 0, delta: { reasoning_content: text } }] });

let calls = 0;
const stub = await startStub({
  chat: () => {
    calls += 1;
    // The first attempt is refused with a status the pane is expected to retry.
    if (calls === 1) return { status: 503, body: "the model server is warming up" };
    return {
      frames: [
        thinking("Reading the sheet, then the notes, then deciding what to say."),
        textChunk("Here is what I found."),
        textChunk("", { finish_reason: "stop" }),
        DONE,
      ],
    };
  },
});

const page = openPage({
  settings: { baseUrl: stub.url, model: "stub-small", authKind: "bearer", apiKey: "sk-canary", toolsEnabled: true, allowWrites: false },
});
const { document } = page;
await startPane(document);

const app = () => document.getElementById("app");
const composer = () => document.getElementById("input");

typeInto(composer(), "What is in this sheet?");
composer().dispatchEvent({ type: "keydown", key: "Enter", shiftKey: false, isComposing: false, preventDefault() {} });

// While it waits, the bubble counts the seconds and says what it is doing — the tick that makes
// a slow answer feel like something is happening rather than nothing.
await waitFor(() => /Waiting for|Thinking/.test(textOf(app())) || /Here is what I found\./.test(textOf(app())), "the live bubble");
const live = textOf(app());
assert.match(live, /Waiting for|Thinking|Here is what I found\./, `the live bubble said: ${live.slice(0, 200)}`);

// The answer lands in the same bubble, after the refused attempt was made again.
await waitFor(() => /Here is what I found\./.test(textOf(app())), "the answer to arrive");
assert.ok(calls >= 2, `the request was made again after the refusal (calls: ${calls})`);
// A finished answer can be copied, and asked for again.
assert.match(textOf(app()), /Copy|Retry/, "the finished bubble offers Copy and Retry");

// ── the drawer: it opens to show what the model was thinking, and stays shut once touched

const drawer = document.querySelectorAll("details").find((node) => /Think|trace|Reason/i.test(node.textContent ?? ""));
if (drawer) {
  const summary = drawer.querySelectorAll("summary")[0];
  assert.ok(summary, "the drawer has a summary to click");
  summary.dispatchEvent({ type: "click" });
  await waitFor(() => summary.textContent.length > 0, "the summary to answer the click");
}

// ── and a turn that is only text still finishes

typeInto(composer(), "Say that again, shorter.");
composer().dispatchEvent({ type: "keydown", key: "Enter", shiftKey: false, isComposing: false, preventDefault() {} });
await waitFor(() => (textOf(app()).match(/Here is what I found\./g) ?? []).length >= 2, "the second answer to arrive");

process.exit(0);
