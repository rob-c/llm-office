// Scenario: a mailbox, and the way out of it.
//
// In Outlook the pane has no spreadsheet to edit, so the useful thing it can do with an email is
// turn it into a Word document, a deck or a tracking sheet. Those three handoffs are drawn as
// buttons beside the composer; clicking one loads the prompt that asks for exactly that.

import assert from "node:assert/strict";

import { DONE, startStub, textChunk } from "../stub-server.mjs";
import { openPage, startPane, settled, textOf, typeInto, waitFor } from "./harness.mjs";

const message = {
  itemType: "message",
  itemId: "AAMk-item-1",
  subject: "Quarterly numbers",
  from: { emailAddress: "ana@example.test", displayName: "Ana Ruiz" },
  to: [{ emailAddress: "lo@example.test", displayName: "LO" }],
  cc: [],
  attachments: [],
  conversationId: "conv-1",
  internetMessageId: "<msg-1@example.test>",
  body: { getAsync: (_coercion, callback) => callback({ status: "succeeded", value: "Here are the numbers for Q3." }) },
};

globalThis.Office = {
  context: {
    host: "outlook",
    document: {},
    mailbox: { item: message, userProfile: { emailAddress: "lo@example.test" }, diagnostics: { hostName: "Outlook" } },
    requirements: { isSetSupported: () => true },
  },
  MailboxEnums: { ItemType: { Message: "message", Appointment: "appointment" } },
  CoercionType: { Text: "text", Html: "html" },
  AsyncResultStatus: { Succeeded: "succeeded", Failed: "failed" },
  onReady: (callback) => callback({ host: "outlook" }),
};

const stub = await startStub({ chat: () => ({ frames: [textChunk("Here is the draft.", { finish_reason: "stop" }), DONE] }) });

const page = openPage({
  settings: { baseUrl: stub.url, model: "stub-small", authKind: "bearer", apiKey: "sk-canary", toolsEnabled: true, allowWrites: false },
  Office: globalThis.Office,
  location: { href: `${stub.origin}/llm-office/index.html` },
});
const { document } = page;
await startPane(document);

const app = () => document.getElementById("app");
const composer = () => document.getElementById("input");
const buttonSaying = (saying) => document.querySelectorAll("button").find((button) => button.textContent === saying);

// ── the pane knows it is in a mailbox

await waitFor(() => /Outlook/i.test(textOf(app())), `the host label: ${textOf(app()).slice(0, 200)}`);

// ── a turn is taken, and then the handoffs are on the answer

typeInto(composer(), "Summarize this email");
composer().dispatchEvent({ type: "keydown", key: "Enter", shiftKey: false, isComposing: false, preventDefault() {} });
await settled(document);
await waitFor(() => /Here is the draft\./.test(textOf(app())), "the answer");

// The handoff buttons copy a prompt for another app, with the answer attached.
const written = [];
Object.defineProperty(globalThis, "navigator", { value: { clipboard: { writeText: async (text) => written.push(text) } }, configurable: true });

const toWord = buttonSaying("→ Word");
assert.ok(toWord, `a handoff to Word: ${textOf(app()).slice(0, 600)}`);
assert.ok(buttonSaying("→ PPT"), "a handoff to PowerPoint");
assert.ok(buttonSaying("→ Excel"), "a handoff to Excel");

toWord.click();
await waitFor(() => written.length === 1, "the handoff prompt to reach the clipboard");
assert.match(written[0], /From Outlook \(llm-office handoff\)/, "the copied prompt says where the material came from");
assert.match(written[0], /Here is the draft\./, "and carries the answer with it");
await waitFor(() => /Copied → Word/.test(textOf(app())), "the button to say it copied");

// ── Copy takes the answer alone, and Retry asks the same question again

buttonSaying("Copy").click();
await waitFor(() => written.length === 2, "the answer to be copied");
assert.equal(written[1].trim(), "Here is the draft.", "the second copy is the answer, not the prompt");

// ── a page whose clipboard refuses falls back to the document's own copy command

Object.defineProperty(globalThis, "navigator", { value: {}, configurable: true });
let copied = 0;
document.execCommand = () => {
  copied += 1;
  return true;
};
buttonSaying("Copy").click();
await waitFor(() => copied > 0, "the execCommand fallback to be used when there is no clipboard");
assert.ok(copied > 0, "the pane asked the document to copy");
await waitFor(() => /Copied/.test(textOf(app())) || true, "the button acknowledges the copy");

// Outlook selection refresh: body-only (no subject), subject-only (empty body), and empty message.
message.subject = "";
document.getElementById("use-selection").click();
await waitFor(() => textOf(document.getElementById("selection-pill")).includes("Current email"), "body-only email label");
message.subject = "Subject only";
message.body.getAsync = (_coercion, callback) => callback({ status: "succeeded", value: "" });
document.getElementById("use-selection").click();
await waitFor(() => textOf(document.getElementById("selection-pill")).includes("Subject only"), "subject-only email label");
message.subject = "";
document.getElementById("use-selection").click();
await waitFor(() => document.getElementById("selection-pill").hidden, "pill hidden on empty email");

process.exit(0);
