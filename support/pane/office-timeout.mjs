// Scenario: Office is on the page and its onReady never answers, so the five-second timeout
// is what opens the pane.
//
// This is the slow path a debugging session actually meets — Office.js fetched, but the host
// never called back — and it is also where the settings screen has a base URL and no model,
// where a listing is asked for a URL a browser refuses to send, and where a send is stopped
// by the settings check before any request exists.

import assert from "node:assert/strict";

import { createCommonDocument } from "../fake-office.mjs";
import { el, openPage, startPane, startStatusServer, textOf, typeInto, waitFor } from "./harness.mjs";

const common = createCommonDocument({ text: "words" });
/** Office.js loaded, onReady registered, and the host never called back. */
const Office = { ...common.Office, onReady: () => undefined };

// A base URL and no model: the pane opens on Settings for the other reason.
const page = openPage({ Office, settings: { baseUrl: "https://llm.example/v1", model: "", authKind: "none" } });
const { document } = page;

// The five-second wait is shortened rather than sat through: only a 5000 ms timer is affected,
// so every other timer in this scenario — and in the harness — keeps its real delay.
const realSetTimeout = globalThis.setTimeout;
globalThis.setTimeout = (fn, ms, ...rest) => realSetTimeout(fn, ms === 5000 ? 0 : ms, ...rest);
await startPane(document);
globalThis.setTimeout = realSetTimeout;

const app = () => document.getElementById("app");
const view = () => app().dataset.view;
const status = () => textOf(document.getElementById("form-status"));
const nav = (label) => document.querySelectorAll(".icon-button").find((button) => button.textContent === label);

assert.equal(view(), "settings", "the pane opened once Office was given up on");

// ── a listing asked for a URL a browser will not send

const stub = await startStatusServer(200, { body: { data: [{ id: "stub-small", object: "model" }] } });
typeInto(el(document, "field-baseUrl"), `${stub.origin.replace("://", "://user:secret@")}/v1`);
typeInto(el(document, "field-model"), "stub-small");
el(document, "list-models").click();
await waitFor(() => textOf(document.getElementById("form-status")).includes("could not be reached"), "the failed listing");
assert.match(status(), /The server refused the key, refused the cross-origin request, or could not be reached/);
assert.match(status(), /A browser cannot tell a refused key/, "and the pane says why a browser cannot be more specific");

// Asking to save that URL is refused, with the reason, in the form itself.
document.querySelector("form").dispatchEvent({ type: "submit" });
assert.equal(view(), "settings");
assert.match(status(), /Put credentials in the auth fields, not in the URL/);

// ── the chat can still be opened, and a send is stopped by the same check

nav("Chat").click();
assert.equal(view(), "chat");
assert.equal(document.getElementById("input").disabled, false, "a base URL and a model is enough to type");

typeInto(document.getElementById("input"), "this turn must not be sent");
document.getElementById("send").click();
assert.equal(view(), "settings", "a send that fails the settings check goes to Settings instead");

await stub.close();
