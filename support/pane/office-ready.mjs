// Scenario: Office.js answers its readiness call twice, and with nothing to say.
//
// A host is not obliged to call back with an object — some builds call back with nothing, and a
// double answer is a real thing when a page is restored from the back/forward cache. The pane
// has to open once, with no host information, and treat the second answer as nothing at all.

import assert from "node:assert/strict";

import { createCommonDocument } from "../fake-office.mjs";
import { openPage, startPane } from "./harness.mjs";

const common = createCommonDocument({ text: "words" });
const Office = {
  ...common.Office,
  onReady(callback) {
    callback();
    callback();
  },
};

const page = openPage({ Office, location: { href: "https://pages.example/llm-office/index.html" } });
await startPane(page.document);

const app = () => page.document.getElementById("app");
assert.equal(app().dataset.view, "settings", "the pane opens on Settings once, with nothing configured");
assert.match(app().textContent, /llm-office/, "and it drew");
assert.equal(page.document.querySelectorAll("main").length, 1, "one view, not two: the second answer changed nothing");
