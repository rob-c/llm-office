// Scenario: Office is on the page and its runtime throws.
//
// The pane has an Office global that fails onReady, so there is no host: it draws, says it is
// not configured, and the document tools are not offered. A pane that dies here would be a pane
// that never opens in the one environment it was built for.

import assert from "node:assert/strict";

import { createCommonDocument } from "../fake-office.mjs";
import { openPage, startPane } from "./harness.mjs";

const common = createCommonDocument({ text: "words" });
const Office = {
  ...common.Office,
  onReady() {
    throw new Error("Office.js is still loading");
  },
};

const page = openPage({ Office, location: { href: "https://pages.example/llm-office/index.html" } });
await startPane(page.document);

const app = () => page.document.getElementById("app");
assert.equal(app().dataset.view, "welcome", "the pane opened anyway on first run");
const gear = page.document.querySelectorAll(".topbar-actions .icon-button").find((b) => b.textContent === "⚙");
gear.click();
assert.equal(app().dataset.view, "settings", "and Settings is one click away");
assert.match(app().textContent, /Model server/, "and the settings screen is there to be filled in");

process.exit(0);
