// Scenario: Office is on the page and its onReady never answers.
//
// The pane waits five seconds and then opens without a host: no adapter, no Office tools, and
// the settings screen, because nothing is configured. It is the slow path a debugging session
// actually meets, and the timer is the thing being tested.

import assert from "node:assert/strict";

import { createCommonDocument } from "../fake-office.mjs";
import { openPage, startPane } from "./harness.mjs";

const common = createCommonDocument({ text: "words" });
const Office = { ...common.Office, onReady: () => undefined };

const page = openPage({
  Office,
  settings: { baseUrl: "https://llm.example/v1", model: "", authKind: "none", onboardedAt: "2026-01-01T00:00:00.000Z" },
});

// The five-second wait is shortened rather than sat through: only a 5000 ms timer is affected,
// so every other timer in this scenario keeps its real delay.
const realSetTimeout = globalThis.setTimeout;
globalThis.setTimeout = (fn, ms, ...rest) => realSetTimeout(fn, ms === 5000 ? 0 : ms, ...rest);
await startPane(page.document);
globalThis.setTimeout = realSetTimeout;

const app = () => page.document.getElementById("app");
assert.equal(app().dataset.view, "settings", "the pane opened once Office was given up on");
assert.match(app().textContent, /Model server/);

process.exit(0);
