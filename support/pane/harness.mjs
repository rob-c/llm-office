// Driving the pane: install a browser, mount the page, import src/ui/app.js, and wait for
// what a person would wait for.
//
// app.js is the one module in this repository with side effects at import time — it reads
// storage, patches the window's network functions and calls boot() — so it cannot be
// imported twice in one process, and the pane's own state (which view it is on, what was
// streamed) is per import. Each scenario under support/pane/ is therefore its own process,
// and test/app-pane.test.mjs runs them and reads their exit codes. Coverage is collected
// from those children too, so a pass here counts for src/ui/app.js exactly as a pass in the
// same process would.

import assert from "node:assert/strict";
import { installBrowser, mountPoint, MemoryStorage } from "../fake-dom.mjs";

export { installBrowser, mountPoint, MemoryStorage };
export { startHeldChat, startStatusServer } from "../stub-server.mjs";
export { el, textOf, typeInto, setChecked, choose, pressKey, submit, drawnText } from "../fake-dom.mjs";

/**
 * A page with its mount point, ready for app.js to be imported into it.
 *
 * @param {object} [o]
 * @param {object} [o.settings] what is already in this browser's storage
 * @param {object} [o.Office]   the Office global, as Office.js would have installed it
 * @param {object} [o.location] the page's own address
 */
export function openPage({ settings = null, Office = undefined, location = undefined, storage = new MemoryStorage() } = {}) {
  if (settings) {
    const stored =
      settings.onboardedAt === undefined && settings.baseUrl && settings.model
        ? { onboardedAt: "2026-01-01T00:00:00.000Z", ...settings }
        : settings;
    storage.setItem("llm-office.settings.v1", JSON.stringify(stored));
  }
  const installed = installBrowser({ storage, Office, location });
  const app = mountPoint(installed.document);
  return { ...installed, app, storage };
}

/** Import the pane and wait until it has drawn something. */
export async function startPane(document) {
  const pane = await import("../../src/ui/app.js");
  await waitFor(() => document.getElementById("app")?.dataset?.view, "the pane's first view");
  return pane;
}

/** Wait until a condition holds. Polls, because the pane is driven by promises. */
export async function waitFor(condition, what, timeoutMs = 15_000) {
  const deadline = Date.now() + timeoutMs;
  for (;;) {
    let value;
    try {
      value = condition();
    } catch {
      value = false;
    }
    if (value) return value;
    if (Date.now() > deadline) throw new Error(`timed out waiting for ${what}`);
    await new Promise((done) => setTimeout(done, 10));
  }
}

/** Wait until the pane is no longer streaming. */
export async function settled(document) {
  await waitFor(() => {
    const send = document.getElementById("send");
    return send && !send.disabled;
  }, "the turn to finish");
}

/** Fail the scenario, in a way that names what was expected and what the pane drew. */
export function expect(condition, what, document) {
  if (condition) return;
  assert.fail(`${what}\nthe pane drew: ${document.getElementById("app")?.textContent ?? "(nothing)"}`);
}

export const WORDS = {
  configuredEmpty: "Ask about the document, or anything else.",
  unconfiguredEmpty: "Point the add-in at a model server first.",
};
