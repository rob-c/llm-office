// The pane itself: src/ui/app.js, the file the bundle's one script starts with.
//
// app.js draws into a document and patches the window, so it cannot be imported twice in one
// process: its state — which view is on screen, what was streamed — is per import, and its
// boot() runs the moment the module is evaluated. Each scenario under support/pane/ is
// therefore its own process, run by this file and judged by its exit code. Coverage is
// collected from those processes too (Node passes NODE_V8_COVERAGE down), so a pass here
// counts for app.js exactly as a pass in this process would.
//
// What is deliberately NOT here: importing app.js in this process to poke at its functions.
// Everything these scenarios touch goes through the DOM, the storage and the network — the
// same surfaces a person and a model server have.

import assert from "node:assert/strict";
import test from "node:test";
import { spawnSync } from "node:child_process";
import { readdirSync } from "node:fs";
import { join } from "node:path";
import { fileURLToPath } from "node:url";

// The scenarios are separate processes, but the harness that runs them is this file's own
// dependency: importing it here means a reader (and the coverage map) can see that this test is
// where src/ui/app.js is exercised.
import "../support/pane/harness.mjs";

const HERE = fileURLToPath(new URL(".", import.meta.url));
const SCENARIOS = join(HERE, "..", "support", "pane");

const CASES = [
  {
    name: "a mailbox, and the handoffs out of it",
    file: "outlook.mjs",
    covers: "src/ui/app.js: the Outlook host, the bubble's Copy and the three cross-app handoff prompts",
  },

  {
    name: "the history view, and opening a saved conversation from it",
    file: "history-load.mjs",
    covers: "src/ui/app.js: refreshSavedHistory, the history rows, loadConversationIntoState, and deleting one",
  },

  {
    name: "the review card: a diff, the Track switch, and unticking a change",
    file: "review.mjs",
    covers: "src/ui/app.js: the review mode, the word diff, the Track Changes pill, and a change's box",
  },

  {
    name: "a change that cannot be taken back, and the word that unlocks it",
    file: "destructive.mjs",
    covers: "src/ui/app.js: the destructive review card, the DELETE gate, the unlock, and the apply",
  },

  {
    name: "the pane noticing an error before anyone asks",
    file: "insights.mjs",
    covers: "src/ui/app.js: the document hints read on boot, the insight chip strip, and a chip's own question",
  },

  {
    name: "watching an answer arrive, after a refused attempt",
    file: "streaming.mjs",
    covers: "src/ui/app.js: the live bubble's timer and phase labels, a retry, the trace drawer, the finished bubble's Copy/Retry",
  },

  {
    name: "the composer's keyboard, and the ways a file gets into it",
    file: "composer-keys.mjs",
    covers: "src/ui/app.js: prompt history up and down, a pasted image read as base64, a text file, an unreadable one",
  },

  {
    name: "the reusable /commands a person adds for themselves",
    file: "skills.mjs",
    covers: "src/ui/app.js: custom skill chips, the add form's refusal, saving one with an app, the slash menu",
  },

  {
    name: "the config copied between apps, pasted, exported, and refused",
    file: "config-io.mjs",
    covers: "src/ui/app.js: the copy/paste/export panel, includeSecrets, the JSON that will not parse",
  },
  {
    name: "switching model server from the header",
    file: "profiles.mjs",
    covers: "src/ui/app.js: the model pill's popover, choosing a profile, and the way to Manage",
  },

  {
    file: "settings.mjs",
    what: "a first run with no Office: the settings screen, saved profiles, listing models, a refused save, clearing, the network panel",
  },
  {
    file: "chat.mjs",
    what: "a configured pane in a plain page: thinking, the answer streamed, a refusal, a stop, a dead server, a new chat",
  },
  {
    file: "office-powerpoint.mjs",
    what: "the pane in PowerPoint: the current slide and its shapes as the selection, the deck's skills and prompts",
  },
  {
    file: "office-word.mjs",
    what: "the pane in Word: the live selection pill, the Word tool set, the skills palette and its own quick prompts",
  },
  {
    file: "office-history.mjs",
    what: "undo, redo, a restore point, attaching a text file, and starting a new chat",
  },
  {
    file: "office-composer.mjs",
    what: "the composer's own machinery: the slash palette, the @mention popup, and the one question a tool call may ask a person",
  },
  {
    file: "office-writes.mjs",
    what: "a pane allowed to write: an applied change and its undo, a review card applied and discarded, and a refusal in read-only mode",
  },
  {
    file: "office-throws.mjs",
    what: "Office is there but its runtime throws: the pane opens anyway, unconfigured",
  },
  {
    file: "office-ready.mjs",
    what: "onReady answers twice and with nothing: the pane opens once, with no host information",
  },
  {
    file: "office-timeout.mjs",
    what: "onReady never answers: the five-second wait, and the pane opens without a host",
  },
];

for (const scenario of CASES) {
  test(`the pane in a real page: ${scenario.what}`, () => {
    const result = spawnSync(process.execPath, [join(SCENARIOS, scenario.file)], { encoding: "utf8", timeout: 120_000 });
    const where = `support/pane/${scenario.file}`;
    assert.equal(result.status, 0, `${where} failed:\n${result.stderr || result.stdout}`);
    assert.equal(result.signal, null, `${where} was killed by ${result.signal}`);
  });
}

test("every scenario is listed here, so none can be left out of the run", () => {
  const onDisk = readdirSync(SCENARIOS)
    .filter((name) => name.endsWith(".mjs") && name !== "harness.mjs")
    .sort();
  assert.deepEqual(onDisk, CASES.map((entry) => entry.file).sort(), "a scenario exists that this file does not run");
});
