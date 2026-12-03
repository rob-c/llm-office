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

const HERE = fileURLToPath(new URL(".", import.meta.url));
const SCENARIOS = join(HERE, "..", "support", "pane");

const CASES = [
  {
    file: "settings.mjs",
    what: "a first run with no Office: the settings screen, listing models, a refused save, clearing, the network panel",
  },
  {
    file: "chat.mjs",
    what: "a configured pane in Excel: thinking, tool calls and their chips, a refusal, a fault, a stop, a tab switch",
  },
  {
    file: "generic.mjs",
    what: "Office is there but onReady throws: the common document API, and a pane with nothing configured",
  },
  {
    file: "office-ready.mjs",
    what: "onReady answers twice and with nothing: the pane opens once, with no host information",
  },
  {
    file: "office-timeout.mjs",
    what: "onReady never answers: the five-second wait, a URL a browser will not send, a send stopped by the settings check",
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
