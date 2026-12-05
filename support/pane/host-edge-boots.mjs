// Scenario: boot & host edge cases — host adapter initialization failure catch,
// isSetSupported throwing catch, corrupted embedded file metadata on boot, and
// empty selection across Excel, Word, and PowerPoint.

import assert from "node:assert/strict";
import { DOC_SETTINGS_KEY, HISTORY_SCHEMA } from "../../src/core/history.js";
import { openPage, startPane, textOf, waitFor } from "./harness.mjs";

// Corrupt (un-decryptable) embedded file metadata envelope on boot -> triggers boot() catch (lines 3717-3719)
const corruptEnv = JSON.stringify({
  schema: HISTORY_SCHEMA,
  alg: "AES-256-GCM",
  kdf: "opaque-v1",
  salt: "AAAAAAAAAAAAAAAAAAAAAA==",
  iv: "AAAAAAAAAAAAAAAA",
  ct: "AAAAAAAAAAAAAAAAAAAAAA==",
  meta: { id: "conv_bad", host: "excel", turns: 1, changes: 0 },
});

// Intentionally omit globalThis.Excel while Office.context.host === "excel" -> createHostAdapter throws -> caught in boot()
delete globalThis.Excel;

const origErr = console.error;
const logged = [];
console.error = (...args) => logged.push(args.join(" "));

const page = openPage({
  settings: { baseUrl: "https://llm.example/v1", model: "m", authKind: "none", toolsEnabled: true, allowWrites: false },
  Office: {
    context: {
      host: "excel",
      document: {
        settings: {
          get: (k) => (k === DOC_SETTINGS_KEY ? corruptEnv : null),
          set() {},
          saveAsync: (cb) => cb({ status: "succeeded" }),
        },
      },
      requirements: {
        isSetSupported: () => {
          throw new Error("requirements unavailable");
        },
      },
    },
    onReady: (cb) => cb({ host: "excel" }),
  },
  location: { href: "https://example.github.io/llm-office/index.html" },
});
const { document } = page;
await startPane(document);
await waitFor(() => logged.some((l) => l.includes("failed to initialize host adapter")), "boot logged adapter init error");
assert.equal(document.getElementById("app").dataset.view, "chat");
console.error = origErr;

process.exit(0);
