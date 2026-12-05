---
title: "Adding a meta verb: verbs.js, the count test, the runner, and the sweep"
kind: "instruction"
summary: "Checklist for adding a shared meta.* verb across all Office hosts without breaking catalogue counts, previews, schemas, or coverage."
tags: [verbs, meta, catalogue, testing, instruction]
created: "2026-12-05T22:00:00.000Z"
updated: "2026-12-05T22:00:00.000Z"
---
Shared `meta.*` verbs are registered once and offered across Excel, Word, PowerPoint, and Outlook. Adding one touches five places:

1. **Catalogue (`src/core/verbs.js`):** Register the verb with `def("meta", "<name>", { risk, description, parameters, required, preview })`. Keep `risk: RISK.READ` for non-mutating meta verbs so `readsDocumentContent()` remains false and policy gates do not treat them as document writes.
2. **Pure validation module (`src/core/<feature>.js`):** Validate arguments and throw `new HostError(CODES.INVALID, "...")` on bad input — never a bare `Error` (`docs/rules/verb-refusals-carry-a-code.md`).
3. **Pane tool runner (`src/ui/app.js`):** Handle `"meta.<name>"` inside `runTool()` before falling through to `runner.run(...)`, and filter it out of `offeredTools` when a mode forbids it (for example, `meta.plan` is omitted in `read-only` mode).
4. **Catalogue & preview tests:** Update the exact total in `test/office-engine.test.mjs` (`VERB_NAMES.length`) and add preview assertions in `test/verb-previews.test.mjs`.
5. **Sweep & pane scenario:** Verify `test/verb-sweep.test.mjs`, `test/verb-schemas.test.mjs`, and `test/coverage-map.test.mjs` stay green, and add a dedicated `support/pane/<feature>.mjs` scenario registered in `test/app-pane.test.mjs`.
