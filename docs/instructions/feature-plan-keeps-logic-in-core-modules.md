---
title: "A feature plan that cannot add an origin: logic in core modules, wiring through existing seams"
kind: "instruction"
summary: "Each planned feature adds a `src/core/*.js` module with its own test and wires into app.js only through an existing seam; the bundle-address, coverage-map and verb-count tests are the tripwires."
tags: [feature-plan, architecture, policy, testing, instruction]
created: "2026-12-05T21:46:22.182Z"
updated: "2026-12-05T21:46:22.182Z"
---
`FEATUREPLAN.md` at the repository root plans five features that add no origin: explain-this-selection, follow-the-document's-conventions, a visible plan before the first tool call, onboarding in the pane, and sensitivity labels. The plan's load-bearing idea is that each feature puts its **logic in a new `src/core/*.js` module with its own test file** and only wires it into `src/ui/app.js` through a seam that already exists — `buildSystemPrompt`'s `extra`, the ask-card pattern, the review card's markup, `#use-selection`.

```text
feature                 new core module            seam it uses
explain this selection  explain-selection.js       loadIntoComposer + the cite renderer
conventions             style-profile.js           buildSystemPrompt({ extra })   app.js:2979
plan before first call  plan.js + a meta.plan verb the ask-card wait pattern
onboarding              onboarding.js              a new "welcome" view
sensitivity labels      labels.js                  refreshDocumentHints + applyPending
```

## The four facts that make it a plan rather than a wish

- `test/bundle.test.mjs` already fails on any address not in `src/core/contract.js`'s inventory, so a feature cannot quietly add a URL.
- `test/coverage-map.test.mjs` already fails on a `src/` module no test reaches, so a new module must come with its test.
- `test/office-engine.test.mjs:60` asserts `VERB_NAMES.length === 221` — adding `meta.plan` means editing that number, which is exactly the tripwire you want.
- `src/core/settings.js:387` `KNOWN_IMPORT_KEYS` silently drops unknown keys on import, so every new setting must be added there or it will vanish on a config round-trip.

## The trap the plan names first

A plan card must render the model's words verbatim. Generating it from the tool calls the pane expects would teach people to distrust the plan, which is worse than having none.
