---
title: "The compliant backlog: explain-selection first, then convention learning, then a visible plan"
kind: "decision"
summary: "Inside the one-origin contract only explain-selection, convention learning, plan-before-change and onboarding are fully buildable — build them in that order; multi-document and MIP stay out."
tags: [features, policy, backlog, decision]
created: "2026-12-05T21:42:24.339Z"
updated: "2026-12-05T21:42:24.339Z"
---
The compliant backlog comes out of the policy, not out of taste: a feature is buildable when its bytes go nowhere but the model server the person configured. Scoring `PIFEATUREANALYSIS.md` §4.1 against `src/core/contract.js`'s three-entry `URL_INVENTORY` leaves exactly three gaps that are fully buildable, one with a compliant variant, and one that is only partly possible.

```text
explain this selection      get_selection/read_selection + insightsFor + the cite renderer
convention learning         excel.read_format, word.list_styles → a local style profile
plan before the first call  a round that emits a plan and no tool calls
onboarding in the pane      static content; no fetch
multi-document context      ✗ as described (Graph); ✓ as a pasted/imported file, or compare_ranges
sensitivity labels          ~ read the label through the adapter; never call MIP
```

## Build order, and why that order

1. **Explain-this-selection** in all four hosts — the highest-recognition competitor interaction, built entirely over verbs that already exist, so zero policy risk and the smallest diff.
2. **Convention learning** — number formats, styles, template: what makes a second turn read as though the same person wrote it.
3. **Plan before the first change** — the trust gap the risk gates half-close already; the changeset can render a plan with no new state.
4. **Onboarding** — ships with the landing page, because that is where a first-time reader arrives from.

## What stays out

Every §7 row is a decision to become a cloud product. The recommendation in the analysis is not to: the shipped safety stack — risk classes, the DELETE gate, preflight, stale detection, the undo journal, the guard — is the thing a cloud competitor cannot copy without giving up its own architecture.
