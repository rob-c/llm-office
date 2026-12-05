---
title: "A generic single word in `keywords:` routes nothing, even though the skill lists it"
kind: "gotcha"
summary: "A single-word skill keyword that is in the router's GENERIC set (chart, deck, report) qualifies nothing on its own; two shipped keywords are dead because of it."
tags: [skills, routing, keywords, tests]
created: "2026-12-05T16:53:20.464Z"
updated: "2026-12-05T16:53:20.464Z"
---
The skill router only credits a keyword when the request has more than one word, or when the single word is not in `GENERIC`. So `chart` (in `GENERIC` at `src/core/skillsRouter.js:21`) and `wording` qualify nothing on their own, even when a SKILL.md lists them under `keywords:`. Both words are in the shipped library today (`skills/excel-dashboard-builder/SKILL.md`, `skills/word-plain-english/SKILL.md`) and both route to nothing.

## What this means for an author

- A shared word ("report", "deck", "audit") is not a claim: two skills in the same app will split it, and neither surfaces first. Seven of the 334 shipped keywords are like that — they are reachable as the *second* answer, which is what `test/skill-keywords.test.mjs`'s `SHARED` map records.
- An error code is a good keyword precisely because it is not generic: `#N/A` routes `excel-formula-debug` first.
- A keyword that routes nowhere is dead weight in the file an author tunes. Two of 334 are inert; `INERT` in `test/skill-keywords.test.mjs` names them, and that test fails the day one starts working so the entry gets deleted rather than forgotten.

```mermaid
flowchart LR
  A["keywords: in SKILL.md"] --> B{"single word?"}
  B -->|no, a phrase| C["matched by phrase, 6 points"]
  B -->|yes| D{"in GENERIC?"}
  D -->|"yes: chart, deck, report"| E["never qualifies a skill"]
  D -->|no| F["4 points if the request contains it"]
  C --> G["top-1 under the threshold?<br/>recommended, not loaded"]
  F --> G
```

## What to do instead

Give the skill two or three words a person would actually type ("build a chart from this table", not "chart") and keep the single words that carry meaning on their own — a formula error code, a named workflow ("redline"), a verb nobody else claims ("triage"). When adding a skill that reuses another's keyword in the same app, add the pair to `SHARED` in `test/skill-keywords.test.mjs` with the owner named, so the ambiguity is a decision rather than an accident.
