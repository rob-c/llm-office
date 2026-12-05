---
title: "Property tests: a seeded generator, and one test() per generated case"
kind: "instruction"
summary: "For model-written input (addresses, prose, formulas) generate a seeded sample once at module level and declare one test() per case asserting a property, not an output."
tags: [tests, property-testing, conventions, a1, markdown]
created: "2026-12-05T17:14:43.017Z"
updated: "2026-12-05T17:14:43.017Z"
---
When a layer's input comes from the model rather than from a form, the examples a person thinks of are the least interesting inputs. The pattern is now in eight files and they are what to copy: `test/address-properties.test.mjs` (182 tests over generated cells, ranges and formulas), `test/text-properties.test.mjs` (338 over generated prose, grids and hostile document text), `test/settings-properties.test.mjs` (267 over generated settings blobs: `normalise` is idempotent, a credential never reaches a URL, export→import preserves the connection), `test/history-context-properties.test.mjs` (170 over generated conversations and records: trimming never grows a conversation and never leaves a tool call unanswered, compaction respects its budget or its floor), `test/suggestion-properties.test.mjs` (237 over generated requests and drafts: routing only offers installed skills, ghost text keeps the draft as a prefix, the palette never returns a command that does not match), `test/changeset-properties.test.mjs` (231 over generated batches: the order is a permutation of what was approved, the books balance after applying, no content argument reaches the audit log), `test/plan-properties.test.mjs` (235 over generated journals and batches: undo is all-or-nothing, a rewind accounts for every change after the point, pre-flight puts every change in exactly one pile) and `test/fence-and-media-properties.test.mjs` (117 over generated argument trees and image sizes: a refusal exists exactly when a hit does, `byteLength` agrees with a real decoder). All eight use a six-line `mulberry32` seeded generator, so the same 40 inputs appear on every run and a failure names an input you can paste back into a one-liner.

## The rules that make it worth having

- Declare **one `test()` per generated case**, not one test looping forty cases. The failing name has to be the input (`word diff #12 reconstructs both texts: the north … → £1.2m and`), otherwise a red run says "the diff is wrong" and you learn nothing.
- Assert a property that survives a rewrite: `same+del === before` and `same+ins === after`; `overwritten <= changed <= cells`; `bounds` and `fromBounds` are inverses; `parseRange(formatRange(r))` keeps the same corners; no `<` in rendered HTML except the module's own tags.
- Keep the alphabet full of what breaks renderers: `<script>`, `<img src=x onerror=…>`, an unclosed code fence, a bare `&`, zero-width characters, emoji, RTL marks, 50 KB of one letter.
- Do not assert the *output* of a pure function you already snapshot elsewhere; assert the relation between two calls.

```mermaid
flowchart LR
  A["seeded mulberry32<br/>at module level"] --> B["CASES = 40 generated inputs"]
  B --> C["for each case: test()"]
  C --> D["property: same+del === before"]
  D -->|fails| E["name is the input,<br/>reproducible"]
  D -->|passes| F["rewrite-safe claim"]
```

## Where it fits

Use it for anything that takes model-written input or a four-writer object: the address layer (`src/core/a1.js`), the diffs (`src/core/diff.js`), the markdown renderer and citation linker (`src/core/citations.js`), the injection scanner (`src/core/injection.js`), settings (`src/core/settings.js`), stored history (`src/core/history.js`), context trimming (`src/core/context.js`) and the suggestion layer (`src/core/next-query.js`, `src/core/skillsRouter.js`). Do not use it for `policy.js`: that is a decision over a small enumerated state (4 modes × 5 risks × gated), and an exhaustive table says more than a sample.
