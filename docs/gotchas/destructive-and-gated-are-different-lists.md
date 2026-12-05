---
title: "Destructive and gated are different lists, and one is nineteen verbs long"
kind: "gotcha"
summary: "`gated` is one verb and `risk: \"destructive\"` is nineteen — reasoning from one list to the other produced a wrong \"dead code\" claim; enumerate both before declaring a branch unreachable."
tags: [verbs, risk, pane, coverage, gotcha]
created: "2026-12-05T17:03:30.088Z"
updated: "2026-12-05T17:03:30.088Z"
---
Two risk flags sit next to each other in the catalogue and mean different things: `gated` is the escape hatch (`meta.execute_officejs`, one verb), and `risk: "destructive"` is anything with no inverse — **nineteen** verbs, from `excel.clear_range` to `ppt.delete_slide`. I reasoned from the gated list to "the destructive review card is dead code", which was wrong, and one command showed it.

```text
catalogue
 ├ gated: true                    → 1 verb   meta.execute_officejs
 └ risk: "destructive"            → 19 verbs excel.clear_range, excel.delete_sheet,
                                    word.delete_range, ppt.delete_slide, …

gated        → toolDefinitions({ allowExecuteJs }): not offered to the model at all
destructive  → the review card's "Type DELETE to unlock" gate; Apply disabled until typed
```

```bash
node -e 'Promise.all([import("./src/core/verbs.js"), import("./src/core/catalogue.js")]).then(([, c]) => {
  console.log("destructive:", Object.entries(c.VERBS).filter(([, d]) => d.risk === "destructive").map(([n]) => n));
  console.log("gated:", Object.entries(c.VERBS).filter(([, d]) => d.gated).map(([n]) => n));
})'
```

## The habit

Before writing "this branch is unreachable", print the *set* that feeds it. A single `grep` for the flag at its definition site found one hit and I nearly published a product finding from it; enumerating the data (19 vs 1) took ten seconds and reversed the conclusion.
