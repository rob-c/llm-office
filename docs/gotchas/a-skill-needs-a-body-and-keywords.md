---
title: "A skill fixture needs a body and keywords, or neither route runs"
kind: "gotcha"
summary: "An explicit `/name` loads a skill's `body` and an automatic route matches its `keywords` — a fixture with neither exercises no skill code at all, and the send path looks covered."
tags: [skills, pane, fixtures, testing, gotcha]
created: "2026-12-05T17:20:20.834Z"
updated: "2026-12-05T17:20:20.834Z"
---
A bundled skill reaches the pane two ways, and they are different code: an explicit `/name` is expanded from the skill's own **body**, while a plain request is matched by `selectAutoSkill` against the skill's **keywords**. A scenario that gives a skill only a `name`, a `description` and `hosts` exercises neither — `explicit?.body` is undefined, so no skill is loaded, and the send path looks covered while both branches are dark.

```text
"/excel-data-cleanup tidy this sheet"
   → expandSlashInput → slashExpanded.skillName → state.skills.find(name) → explicit.body → activeSkill
"clean up the messes in this sheet"
   → !slashExpanded.matched → selectAutoSkill({ request, host, skills }) → routed skill → activeSkill
```

## The fixture a skill needs

```js
globalThis.__LLM_OFFICE_SKILLS__ = [
  { name: "excel-data-cleanup", description: "…", hosts: ["excel"],
    body: "Step 1: find errors. Step 2: fix them.",     // for the /name route
    keywords: ["clean up", "messes"] },                // for the automatic route
];
```

## Why the pane needs the global at all

`installedSkillsFor(hostKind)` reads `globalThis.__LLM_OFFICE_SKILLS__` and filters by host; with no host it returns `[]`, so a scenario with no Office frame has no slash commands at all and its palette can never open. Set both the global and the frame.

The same run took `src/ui/app.js` to 87.1% — the Skills toggle, Discard, and both skill routes.
