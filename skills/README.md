# Skills

Playbooks the model can load when a request matches. One folder per skill, each
containing a `SKILL.md` with YAML front matter:

```markdown
---
name: excel-model-audit
description: Audit a financial model for hardcoded values and broken references.
hosts: [excel]
version: 1
---

# Title

Prose instructions. Refer to verbs by name (`excel.read_range`), never to code.
```

## Rules for authors

1. **Say when to use it, first line.** The description is all the model sees until
   it loads the skill, so it must be a trigger, not a summary.
2. **Reference verbs by name.** The catalogue in `docs/11-action-catalogue.md` is
   the vocabulary; a skill that invents a verb teaches the model to fail.
3. **Bound the work.** "At most 20 paragraphs at a time", "four to eight slides".
   Unbounded instructions produce unbounded tool calls.
4. **State what not to do.** The most useful line in most skills is a *never*.
5. **No network, no files, no code.** A skill is prose; anything else is a bug.

## Bundling

Skills in this directory are parsed and inlined into `dist/index.html` at build time by `scripts/build.mjs`. To add or edit a skill, update its folder here and run `npm run build`. The model sees names and one-line descriptions up front, and loads full bodies on demand with `meta.skills_load`.

## Shipped today

| Skill | Host | What it does |
|---|---|---|
| `excel-model-audit` | Excel | four checks for hardcoded values, inconsistent columns, broken refs, totals that do not tie |
| `excel-scenario` | Excel | base / upside / downside without disturbing the model |
| `word-plain-english` | Word | rewrite preserving styles, numbering and tracked changes |
| `excel-sensitivity-table` | Excel | a two-way grid built from formulas, never pasted values |
| `word-redline-summary` | Word | classify tracked changes and say what to push back on |
| `ppt-deck-outline` | PowerPoint | plan then build slides using the deck's own layouts |
