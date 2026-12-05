---
title: "A refused verb argument covers the refusal and hides the body behind it"
kind: "instruction"
summary: "When the verb sweep's generated arguments are refused, the refusal branch is covered and the body is not — probe every verb and print its `code: message`, then fix the sampler shape it names."
tags: [coverage, testing, sweep, sampler, instruction]
created: "2026-12-04T11:59:07.147Z"
updated: "2026-12-04T11:59:07.147Z"
---
A refusal is cheap coverage and a lie. When the sweep's generated arguments are *rejected* before the adapter body runs, the `INVALID_ARGUMENT` branch lights up and the body it guards stays dark — so the report looks healthy per-verb while seven PowerPoint verbs executed nothing. The tell is a run of uncovered blocks *after* an argument validation: `ppt.add_shape`, `ppt.set_shape_style` and `ppt.add_callout_card` all refused on "outline must be a colour like #1B5E20" because the sampler knew `color` and `fill` but not `outline` or `accent`.

```text
sampleValue(name, spec)
  enum              → spec.enum[0]
  number, /width/   → 480   (a chart is 160–960 points wide; 2 is refused)
  number, /height/  → 300   (120–540 high)
  array, /series/   → [{ name, values: [1, 2, 3] }]   (as many values as categories)
  array, /colou?rs?/ → ["#1B5E20", "#0D47A1", "#B71C1C"]
  string, /layout/  → "Title 1"                        (a deck only answers names it has)
```

## Finding the arguments a verb refuses

Run one probe that prints, per verb, `code: message`, and read the messages rather than guessing:

```js
for (const [name, def] of Object.entries(VERBS)) {
  const out = await adapter.execute({ verb: name, args: sampleArgs(def) }).then(() => null, (e) => `${e.code}: ${e.message}`);
  if (out) console.log(name, out);
}
```

Every message names exactly the argument that is wrong. Four sampler fixes — layout, colours, series, sizes — took `ppt/index.js` from 87.6% to 91.0%.

## What a refusal *should* mean

The refusals that remain are `UNSUPPORTED`: a chart needs a base64 encoder the double has not got, and an old PowerPoint cannot insert a picture. Those are branches the sweep exists to reach, and no fixture change should remove them.
