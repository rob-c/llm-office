---
title: "A boolean argument off the wire can be the string \"false\", which is truthy"
kind: "gotcha"
summary: "A JSON tool call can send bold:\"false\" and Boolean(\"false\") is true, so Excel formatting does the opposite; parse booleans with one strict asBoolean helper."
tags: [adapter, validation, excel, tool-calls, bugs]
created: "2026-12-05T16:40:19.776Z"
updated: "2026-12-05T16:40:19.776Z"
---
Every write verb this plugin offers is reached from a JSON tool call, so a boolean argument can arrive as the string `"false"` — and `Boolean("false")` is `true`. The Excel adapter applies format flags with exactly that coercion, so a model asking to un-bold a cell bolds it, reports success, and nothing anywhere says otherwise. The same coercion is in `wrap_text` (`src/hosts/excel/index.js:823`), and the class of bug is anywhere a verb does `Boolean(args.x)` on a value that came off the wire (`freeze`, `protect`, `hidden`, `has_header`, `as_text`, `as_formulas`, `autoFit`, PowerPoint's `bold`/`italic`/`show_*`).

```mermaid
flowchart LR
  A["tool call JSON<br/>bold: \"false\""] --> B["adapter.execute"]
  B --> C["Boolean(args.bold)"]
  C -->|"\"false\" is a non-empty string"| D["true"]
  D --> E["cell is bold<br/>result says changed: [bold]"]
  F["asBoolean(\"false\", \"bold\")<br/>the fix"] --> G["false"]
```

## How to see it

```bash
cd <repo> && node --input-type=module -e '
import "./src/core/catalogue.js";
import { createExcelAdapter } from "./src/hosts/excel/index.js";
import { fakeExcel } from "./support/fake-hosts.mjs";
const excel = createExcelAdapter({ Excel: fakeExcel().Excel });
console.log(await excel.execute({ verb: "excel.format_range", args: { address: "A1", bold: "false" } }));
'
# { sheet: "Sheet1", address: "A1", changed: [ "bold" ] }   ← and the cell is bold
```

`support/fake-hosts.mjs` is a test fixture but plain JavaScript: `fakeExcel()`, `fakeWord()`, `fakePpt()` build the object models the adapters touch, so any verb can be driven from a one-liner with no Office and no test file.

## What to do about it

Write one `asBoolean(value, name)` beside `clip` and `grid` in `src/core/verbs.js` that accepts real booleans, `"true"/"yes"/"1"` and `"false"/"no"/"0"`, returns `undefined` for absent, and throws `HostError(CODES.INVALID, …)` naming the argument for anything else — the same shape `src/core/colour.js` uses for colours. Use it for every boolean argument in every adapter.

The full list of findings from the same test run — the two doors (`ui/office-host.js` and `hosts/excel/index.js`) disagreeing about validation, `excel.write_range` writing an empty cell when `values` is missing, `sort_range` failing with a raw JavaScript error message instead of a repair hint, and the rest — is in `TESTFINDINGS.md` at the repository root, each with a reproduction and a fix sketch.
