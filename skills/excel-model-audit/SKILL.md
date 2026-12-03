---
name: excel-model-audit
description: Audit a financial model for hardcoded values, inconsistent formulas, and broken references.
hosts: [excel]
keywords: ["audit", "hardcoded", "hard-coded", "hard coded", "sound", "tie", "tie out", "inconsistent", "inconsistency", "check my model", "financial model", "model for errors", "before I send", "review the formulas", "check the formulas"]
version: 1
---

# Auditing a spreadsheet model

Use this when the user asks whether a model is sound, "check my formulas", "why
does this not tie", or is about to send a workbook to someone else.

## 1. Map before you read

1. `excel.list_sheets` — note which sheet looks like Inputs, which like Model,
   which like Output.
2. `excel.read_workbook_stats` — if used cells > 1 000 000, tell the user the
   audit will be scoped to the sheets they name, and ask which.
3. `excel.list_named_ranges` — a model with no names is usually a model with
   hardcoded ranges.

## 2. The four checks

Run them one sheet at a time, and report findings as you go rather than at the end.

### Check A — hardcoded numbers inside a formula block

Read each model block with `excel.read_range` and `include_formulas: true`. A cell
whose formula contains a literal that is not 0, 1 or 100 where its neighbours
reference cells:

```
B7  =B6*C6      ← consistent
B8  =B7*1.035   ← suspicious: 3.5% is buried in the formula
```

Report: sheet, cell, formula, and what the literal probably should be (a named
input). Propose `excel.set_named_range` + `excel.write_formulas` to fix **only if
the user asks**.

### Check B — a column that does not follow its own pattern

For each column in the block, compare the formulas down the column. Flag any cell
whose R1C1 shape differs from its neighbours (`=B6*C6` vs `=$B$6*C6` is a real
bug 90 % of the time).

### Check C — broken or circular references

`excel.read_range` with formulas on the output sheet. Values of `#REF!`,
`#DIV/0!`, `#VALUE!` or `#N/A` are the entry points. For each, read the referenced
cells and explain the *chain*, citing each hop: `B145 ← C22 ← Sheet2!A9`.

### Check D — totals that do not tie

If there is a Total row/column, `excel.evaluate` the sum and compare with the
stated total. A mismatch is a finding; do not "fix" it by overwriting the total.

## 3. Report

Answer in this shape:

- **What I checked** — sheets and ranges, with the used range of each.
- **Findings** — one line each: `Sheet!Cell — what is wrong — why it matters`,
  every cell cited as `[Model!B8]` so the user can click it.
- **What I did not check** — be explicit; a partial audit presented as complete is
  worse than no audit.
- **Suggested fixes** — as prose. Only propose tool calls if the user asked you to
  change something.

## Rules

- Never write to the workbook during an audit unless asked.
- Never claim a model "balances" if you have not evaluated the totals.
- If a sheet is protected, say so and audit what is readable.
