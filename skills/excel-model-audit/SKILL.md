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

1. `excel.dependency_map` — maps every cross-sheet formula edge, flags potential circular
   sheet cycles, lists orphan sheets, and reports per-sheet formula totals in one call.
2. `excel.read_workbook_stats` and `excel.list_named_ranges` — if used cells > 1 000 000,
   scope the audit to the sheets the user names.

## 2. The four checks

Start with `excel.inspect_formulas` on each model/output sheet (catches errors, hardcoded
numbers inside formula columns, volatile functions like `INDIRECT`/`OFFSET`, and external
workbook links in one pass), then drill in:

### Check A — hardcoded numbers inside a formula block

Review `hardcodedInFormulaCols` from `excel.inspect_formulas` and inspect suspicious blocks
with `excel.read_range` (`include_formulas: true`). Flag literals buried inside formulas
(`=B7*1.035` beside `=B6*C6`). Propose `excel.set_named_range` + `excel.write_formulas`
**only if the user asks**.

### Check B — a column that does not follow its own pattern

Compare formulas down key columns. Flag any cell whose R1C1 shape differs from its neighbours
(`=B6*C6` vs `=$B$6*C6`).

### Check C — broken or circular references

Run `excel.find_errors` across the workbook, then call `excel.trace` (`direction: "precedents"`)
on each error cell to explain the causal chain hop by hop: `[Model!B145]` ← `[Calc!C22]` ← `[Inputs!A9]`.

### Check D — totals that do not tie & hidden filters

1. Check `excel.list_filters` so hidden filtered rows aren't mistaken for missing data.
2. On Total rows/columns, `excel.evaluate` the expected sum and compare with the stated total.
   Report mismatches without silently overwriting totals.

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
