---
name: excel-scenario
description: Build base / upside / downside scenarios from an existing model without disturbing it.
hosts: [excel]
keywords: ["scenario", "base case", "upside", "downside", "best case", "worst case", "optimistic", "pessimistic", "what if", "three cases", "cases"]
version: 1
---

# Building scenarios

Use this when the user asks for "a scenario tab", "sensitivities", "what if we grow
slower", or "compare three cases".

## 1. Understand the inputs first

1. `excel.list_sheets` and `excel.list_named_ranges`.
2. Identify the *drivers*: cells that are blue-font inputs, or the only cells in a
   block with no formula. Read them: `excel.read_range` with formulas.
3. Confirm with the user which drivers to vary if there are more than four. Do not
   guess: varying the wrong input makes the whole exercise useless.

## 2. Choose the shape

Offer two, and pick the second unless the user asked for sheets:

**A. One sheet, three columns** — best for few drivers.
```
        A            B        C        D
  1   Driver       Base     Upside   Downside
  2   Growth       3.0%     4.5%     1.5%
  3   Churn        8.0%     7.0%     10.0%
```

**B. Three sheets** — best when the model is large: `excel.duplicate_sheet` of the
model sheet, renamed `Model (Base)`, `Model (Upside)`, `Model (Downside)`. Never
duplicate the *inputs* sheet three times: inputs stay single-source.

## 3. Build it

1. `excel.duplicate_sheet` (if shape B) — one action each.
2. `excel.add_sheet` for a `Scenarios` summary if one does not exist.
3. `excel.write_range` the driver table.
4. On each model sheet, `excel.write_formulas` so the driver cells *reference* the
   scenario table (`=Scenarios!C2`) rather than holding literals.
5. `excel.create_table` over the scenario data so it can be filtered.
6. If the user wants a picture: `excel.create_chart` on the output row.

All of this goes into **one changeset** so the user sees the whole plan as a unit.

## 4. Report

- Which drivers were varied and by how much.
- Where the scenarios live.
- Which cells now reference the scenario table, cited.
- The output for each case, with the formula chain behind the number.

## Rules

- Duplicate, never overwrite the user's model.
- Inputs are single-source: scenarios change *references*, not hardcoded numbers in
  three places.
- If a driver is not independent (e.g. growth and churn are linked), say so instead
  of pretending the axes are orthogonal.
