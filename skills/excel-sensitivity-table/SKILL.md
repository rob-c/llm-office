---
name: excel-sensitivity-table
description: Build a two-way sensitivity table showing how an output moves as two inputs vary.
hosts: [excel]
keywords: ["sensitivity", "two-way", "two way", "data table", "grid of", "tabulate", "if both", "both change", "vary"]
version: 1
---

# A sensitivity table

Use this when the user asks "what if growth and churn both move", "show a sensitivity",
"tabulate the output" or wants a data table without Excel's Data Table feature (which
Office.js cannot drive).

## 1. Find the mechanism first

1. `excel.list_sheets`, then `excel.read_range` with formulas on the model sheet.
2. Identify **one output cell** (a total, a margin, an IRR) and **two independent inputs**.
   Confirm them with the user — a sensitivity table about the wrong two inputs is worse
   than none.
3. If an input is derived from the other, say so and stop: the grid would be meaningless.

## 2. Choose the shape

```
        A            B        C        D        E
  1   Growth ↓ / Churn →   6%       8%      10%
  2        1%             x        x        x
  3        3%             x        x        x
  4        5%             x        x        x
```

Row input down column A, column input across row 1, output in the body.

## 3. Build it without touching the model

1. `excel.add_sheet` a new sheet named for the exercise (`Sensitivity`).
2. `excel.write_range` the axes (labels and values) — these are plain numbers.
3. Body cells must be **formulas that read the model**, not pasted values. A sensitivity
   grid of hard-coded numbers is dead the moment an input changes. Write them with
   `excel.write_formulas`, which writes a grid of formulas in one call and says so in the
   preview — a `=B14-B4` written through `excel.write_range` is a formula too, but one call
   that means "formulas everywhere" is easier to check before it lands.
4. If the output cannot be expressed as a formula of the two inputs, say so and offer to
   compute the grid with `excel.evaluate` instead, proposing the resulting block as one
   change.

Everything lands as **one changeset** so the user sees the whole grid before it exists.

## 4. Report

- Which output, which two inputs, and the ranges used.
- The shape of the grid (rows × columns) and where it lives.
- Any pair of inputs that produced an error (`#DIV/0!`, `#VALUE!`) — never hide those.

## Rules

- Never overwrite the model sheet to build the table.
- Never present a grid you have not read back at least once.
- If the model has no single output (many outputs), offer one table per output rather than
  a combined sheet.
