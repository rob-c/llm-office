---
name: excel-sensitivity-table
description: Build a dynamic two-way sensitivity grid with live formulas, color-scale heatmap styling, and error checks without disturbing the original model.
hosts: [excel]
keywords: ["sensitivity", "two-way", "two way", "data table", "grid of", "tabulate", "if both", "both change", "vary", "heatmap"]
version: 2
---

# Two-Way Sensitivity Table

Use this when the user asks "build a two-way sensitivity table", "what if growth and churn both move", "show a sensitivity grid", "discount rate vs terminal growth", or wants a data table without Excel's legacy Data Table array (which Office.js cannot drive).

## 1. Verify the output and two independent inputs
1. Call `excel.list_sheets`, `excel.list_named_ranges`, and `excel.dependency_map` to trace the headline output back to its root inputs.
2. Read the model formulas (`excel.read_range` with formulas) and confirm **one output cell** (e.g. NPV, IRR, EBITDA margin) and **two independent inputs**.
3. If one input is derived from the other, stop and tell the user — the grid would be meaningless.

## 2. Layout shape
```
        A                    B       C       D       E
  1   Growth ↓ / Churn →    6%      8%     10%     12%
  2         1%              =…      =…      =…      =…
  3         3%              =…      =…      =…      =…
  4         5%              =…      =…      =…      =…
```
Put the row driver down column A, column driver across row 1, and highlight the current Base Case intersection.

## 3. Build on a dedicated `Sensitivity` sheet
1. `excel.add_sheet` named `Sensitivity` (never overwrite the model sheet).
2. `excel.write_range` the title block and axis values (styled as inputs with `excel.format_range` + matching number format `%` / currency).
3. Write the grid body with `excel.write_formulas` using mixed absolute/relative references (`$A2`, `B$1`) that compute the output dynamically whenever axes change.
   - If the output depends on a multi-step iterative model that cannot be collapsed into a single closed-form formula, say so transparently and compute the grid via `excel.evaluate` as one clearly labeled evaluated block (noting it is a snapshot).
4. Apply a clean 3-color heatmap (`excel.conditional_format` with `rule: "color_scale"`) across the grid body, plus clean borders (`excel.set_borders`) and `excel.autofit`.

## 4. Verify & report
1. Run `excel.find_errors` on `Sensitivity` and read back the grid (`excel.read_range`) — never report a grid you have not read back.
2. Call `excel.capture_range` (if vision is available) to verify the heatmap and labels fit cleanly with zero `###` truncation.
3. Report: output formula, the two input axes, grid dimensions, min/base/max values with clickable citations (`[Sensitivity!B2:E4]`), and any input pair that produced an error (`#DIV/0!`, `#NUM!`).
