---
name: excel-variance-reconcile
description: Compare two sheets or ranges (Budget vs Actuals, Forecast vs Prior, v1 vs v2), surface top variances and formula drift, and build a live variance bridge.
hosts: [excel]
keywords: ["reconcile", "reconciliation", "variance", "budget vs actual", "actuals", "compare sheets", "compare ranges", "diff sheets", "what changed between", "delta", "bridge"]
version: 1
---

# Variance & Sheet Reconciliation

Use this when the user asks to "compare Budget vs Actuals", "reconcile two sheets", "show what changed between v1 and v2", or "build a variance bridge".

## When to use
- Comparing two versions of a model, two periods, or Budget vs Actuals.
- Explaining why two summary totals disagree or identifying formula drift between sheets.

## Steps
1. Call `excel.list_sheets` and `excel.list_filters` on both sheets so active filters do not hide rows during reconciliation.
2. Call `excel.compare_ranges` between baseline (`sheet_a`/`address_a`) and comparison (`sheet_b`/`address_b`) to compute exact changed cell counts, value deltas, percent changes, and formula drift in one call.
3. For the largest unexpected variances, call `excel.trace` (`direction: "precedents"`) or `excel.dependency_map` to identify the root driver rather than just restating the delta.
4. Present a crisp executive breakdown ranked by absolute variance, citing every cell as `[Sheet!Cell]`.
5. If the user asks to build a variance sheet:
   - Create a dedicated `Variance` sheet with `excel.add_sheet` and colour its tab with `excel.set_tab_color`.
   - Write live formulas (`=Actual-Budget`, `=IFERROR((Actual-Budget)/ABS(Budget),0)`) with `excel.write_formulas`.
   - Apply accounting borders (`excel.set_borders` `preset: "total"`), number formats (`#,##0`, `0.0%`), and highlight material variances with `excel.conditional_format`.
   - Finish with `excel.autofit` and `excel.inspect_formulas` to confirm zero errors.

## Never
- Never hardcode variance deltas as static numbers when live formulas can link both sheets.
- Never claim two sheets reconcile if `shape_mismatch` is true or filters are active without stating it.
