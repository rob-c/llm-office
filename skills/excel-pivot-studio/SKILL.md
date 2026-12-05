---
name: excel-pivot-studio
description: Build, reshape, sort, filter, and slice Excel PivotTables cleanly without deleting and recreating existing pivots.
hosts: [excel]
keywords: ["pivot", "pivot table", "pivottable", "slicer", "slice by", "cross-tab", "crosstab", "group by", "summarize by", "refresh pivot"]
version: 1
---

# Excel Pivot Studio

Use this when the user asks to "build a pivot table", "create a pivot summary with slicers", "group revenue by region and quarter", "update the existing pivot table", or "sort and filter this pivot".

## When to use
- Creating a new interactive PivotTable summary from a structured range or Excel Table.
- Modifying, sorting, filtering, refreshing, or adding slicers to an existing PivotTable.

## 1. Inspect existing tables and pivots first
1. Call `excel.list_sheets`, `excel.list_tables`, and `excel.list_pivots` to see what already exists.
2. Call `excel.summarize_column` on the source table/range to verify exact column header names, data types (numeric vs categorical), and whether blank headers exist (PivotTables fail on blank headers).
3. **Reshape, don't rebuild**: If a PivotTable already exists for this data, modify it in place using `excel.update_pivot`, `excel.sort_pivot`, `excel.filter_pivot`, or `excel.refresh_pivot` instead of deleting and recreating it.

## 2. Build or update the PivotTable cleanly
1. Place a brand-new pivot on a dedicated summary sheet (`excel.add_sheet`, e.g. `Pivot Summary`) so it never collides with growing source data.
2. Call `excel.create_pivot` with exact header strings from step 1 (`rows`, `columns`, `values`, `filters`).
3. Sort meaningfully (`excel.sort_pivot` descending by the primary value field) and apply any requested category filter (`excel.filter_pivot`).
4. If the user wants interactive filtering, add 1–2 high-value slicers via `excel.create_slicer` positioned neatly beside (never overlapping) the pivot range.
5. Optionally add a companion chart (`excel.create_chart`) and call `excel.autofit` on the pivot sheet.

## 3. Verify & report
1. Call `excel.refresh_pivot` and `excel.read_range` on the pivot output to confirm totals tie out and zero `#REF!` / `(blank)` surprises appeared.
2. Call `excel.capture_range` (when vision is available) to verify slicers and pivot columns do not overlap or truncate.
3. Report: source table/range, pivot location (`[Pivot Summary!A3]`), rows/columns/values configured, top 3 findings from the pivot, and any slicers added.

## Never
- Never guess column header spellings — always verify exact headers first.
- Never delete an existing PivotTable just to change a field, sort order, or filter.
