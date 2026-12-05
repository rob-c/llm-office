---
name: excel-scenario
description: Build linked Base / Upside / Downside scenarios from an existing model using dependency discovery, single-source drivers, and side-by-side KPI comparison.
hosts: [excel]
keywords: ["scenario", "base case", "upside", "downside", "best case", "worst case", "optimistic", "pessimistic", "what if", "three cases", "scenario comparison"]
version: 2
---

# Building scenarios

Use this when the user asks for "a scenario tab", "compare base upside and downside scenarios", "what if we grow slower", "best case vs worst case", or "build three cases".

## 1. Discover true root drivers first
1. Call `excel.list_sheets`, `excel.list_named_ranges`, and `excel.dependency_map` to identify the real root input drivers and headline outputs automatically instead of guessing.
2. Read the candidate driver block with `excel.read_range` (including formulas) to verify which cells are independent inputs vs derived cells.
3. If there are more than four root drivers, confirm with the user which 2–4 drivers to vary before building.

## 2. Choose the clean architecture
Offer two shapes, defaulting to **A** for compact models and **B** for multi-block models:
- **A. Single `Scenarios` sheet with side-by-side columns** (`Driver | Base | Upside | Downside`) plus a KPI Comparison block referencing each case via formulas.
- **B. Linked model duplicates** (`excel.duplicate_sheet` → `Model (Base)`, `Model (Upside)`, `Model (Downside)`) driven by one single-source `Scenarios` assumptions table. Never duplicate an inputs sheet three times.

## 3. Build in one cohesive changeset
1. `excel.add_sheet` for `Scenarios` (and `excel.duplicate_sheet` if using shape B).
2. `excel.write_range` the driver assumptions table (style inputs in blue font `#0000FF` via `excel.format_range`).
3. Wire formulas with `excel.write_formulas` so every case references the `Scenarios` driver cells (`=Scenarios!C2`) and the summary comparison table pulls outputs via live formulas.
4. Promote the summary block with `excel.create_table` + `excel.toggle_table_totals` (where additive) + `excel.set_table_style`.
5. Add a comparison chart (`excel.create_chart` + `excel.configure_chart_series`) showing Base / Upside / Downside side by side.

## 4. Verify & report
1. Run `excel.find_errors` across the new sheets to confirm zero `#REF!`, `#NAME?`, or `#VALUE!` errors.
2. If vision is available, call `excel.capture_range` on the `Scenarios` summary to confirm clean formatting and zero `###` truncation.
3. Report: drivers varied, exact cell citations (`[Scenarios!B2:D5]`), formula chain for each headline KPI, and any non-orthogonal driver assumptions (e.g. growth and churn linked).

## Rules
- Duplicate, never overwrite the user's original model tab.
- Inputs stay single-source: scenarios change *references*, never duplicated hardcoded numbers.
