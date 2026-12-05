---
name: excel-data-profiler
description: Profile a dataset's distributions, missing values, outliers, duplicates, filters, and formula health in one pass before cleaning or modelling.
hosts: [excel]
keywords: ["profile", "statistics", "summary stats", "outliers", "missing values", "duplicates", "data quality", "distribution", "describe dataset", "explore data"]
version: 2
---

# Excel Data Profiler

Use this when the user asks to "profile this dataset", "summarize these columns", "check data quality", "find outliers and missing values", or "give me descriptive statistics".

## When to use
- User asks to explore, profile, summarize, or check data quality on a large table or sheet without dumping raw rows into chat.
- Before cleaning, pivoting, or building a model on unfamiliar data.

## 1. Survey in one pass (read-only)
1. Call `excel.list_sheets`, `excel.list_tables`, and `excel.get_selection` (when the user references "this selection") to locate the exact dataset boundary.
2. Call `excel.list_filters` — active AutoFilters hide rows and can distort manual checks if overlooked.
3. Call `excel.summarize_column` on the full data range to get per-column types, counts, missingness, uniqueness, quartiles, min/max, mean, median, stdev, and top categories in one atomic call.
4. Call `excel.inspect_formulas` on the same sheet to surface formula errors, hardcoded overrides inside formula columns, and volatile functions (`OFFSET`, `INDIRECT`, `NOW`).

## 2. Report findings with exact citations
Present a compact markdown summary table:
- **Shape & scope**: sheet, table name (if any), row/column count, active filters, and clickable anchor (`[Sheet1!A1:H250]`).
- **Per-column health**: type, non-null count, missing %, distinct count, min / median / max (or top 3 values for text), and anomaly flags (skew, extreme outliers, mixed numeric/text types).
- **Formula & structural alerts**: errors, hardcoded overrides, merged cells, or blank header gaps.

## 3. Offer non-destructive next steps
Only if the user asks to act on the findings, offer targeted follow-ups:
- Highlight anomalies without modifying data: `excel.conditional_format` (`rule: "duplicates"`, `"top10"`, or `"color_scale"`).
- Add input guardrails: `excel.data_validation`.
- Clean or deduplicate: hand off to `excel-data-cleanup` (`excel.clean_range`, `excel.remove_duplicates`).

## Never
- Never dump hundreds of raw rows into chat when `excel.summarize_column` answers the question.
- Never delete rows or remove duplicates during a profiling pass without explicit user approval.
