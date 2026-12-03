---
name: excel-data-profiler
description: Profile a dataset's distributions, missing values, duplicates, and formula health in one pass before cleaning or modelling.
hosts: [excel]
keywords: [profile, statistics, summary, outliers, missing, duplicates, quality, audit]
version: 1
---

# Excel Data Profiler

## When to use
- User asks to explore, profile, summarize, or check data quality on a large table or sheet.
- User wants descriptive statistics (mean, median, quartiles, stdev, missing counts, unique counts) without dumping raw rows into chat.

## Steps
1. Call `excel.list_sheets` and `excel.summarize_column` on the target range to get per-column counts, missingness, uniqueness, quartiles, mean, median, stdev, and top categories in one call.
2. Call `excel.inspect_formulas` to surface formula errors, hardcoded constants inside formula columns, and volatile functions (`OFFSET`, `INDIRECT`, `NOW`).
3. Report findings concisely with clickable cell citations (`[Sheet1!A1]`).
4. Only if the user asks to clean the data: offer concrete actions such as `excel.remove_duplicates`, `excel.find_and_replace`, `excel.conditional_format` (`rule: "duplicates"` or `"color_scale"`), or `excel.data_validation`. Never delete or deduplicate without clear user intent.
