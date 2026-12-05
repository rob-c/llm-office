---
name: excel-formula-debug
description: Work out why a cell shows the wrong number or an error by tracing its formula chain, formatting, and active filters rather than guessing.
hosts: [excel]
keywords: ["#N/A", "#REF!", "#VALUE!", "#DIV/0!", "#NAME?", "#SPILL!", "debug", "vlookup", "xlookup", "lookup", "zero", "is wrong", "total is wrong", "shows zero", "returning an error", "error"]
version: 2
---

# Debugging a formula

Use this when the person says "this total is wrong", "why is this #N/A", "why is B12 returning #REF!", "the sum doesn't add up", "it says zero when it shouldn't", or points at a cell and asks what happened.

The rule for this whole skill: **read the formula chain before you change anything.** A wrong number is evidence, not a bug to be overwritten.

## 1. Inspect the cell and surrounding context
1. `excel.read_cell` — not `read_range`. It gives the value, the text Excel *shows*, and the formula, which are three different things and their disagreement is usually the answer.
2. `excel.read_format` on the same cell. A number formatted as text, or a custom format like `;;;` hiding it, looks broken when the underlying value is fine.
3. `excel.list_filters` on the sheet — if rows are filtered out, `SUM()` still includes hidden rows while `SUBTOTAL(109, ...)` excludes them (one of the most common causes of "the total doesn't match what I see").
4. If a cell looks blank yet changes totals, check `excel.list_conditional_formats` for hidden or white-on-white rules.

## 2. Follow the dependency chain
1. `excel.trace` with `direction: "precedents"` to find every cell the formula reads, and `direction: "dependents"` to see what downstream cells break if it changes.
2. Recurse bounded: at most three levels, never visiting the same cell twice. Print the chain clearly with clickable links: `[Summary!D12] = SUM(D2:D11) → [Summary!D7] = B7*C7 → [Summary!C7] is text "42 "`.
3. For sheet-wide error clusters, run `excel.find_errors` and `excel.inspect_formulas` to see if the bug is isolated or repeated down a whole column.
4. Use `excel.evaluate` to test your candidate fix *without touching the workbook* first.

## 3. Name the root cause before proposing a fix
State the cause in one sentence before proposing any edit:

| Symptom | Usual root cause | Check |
|---|---|---|
| `#N/A` | Lookup key missing, trailing spaces, or text vs number mismatch | `excel.find_errors`, then `excel.read_cell` on both lookup key and target key |
| `#REF!` | Deleted row, column, or sheet | `excel.trace` precedents — broken ref stands out immediately |
| `#VALUE!` | Text or spaces inside arithmetic | `excel.read_cell` on precedents; check for trailing spaces or currency text |
| `#DIV/0!` | Zero or blank denominator | Trace divisor; fix missing input or guard with `IF(den=0, 0, ...)` |
| `#SPILL!` | Dynamic array blocked by non-empty cell below/right | `excel.read_range` around the spill area |
| Total too high/low | Range stops short, or `SUM` counting filtered rows | Compare range against used range and `excel.list_filters` |
| Total is zero | Numbers stored as text (left-aligned) | `excel.read_format` and `excel.read_cell` |

Offer the **smallest root-cause fix** — prefer fixing the input, range, or text-as-number coercion over masking errors with blanket `IFERROR(..., 0)`.

## 4. Verify after fixing
1. Run `excel.calculate` (if manual calculation or stale values are suspected) and `excel.read_cell` on the fixed cell and its direct dependents.
2. Run `excel.find_errors` on the sheet to confirm zero newly introduced errors.
3. For "what input hits target X?" questions, use `excel.goal_seek` only when explicitly requested and warn that it modifies the input cell.

## Never
- Never overwrite a cell to mask a symptom before naming the root cause cell.
- Never `excel.write_range` over a whole column to "refresh" it — unread formulas will be destroyed.
- Never invent a cause if a sheet is protected or hidden; state the exact blocker instead.
