---
name: excel-formula-debug
description: Work out why a cell shows the wrong number or an error, by following the formula rather than guessing.
hosts: [excel]
keywords: ["#N/A", "#REF!", "#VALUE!", "#DIV/0!", "debug", "vlookup", "xlookup", "lookup", "zero", "is wrong", "total is wrong", "shows zero", "returning an error", "error"]
version: 1
---

# Debugging a formula

Use this when the person says "this total is wrong", "why is this #N/A", "the sum doesn't
add up", "it says zero when it shouldn't", or points at a cell and asks what happened.

The rule for this whole skill: **read the formula chain before you change anything.** A
wrong number is evidence, not a bug to be overwritten.

## 1. Look at the cell, in full

1. `excel.read_cell` — not `read_range`. It gives the value, the text Excel *shows* and the
   formula, which are three different things and their disagreement is usually the answer.
2. `excel.read_format` on the same cell. A number formatted as text, or a format with
   `;;;` hiding it, looks broken and is not.
3. If the person is looking at a cell that seems blank but the totals change, suspect a
   conditional format or white font: `excel.list_conditional_formats`.

## 2. Follow it

1. `excel.trace` with `direction: "precedents"` gives the cells the formula reads.
   `direction: "dependents"` gives the cells that read it — do this one too, because the
   bug is often in a cell nobody is looking at.
2. Recurse, but bounded: at most three levels, and never the same cell twice. Say the chain
   out loud as you go: `D12 = SUM(D2:D11) → D7 = 0 → D7 = B7*C7 → C7 is text`.
3. `excel.evaluate` to check a formula *without writing it*: paste the suspect formula and
   see what Excel would return. This is how you test a theory without touching the file.

## 3. Name the cause, then offer the fix

Say which of these it is, in one sentence, before proposing any change:

| symptom | usual cause | check |
|---|---|---|
| `#N/A` | a lookup found nothing | `excel.find_errors` with the sheet, then read the lookup's key column |
| `#REF!` | a deleted row, column or sheet | `excel.trace` precedents — the missing one shows up |
| `#VALUE!` | text where a number belongs | `excel.read_cell` shows text in the formula's input |
| `#DIV/0!` | an empty denominator | trace the divisor; often `0` or blank, and the fix is `IFERROR` |
| a total that is short | a range that stops one row early | compare the range against the used range |
| a total that is zero | numbers stored as text | `excel.read_format`; text is left-aligned by default |
| a number that will not round | the cell holds a formula returning text | `read_cell` shows the formula, not the value |

Then offer the smallest fix that does not hide the problem: prefer correcting the input or
the range over wrapping everything in `IFERROR`. Wrapping the whole model in `IFERROR`
converts one visible error into a lot of invisible zeros.

## 4. When the target is the unknown, not the formula

`excel.goal_seek` answers "what growth rate do I need to hit £5m". Say what it changed and
what it reached, and warn that it edits the input cell. Use it only when the person asks
for a target, never as a way to make a total look right.

## Never

- Never overwrite a cell to fix a symptom before you have said which cell caused it.
- Never `excel.write_range` over a whole column to "refresh" it — the formulas you did not
  read are the ones that will break.
- Never present a guess about the cause as a finding. If the chain stops because a sheet
  is protected or a cell is hidden, say that instead of inventing the rest.
