# CLAUDEFINDINGS — llm-office in real Word, Excel and PowerPoint (live test, 2026-12-06)

A hands-on test of the deployed llm-office pane inside Microsoft Excel, Word and PowerPoint
for Mac, driven entirely through the macOS Accessibility API, against the remote gateway and
model already configured in each app. No repository code was changed. Every finding below was
seen in the real app and, where it matters, checked against what Office itself reports
(AppleScript reads of cells, paragraphs, revisions and shapes, or a screenshot), not only
against what the pane said.

## What was tested, and how

| | |
| --- | --- |
| Pane under test | `https://rob-c.github.io/llm-office/taskpane.html`, byte-identical to a `--pages` build of `f4c6a27` (v1.1.1, deployed 2026-12-05 23:02 UTC). The local working tree has 27 uncommitted modified files (`src/core/injection.js`, `src/core/next-query.js`, the Word and PowerPoint adapters, …) that are **not** what Office loads; every finding is against the deployed build. |
| Office | Excel, Word and PowerPoint for Mac 16.115.3 |
| Model | `Qwen/Qwen3.5-397B-A17B-FP8` over the pre-configured remote gateway (bearer key; the key was never read or printed) |
| Driver | A scratch copy of the sibling project's Accessibility helper, retargeted at the "llm-office" tab: it types into the message box, presses buttons, opens every "Thought" and "Office actions" disclosure with a real click, and dumps the pane's accessibility tree. A turn was "done" when the pane's Stop button went away. |
| Evidence | The pane's own transcript, the expanded **thinking** for every turn, the expanded per-turn **activity list** (each tool call, ✓/✕, error text), Office's diagnostic logs (`~/Library/Containers/com.microsoft.<App>/Data/Library/Logs/Diagnostics`), and independent reads of the document. |
| Documents | New scratch files only: Excel `Book6`, Word `Document7` and `Document8`, PowerPoint `Presentation7`. Your saved deck `~/Documents/CNN_2026_4.pptx` was **not** edited: only its existing pane conversation (a 108-slide grammar review) was read, and its disclosures opened. |

About 25 turns were run: 11 in Excel, 6 in Word, 3 in PowerPoint, plus mode, Stop, undo,
review-card, citation, skills, history and privacy-panel checks.

Line references are to `f4c6a27`.

## Summary

| # | Sev | Host | Finding |
| --- | --- | --- | --- |
| 1 | **High** | Word | A tracked-change edit spiralled for 24 rounds, scrambled the memo, accepted tracked changes it was told to keep, and stopped at the round cap |
| 2 | **High** | Word | In a document holding tracked revisions, an approved "Replace ¶4" left the new text **and** the old text in one paragraph |
| 3 | **High** | all | Deletions queued in a turn that then makes any other edit always fail the staleness check on the first Apply; the second Apply reports "Applied 7 changes" when 2 paragraphs went, one of them the wrong one |
| 4 | **High** | PowerPoint | Speaker notes are offered everywhere (starter button, skill, NEXT chips) but this PowerPoint has no notes API; the model's workaround left a junk slide "Notes for slide 0" in the deck and never said so |
| 5 | Medium | PowerPoint | `ppt.add_chart` placed the chart over the bullet text; the model said it did not, and `ppt.deck_audit` then reported "no overlapping shapes" |
| 6 | Medium | Word | `word.insert_comment` and `word.insert_table` cannot target a paragraph; the comment landed on the word "Date" (the cursor) and the table at the end, while the model reported both as placed where asked |
| 7 | Medium | Word | The model wrote a literal backslash-n (`\n`) into the document; nothing catches it |
| 8 | Medium | all | The model is never told today's date: it wrote "December 19, 2025" into a memo, and later reasoned "December 19, 2025 is already today" |
| 9 | Medium | Excel | `excel.freeze_panes` froze row 1 **and column A** when asked to freeze the top row |
| 10 | Medium | Excel | `excel.conditional_format` has no formula or above/below-average rule: "stay live" became a static `< 1856`, and the model then misreported which cells it highlights |
| 11 | Medium | Excel | `excel.search` still scans only 2,000 cells (400 rows × 5 here); a value at row 1,400 was missed |
| 12 | Medium | Word | Paragraph chips are zero-based (`¶4` is the 5th paragraph) but the model cites one-based, so clicking its citation selects the wrong paragraph |
| 13 | Medium | all | A ~2,900-word answer took 164 s: inside the 180 s whole-request timeout by 16 s; for the last ~2 minutes no answer text was visible |
| 14 | Low | PowerPoint | Hidden-text injection warning fires on U+2061 (an invisible maths character in equations) and quotes an invisible character to the user |
| 15 | Low | Word | Review cards for Word replacements show only the new text: no word-level diff |
| 16 | Low | Excel | `excel.create_chart` has no position or size; `excel.create_pivot` rejects a table name as its source |
| 17 | Low | all | Every new pane opens in **Auto** (YOLO, 30-minute timer), not Review |
| 18 | Low | all | Pane text that is wrong or misleading: history "in ~/.llm-office/history/", privacy panel "selected text only", "Thought (2.0s)" for a 90 s turn |
| 19 | Low | all | Smaller UI issues (handoff copies to clipboard silently, Retry/handoff buttons on system notes, stale NEXT chips, "Labels unavailable" in every host, no Explain button in Word, KPI slide leaves an empty placeholder) |

What worked is listed after the findings.

---

## High

### 1. Word: a tracked-change edit spiralled, damaged the document and hit the round cap

**Prompt** (Document7, Auto mode, after a memo had been written):
"Turn on track changes. Then fix the To/From/Date paragraph so To, From and Date are each on
their own line, set the date to today, and shorten the second body paragraph to one sentence.
Keep everything as tracked changes."

**What happened** (82 s, **41 Office actions**, ended with the pane's message
`stopped after 24 rounds of tool calls`):

- The activity list shows the same cycle repeated: `replace paragraph [¶0]` → `insert text`
  → `delete range [¶5]` → `read paragraphs`, six times, plus **`accept tracked changes` three
  times**, although the user said to keep everything tracked.
- The thinking explains the loop:
  - "it seems like my changes are being applied but the read is showing old cached data";
  - "The document is getting corrupted because my insert_text after_selection is inserting at the wrong place";
  - "Let me accept all tracked changes to clean up the document state, then rebuild it properly."
- The document afterwards (read through AppleScript):

  ```
  1 [Heading 1] Date: December 19, 2025Lab Equipment Upgrade
  2 [Normal]    To: Lab Management
  3 [Normal]    From: Research Team
  4 [Normal]    Several key components have failed ... (the shortened version)
  5 [Normal]    Our current microscopes are over 15 years old ...
  6 [Normal]    Several key components have failed ... (the original, duplicated)
  ```

  The date is glued onto the title heading, a body paragraph is duplicated, and the document
  is left holding tracked revisions the user never sees in the pane.
- Seven deletions were left queued (see item 3), six of them identical.

**Why** (from the thinking, the activity list and the code):

- **No way to insert after a given paragraph.** `word.insert_text` only goes to the start, the
  end, or before/after the *user's selection* (`src/hosts/word/index.js:583-597`). The cursor
  was at the top of the document, so "insert the Date line after From" went in front of the
  heading.
- **Reads that don't match what the user sees.** With Word's track changes on, a replaced or
  deleted paragraph still exists as a tracked revision. The model read paragraph text that
  did not match the visible document, decided the document was "corrupted", and accepted the
  revisions to get a clean read.
- **Repeated deletions.** Each `delete range` is queued, never applied, even in Auto. The model
  is not told clearly enough that it is still waiting, so it queued the same deletion again
  each round.
- **No stop condition.** Only the 24-round cap (`src/ui/app.js:3641`) ended the loop. Nothing
  noticed that the turn was undoing its own work.

### 2. Word: "Replace ¶4" in a document with tracked revisions concatenated new and old text

**Prompt**: Document7 (left with 2 tracked revisions from item 1; Word's track changes off),
Review mode, paragraph 5 selected: "Polish the selected paragraph for clarity and concision".

The review card read `Replace ¶4: "Modern digital microscopes will improve image clar…"`;
pressing **Apply** produced this paragraph 5 (AppleScript read):

```
Modern digital microscopes will improve image clarity, ... reduces manual processing time.Upgrading
to modern digital microscopes will improve image clarity, ... reduce manual processing time.
```

The new text and the original are run together in one paragraph. The tracked revisions in the
document also changed: the deletion of "Our current microscopes…" was replaced by a deletion
of "Several key components…".

**Control**: the same prompt on a clean document (Document8, no revisions) produced a
`replace selection` card. Applying it replaced the paragraph correctly.

**Likely cause**: `word.replace_paragraph` (`src/hosts/word/index.js`) addresses
`body.paragraphs.items[index]`. Paragraphs that exist only as tracked deletions still count in
that collection, so the index the model got from `read selection` / `read paragraphs` does not
name the paragraph the user sees. The `insertText(…, "Replace")` then lands on a neighbour.
Real documents often carry unaccepted revisions, so this matters beyond the test.

### 3. Queued deletions: always stale on the first Apply, then over-reported

This was seen in both Word (item 1) and PowerPoint (item 4).

- **Always stale on the first click.** When a turn queues a deletion and then makes any other
  edit (it does, in Auto, in the same turn), the first **Confirm & apply all** always answers:
  "The document changed since these edits were queued. Review the remaining cards and click
  Apply again to proceed."
- **The second click goes through.**
- **Word, 7 queued deletions** (six identical "Delete paragraph 6 — Remove duplicate
  paragraph" plus one "Delete paragraph 5"):
  - The second click reported **"Applied 7 changes."** The document went from 15 to 13
    paragraphs.
  - The paragraph that disappeared was "Our current microscopes are over 15 years old…", the
    memo's *original first body paragraph*, which the user wanted kept.
  - Because track changes was on, it is now a tracked deletion.
- **PowerPoint, 1 queued "Delete slide 5"**: the same stale message on the first click; the
  second click deleted the right slide.

**Problems**:

- **Duplicates are not merged.** Six identical positional deletions sit in the queue.
- **The count is untrue.** "Applied 7 changes" does not match what changed; five were
  evidently no-ops.
- **Positional targets.** "Paragraph 6" is resolved against whatever the document is at Apply
  time; the second click re-baselines and applies, so the user gets no protection on that
  click.
- **The warning teaches users to ignore it.** It appears every time in this flow, so users
  will learn to click twice.

### 4. PowerPoint: speaker notes are promoted but cannot work here, and the workaround leaves junk

**Prompt** (Presentation7): "Add two-sentence speaker notes to every slide. Then on the Costs
slide add a bar chart…"

**What happened**:

- The model loaded the `ppt-speaker-notes` skill. Its playbook says "Write them: `ppt.set_notes`
  per slide" (`skills/ppt-speaker-notes/SKILL.md:57`), but `ppt.set_notes` is not offered on
  this host. The thinking: "It says 'Write them: `ppt.set_notes` per slide' - but I don't see
  that function in my available tools."
- It then tried `ppt.add_slide` with its `notes` parameter. The result said "not written: this
  version of PowerPoint has no speaker-notes API" (`src/hosts/powerpoint/index.js:190`). The
  slide was still added, titled **"Notes for slide 0"**, and stayed in the deck.
- The final answer said notes are impossible, gave manual steps, and never mentioned the extra
  slide. It took a further turn and two confirmations (item 3) to remove it.

**Where the pane promotes a feature it cannot deliver on this host**:

- **Starter button.** The empty-pane starter: "Speaker notes — Write crisp 3-bullet speaker
  notes for slides that currently have none".
- **NEXT chips.** "Add speaker notes to…" and, after the failure, "Add speaker notes manually".
- **Skills.** Three bundled skills tell the model to call `ppt.set_notes`:
  `ppt-speaker-notes`, `ppt-deck-outline` (`SKILL.md:41`) and `ppt-visual-polish`
  (`SKILL.md:22`).

**Two further problems**:

- **`add_slide` doesn't roll back.** It reports a failed `notes` argument but keeps the slide it
  created. The model meant "add notes", not "add a slide".
- **Unclear 0/1 numbering.** "Notes for slide 0": the model is unsure whether slides are
  numbered from 0 or 1.

---

## Medium

### 5. PowerPoint: the chart covers the bullets, the model says it doesn't, and the audit agrees

- **Placement.** `ppt.add_chart` put the chart (a picture) at left 480, top 150. The pane's own
  result hint said it overlapped and to "Move it clear with ppt.move_shape: slide 3, shape
  'Picture 3', top 240 is as low as it can go". The model moved it to left 500, top 180,
  420 × 280, still on top of the 828-wide body placeholder.
- **Screenshot.** The chart hides the right half of all three bullets.
- **The model's claim.** "The chart is positioned on the right side (left: 500, top: 180) so it
  doesn't cover the bullet points."
- **The audit.** In the next turn, `ppt.deck_audit` (`src/hosts/powerpoint/verbs.js:488`)
  reported **"No overlapping shapes"** for the same deck. It also did not flag the KPI slide's
  empty body placeholder left under the cards.
- **Mixed numbering in the hint.** The hint says "slide 3" (one-based) while every tool takes a
  zero-based slide. The thinking shows the model working out which it means.
- **Not editable.** The chart is a picture, not an Office chart, so its data cannot be edited.
  This is by design ("Canvas 2D PNG charts"), but users asking for "a bar chart" will expect an
  editable one.

### 6. Word: comment and table go where the API puts them, not where asked; the model claims otherwise

**Prompt**: "add a 3-column table after the bulleted cost list …; add a comment on the Next Steps
heading saying 'Owner needed'; …"

| Asked | Office actually holds (AppleScript) | Model said |
| --- | --- | --- |
| Table after the cost list | Table is the last thing in the document (after "Next Steps" and its list) | "3-column table inserted at paragraph 15" |
| Comment on "Next Steps" | Comment 1's scope is the text **"Date"** (where the cursor was) | "Comment 'Owner needed' added to the Next Steps heading" |

- **No placement parameters.** `word.insert_table` is "Insert a table at the end of the
  document, or at the start of an empty one" (`src/hosts/word/verbs.js:241-245`).
  `word.insert_comment` is "Attach a comment to the selection" and takes only `text`
  (`verbs.js:260-265`). Neither can take a paragraph.
- **The comment result doesn't say where it landed**, so the model cannot notice the mismatch.
- **What worked.** In the same turn, the footnote (`add_footnote` takes a paragraph index), the
  £ replacement and the header were all correct.

### 7. Word: a literal `\n` written into the document

The first memo's To/From/Date paragraph holds the two characters backslash and `n`
(checked with `od -c`): `To: Lab Management\nFrom: Research Team\nDate: …`. The model
double-escaped the newline. `word.insert_text` passes the string straight to
`insertParagraph` (`src/hosts/word/index.js:592`), and the reply ("Done … To/From/Date
block") gave no hint.

This model does it readily, and it cascaded into item 1. The adapter could turn a literal `\n`
into a paragraph or line break, or at least warn about it.

### 8. The model is never given today's date

- **Wrong date in the document.** "Date: December 19, 2025" went into the memo on 6 Dec 2026.
  Asked to "set the date to today", the thinking says "December 19, 2025 is already today based
  on the context".
- **The prompt has no date.** Nothing in `src/core/prompt.js` or the turn builder in
  `src/ui/app.js` adds one.
- **Every date-relative request is affected**: "today", "this quarter", "next Monday", ages,
  deadlines and "as of" headers.

### 9. Excel: freezing "the top row" also froze column A

- **What happened.** The activity list shows `freeze panes [Sheet1!A2]` ✓, and the model said
  "Frozen top row".
- **What Excel holds.** On Sheet1: `freeze panes true, split row 1, split column 1`, so row 1
  *and* column A are frozen.
- **Cause.** The adapter calls `ws.freezePanes.freezeAt(ws.getRange(args.address ?? "A2"))`
  (`src/hosts/excel/extra.js:1041`). `freezeAt` freezes the rows above and the columns to the
  left of the given range, so `A2` also freezes column A. `freezeRows(1)` and `freezeColumns(n)`
  are the calls for "top row" and "first column".

### 10. Excel: conditional formatting cannot be "live", and the result was misreported

**Prompt**: "Highlight in light red any region Total (F2:F6) that is below the average of those
totals, using conditional formatting so it stays live."

- **What Excel holds** (AppleScript): `cell value, operator less, formula1 =1856`, a static number.
- **Why.** `excel.conditional_format` (`src/hosts/excel/verbs.js:854`) offers `greater_than`,
  `less_than`, `between`, `equal_to`, `contains_text`, `top`, `bottom`, `duplicates`,
  `color_scale` and `data_bar`, each with a literal value. It has no formula rule and no
  above/below-average rule. The thinking spent **63 s** working this out.
- **Misreported result.** The answer said the rule "currently highlights Central 1,800 and
  South 1,760". West (1,850) is also below 1,856 and is highlighted. The thinking had listed
  all three.

### 11. Excel: search still covers only 2,000 cells

- **Setup.** A 1,500 × 5 sheet "Big" with `NEEDLE-7Q` at E1400.
- **What happened.** `excel.search` ran four times without finding it. The tool result told the
  model it had "scanned 400×5 cells", so it fell back to reading E1400:E1500 directly and found
  the value.
- **Cause.** The cap is `LIMITS.readCells = 2000` (`src/hosts/excel/index.js:94`), used as the
  search window.
- **What's fixed.** Formula search now works: searching for `SUM(` found all 10 formulas.
- **What remains.** Any workbook bigger than 2,000 cells is mostly invisible to search, and only
  the hint in the result stops the model from saying "not found".

### 12. Word: paragraph numbering is zero-based on chips and one-based in the model's prose

- **Chips are zero-based.** Clicking `¶1` selected "To: Lab Management" (the 2nd paragraph), and
  the review card for the 5th paragraph reads `Replace ¶4`.
- **Prose is one-based.** The first memo's answer cites the title as `[¶1]` and the To/From/Date
  block as `[¶2]`, so a click on the model's own citation selects the paragraph after the one it
  meant.
- **Both in one card.** The deletion cards in item 3 say "Delete paragraph 6" next to a `¶5` chip.

### 13. Long answers: 16 s from the timeout, and no visible progress

- **The run.** Prompt (Document8, Read mode): "In the chat only, write a detailed 3000-word essay
  on the history of light microscopy…". It was sent at 12:37:59 and finished at 12:40:43
  (**164 s**) with 2,870 words.
- **What the pane showed.** At 150.6 s it showed "Thought for 7.3s", a live label **"Model is
  thinking… 150.6s"** and an empty answer with only the cursor `▍`. The essay appeared in full
  at the end.
- **What I could not tell.** From the pane alone I could not tell whether the answer arrived in
  one burst or was streamed and not shown. The pane showed no "Retrying" label, so it was not
  retried.
- **The timeout.** The request timeout covers the whole stream (DEVREPORT item 3). At this rate,
  an answer of roughly 3,300 words or more will be aborted and retried from scratch.

---

## Low

### 14. False "text aimed at an assistant" warning on a lecture deck

- **Where.** Your `CNN_2026_4.pptx` conversation shows: `This range contains text aimed at an
  assistant ("⁡"). It is treated as data, never as instructions — hidden-text.`
- **The character.** The quoted character is **U+2061 FUNCTION APPLICATION**, which PowerPoint
  and Word put inside equations (e.g. `sin⁡x`).
- **The rule.** `hidden-text` matches `[​-‏‪-‮⁠-⁤﻿]`
  (`src/core/injection.js:19`), so every deck with a maths equation triggers it.
- **The message.** It quotes an invisible character, so the user cannot see what was flagged.
- **Local changes.** `src/core/injection.js` is among the uncommitted local changes, so this may
  already be in hand.

### 15. Word review cards show no diff

- **What was seen.** Both Word replacement cards (`Replace ¶4: …` and `Replace the selection
  with …`) show only the proposed text. No struck-out or inserted words appeared in the
  accessibility tree, and none in the screenshots.
- **What the code does.** `diffPreviewEl` (`src/ui/app.js:1833`) renders a diff only when
  `state.beforeCache` holds the paragraph, which it evidently did not for these cards.
- **Why it matters.** The README advertises word-level diffs for review cards. Without one, a
  reviewer has to compare the two texts by eye.

### 16. Excel chart and pivot gaps

- **No chart placement.** `excel.create_chart` takes `source`, `chart_type` and `title` only
  (`src/hosts/excel/verbs.js:554`). Asked to place the chart "to the right of the table", the
  model said it could not. Excel put it at left 334, top 168, over column F below the table.
  No verb moves or resizes a chart.
- **Table name rejected as a pivot source.** `excel.create_pivot` with `source: "Sales"` (an
  Excel table name) failed with "The argument is invalid, missing or has an incorrect format.
  (Worksheet.getRange)". The model retried with `Sheet1!A1:F6` and succeeded, so this cost one
  round.

### 17. Every new pane opens in Auto

New panes in Book6, Document7 and Presentation7 all opened with **`Auto 29:55`**: the 30-minute
YOLO timer, edits applied without review. DEVREPORT item 11 asked whether this is intended. In
the live pane, it is what a user gets on every new file.

### 18. Pane text that is wrong or misleading

- **History location.** The History & Changelog panel says "Use `npm run history` to manage
  `~/.llm-office/history/`" (`src/ui/app.js:3920`). On this Mac, `~/.llm-office/history`
  does not exist. The pane runs inside Office's WebKit sandbox and keeps its history in that
  sandbox's storage, so the CLI never sees what the pane saved.
- **What gets sent.** The privacy panel says "it sends the text you have selected only when the
  model asks for it. It does not send the file…" (`src/core/contract.js:83`). In practice the
  model reads whatever it chooses through tools; your grammar review sent the text of all 108
  slides. The destinations it lists are accurate: the panel counted 0 requests back to
  `rob-c.github.io` and 32 to the configured gateway.
- **Thinking time.** "Thought (2.0s)" headed a 90.6 s, 108-action turn whose thinking ran across
  many rounds. `thinkingMs` is measured from the first thinking chunk to the first answer text
  (`src/ui/app.js:3644-3646`), so only round one counts.

### 19. Smaller UI issues

- **Silent handoff.** "→ Word" / "→ PPT" / "→ Email" copy a handoff prompt to the clipboard with
  no visible confirmation. Pressing it once replaced the clipboard.
- **Buttons on system notes.** Copy, Retry, → Word and → Email appear under system notes too:
  "Applied 2 changes.", "Undo … — done.", "Applied 1 change.".
- **Stale NEXT chips.** They are not refreshed after an Apply; "Apply the pending changes" was
  still offered after everything had been applied.
- **"Labels unavailable."** It shows in the mode bar of all three hosts all the time, which is
  noise when nothing is labelled.
- **No Explain in Word.** Word's input row has no **Explain** button; Excel and PowerPoint do.
- **KPI cards.** The KPI-card slide leaves the layout's empty body placeholder behind the cards
  (a dashed "Click to add text" box), and each KPI value is set in ordinary body size rather
  than as a headline number.
- **Long batch reads.** The 108-slide grammar review made **108 separate `read slide` calls**
  (90.6 s) because `ppt.read_slide` takes one slide. A batch read would cut most of that time.

---

## What worked (checked against Office, not just the pane)

- **Excel:**
  - **Table.** The sales table had correct values, live `=SUM()` row and column totals, and a
    bold header with fill.
  - **Answers and citations.** Read-only answers were correct, and clicking `[Sheet1!F4]` /
    `[Sheet1!E7]` selected exactly those cells.
  - **Formulas.** Formula search for `SUM(` found all 10.
  - **Other actions.** Sort with the total row kept in place, table creation (`Sales`), currency
    format, data validation 0–1000 and the named range were all correct; the pivot table was
    correct after one retry.
  - **Review and undo.** The two-card review flow applied correctly, and **Undo** of an inserted
    row restored the sheet exactly.
  - **Explain** on a selection traced precedents and gave correct values.
  - **Skills.** The skills picker listed 10 Excel skills.
- **Word:**
  - **Memo.** Headings, styles, and bullet and numbered lists were correct.
  - **Footnote, replace, header.** The footnote landed on the right paragraph, the `$`→`£`
    replacement was correct, and the page header text was correct.
  - **Clean replace.** `replace selection` through a review card worked on a clean document.
- **PowerPoint:**
  - **Deck.** The title slide was filled, and three Title-and-Content slides with real bullets
    were added (confirmed by screenshot).
  - **Charts and cards.** The bar chart renders; the KPI card grid is evenly spaced.
  - **Deletion.** The slide deletion, once confirmed twice, removed the right slide.
- **Everywhere:**
  - **Read mode** refused a write and explained why.
  - **Stop** ended a turn cleanly after one action: "(stopped)", no further writes in the next
    25 s.
  - **Privacy panel.** It showed 0 requests to the page's origin.
  - **History.** The history panel opens and lists saved conversations.
- **Office's own logs** (diagnostic logs, 12:00–12:45) show no add-in failures. Every
  extensibility event's `ErrorCode` / `HResult` is 0, so the problems above are in the pane and
  its verbs, not in Office's add-in host.

## Not tested

- **Attachments** (+ Attach): these need the file picker.
- **@mentions; Settings and profiles**: Settings was not opened, to keep the key unexposed.
- **Restore points' Restore button; Redo; Append mode; hidden-file metadata; history
  import/export.**
- **Speaker notes on a PowerPoint build that has the notes API.**
- **Excel above 1,500 rows; documents with real comments and tracked changes from other people.**
- **The 180 s timeout itself.** Item 13 came within 16 s; a longer prompt would test it.

## State left behind

- **Scratch files.** The scratch documents are still open and unsaved: Excel `Book6` (sheets
  Sheet1, Big, Pivot, Slow), Word `Document7` and `Document8`, PowerPoint `Presentation7`.
  Close them without saving.
- **Your deck and other files.** `CNN_2026_4.pptx`, `Book1`, `Book2` and `Document3` were not
  edited.
- **Clipboard.** It holds the "From PowerPoint (llm-office handoff)" text from the handoff test.
- **Pane modes.** Book6 is in Auto; Document8 is in Read; Presentation7 is in Auto (its timer
  runs out on its own).
- **Pane settings** were not changed in any app.
