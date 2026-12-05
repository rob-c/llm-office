# Fixes needed after the live test in real Office

Tested 2026-12-03 on macOS, in real Excel, Word and PowerPoint, against the deployed build
at `https://rob-c.github.io/llm-office/`, which was then a build of commit `c6bd16d`.
This file is the work list that came out of that test, reviewed later the same day
against the recorded results and the code (see "Review notes" at the end).

**Read this first**

- The test found eleven things broken.
- **A second commit, `4ebb706`, was pushed and deployed at 20:41 UTC the same day, after
  the test.** It changes the code for items 1 to 5 and rebuilds much of the pane. The live
  page is now a build of `4ebb706`. Nothing in that commit has been run in the real apps.
- So the work now is, in order:
  1. Re-test the pane in the real apps (section "Re-check after `4ebb706`"). About 1,800
     lines of `src/ui/app.js` changed, and everything under "What passed" was only seen
     working on the older build.
  2. Run the 13 added Excel verbs in real Excel (item 5). They can be reached now and
     have never been executed.
  3. Fix items 8, 9, 10, 7, 11 and 6, which `4ebb706` did not touch.
- Every "Seen" below was observed in the real apps on `c6bd16d`. Where an entry says
  "cause, from reading the code", the cause was read, not proven by a fix.
- Line numbers: for the adapters (`src/hosts/…`) and `src/core/changeset.js` they are
  correct at `4ebb706`. For `src/ui/app.js` an entry gives the line at `c6bd16d`, where
  the fault was (read it with `git show c6bd16d:src/ui/app.js`), and separately where the
  fix is at `4ebb706`.

## Summary

| # | Area | Problem | Severity | Origin | State at `4ebb706` (deployed) |
| --- | --- | --- | --- | --- | --- |
| 1 | Pane | Apply one change, then Apply all: the rest are lost | High | this project's pane | fix in code; not confirmed in the apps |
| 2 | Pane | Meta-tool results framed as untrusted document content | High | this project's pane | fix in code, with a test; not confirmed in the apps |
| 3 | Pane | @mention targets and insight chips never refresh | Medium | this project's pane | fix in code; not confirmed in the apps |
| 4 | Pane | "List models" saves settings before Save | Low | this project's pane | fix in code; not confirmed in the apps |
| 5 | Excel | All 13 added verbs: "not implemented … in this build" | High | added here | reachable now; none has ever run in Excel |
| 6 | Excel | Narrow-column (`####`) warning never fires | Low | inherited | open |
| 7 | Word | `word.insert_ooxml` at the end merges into the previous paragraph | Medium | inherited | open |
| 8 | Word | `word.set_table_cell` with text only fails | Medium | inherited | open |
| 9 | Word | `word.list_bookmarks` fails | Medium | added here | open |
| 10 | PowerPoint | `ppt.hide_slide` reports success, slide stays visible | Medium | added here | open |
| 11 | PowerPoint | Text inside tables cannot be read or searched | Medium | inherited | open |

"Inherited" means the same code is in the sibling project and fails the same way there.
"Added here" means the verb exists only in this project. "Open" means the faulty lines are
unchanged at `4ebb706`.

## Ground rules

- **"The sibling project"** means the checkout in the directory beside this one that the
  Office engine was ported from. A test here (`test/bundle.test.mjs`) fails if any file in
  this repository contains its name, its city or its university domain. This file avoids
  them; so must any fix, comment or test you add.
- Do not edit the sibling project. Fix inherited items here only.
- **This repository has no fake Office.** `test/office-engine.test.mjs` checks the
  catalogue, policy, changeset and agent loop, and that every catalogue verb has an
  implementation. Nothing in the tests calls an adapter verb against
  any model of Excel, Word or PowerPoint, which is why none of items 5 to 11 was caught.
  The sibling project has fakes (`test/fake-office.mjs`, `test/fake-excel.mjs`) that could
  be ported; until then an adapter fix can only be confirmed in the real app.
- Pane and core fixes can and should get a Node test. Note what the tests added in
  `4ebb706` do and do not cover (items 1 and 2 below).
- `test/bundle.test.mjs` also fails if any file outside `test/` contains a call that opens
  a listening socket; only `scripts/serve.mjs` and `support/stub-server.mjs` are allowed.
  That includes documents. Keep a live-test server outside the repository, or add it to
  that test's list on purpose. (`support/stub-server.mjs` is plain http, which the pane
  cannot reach on macOS, so it cannot be used for live testing as it is.)
- Run test files one at a time (`node --test test/<file>`); the whole-suite `npm test` is
  blocked in this environment. After changing `src/`, rebuild (`npm run build`) and run
  `npm run verify`.
- A fix is not live until it is committed, pushed and the `pages` workflow has run. Ask
  the user before committing or pushing.

## How each item was reproduced

A scripted stand-in model on `https://localhost` answered the pane's chat requests with
fixed tool calls. The real pane ran each call against the real document and sent the
result back in its next request, where it was checked. "Call" below means that tool call
with those arguments, made by the pane in Auto-apply mode unless the entry says otherwise.
A working stand-in server is listed under "Re-testing in the real apps".

---

## A. Pane and core (all three apps)

### 1. Review mode drops the remaining changes after a single Apply — HIGH

- **Reproduce:** set the mode to "Review changes". Have the model queue two or more writes
  in one turn. Press the **Apply** button on the first card, then **Apply all**.
- **Expected:** the remaining changes are applied.
- **Seen:** the first Apply says "Applied 1 change." Apply all then says "Applied 0
  changes.", the remaining cards disappear and the document is unchanged. In Excel, with
  three queued changes (two `excel.write_range`, one `excel.format_range`), one was
  applied and two were lost. Also seen in Word with two changes.
- **Cause, from reading the code:**
  - `applyChangeset` (`src/core/changeset.js:217`) returns
    `{ applied: [], failed: [], skipped: changeset.pending, stale: true }` when
    `changeset.documentVersion` differs from `adapter.version()`.
  - Each adapter adds one to its version on every write of its own
    (`src/hosts/excel/index.js:841`, `word/index.js:1417`, `powerpoint/index.js:1494`).
    The changeset kept the version it was created with. So the first Apply made the same
    changeset stale for every later Apply.
  - `applyPending` (`src/ui/app.js:956` at `c6bd16d`) approved the changes before calling
    `applyChangeset` and never read `res.stale`. On a stale result the changes were left
    in state "approved", so they were no longer pending and their cards vanished.
- **State at `4ebb706`:** `applyPending` (`src/ui/app.js:2104`) now sets
  `state.changeset.documentVersion` to the adapter's version after each apply. On a stale
  result it puts the approved changes back to pending, moves the version forward, and
  tells the person "The document changed since these edits were queued. Review the
  remaining cards and click Apply again to proceed."
- **What is not covered:**
  - The new test, "partial apply advances changeset documentVersion so remaining review
    cards still apply", calls `applyChangeset` directly and sets the version itself. It
    proves the idea, not `applyPending`; the pane's own path has no test.
  - On a stale result the pane does not re-check each change against the document, as the
    sibling project's pane does with `preflight`; it asks the person to press Apply again.
- **Done when:** in the real app, with three queued changes, Apply on one card and then
  Apply all applies all three; and after an edit made by hand between queueing and
  applying, the cards stay and the warning appears.

### 2. Meta-tool results are framed as untrusted document content — HIGH

- **Reproduce:** call `meta.ask_person` and answer it in the pane; or call
  `meta.skills_load`. Look at the `tool` message in the pane's next request.
- **Expected:** plain JSON, as in the sibling project.
- **Seen:** the result is wrapped in `<document_content>…</document_content>`. Seen for
  `meta.ask_person`, `meta.skills_list`, `meta.skills_suggest`, `meta.skills_load`,
  `meta.lookup_api` and `meta.changeset_preview`.
- **Why it matters:** the system prompt tells the model that anything inside those tags is
  data and must never be followed. That now covers the skill playbook the model just
  asked for and the person's own answer to its question.
- **Cause:** `src/ui/app.js:1274` at `c6bd16d` passed `readsDocument: (name) =>
  isRead(name)`, and all six of those tools have risk "read".
- **State at `4ebb706`:** a new `readsDocumentContent` in `src/core/verbs.js:205` is true
  only for reads whose host is not "meta", and the pane passes it to `runAgent`
  (`src/ui/app.js:2462`). The test "readsDocumentContent frames host reads but never
  meta.* tools" covers the predicate.
- **Done when:** in the real app, the `tool` message for `meta.ask_person` and
  `meta.skills_load` arrives without `<document_content>`, and the one for a document
  read (`excel.read_range`) still has it.

### 3. @mention targets and insight chips never refresh — MEDIUM

- **Reproduce:** open the pane on a blank workbook. Add sheets and a table, by tool calls
  or by hand. Type `@` in the message box.
- **Expected:** the menu offers the sheets, tables and names that exist now.
- **Seen:** Excel offered only `@Sheet1` after four sheets and a table had been added.
  PowerPoint offered only `@[slide 1]` on a four-slide deck. Word, whose pane had been
  reopened after the edits, offered the current headings. Insight chips come from the
  same snapshot.
- **Cause:** `refreshDocumentHints()` was called once, at start-up (`src/ui/app.js:1433`
  at `c6bd16d`).
- **State at `4ebb706`:** it is also called after Apply, after Undo and Redo, after a turn
  that applied changes, and when an outside edit is detected (`src/ui/app.js`, seven call
  sites). No test.
- **Done when:** in the real app, a sheet added during the session appears in the `@`
  menu without reopening the pane, in Excel and in PowerPoint (a new slide).

### 4. "List models" saves the settings before Save is pressed — LOW

- **Seen, from reading the code:** `listModels` (`src/ui/app.js:435` at `c6bd16d`) began
  with `saveSettings(globalThis.localStorage, validate(draft).settings)`, valid or not.
  The README says nothing is stored or sent before **Save**.
- **State at `4ebb706`:** `listModels` (`src/ui/app.js:863`) builds a temporary client and
  network guard from the draft and no longer saves. No test.
- **Done when:** in the real app, typing a new base URL, pressing List models and then
  closing the pane without Save leaves the stored settings as they were.

### Smaller things, same area

- **Tool count.** The header counted `meta.execute_officejs`, which is never offered:
  Word's header said 57 tools while 56 were sent. At `4ebb706` gated verbs are left out
  of the count (`src/ui/app.js:2637`). Check the number in the real app.
- **System prompt numbering.** Three rules were numbered "8.". Fixed at `4ebb706`
  (`src/core/prompt.js`), which also adds a rule asking the model for a `<next_steps>`
  block.
- **`meta.complete`** is the one verb of the sibling project that is absent here (180
  verbs here, 151 there, 30 added, 1 missing). Decide whether that is intended and write
  the answer down.
- **Dots in tool names.** Names such as `excel.read_range` are sent as they are. The
  user's own gateway accepts them. OpenAI's API allows only letters, digits, `_` and `-`
  in a function name, so a strict server would reject every request that offers tools.
  Not tested against such a server.
- **Request size.** Each chat request was about 135 KB, mostly tool schemas. Small local
  models with short context windows will not cope. Not a fault; worth a README line.
- **README facts now known.** Office on macOS blocks `http://localhost` and
  `http://127.0.0.1` from the https pane: no request reaches the server and the pane shows
  its general "could not be reached" message. `https://localhost` with a certificate the
  Mac trusts works. The manifest is accepted by Excel, Word and PowerPoint, and settings
  persist, separately in each app. The README's "Mixed content" section and its "not
  verified" table can be updated with these.

---

## B. Excel

### 5. All 13 added verbs fail: "not implemented for Excel in this build" — HIGH

- **Verbs:** `excel.set_borders`, `excel.set_page_setup`, `excel.find_and_replace`,
  `excel.remove_duplicates`, `excel.set_tab_color`, `excel.set_internal_link`,
  `excel.group_rows`, `excel.group_columns`, `excel.inspect_formulas`,
  `excel.summarize_column`, `excel.insert_table_column`, `excel.toggle_table_totals`,
  `excel.set_table_style`.
- **Seen (on `c6bd16d`):** every call failed with `excel.<verb> is not implemented for
  Excel in this build` (thrown at `src/hosts/excel/index.js:821`), while the model was
  still offered all 13.
- **Cause:** the implementations are in `src/hosts/excel/extra.js`, which is loaded only
  for names listed in `EXTRA_VERBS` (`src/hosts/excel/index.js:17`). The 13 names were
  not in that list.
- **State at `4ebb706`:** the names are in the list, and the test "every catalogue verb
  for Excel, Word and PowerPoint is implemented and routable" guards against a repeat.
  The scratch sheet used by `extra.js` was renamed.
- **Still to do:** run all 13 in real Excel. None has ever executed there. The step list
  is under "Step lists". Expect some to fail the way items 9 and 10 do: code that looks
  right and calls something the real app does not have.
- **Done when:** each of the 13 passes its step in real Excel.

### 6. The narrow-column (`####`) warning never fires — LOW, inherited

- **Reproduce** (on any sheet):
  ```
  excel.write_range        {"address":"P3","values":[["Grand total",1234567]]}
  excel.resize             {"address":"P:Q","column_width":2}
  excel.set_number_format  {"address":"Q3","format":"#,##0"}
  excel.read_cell          {"cell":"Q3"}
  ```
- **Expected (the sibling project's plan):** `set_number_format` returns `too_narrow`
  naming column Q and telling the model to call `excel.autofit`; `read_cell.text` is
  `####`.
- **Seen:** no `too_narrow`. `read_cell` returned `"text":"1,234,567"`. Excel itself
  (asked by AppleScript) reported the column 0.18 wide.
- **Cause:** `narrowColumns` (`src/hosts/excel/index.js:247`) decides by loading
  `range.text` and matching cells that are only `#`. Excel for Mac returns the formatted
  value in `range.text`, not what is drawn.
- **Fix direction:** compare widths instead. Load the column width
  (`range.format.columnWidth`) and estimate the width the displayed text needs from its
  length and font size. An estimate that sometimes says "too narrow" for a cell that just
  fits costs one unneeded `excel.autofit`; that is acceptable.
- **Done when:** the four calls above return `too_narrow` for column Q in real Excel.

---

## C. Word

### 7. `word.insert_ooxml` at the end merges into the previous paragraph — MEDIUM, inherited

- **Reproduce:**
  ```
  word.insert_text      {"location":"end","text":"Attendees","style":"Heading 2"}
  word.insert_ooxml     {"ooxml":"<w:p><w:r><w:t>Ada Lovelace</w:t></w:r></w:p>","location":"end"}
  word.read_paragraphs  {"start":0,"count":200}
  ```
- **Expected:** a new last paragraph, "Ada Lovelace", in style Normal.
- **Seen:** one paragraph, "AttendeesAda Lovelace", in Heading 2. A second fragment
  joined it as well ("AttendeesAda LovelaceCharles Babbage"). Text inserted at the end
  afterwards also took Heading 2. The verb's own result was wrong twice: it said the
  XML landed "at paragraph 20" of a document that then had 19, and that its paragraph
  "was given a style of its own … so it does not take the style of the paragraph above".
- **Where:** `src/hosts/word/index.js:389`; the insert is line 404,
  `ctx.document.body.insertOoxml(xml, "End")`.
- **Cause, as observed:** Word joins the first paragraph of the inserted package to the
  document's last paragraph, which keeps its own style.
- **Fix direction (untested, try in the real app):** insert an empty paragraph at the end
  first and put the XML into that paragraph's range; or insert after the last paragraph's
  range rather than at the body's end. Then make the verb's note true or drop it.
- **Done when:** the three calls above leave "Attendees" (Heading 2) and "Ada Lovelace"
  (Normal) as separate paragraphs, and a following `word.insert_text` at the end is Normal.

### 8. `word.set_table_cell` with text only fails — MEDIUM, inherited

- **Reproduce:** with a table of at least two rows and columns in the document,
  `word.set_table_cell {"table":0,"row":1,"col":1,"text":"+9%"}`.
- **Expected:** applied, with `result.before` holding the old text.
- **Seen:** "The property 'color' is not available. Before reading the property's value,
  call the load method on the containing object and call "context.sync()" on the
  associated request context." The cell is unchanged (it read back empty). The same call
  with `fill`, `text_color` or `bold` added works.
- **Also seen:** `{"table":0,"row":9,"col":0,"text":"x"}` on a four-row table fails with
  a bare "ItemNotFound", not "table 1 has 4 rows and 2 columns; there is no row 10…".
- **Cause, from reading the code:** the failure is in the undo capture, which runs before
  the verb. At `src/hosts/word/index.js:1511` to 1532 it loads the font only when a
  formatting argument was given (line 1518) but reads `cell.body.font.color` and `.bold`
  every time (lines 1523 and 1524). It also calls `table.getCell(row, col)` with no
  bounds check, so the verb's own check (line 790) is never reached.
- **Fix direction:** read the font only when it was loaded, and check the row and column
  against the table's size before `getCell`, returning `null` (no undo) so the verb can
  report the bounds error itself.
- **Done when:** the text-only call applies and can be undone, and the out-of-range call
  returns the "has N rows and M columns" message.

### 9. `word.list_bookmarks` fails — MEDIUM, added here

- **Seen:** "ctx.document.body.getBookmarks is not a function." `word.add_bookmark
  {"name":"ExtraMark","index":23}` just before it reported success.
- **Where:** `src/hosts/word/index.js:1171`, `ctx.document.body.getBookmarks(true, true)`.
- **Fix direction (from memory of the Office.js reference, check it):** `getBookmarks` is
  a method of `Word.Range`, not `Word.Body`; `ctx.document.body.getRange("Whole")
  .getBookmarks(true, true)` is the likely form. The verb already requires WordApi 1.4.
- **Done when:** after `word.add_bookmark` with name "ExtraMark", `word.list_bookmarks`
  returns a list containing it. That also proves `add_bookmark`, which has only ever been
  seen to report success.

---

## D. PowerPoint

### 10. `ppt.hide_slide` reports success but does nothing — MEDIUM, added here

- **Reproduce:** `ppt.hide_slide {"slide":3,"hidden":true}`.
- **Seen:** `{"ok":true,"slide":3,"hidden":true,"before":false}`. PowerPoint (asked by
  AppleScript) said the slide was not hidden. A second
  call, `{"slide":3,"hidden":false}`, again reported `"before":false`.
- **Where:** `src/hosts/powerpoint/index.js:1239`. It loads `slide.isHidden`, then assigns
  it. Neither step raised an error and neither had any effect, which is what an unknown
  property on a proxy object does. The verb is declared as needing PowerPointApi 1.8
  (`src/hosts/powerpoint/verbs.js:491`).
- **Fix direction:** find out whether Office.js can hide a slide at all, and from which
  requirement set. If it can, use that and read the value back before reporting. If it
  cannot, stop offering the verb: put it in the adapter's `unavailable` map, as
  `ppt.set_notes` is when the notes API is missing (`src/hosts/powerpoint/index.js:1665`).
- **Done when:** the verb either hides the slide (confirmed outside the add-in) or is not
  offered and refuses with a clear message. It must never report a change it did not make.

### 11. Text inside tables cannot be read or searched — MEDIUM, inherited

- **Seen:** after `ppt.add_table` with cell text, `ppt.read_slide` returned the table as
  `{"name":"Table 11","kind":"table","text":""}`. `ppt.find_text {"query":"North"}`
  returned no hits although a cell contained "North". So the model cannot see what a
  table says, and the text written by `ppt.format_table_cell` (added here,
  `src/hosts/powerpoint/index.js:1046`) could not be read back.
- **Cause:** deliberate. `textless` (`src/hosts/powerpoint/index.js:1262`) lists tables
  among shapes with no text frame, and `textsOf` returns `null` for them. `ppt.read_slide`
  (line 306) and `ppt.find_text` (line 433) both go through it.
- **Fix direction (from memory of the Office.js reference, check it):** for a shape of
  type table, call `shape.getTable()` and load the table's `values`, guarded by the same
  requirement set `ppt.format_table_cell` needs (PowerPointApi 1.8). Return the cells in
  `read_slide` and search them in `find_text`.
- **Done when:** `read_slide` returns a table's cell text, `find_text` finds a word that
  is only in a table, and `format_table_cell`'s text is confirmed by reading it back.

---

## Re-check after `4ebb706`

The commit's message is "Upgrade task-pane UI with live thinking, next-query completion,
and pane fixes". Besides the fixes above it adds, in the pane:

- suggested follow-up prompts after a turn, read from a `<next_steps>` block the model may
  append (`src/core/next-query.js`, new), and inline completion of a half-typed query;
- a `/` palette for the bundled skills;
- saved server profiles inside the settings (`src/core/settings.js`), so more than one
  base URL and credential can now be stored in the browser;
- review cards that can be selected and applied as a group;
- thinking text read from `delta.reasoning` as well as `delta.reasoning_content`
  (`src/core/sse.js`).

None of this has been run in Excel, Word or PowerPoint. Check in the real apps:

1. Items 1 to 4, each by its "Done when" line.
2. The basics again, on each app: open the pane, save settings, one plain turn, one turn
   with a read, one with a write in Auto-apply, one write in Review mode with Apply, a
   deletion with the typed `DELETE`, Undo, Redo, Read-only refusal, Use selection.
3. The new parts: that a `<next_steps>` block is hidden from the reply and shown as
   suggestions; that a reply cut off in the middle of such a block does not leak it; the
   `/` palette; switching between two saved profiles, and that the request then goes to
   the new origin with the new credential and nowhere else (the Network view).
4. The privacy claims the README makes, which the profiles feature touches: that nothing
   is stored before Save, and that "Clear all settings" removes every profile.

The stand-in server below can produce a `<next_steps>` block if you add a branch that
answers a chosen word with text ending in one.

---

## Not faults (do not "fix" these)

- **PowerPoint speaker notes.** This PowerPoint build has no notes API. `ppt.set_notes`
  and `ppt.read_notes` refuse with a clear message; the sibling project's plan accepts
  that.
- **PowerPoint's Add-ins menu does not open on a deck with no slides.** That is
  PowerPoint, not the add-in.
- **`word.capture_page`** is unavailable by design.
- **`meta.lookup_api`** found nothing for "insertParagraph". The bundled index is small
  and curated.
- **A refusal with different wording.** `word.set_table_cell` with `fill:"red"` is
  refused, correctly. The message gives `#1B5E20` as its example where the sibling
  project's plan expects `#C00000`.
- **Three Excel plan steps (110 to 112)** failed because an earlier step of the same plan
  had written into the cells a spill needed. Re-run on empty cells, the array guard
  refused correctly.

## What passed on `c6bd16d` (do not break it)

All of this was seen on the build tested, before `4ebb706`. The verb results should
still hold, because the Word and PowerPoint adapters did not change and Excel's changed
only in its list of routed verbs. The pane results need seeing again.

| App | Sibling project's plan steps | Deletions | After-checks | Added verbs |
| --- | --- | --- | --- | --- |
| Excel | 126 / 131 | 12 / 12 | 8 / 8 | 0 / 13 (item 5) |
| Word | 69 / 75 | 3 / 3 | 3 / 3 | 8 / 9 |
| PowerPoint | 79 / 79 | 3 / 3 | 2 / 2 | 6 / 8 confirmed |

- Excel's five misses: item 6 (two steps) and the three plan steps listed above.
- Word's six misses: item 7 (two steps), item 8 (three steps) and the reworded refusal.
- Added Word verbs that worked: `format_paragraph`, `insert_heading`,
  `insert_section_break`, `add_footnote`, `list_footnotes`, `add_bookmark` (reported
  success only; see item 9), `style_table`, `document_audit`.
- Added PowerPoint verbs that worked: `get_selection`, `set_slide_background`,
  `set_shape_style`, `add_callout_card`, `align_shapes`, `deck_audit`. `hide_slide` is
  item 10; `format_table_cell` reported success and could not be read back (item 11).

Also working in the real apps:

- Streaming text and thinking text; the bearer header; several tool calls in one model
  message; a turn of 20 tool rounds.
- Review cards with grid and word diffs; a single Apply; Discard; the typed DELETE gate
  for destructive changes; Undo and Redo; refusals in Read-only mode.
- The drop from Auto-apply to Review when the document is edited outside the pane.
- `meta.ask_person` (question card, choice buttons, answer returned), skills,
  `meta.lookup_api`, the error for an unknown tool name.
- Slide and range captures sent to the model as images; Use selection; markdown rendered
  with markup shown as text, not run.
- The Network view: 0 requests back to the page's origin across 129 model requests.
- One real turn against the user's own gateway from Excel, with tool calls and a
  clickable citation.

## Not tested

- Anything in `4ebb706` (see "Re-check after `4ebb706`").
- Attachments (the file dialog), Stop in the middle of a turn, Append mode, Undo all, and
  a real rewind with Restore turn (pressed once after a read-only turn: "Already at that
  point.").
- The 13 added Excel verbs' actual behaviour (item 5).
- Windows, Office on the web, and any model server other than the stand-in and the
  user's gateway.

---

## Re-testing in the real apps

### Set-up

1. **Serve the build under test to the pane.** The live page is `4ebb706` and the three
   apps already load it. For a build that is not deployed, self-host it: `npm run serve`,
   then `npm run sideload -- install --self-hosted`.
2. **Start a model server on https.** Plain-http loopback is blocked (see "README facts"
   above). The sibling project's `certs/localhost.crt` and `certs/localhost.key` are a
   localhost certificate this Mac already trusts.
3. **Point the pane at it:** Settings → base URL `https://localhost:18766/v1`, model
   `stand-in`, any API key. In the API key box use real keystrokes; the field ignores a
   value set through the accessibility API.
4. **Use a new blank file** for each run.

Things that cost time on the first run:

- Word and PowerPoint show the ribbon button only after the add-in has been opened once
  from Home → Add-ins → Developer Add-ins.
- In PowerPoint, open the pane on a deck that has a slide. If you then delete slides by
  hand, the pane drops to Review mode ("the document changed outside the pane"); switch
  it back to Auto-apply.
- The pane stops a turn after 24 model rounds, so send at most about 20 tool calls per
  message.
- The message box may turn straight quotes into curly ones. The server below undoes that.
- **Each Office app keeps its own settings, and Excel holds the user's real gateway
  key.** Before repointing Excel's pane, back the setting up; restore it afterwards; never
  print it. Word and PowerPoint had no saved settings and were left with none.

### A stand-in model server

The request handler below is the whole of the scripted model. Checked on 2026-12-03
against this project's own `createLlmClient` and `runAgent`. Save it as `handler.mjs` in a
folder outside the repository.

```js
// Type in the pane:   call <verb> <json-args>
// The pane runs the verb in the real document; the result is printed by this process.
const sse = (chunk) => `data: ${JSON.stringify({ id: "s", object: "chat.completion.chunk", choices: [{ index: 0, ...chunk }] })}\n\n`;
const text = (m) => (typeof m?.content === "string" ? m.content : (m?.content ?? []).map((p) => p.text ?? "").join(""));
const say = (res, words) => res.end(sse({ delta: { content: words } }) + sse({ delta: {}, finish_reason: "stop" }) + "data: [DONE]\n\n");

export function handler(req, res) {
  let raw = "";
  req.on("data", (c) => (raw += c));
  req.on("end", () => {
    res.setHeader("access-control-allow-origin", req.headers.origin ?? "*");
    res.setHeader("access-control-allow-headers", req.headers["access-control-request-headers"] ?? "authorization, content-type");
    res.setHeader("access-control-allow-methods", "GET, POST, OPTIONS");
    if (req.method === "OPTIONS") return res.writeHead(204).end();
    if (req.method === "GET") return res.writeHead(200, { "content-type": "application/json" }).end(JSON.stringify({ object: "list", data: [{ id: "stand-in", object: "model" }] }));
    const messages = JSON.parse(raw || "{}").messages ?? [];
    const last = messages.at(-1);
    res.writeHead(200, { "content-type": "text/event-stream" });
    if (last?.role === "tool") {
      console.log("RESULT", text(last));
      return say(res, "done");
    }
    // The pane's message box may turn straight quotes into curly ones.
    const said = text(last).trim().replace(/[\u201c\u201d]/g, '"').replace(/[\u2018\u2019]/g, "'");
    const call = /^call\s+(\S+)\s*(.*)$/s.exec(said);
    if (!call) return say(res, "say: call <verb> <json>");
    console.log("CALL  ", call[1], call[2] || "{}");
    const tool = { index: 0, id: `c${Date.now()}`, type: "function", function: { name: call[1], arguments: call[2] || "{}" } };
    res.end(sse({ delta: { role: "assistant", tool_calls: [tool] } }) + sse({ delta: {}, finish_reason: "tool_calls" }) + "data: [DONE]\n\n");
  });
}
```

To run it, write a launcher beside it that imports `createServer` from `node:https`,
passes it `{ cert, key }` (the two certificate files, read with `readFileSync`) and
`handler`, and starts it on port 18766 bound to `127.0.0.1`. The launcher is two lines.
It is not printed here because of the bundle test's rule on listening sockets (see
"Ground rules"). A tested copy of both files is in the temporary folder named below, under
`mini/`.

Reading what comes back:

- The `tool` message holds `{"ok":true,"result":…}` or `{"ok":false,"error":…}`.
- A write that was applied has `"applied":true` and the verb's own result under `result`.
- A write that was queued (Review mode, or any destructive verb) has `"queued":true`;
  apply it in the pane, typing `DELETE` when asked.
- Results of document reads are wrapped in `<document_content>`. Meta-tool results were
  too on `c6bd16d` and should not be on `4ebb706` (item 2).
- A capture arrives as an `image_url` part in a user message after the `tool` message.

The fuller harness used on 2026-12-03 replayed the sibling project's whole live plans
(`scripts/live/plans/` there) and drove the pane through the accessibility API. It is in
a temporary folder that a reboot may clear:
`/private/tmp/claude-504/s/145621349203/scratchpad/` (`mini/` holds the small server above,
`sweep/` and `tools/` the full harness, `run/` the per-step results). Everything needed to repeat the checks without it is in
this file.

## Step lists

### Item 5: the 13 added Excel verbs

Run in order on a blank workbook. Each write should come back `"applied":true` unless the
line says otherwise.

```
excel.add_sheet            {"name":"Extra","activate":true}
excel.write_range          {"sheet":"Extra","address":"A1","values":[["Name","Qty","Price"],["a",1,2],["b",3,4],["a",1,2],["c",5,6]]}
excel.set_borders          {"sheet":"Extra","address":"A1:C5","preset":"grid"}          (also "total", "underline", "box", "none")
excel.set_page_setup       {"sheet":"Extra","orientation":"landscape","fit_to_pages_wide":1,"fit_to_pages_tall":0,"print_title_rows":"1:1","print_gridlines":true,"paper_size":"A4"}
excel.find_and_replace     {"sheet":"Extra","query":"b","replace":"bee","complete_match":true}     then read A3 = "bee", A2 still "a"
excel.set_tab_color        {"sheet":"Extra","color":"#2563EB"}                           then {"color":""}
excel.set_internal_link    {"sheet":"Extra","cell":"E1","target_sheet":"Sheet1","target_cell":"A1","label":"Go"}   then read E1 = "Go"
excel.group_rows           {"sheet":"Extra","address":"2:4"}                             then {"ungroup":true}
excel.group_columns        {"sheet":"Extra","address":"B:C"}                             then {"ungroup":true}
excel.write_formulas       {"sheet":"Extra","address":"G1","formulas":[["=B2*C2"],["=B3*C3+7"],["=B4/0"],["=NOW()"]]}
excel.inspect_formulas     {"sheet":"Extra"}                                             reports the #DIV/0!, the hard-coded 7 and NOW()
excel.summarize_column     {"sheet":"Extra","address":"A1:C5"}                           mean/median for Qty and Price, counts for Name
excel.create_table         {"sheet":"Extra","address":"A1:C5","name":"ExtraTable","has_headers":true}
excel.insert_table_column  {"sheet":"Extra","table":"ExtraTable","name":"Value","formula":"=[@Qty]*[@Price]"}   then read_table: 4 columns, first row's last value 2
excel.toggle_table_totals  {"sheet":"Extra","table":"ExtraTable","show":true,"totals":{"Qty":"sum","Price":"average"}}   then read A6:C6 = total row (Qty 10, Price 3.5); then {"show":false}
excel.set_table_style      {"sheet":"Extra","table":"ExtraTable","style":"TableStyleMedium2","banded_rows":true,"filter_button":false}
excel.write_range          {"sheet":"Extra","address":"J1","values":[["K","V"],["x",1],["y",2],["x",1],["z",3]]}
excel.remove_duplicates    {"sheet":"Extra","address":"J1:K5","columns":[1,2],"has_header":true}   queued (destructive); after typing DELETE, J4 = "z" and J5 is empty
```

Those expectations were written from the verbs' schemas, before any of them had run.
Where a result differs, decide whether the verb or the expectation is wrong.

### Items 7 to 9: Word

On a blank document:

```
word.insert_text       {"location":"end","text":"Attendees","style":"Heading 2"}
word.insert_ooxml      {"ooxml":"<w:p><w:r><w:t>Ada Lovelace</w:t></w:r></w:p>","location":"end"}
word.read_paragraphs   {"start":0,"count":200}                       item 7: "Attendees" and "Ada Lovelace" are separate; the second is Normal
word.insert_table      {"rows":2,"cols":2,"cells":[["Region","Change"],["North","+8%"]]}
word.set_table_cell    {"table":0,"row":1,"col":1,"text":"+9%"}      item 8: applied, result.before is "+8%"
word.read_tables       {"index":0}                                   row "North" now ends "+9%"
word.set_table_cell    {"table":0,"row":9,"col":0,"text":"x"}        item 8: refused, "table 1 has 2 rows and 2 columns…"
word.add_bookmark      {"name":"ExtraMark","index":0}
word.list_bookmarks    {}                                            item 9: the list contains "ExtraMark"
```


### Items 10 and 11: PowerPoint

On a deck with at least two slides:

```
ppt.add_table          {"slide":1,"rows":2,"cols":2,"cells":[["Region","Change"],["North","+8%"]],"left":60,"top":300}   result.shape is the table's name
ppt.read_slide         {"index":1}                                   item 11: the table's cells are returned
ppt.find_text          {"query":"North"}                             item 11: one hit, on slide 2
ppt.format_table_cell  {"slide":1,"shape":"<table name>","row":1,"col":0,"text":"bee","bold":true}
ppt.find_text          {"query":"bee"}                               item 11: one hit
ppt.hide_slide         {"slide":1,"hidden":true}                     item 10: the slide is hidden in PowerPoint's slide list
ppt.hide_slide         {"slide":1,"hidden":false}                    item 10: result has "before":true
```


---

## State of the repository when this was last updated

Late on 2026-12-03:

- `HEAD` is `4ebb706` on `main`, equal to `origin/main`. The `pages` workflow for it
  succeeded, and the live `index.html` is byte-identical to
  `node scripts/build.mjs --pages https://rob-c.github.io/llm-office/` run on that commit.
- The working tree is clean apart from this file, which is not tracked.
- `test/office-engine.test.mjs` passes 14 of 14 and `test/bundle.test.mjs` 19 of 19, with
  this file in place. The other eight test files were not re-run on `4ebb706`.
- The installed manifests in the three apps are unchanged; they load whatever the live
  page is, so the apps get `4ebb706` when the pane is next opened.

## Review notes

What changed when this file was reviewed against the recorded results and the code:

- **Status.** `4ebb706` landed during the review. Items 1 to 5 were re-read at that commit
  and their state recorded; items 6 to 11 were confirmed unchanged line by line.
- **Corrected.** A ground rule said to make "the fake Office" fail first; this repository
  has none, and the rule now says so. Item 11 was called a defect in reading; the code
  skips tables on purpose, so it is a gap, and the entry says where.
- **Sharpened.** Item 8's cause is given to the line, with the reason the bounds message
  is lost. Item 2 lists the six tools actually seen framed. Item 3 records that Word
  showed current headings only because its pane had been reopened. Item 7 records that
  the verb's own result misreports where the XML landed.
- **Added.** The summary table, "Re-check after `4ebb706`", the "Not faults" list, the
  per-app count of added verbs, a tested request handler for a stand-in model, and step
  lists for Word and PowerPoint.
- **Removed.** The stand-in server was first printed whole. A bundle test rejects any file
  outside `test/` that opens a listening socket, so only the handler is printed.
