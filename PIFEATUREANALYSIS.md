# PI FEATURE ANALYSIS — llm-office against Claude for Office and OpenAI's Office add-in

**Status of this document.** The web search provider for this session answered
`quota_exceeded: the organization's web search limit for this period is exhausted`, so no
online research was possible while it was written. Everything in section 2 is **verified from
this repository** and is reproducible with the commands shown. Everything in section 3 is
**from model knowledge and is explicitly labelled with a confidence level** — it is a starting
hypothesis, not a citation. Section 5 is the exact protocol to replace section 3 with verified
facts, including the search strings and the product URLs, so the gap can be closed in one pass.

The distinction matters: a feature matrix built from memory of a competitor's marketing page is
how teams spend a quarter building something that shipped last month.

---

## 1. Method

- Ours: read from the live catalogue, not from the README. `node -e` against
  `src/core/catalogue.js` and `src/core/verbs.js` prints the verb list, the per-host counts and
  the risk distribution quoted below.
- Theirs: model knowledge as of the training cut-off, with every claim tagged
  `[high]` / `[medium]` / `[low]` confidence. Nothing here is quoted from a fetched page,
  because none could be fetched.
- The comparison is at the level of **capability a person can use in the add-in**, not at the
  level of API surface: two products can both "edit cells" and be a year apart in how they do it.

---

## 2. What llm-office has today (verified)

### 2.1 Inventory

```text
total verbs: 221
  excel       95    word      61    powerpoint  42    outlook    16    meta  7
by risk: read 72 · overwrite 59 · additive 47 · structural 24 · destructive 19
bundled skills: 32
hosts in the manifests: Excel, Word, PowerPoint (manifest.xml) + Outlook (manifest-outlook.xml)
```

Reproduce:

```bash
node -e 'import("./src/core/catalogue.js").then((c)=>{const a=c.VERBS;const h={};for(const n of Object.keys(a)){const k=n.split(".")[0];(h[k]??=[]).push(n.split(".")[1]);}for(const[k,v]of Object.entries(h))console.log(k,v.length,v.join(" "));})'
```

### 2.2 Excel (95 verbs)

Reading: `list_sheets read_range read_format get_selection read_table list_tables list_charts
list_named_ranges list_comments search capture_range read_workbook_stats evaluate snapshot
read_cell list_pivots list_conditional_formats list_filters`.

Writing: `write_range write_formulas append_rows append_columns fill_down move_range clear_range
copy_range format_range set_number_format hide_rows hide_columns merge_cells unmerge_cells
autofit resize add_sheet rename_sheet delete_sheet duplicate_sheet insert_rows delete_rows
insert_columns delete_columns create_table delete_table sort_range freeze_panes
set_named_range protect_sheet add_image delete_shape add_comment respond_to_comment
find_and_replace remove_duplicates set_tab_color set_internal_link group_rows group_columns
insert_table_column toggle_table_totals set_table_style set_page_setup set_borders
set_sheet_visibility convert_to_values`.

Analysis and audit: `find_errors trace goal_seek data_validation conditional_format
inspect_formulas summarize_column dependency_map compare_ranges clean_range filter
create_chart configure_chart configure_chart_series delete_chart create_pivot update_pivot
sort_pivot filter_pivot refresh_pivot delete_pivot create_slicer delete_slicer calculate
add_table_row delete_table_row move_sheet`.

### 2.3 Word (61 verbs)

`snapshot read_paragraphs read_selection find_text read_tables read_fields read_document_stats
read_headers_footers read_section read_properties list_comments list_styles list_footnotes
list_bookmarks list_content_controls list_tracked_changes` and writes:
`insert_text append_paragraphs replace_paragraph replace_selection search_replace apply_style
set_style_format format_paragraph insert_heading insert_list insert_table insert_ooxml
get_ooxml insert_hyperlink insert_toc insert_field insert_image insert_page_break
insert_section_break add_footnote add_endnote add_bookmark insert_comment reply_comment
resolve_comment delete_comment set_table_cell add_table_row delete_table_row add_table_column
merge_table_cells style_table insert_content_control fill_content_controls update_headers_footers
set_page_setup delete_range set_track_changes accept_tracked_changes reject_tracked_changes
apply_redline_diff set_properties document_audit review_matrix`.

### 2.4 PowerPoint (42 verbs)

`snapshot read_slide read_notes read_theme read_document_stats read_slide_geometry
get_selection list_layouts list_shapes find_text capture_slide` and writes:
`add_slide duplicate_slide delete_slide move_slide set_shape_text set_shape_bullets
add_text_box add_shape add_image add_table add_chart add_callout_card add_card_grid
add_process_flow add_timeline apply_layout replace_text_everywhere format_shape delete_shape
arrange_shape move_shape match_size align_shapes set_notes set_slide_background
set_shape_style format_table_cell hide_slide normalize_typography deck_audit
export_rehearsal_script`.

### 2.5 Outlook (16 verbs) and meta (7)

Outlook: `snapshot read_message read_appointment list_attachments read_attachment get_categories
set_categories open_reply_draft create_meeting_draft read_draft set_subject set_body
insert_at_cursor add_recipients set_meeting_details draft_audit` — **no send verb, by design**;
writes open a pre-filled draft.

Meta: `skills_list skills_load skills_suggest ask_person lookup_api changeset_preview
execute_officejs` (the last is gated off unless tenant and person both allow it).

### 2.6 The safety and trust stack — where this product differs in kind, not degree

These are not verbs; they are the things a person needs before letting a model touch a real
workbook, and they are all in the shipped page:

- **Four modes** — Read / Review / Append / Auto, with `Auto` on a five-minute armed timer.
- **A changeset with per-change risk** (read, additive, overwrite, structural, destructive) and a
  **type-DELETE gate** for the nineteen destructive verbs.
- **Preflight before apply** — a queued change is re-validated against the document as it is now.
- **Stale detection** — if the document moved under a queued change, `applyChangeset` answers
  `stale` and the cards go back to proposed rather than writing over them.
- **Undo, redo, restore points, and a journal** with inverses captured before each apply.
- **Citations with anchors** — `[Sales!B2](excel:Sales!B2)` renders as a button that navigates.
- **A network guard** — one allowed origin, every refusal counted and listed, no third-party
  requests, and a `network-contract.txt` beside the page stating exactly what it contacts.
- **Encrypted on-device history**, plus optional **hidden in-file metadata** so a conversation can
  travel inside the document.
- **A capability fence** — `robot`-style injection scanning of document text before it is sent.

---

## 3. What Claude for Office and OpenAI's Office add-in have (UNVERIFIED — model knowledge)

**This section must be replaced by section 5's findings before any of it is quoted.** Each row
carries a confidence tag; the honest summary is that Claude's add-ins are real and shipping and
that I am not confident an OpenAI first-party Excel/PowerPoint add-in exists as a product at all
as opposed to a Microsoft-side integration.

| Capability | Claude for Excel / PowerPoint | OpenAI / ChatGPT in Office | Confidence |
| --- | --- | --- | --- |
| Sidebar add-in inside the desktop app (Excel, PowerPoint; later Word) | yes — research preview for Max/Team/Enterprise, macOS and Windows | Microsoft 365 Copilot is the shipping path; a first-party OpenAI add-in is `[low]` | `[high]` for Claude, `[low]` for OpenAI |
| Reads the whole workbook including formulas and dependencies | yes | yes via Copilot | `[high]` / `[medium]` |
| Writes cells and formulas | yes | yes | `[high]` / `[medium]` |
| **Cell-level citations that click through to the cell** | yes — a headline feature | Copilot references files, not cells `[medium]` | `[high]` |
| **Follows the workbook/deck's own conventions** (number formats, styles, template) | yes | unknown | `[medium]` |
| Multi-file / multi-workbook context in one conversation | claimed `[medium]` | yes via Graph in Copilot | `[medium]` |
| Preview of changes before they land | yes `[medium]` | yes `[medium]` | `[medium]` |
| Undo of the model's own edits with inverses | app-level undo `[low]`; a model-aware journal is not documented | no | `[low]` |
| Risk classification per change and a destructive-action gate | not documented | not documented | `[low]` |
| Network guarantee / offline-capable local model | no — it is a hosted model | no | `[high]` |
| Bring-your-own OpenAI-compatible server | no | n/a | `[high]` |
| PowerPoint deck building from a brief, with layouts and typography | yes `[medium]` | Copilot can draft slides `[medium]` | `[medium]` |
| Speaker notes, rehearsal script | not documented | not documented | `[low]` |
| Word tracked changes / redline review | Claude for Word `[low]` — Word support was announced after Excel/PowerPoint | yes via Copilot `[medium]` | `[low]` |
| Outlook mail drafting | not documented | Copilot does this natively `[medium]` | `[low]` |
| Plan/thinking trace the person can read | partial — collapsed reasoning `[medium]` | yes `[medium]` | `[medium]` |
| Skills / reusable playbooks the user authors | no (Projects/prompts, not in-app) | no (custom GPTs are not in-app) | `[medium]` |
| Slash commands, `@` mentions, ghost-text completion | not documented | not documented | `[low]` |
| Encrypted local conversation history inside the document | not documented | no | `[low]` |
| Audit verbs (dependency map, formula inspection, deck audit, review matrix) | partial — "explain" prompts, not verbs | partial | `[medium]` |

---

## 4. The gap list, split by what kind of gap it is

### 4.1 Probably missing here, and worth having

1. **A one-click "explain this" from a selection, in every host.** The pane has a selection pill
   and an insights strip, but the canonical competitor interaction is: select cells → one button →
   an explanation with citations. Ours requires typing.
2. **Multi-document context.** One pane is bound to one open document. Claude's and Copilot's
   pitch includes reasoning across several files; ours cannot see a second workbook at all.
3. **Following the document's own conventions systematically.** `excel.read_format` exists, but
   there is no verb that says "learn this workbook's number formats and style set and use them";
   `normalize_typography` does the deck-side equivalent.
4. **A visible plan before the first change.** We show the changeset after the model has decided;
   a "here is what I intend to do" step before any tool call is a different, cheaper-to-trust
   shape.
5. **Sensitivity labels and permissions awareness.** Not in the catalogue, and in a regulated
   shop it is the first question asked.
6. **Onboarding inside the pane.** The landing-page work (see LANDINGPAGE.md) is the moment to
   add a first-run walkthrough; the pane currently opens on Settings and explains nothing.

### 4.2 Unknown — decide after section 5

- Whether competitors have a per-change risk gate (if not, that is a real differentiator to
  advertise, not just to have).
- Whether they expose an undo journal (same).
- Whether Claude for Word shipped and with what surface.
- Whether an OpenAI first-party add-in exists at all, or only Copilot.

### 4.3 Deliberately absent — do not "fix"

- **No send in Outlook.** Drafts only, enforced by tests.
- **`meta.execute_officejs` gated off.** An escape hatch that runs arbitrary Office.js inside a
  customer document is not a feature to switch on for convenience.
- **No telemetry, no third-party host.** The guard is the product.
- **No server-side account.** Keys stay in local storage and go to one origin.

---

## 5. Verification protocol — replace section 3 with facts in one pass

Run these when search quota returns. For each, record the URL, the date, and one line of what it
actually says.

**Claude**

1. `anthropic.com/news` — search "Claude for Excel", "Claude for PowerPoint", "Claude for Word".
   These are the announcement pages; they carry the supported hosts, the plan tiers and the
   date.
2. `support.claude.com` — search "Excel add-in", "PowerPoint add-in" for the install and
   permissions articles, which state what the add-in can read and write.
3. The add-in's own in-product docs, if any are public.

**OpenAI / Microsoft**

4. `openai.com/index` and `help.openai.com` — search "Excel", "PowerPoint", "Microsoft 365".
   Establish first whether a **first-party** add-in exists; if it does not, the comparison is
   against Microsoft 365 Copilot and should be labelled as such.
5. `learn.microsoft.com` — "Office Add-ins with Copilot", "Copilot in Excel", for what Copilot
   itself does, since that is what most customers will compare against.

**Protocol for any claim that survives**

- Only record a capability if a page states it in the product's own words; quote it.
- Distinguish **preview** from **GA** and **paid tier** from **free** — a research preview on
  Max-only is not the same competitive fact as a shipping feature.
- Two independent sources for anything you intend to put on a landing page.

---

## 6. If you want the honest one-line answer today

llm-office is **narrower in reach and deeper in safety**. It has fewer hands-on conveniences than
a hosted assistant inside Excel, and it has machinery neither competitor documents: per-change
risk classes, a destructive gate, preflight, stale detection, an undo journal, a network guard,
and a model-agnostic, local-first architecture. The gaps to close are **one-click explanation,
multi-document context, and convention learning** — in that order, because those are the three a
person notices in the first ten minutes.
