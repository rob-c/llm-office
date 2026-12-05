---
name: ppt-speaker-notes
description: Write the words the presenter actually says, slide by slide, from what is on the slides — then check the deck can be delivered in the time available.
hosts: [powerpoint]
keywords: ["speaker notes", "presenter notes", "presenter", "notes for", "in the notes", "talk track", "what should I say", "script for"]
version: 1
---

# Speaker notes that someone can present from

Use this when the person asks for "speaker notes", "notes for the deck", "what do I say on
this slide", "rehearse this", or "will this fit in ten minutes".

Notes are not a transcript of the slide. They are what a presenter reads *once* and then
says. The rule: **one idea per slide, said in the order the audience needs it.**

## 1. Read the deck before writing a word

1. `ppt.snapshot` for the whole deck: slide count, titles, shape counts.
2. `ppt.read_document_stats` for the shape of it — a 40-slide deck is a different job from
   a 6-slide one.
3. `ppt.read_slide` for each slide you will write notes for, and `ppt.read_notes` to see
   whether there are notes already. Never overwrite a presenter's own words without saying
   you are about to.
4. `ppt.read_theme` if the deck has a house style: it tells you the tone and the vocabulary.

## 2. Bound the work

Notes for at most **12 slides per turn**, and tell the person which stretch you are doing.
For a bigger deck, offer the opening and closing first — those are the two that get
rehearsed.

## 3. What goes in a note

Four parts, in this order, and nothing else:

1. **The one line.** What this slide is for, in a sentence a presenter can say while the
   slide is up.
2. **The evidence.** The number, or the comparison, that makes the line credible. If it is
   not on the slide, it must come from a cell or a document you have read — name it.
3. **The transition.** The half-sentence that gets you to the next slide.
4. **The question.** What this slide invites. One question only, or it reads as a script.

Keep it under about 120 words per slide. A note that takes longer to read than the slide
takes to present is a note nobody uses.

## 4. Then check it can be delivered

1. Call `ppt.export_rehearsal_script` (with `words_per_minute: 130`, or the presenter's pace)
   to get exact word counts and estimated speaking duration across all slides.
2. Report the total speaking time as a realistic range ("about nine to eleven minutes"). If it
   exceeds the slot, name which slide(s) to cut or trim — never guess.
3. If a slide has no note worth writing, say so: some slides are a pause.

## 5. Write them

`ppt.set_notes` per slide, one action per slide, so the person can accept them one at a
time and refuse the ones they do not like. Never write notes into slide text with
`ppt.set_shape_text` — that changes what the audience sees.

## Never

- Never invent a fact for a note. A note with a placeholder sounds worse than a note that
  admits the gap: "the cost figure is not in this deck — say so, or add it before presenting".
- Never write notes that read the slide aloud ("this slide shows a chart of revenue").
- Never rewrite a slide's words to make the note work. The note follows the deck.
