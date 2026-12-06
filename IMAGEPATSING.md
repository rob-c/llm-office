# IMAGEPATSING — can screen, slide and sheet captures reach a vision model?

*(Filename as requested. This is `IMAGEPATSING.md`; the intended word was probably "image
pasting" — the file is named exactly what the request asked for.)*

**Short answer.** Yes for a **range in Excel** and a **slide in PowerPoint**: both are rendered by
Office.js into a PNG, validated, and posted to the configured model server as an `image_url` part of
a **user** message — the only place an OpenAI-compatible gateway accepts an image. **No for a Word
page**: Word has no render API, and `word.capture_page` refuses by name. A person can also attach
their own images, and the model can refer to them by number so it never has to repeat a megabyte of
base64. The whole path adds **no network origin** — the image travels inside the same
`POST {base}/chat/completions` the pane already makes.

Five things are wrong or missing, and they matter more than the parts that work: **nothing ever
tells the pane whether the model can see**, so a text-only model is sent images anyway; **an
attachment is never size-checked**, so one photograph can blow the request; **the context trimmer
cannot see images at all**, so it under-counts a conversation with them; Excel's capture has no
width control, so an oversized range fails *after* the render; and the published
`network-contract.txt` **does not say the pane can send a picture of your document**, which it can.

---

## 1. The mechanism, end to end

```text
model calls a capture verb
   excel.capture_range {sheet, address}      → range.getImage()            ExcelApi 1.7
   ppt.capture_slide   {index, width=960}    → slide.getImageAsBase64()    PowerPointApi
                                            → { label, base64, mime:"image/png" }
   ↓ adapter returns a plain object with base64
agent.js  runTool → value.base64 is present → acceptCapture(...)         src/core/vision.js
   ↓ validations: not empty (UNSUPPORTED), ≤ 768 KB (TOO_LARGE), PNG size read from the IHDR
   ↓ the tool result keeps a *text* summary; the image is queued, not put in the tool message
agent.js:316-322   after the round's tool results, for each queued capture:
   messages.push(imageMessage(capture, {caption}))
                     → { role:"user", content:[ {type:"text",…}, {type:"image_url", image_url:{url:"data:image/png;base64,…"}} ] }
   ↓ yields an `image` event so the pane can show what was sent
client.chat → POST {base}/chat/completions   ← the one origin the guard allows
```

Exact anchors, all checkable:

| Claim | Where |
| --- | --- |
| The rules for handing an image to a model, and the note that it never touches the network except inside a chat request | `src/core/vision.js:1-9` |
| Size limits: `MAX_IMAGE_BYTES = 768 * 1024`, `MAX_IMAGE_WIDTH = 1024` | `src/core/vision.js:13-14` |
| PNG dimensions read from the IHDR bytes 16..23, no image library | `src/core/vision.js:29-47` |
| `acceptCapture` throws `UNSUPPORTED` for no data and `TOO_LARGE` with a sentence telling the model to capture a smaller range | `src/core/vision.js:57-62` |
| `imageMessage` builds the `image_url` part and a caption ending "Judge the formatting from this image rather than assuming the change worked" | `src/core/vision.js:71-80` |
| `canSee(capability)` — "Unknown models answer no" — and `cannotSeeMessage` | `src/core/vision.js:83-91` |
| Captures are queued per round and pushed as **user** messages *after* the tool results, because gateways refuse images inside tool messages | `src/core/agent.js:134, 275-286, 316-322` |
| A turn can see more than one capture: every queued capture is sent, with no count cap | same |
| User-attached pictures: `attachmentMessage(text, images)` | `src/core/vision.js:~135` |
| The model names an attachment by number and the pane supplies the bytes: `resolveAttachment(args, messages)`, refusing with `INVALID_ARGUMENT` and "the user attached 3 (numbered from 1)" | `src/core/vision.js:~155-174` |
| Distinguishing a pane capture from a user attachment by the caption | `isCapture`, `userText`, `attachedPictures` in `src/core/vision.js` |

### 1.1 Per host

| Host | Render path | Requirement | Verdict |
| --- | --- | --- | --- |
| **Excel** | `range.getImage()` — base64 PNG **at the range's own size** | `ExcelApi 1.7` (`src/hosts/excel/verbs.js:104`) | works; no width parameter, so size is whatever the range is |
| **PowerPoint (slide)** | `slide.getImageAsBase64({ width })`, default 960 px | the verb declares `PowerPointApi 1.8` (`src/hosts/powerpoint/verbs.js:84`); the runtime check says "1.2 with getImageAsBase64" (`index.js:643-646`) | works; **the two requirements disagree** — see G6 |
| **PowerPoint (chart)** | drawn locally on a canvas, then `toDataURL("image/png")` | none — pure DOM | works, and it is the only host that can render a *new* object without the host's help (`src/hosts/powerpoint/chart.js:290, 400`) |
| **Word** | none | — | **refuses**: `word.capture_page` throws `UNSUPPORTED` with *"Word has no way to render a page as an image; read the paragraphs and their styles instead"* (`src/hosts/word/index.js:37, 415`) |
| **Outlook** | none | — | no capture verb; `read_attachment` decodes only text/CSV/JSON/Markdown and refuses binary (`src/hosts/outlook/index.js:233-235`) |
| **The pane itself / the screen** | none | — | **impossible in an add-in**: a browser page cannot screenshot the host window; `getDisplayMedia` needs a user gesture and is not available inside an Office webview. The only images possible are ones the *host* renders, or ones the *person* attaches |

---

## 2. What the model can actually do with a capture

**It can verify.** The reason the module exists is stated in its own header: *"A styling change can
be described but not verified in text: 'the header is bold' is a claim, and the model has no way to
check it."* So the intended loop is: change the document with verbs → capture → look → decide → call
more verbs → capture again. That loop works today: images are queued per round and sent before the
next one.

**It can diagnose.** "This table is unreadable because column C is 4 px wide", "the callout covers
the title", "the slide has three competing focal points" — judgements no format read can produce.

**It cannot edit by pixels.** There is no verb that takes an image and writes back. Anything the
model sees must be translated into verbs (`set_number_format`, `format_shape`, `align_shapes`,
`normalize_typography`). A capture is evidence, not an editing surface.

**It cannot read data it could not read as text.** A capture of a range is strictly worse than
`read_range` for values: same tokens for less information, plus the risk of OCR-shaped mistakes.
Its value is the *rendering* — fonts, overflow, fill, alignment, chart legibility — which is exactly
what a text read cannot express.

**Cost.** One image is a real token charge on every backend I know (of the order of hundreds to
~1.6k tokens for a 1024 px image, depending on the provider), and it is re-sent on every subsequent
turn because it is part of the message history. A four-turn styling conversation with a capture per
turn is not free.

---

## 3. What a person can do without the model asking

- **Attach images themselves**: `handleAttachmentFiles` reads up to **4** files with `FileReader`
  into `state.attachments` as `{kind:"image", mime, base64}` (`src/ui/app.js:2775-2790`), and
  `attachmentMessage` puts them in the turn.
- **Paste an image** into the composer (`handleComposerPaste` → the same path).
- **Drop a file** on the composer (`ondrop` → `handleAttachmentFiles`).
- There is **no button that says "look at this"** — `rg capture src/ui/app.js` finds nothing. A
  person cannot ask the pane to capture and send; only the model can decide to, by calling a verb.

---

## 4. Findings

### G1 — Nothing ever tells the pane whether the model can see (`canSee` is unused)

`canSee(capability)` exists, is exported, is documented ("Unknown models answer no — silently
dropping an image is worse"), and is **called only from its own test**. `runAgent` takes
`visionAllowed = true` as a default (`src/core/agent.js:97`) and the pane's call site passes
everything *except* that (`src/ui/app.js:3635-3651`). So `visionAllowed` is always true, the
`cannotSeeMessage` refusal at `agent.js:275-278` is unreachable in the product, and a text-only model
receives an `image_url` part. What happens next is the server's business: some return 400 and the
turn fails with the provider's error text; some ignore the part and answer as if blind; a few
hallucinate a description. None of those is the refusal the code was written to give.

**Consequence.** The one failure mode the module guards against is the one that can still happen,
and it happens on the most common configuration in this project's own documentation: a local
llama.cpp or Ollama server running a text model.

### G2 — There is no source of model capability anywhere

`/v1/models` is read for ids only. No metadata is parsed for vision (Ollama exposes
`capabilities`, llama.cpp exposes `architecture.input_modalities`, others expose nothing), and there
is no setting for "this model can see". So even if `visionAllowed` were wired up, there is nothing to
wire it to.

**Consequence.** Same as G1, plus: a person with a vision model has no way to say so, and a person
with a text-only one has no way to stop the pane offering the capture verbs at all.

### G3 — An attachment is never size-checked

`MAX_IMAGE_BYTES` and `MAX_IMAGE_WIDTH` are enforced by `acceptCapture` — which runs on *captures*.
A file the person attaches bypasses both: `handleAttachmentFiles` pushes whatever `FileReader`
produced (`src/ui/app.js:2782`). A 12 MP phone photograph is ~4 MB → ~5.5 MB of base64 in one
message part.

**Consequence.** A request a server rejects, or accepts and charges for; and, worse, a conversation
whose history now contains megabytes that will be re-sent every turn until the session ends.

### G4 — The context trimmer cannot see images at all

`tokensOf(messages)` is `estimateTokens(messages.map((m) => textOf(m.content)).join("\n"))`
(`src/core/context.js:19`), and `textOf` deliberately returns only the text parts — "never a
megabyte of base64 counted as prose" (`src/core/vision.js:99-108`). That is right for *not*
counting base64 as words, and wrong for deciding whether the conversation fits.

**Consequence.** A conversation with four captures is estimated as almost empty, so `trimForContext`
declines to trim, and the request the provider receives is far past the window the trimmer believed
it was protecting. The image-aware estimate has to be a per-image constant (or the provider's own
accounting), not zero.

### G5 — Excel's capture has no width control, so oversize fails after the render

`excel.capture_range` takes `{sheet, address}` only (`src/hosts/excel/verbs.js:107-110`) and returns
the range at its own size. `ppt.capture_slide` takes `width` with a default of 960. So the one host
where a large selection is easiest to make is the one where the model cannot ask for a smaller
render; it has to guess a smaller range and try again, and each attempt costs a round trip.

### G6 — PowerPoint's requirement is declared two different ways

The verb says `requires: { set: "PowerPointApi", version: "1.8" }`
(`src/hosts/powerpoint/verbs.js:84`); the runtime refusal says *"this PowerPoint build cannot render
a slide as an image (needs PowerPointApi 1.2 with getImageAsBase64)"* (`src/hosts/powerpoint/index.js:643-646`).
One of them is wrong, and whichever is wrong decides whether a user with 1.2 sees the verb offered
and then refused, or never sees it at all.

### G7 — A capture is identified by a phrase in its caption

`isCapture` tests the caption against `/Judge the formatting/` (`src/core/vision.js:114`). A person
who types "Judge the formatting of this table against our house style" produces a user message that
`isCapture` calls a capture — and `userText` then returns `null` for it, so anything that treats
that message as the person's words (steering, transcript reconstruction, `attachedPictures`) is
looking at the wrong thing.

### G8 — There is no affordance for a person to ask for a look

No button, no next-query chip, no slash command. The capability is model-initiated only, which means
it is undiscoverable: the person who most needs it ("why does this look wrong?") cannot ask for it,
and a model that does not read the tool descriptions carefully will never use it.

### G9 — Nothing downscales

There is no resize path anywhere: not for attachments (no canvas step), not for captures (the host
renders at the requested or natural size), not before sending (no re-encode). A canvas exists in the
page already — `src/hosts/powerpoint/chart.js` uses one to draw charts and `toDataURL("image/png")` —
so the machinery for a local downscale is present in the codebase and unused for this.

### G10 — The published contract does not mention images

`dist/network-contract.txt`, "WHAT IT SENDS THERE", says: *"The messages you type, the conversation
so far, the model id, the tools you allowed, and your credential as a request header. If you leave
the document tools on, it sends the text you have selected only when the model asks for it. It does
not send the file, its path, your name, or anything about the machine you are on."*

It **does not say that the pane can send a rendered picture of the document**. `excel.capture_range`
and `ppt.capture_slide` do exactly that, and a picture of a page carries more than text: every cell,
comment, hidden column, chart and watermark visible in the render. This is the most serious finding
in this document, because it is a *promise* about the product that the product can break without any
warning to the person reading it.

`src/core/contract.js`'s `URL_INVENTORY` is unaffected — no origin changes — which is why no test
caught it: the contract test enumerates **addresses**, not **payloads**.

### G11 — `MAX_WIDTH_HINT = 1024` is a schema hint, not an enforcement

`src/core/verbs.js:19` publishes the number in tool schemas; nothing checks a capture against it
(`acceptCapture` will happily accept a 4000 px PNG under 768 KB). A large flat-colour render is small
in bytes and huge in pixels, which is precisely the case the byte limit does not catch and the token
bill does.

---

## 5. Does any of this break the network policy?

**No.** An image is a field in the body of the request the pane already sends to the one origin in
Settings. `src/core/vision.js`'s header says it: *"The image never touches the network except as
part of a chat request to the configured model server."* No new address, no upload endpoint, no CDN,
no signed URL. `test/bundle.test.mjs` would fail on any new address and there is none.

What it *does* change is the **shape of what leaves the machine**, which is G10. The policy the
project actually enforces is about *destinations*; the promise the person reads is about *content*.
Those are different claims and only one of them is tested.

---

## 6. What I would do, in order (no code written for this document)

1. **Fix the contract text (G10) first**, before anything else. One paragraph in
   `src/core/contract.js` naming captures: what they are, that they can show comments and hidden
   cells, that they go only to the configured server, and that they are sent only when the model asks
   to look. Add a test that the built `network-contract.txt` mentions the word "image" so the promise
   cannot regress — the same style as the existing "no address but the ones in the inventory" test.
2. **Make `visionAllowed` real (G1, G2).** A settings field with three states — *can see*,
   *cannot see*, *ask the server* — defaulting to *cannot see* for a model id the pane has no
   evidence for, because the current silent default is the one that fails worst. When a capture verb
   is offered and the answer is "cannot", drop the capture verbs from `toolDefinitions` so the model
   is never tempted, and pass `visionAllowed` at the call site at `app.js:3635` so
   `cannotSeeMessage` becomes reachable.
3. **Bound an attachment (G3, G9).** Run every attached image through the same `acceptCapture`
   limits, and downscale with the canvas the chart renderer already uses rather than refusing: a
   person's photograph is a legitimate thing to attach, and a 1024 px re-encode costs nothing.
4. **Make the trimmer image-aware (G4).** A per-image constant in `tokensOf`, wide by default
   (an image is never cheap), so the trimmer errs toward trimming a conversation that carries
   pictures.
5. **Give Excel's capture a width (G5)** and enforce `MAX_WIDTH_HINT` in `acceptCapture` by
   re-encoding or refusing with the number (G11).
6. **Reconcile PowerPoint's requirement (G6)** — one number, in the verb and in the refusal.
7. **Replace the caption test (G7)** with a structural marker on the message (a `name` field, or a
   part the model can see but the classifier reads), so a person's words can never be mistaken for a
   capture.
8. **Add the affordance (G8).** A "Look at it" chip beside the selection pill in Excel and
   PowerPoint — the same shape as the explain-selection button in `FEATUREPLAN.md` §1 — which sends a
   turn whose first action is the capture verb. In Word it is absent, with the reason on its face
   rather than a disabled button that explains nothing.
9. **Word stays text-only, and says so.** The refusal already exists and reads well. The honest
   addition is one line in the Word host's prompt rules: "you cannot see this document rendered;
   judge formatting from the style and format verbs, and say that you have not seen it."

---

## 7. How to check every claim in this document

```bash
# the rules, the limits, the two message shapes
rg -n "MAX_IMAGE_BYTES|MAX_IMAGE_WIDTH|export function acceptCapture|imageMessage|canSee|cannotSeeMessage" src/core/vision.js

# captures queued per round and sent as user messages after the tool results
rg -n "images.push|imageMessage\(" src/core/agent.js

# the pane never passes visionAllowed
sed -n '3635,3655p' src/ui/app.js

# who calls canSee — only the test
rg -n "canSee" src/ test/

# the three render paths, and the one that refuses
rg -n "getImage|getImageAsBase64|toDataURL" src/hosts/
rg -n 'UNAVAILABLE\["word.capture_page"\]' -B2 -A2 src/hosts/word/index.js

# the attachment path, and the absence of any size check on it
rg -n "attachments.push|handleAttachmentFiles" src/ui/app.js

# the trimmer's blind spot
rg -n "const tokensOf|textOf\(" src/core/context.js

# the contract paragraph that does not mention images
sed -n '/WHAT IT SENDS THERE/,/WHERE YOUR CREDENTIAL/p' dist/network-contract.txt
```
