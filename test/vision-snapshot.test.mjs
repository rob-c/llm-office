// What the model is allowed to look at, and what it is told about the document.
//
// vision.js is the rule book for images: how big a capture may be before it is refused, which
// message carries it to an OpenAI-compatible gateway, and how a picture the *user* attached is
// told apart from a capture the pane made. snapshot.js is the other half of the same idea — a
// map of the document, small enough to travel with every turn, trimmed in a fixed order until
// it fits.

import assert from "node:assert/strict";
import test from "node:test";

import { MAX_IMAGE_BYTES, acceptCapture, attachedPictures, attachedText, attachmentMessage, byteLength, canSee, cannotSeeMessage, dataUrl, describeCapture, imagesOf, imageMessage, isCapture, resolveAttachment, textOf, userText } from "../src/core/vision.js";
import { clip, estimateTokens, excelSnapshotText, fitToBudget, pptSnapshotText, snapshotText, wordSnapshotText } from "../src/core/snapshot.js";

const b64 = (bytes) => Buffer.alloc(bytes).toString("base64");

// ───────────────────────────────────────────────────────────────── images

test("a data URL's bytes are counted from its base64, padding and all", () => {
  assert.equal(byteLength(b64(3)), 3);
  assert.equal(byteLength(`data:image/png;base64,${b64(10)}`), 10);
  assert.equal(byteLength(""), 0);
  assert.equal(byteLength(null), 0);
  // "AA==" is one byte, "AAA=" two, "AAAA" three.
  assert.equal(byteLength("AA=="), 1);
  assert.equal(byteLength("AAA="), 2);
  assert.equal(byteLength("AAAA"), 3);
});

test("an image is a data URL of the mime type it says it is", () => {
  assert.equal(dataUrl({ base64: b64(2) }), `data:image/png;base64,${b64(2)}`);
  assert.equal(dataUrl({ mime: "image/jpeg", base64: b64(2) }), `data:image/jpeg;base64,${b64(2)}`);
  assert.equal(dataUrl({ base64: `data:image/webp;base64,${b64(2)}` }), `data:image/webp;base64,${b64(2)}`, "an existing header mime is preserved, not doubled");
  assert.equal(dataUrl({ mime: "image/png", base64: `data:image/webp;base64,${b64(2)}` }), `data:image/png;base64,${b64(2)}`, "an explicit mime overrides the existing header");
});

test("a capture is accepted with its size, or refused with a code the model can act on", () => {
  const ok = acceptCapture({ base64: b64(64), width: 800, height: 600, label: "sheet" });
  assert.deepEqual(ok, { mime: "image/png", base64: b64(64), bytes: 64, width: 800, height: 600, label: "sheet" });
  assert.equal(acceptCapture({ base64: b64(1) }).label, "document", "the default label");

  const empty = capture(() => acceptCapture({ base64: "" }));
  assert.equal(empty.code, "UNSUPPORTED");
  assert.match(empty.message, /the document produced no image data/);

  const huge = capture(() => acceptCapture({ base64: b64(MAX_IMAGE_BYTES + 1024), label: "slide" }));
  assert.equal(huge.code, "TOO_LARGE");
  assert.match(huge.message, /the slide image is \d+ KB, over the 768 KB limit; capture a smaller range or a lower width/);
});

/** The error a call throws, so its code and message can be read. */
function capture(fn) {
  try {
    fn();
  } catch (error) {
    return error;
  }
  throw new Error("nothing was thrown");
}

test("an image reaches the model in a user message, with a caption that says why it is there", () => {
  const message = imageMessage({ label: "sheet", width: 100, height: 50, base64: b64(4) });
  assert.equal(message.role, "user");
  assert.equal(message.content[0].type, "text");
  assert.match(message.content[0].text, /Here is how the sheet looks now \(100×50 px\)/);
  assert.match(message.content[0].text, /Judge the formatting from this image/);
  assert.equal(message.content[1].type, "image_url");
  assert.equal(message.content[1].image_url.url, `data:image/png;base64,${b64(4)}`);
  // The caption can be replaced, and a capture with no size still reads.
  const captioned = imageMessage({ label: "chart", base64: b64(2) }, { caption: "the new chart" });
  assert.equal(captioned.content[0].text, "the new chart");
  const unsized = imageMessage({ label: "slide", base64: b64(2) });
  assert.match(unsized.content[0].text, /\(\?×\? px\)/);
});

test("a model that cannot see is told so, and a model nobody knows is assumed blind", () => {
  assert.equal(canSee({ vision: true }), true);
  assert.equal(canSee({ vision: false }), false);
  assert.equal(canSee(undefined), false, "silently dropping an image is worse than saying so");
  assert.equal(canSee({}), false);
  assert.match(cannotSeeMessage("qwen2.5:7b"), /^qwen2\.5:7b cannot see images/);
  assert.match(cannotSeeMessage(), /^this model cannot see images/);
  assert.match(cannotSeeMessage(), /say that you have not seen it rendered/);
});

test("a capture describes itself in one line", () => {
  assert.equal(describeCapture({ label: "sheet", width: 100, height: 50, bytes: 2048 }), "sheet · 100×50 px · 2 KB");
  assert.equal(describeCapture({ label: "chart", bytes: 100 }), "chart · ?×? px · 0 KB");
});

// ─────────────────────────────────────────────────────── message content

test("the words of a message are its text parts, and never the image data", () => {
  assert.equal(textOf("hello"), "hello");
  assert.equal(textOf([{ type: "text", text: "one" }, { type: "image_url", image_url: { url: "data:…" } }, { type: "text", text: "two" }]), "one\ntwo");
  assert.equal(textOf([{ type: "text" }]), "", "a text part with no text is nothing");
  assert.equal(textOf(null), "");
  assert.equal(textOf({ type: "text", text: "not an array" }), "", "a lone part is not a message body");
  assert.deepEqual(imagesOf([{ type: "image_url", image_url: { url: "u1" } }, { type: "text", text: "x" }, { type: "image_url" }]), ["u1"]);
  assert.deepEqual(imagesOf("a string"), []);
});

test("a capture is told apart from something the user attached, by its caption", () => {
  const fromPane = imageMessage({ label: "sheet", width: 10, height: 10, base64: b64(2) });
  const fromUser = attachmentMessage("look at this", [`data:image/png;base64,${b64(2)}`]);
  assert.equal(isCapture(fromPane), true);
  assert.equal(isCapture(fromUser), false);
  assert.equal(isCapture({ role: "assistant", content: fromPane.content }), false, "only a user message can be a capture");
  assert.equal(isCapture({ role: "user", content: "a string" }), false);

  assert.equal(userText({ role: "user", content: "typed" }), "typed");
  assert.equal(userText(fromUser), "look at this");
  assert.equal(userText(fromPane), null, "the pane's own capture is not something the user typed");
  assert.equal(userText({ role: "assistant", content: "hi" }), null);
  assert.equal(userText({ role: "user", content: 42 }), null);
});

test("a prompt with pictures attached is a multi-part message, and plain text without them", () => {
  assert.deepEqual(attachmentMessage("hello", []), { role: "user", content: "hello" });
  const withImage = attachmentMessage("hello", ["data:image/png;base64,AA=="]);
  assert.deepEqual(withImage, {
    role: "user",
    content: [
      { type: "text", text: "hello" },
      { type: "image_url", image_url: { url: "data:image/png;base64,AA==" } },
    ],
  });
});

test("an attached text file is named, fenced by something it cannot contain, and cut with a note", () => {
  const csv = attachedText("figures.csv", "a,b\n1,2");
  assert.equal(csv, "[Attached file: figures.csv]\n```csv\na,b\n1,2\n```");
  assert.match(attachedText("notes.md", "# title"), /```markdown/);
  assert.match(attachedText("notes.txt", "plain"), /^\[Attached file: notes.txt\]\n```\nplain\n```$/, "an unknown kind gets a plain fence");
  // Windows line endings are normalised.
  assert.equal(attachedText("a.txt", "one\r\ntwo").split("\n")[2], "one");
  // A file that is itself full of backticks gets a longer fence, so it cannot close the block.
  const tricky = attachedText("a.txt", "```js\ncode\n```");
  assert.match(tricky, /````/);
  assert.ok(tricky.includes("```js"), "the file's own fence survives inside");
  // A long file is cut, and the note says how much was left out.
  const long = attachedText("a.txt", "x".repeat(50), 10);
  assert.match(long, /… \(40 more characters not included\)/);
});

test("the pictures a user attached are listed oldest first, and captures are not among them", () => {
  const messages = [
    { role: "user", content: [{ type: "text", text: "first" }, { type: "image_url", image_url: { url: "u1" } }] },
    imageMessage({ label: "sheet", base64: b64(2) }),
    { role: "assistant", content: "ok" },
    { role: "user", content: [{ type: "text", text: "second" }, { type: "image_url", image_url: { url: "u2" } }] },
  ];
  assert.deepEqual(attachedPictures(messages), ["u1", "u2"]);
  assert.deepEqual(attachedPictures([]), []);
  assert.deepEqual(attachedPictures(undefined), []);
});

test("a model names an attachment by number, and the pane supplies the data", () => {
  const messages = [attachmentMessage("look", [`data:image/png;base64,${b64(4)}`])];
  const resolved = resolveAttachment({ attachment: 1 }, messages);
  assert.equal(resolved.base64, b64(4), "the header is stripped: the tool wants the bytes");
  assert.equal(resolveAttachment({ attachment: 1, base64: "already" }, messages).base64, "already", "data already given is left alone");
  assert.deepEqual(resolveAttachment({ range: "A1" }, messages), { range: "A1" }, "no attachment named, nothing to do");
  assert.equal(resolveAttachment({ attachment: null }, messages).attachment, null);
  assert.equal(resolveAttachment({}, messages).attachment, undefined);
  assert.deepEqual(resolveAttachment(undefined, messages), {}, "no arguments at all is no attachment at all");

  const none = capture(() => resolveAttachment({ attachment: 2 }, messages));
  assert.equal(none.code, "INVALID_ARGUMENT");
  assert.match(none.message, /there is no attached picture 2; the user attached 1 \(numbered from 1\)/);

  const empty = capture(() => resolveAttachment({ attachment: 1 }, []));
  assert.match(empty.message, /the user has not attached a picture/);

  const notANumber = capture(() => resolveAttachment({ attachment: "the first one" }, messages));
  assert.equal(notANumber.code, "INVALID_ARGUMENT", "a name that is not a number is not a picture");
});

// ─────────────────────────────────────────────────────────────── snapshots

test("tokens are estimated from characters, and text is clipped with an ellipsis", () => {
  assert.equal(estimateTokens("abcd"), 1);
  assert.equal(estimateTokens(""), 1, "nothing is still at least one token");
  assert.equal(estimateTokens("a".repeat(4000)), 1000);
  assert.equal(clip("short", 10), "short");
  assert.equal(clip("longer than ten", 10), "longer tha…");
  assert.equal(clip(null, 10), "");
});

test("a snapshot is trimmed in a fixed order until it fits, and says which step it stopped at", () => {
  const data = {
    title: "Book",
    outline: Array.from({ length: 60 }, (_, i) => ({ name: `Sheet${i}`, used: "A1:B2" })),
    selection: { sheet: "Sheet1", address: "A1", values: [[1]] },
    tables: [{ name: "T" }],
    charts: [{ name: "C" }],
  };
  const render = (d) => excelSnapshotText(d);

  const roomy = fitToBudget(data, { budgetTokens: 100_000, render });
  assert.equal(roomy.tokens <= 100_000, true);
  assert.equal(roomy.data.trimmed, undefined, "nothing was trimmed");

  const tight = fitToBudget(data, { budgetTokens: 200, render });
  assert.ok(tight.tokens <= 200, "it fits");
  assert.ok(["outline", "selection", "minimal"].includes(tight.data.trimmed), `trimmed by ${tight.data.trimmed}`);
  assert.match(tight.text, /outline trimmed to fit the context budget/);

  // Even when nothing fits, the smallest attempt is returned rather than nothing.
  const impossible = fitToBudget(data, { budgetTokens: 1, render });
  assert.equal(impossible.data.trimmed, "minimal");
  assert.ok(impossible.text.length > 0);
});

test("an Excel snapshot is a map of the workbook: sheets, tables, the selection and two warnings", () => {
  const text = excelSnapshotText({
    title: "Quarterly",
    size: { value: 3, unit: "sheets" },
    outline: [
      { name: "Sheet1", used: "A1:C4", tables: ["Sales"], charts: 2, active: true },
      { name: "Sheet2" },
    ],
    namedRanges: ["Targets"],
    selection: { sheet: "Sheet1", address: "B2", values: [[1]] },
    calculation: "manual",
    locale: { name: "German", group: ".", decimal: "," },
  });
  assert.match(text, /^# Quarterly \(Excel\)/);
  assert.match(text, /Size: 3 sheets/);
  assert.match(text, /Sheets \(2\):/);
  assert.match(text, /- Sheet1 — used A1:C4; tables: Sales; charts: 2  ← active/);
  assert.match(text, /- Sheet2 — used empty/);
  assert.match(text, /Named ranges: Targets/);
  assert.match(text, /Selection: Sheet1!B2 with values/);
  assert.match(text, /Calculation: manual/);
  assert.match(text, /Locale: German/);
  // An empty workbook still renders, with its defaults.
  const empty = excelSnapshotText({});
  assert.match(empty, /^# workbook \(Excel\)/);
  assert.match(empty, /Sheets \(0\):/);
});

test("a Word snapshot is headings and the selection, and a PowerPoint one is slides", () => {
  const word = wordSnapshotText({
    title: "Report",
    size: { value: 12, unit: "paragraphs" },
    selection: { style: "Heading 1", paragraphIndex: 4, text: "the selected sentence" },
    outline: [{ index: 4, text: "Heading", style: "Heading 1" }],
    trimmed: "outline",
  });
  assert.match(word, /^# Report \(Word\)/);
  assert.match(word, /12 paragraphs/);
  assert.match(word, /Selection: style “Heading 1” at ¶4/);
  assert.match(word, /Selected text: the selected sentence/);
  assert.match(word, /- ¶4 “Heading” — Heading 1/);
  assert.match(word, /outline trimmed/);
  assert.match(wordSnapshotText({}), /^# document \(Word\)/);
  assert.match(wordSnapshotText({ selection: { style: "x", paragraphIndex: 1 } }), /Selection: style “x” at ¶1/, "a selection with no text says only where it is");

  const ppt = pptSnapshotText({
    title: "Deck",
    size: { value: 3 },
    outline: [{ index: 0, title: "Intro", shapes: 4 }, { index: 1, title: "Body", shapes: 6 }],
    current: 1,
    large: "This deck is large: ask for a range of slides.",
  });
  assert.match(ppt, /^# Deck \(PowerPoint\)/);
  assert.match(ppt, /- 1\. “Intro” — 4 shapes/, "slides are numbered from one, as a person counts them");
  assert.match(ppt, /Current slide: 2/);
  assert.match(ppt, /slides 1–2 of 3 are listed/);
  assert.match(ppt, /This deck is large/);
  // A trimmed deck says so instead when everything is listed.
  assert.match(pptSnapshotText({ size: { value: 2 }, outline: [{ index: 0, title: "a", shapes: 1 }, { index: 1, title: "b", shapes: 1 }], trimmed: "outline" }), /outline trimmed/);
});

test("a snapshot for any host, including the one that is not a document", () => {
  assert.match(snapshotText("excel", null), /# workbook \(Excel\)/, "null is Office not having answered yet");
  assert.match(snapshotText("word", { title: "T" }), /# T \(Word\)/);
  assert.match(snapshotText("powerpoint", { title: "P" }), /# P \(PowerPoint\)/);
  assert.match(snapshotText("ppt", { title: "P" }), /# P \(PowerPoint\)/);
  assert.equal(snapshotText("unknown", { a: 1 }), '{"a":1}', "anything else is JSON, so nothing is lost");
  assert.equal(snapshotText("unknown", undefined), "{}");
});

// ─────────────────────────────────────────────── the Office.js reference index

test("the index is read once from disk, and the pane's fetch path is exercised too", async () => {
  const { fetchApiIndex, formatMatches, loadApiIndex, searchApi } = await import("../src/core/apiIndex.js");

  // A reset clears the cache, so the next call has to go and get it.
  const fromDisk = await fetchApiIndex(undefined, { reset: true });
  assert.ok(Array.isArray(fromDisk.entries) && fromDisk.entries.length > 10, "the index has entries");
  const cached = await fetchApiIndex();
  assert.equal(cached, fromDisk, "the second call is served from memory");

  // The pane has no filesystem: it reads the file from the add-in's own origin (or from the
  // inlined copy in a direct build), which is the branch a browser takes.
  const fetched = await fetchApiIndex(new URL("https://pages.example/llm-office/references/officejs.json"), {
    reset: true,
    platform: null,
    fetchImpl: async (url) => ({
      ok: true,
      status: 200,
      text: async () => JSON.stringify({ entries: [{ host: "Excel", name: "Range.getImage", signature: "range.getImage()", note: "png" }] }),
    }),
  });
  assert.equal(fetched.entries.length, 1);
  // And a platform whose getBuiltinModule is missing takes the same road.
  const noBuiltins = await fetchApiIndex(undefined, {
    reset: true,
    platform: {},
    fetchImpl: async () => ({ ok: true, status: 200, text: async () => JSON.stringify({ entries: [] }) }),
  });
  assert.deepEqual(noBuiltins.entries, []);

  // loadApiIndex itself is the synchronous, Node-side reader.
  await fetchApiIndex(undefined, { reset: true });
  assert.ok(loadApiIndex().entries.length > 10);

  // Search reads a given index or the loaded one, and an empty query says what to give it.
  assert.match(searchApi("").note, /give an API name/);
  const found = searchApi("getImage", { index: { entries: [{ host: "Excel", name: "Range.getImage", signature: "r.getImage()", note: "png" }] } });
  assert.equal(found.matches.length, 1);

  // A word that appears only in the note still finds the entry, at the lowest score; a host
  // filter keeps another host's entry out; and a query that matches nothing says so.
  const index = {
    entries: [
      { host: "Excel", name: "Range.getImage", signature: "r.getImage()", note: "renders the range as a png", since: "1.7" },
      { host: "Word", name: "Body.getOoxml", signature: "b.getOoxml()", note: "the document as a package", since: "1.1" },
    ],
  };
  assert.deepEqual(searchApi("png", { index }).matches.map((m) => m.name), ["Range.getImage"], "a note word is enough");
  assert.deepEqual(searchApi("getOoxml", { index, host: "Excel" }).matches, [], "the host filter keeps the other host out");
  assert.deepEqual(searchApi("nothing like this", { index }).matches, []);
  assert.match(formatMatches(searchApi("nothing like this", { index })), /^No API matched “nothing like this”\./);

  const formatted = formatMatches(searchApi("getImage", { index }));
  assert.match(formatted, /^Excel · Range\.getImage \(1\.7\)\n  r\.getImage\(\)\n  renders the range as a png$/);
});
