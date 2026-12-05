// Letting the model look at the document — and the rules that stop an image becoming a
// megabyte of base64 counted as prose.
//
// A capture is produced by Office.js in the pane and passed as a data URL; it never
// touches the network except inside the chat request to the configured server. What this
// file pins is the size limit and its refusal, the wire shapes, and the ambiguous case:
// a user-role message with an image is either something the pane showed the model or
// something the user attached, and the two must not be confused.

import assert from "node:assert/strict";
import test from "node:test";
import {
  MAX_ATTACHED_TEXT,
  MAX_IMAGE_BYTES,
  acceptCapture,
  attachedPictures,
  attachedText,
  attachmentMessage,
  byteLength,
  canSee,
  cannotSeeMessage,
  dataUrl,
  describeCapture,
  imageMessage,
  imagesOf,
  isCapture,
  resolveAttachment,
  textOf,
  userText,
} from "../src/core/vision.js";

const SMALL = "A".repeat(4000); // 3 000 bytes of image, well under the limit

// ─────────────────────────────────────────────────────── sizes

test("byteLength counts unpadded base64 correctly", () => {
  assert.equal(byteLength("AAAA"), 3);
  assert.equal(byteLength("AAA="), 2);
  assert.equal(byteLength("AA=="), 1);
});

test("byteLength ignores a data-URL prefix", () => {
  assert.equal(byteLength(`data:image/png;base64,AAAA`), 3);
  assert.equal(byteLength(""), 0);
  assert.equal(byteLength(null), 0);
});

test("dataUrl rebuilds the prefix with the image's own mime type", () => {
  assert.equal(dataUrl({ base64: "AAAA" }), "data:image/png;base64,AAAA");
  assert.equal(dataUrl({ mime: "image/jpeg", base64: "AAAA" }), "data:image/jpeg;base64,AAAA");
});

test("dataUrl does not double up a prefix it was already given", () => {
  assert.equal(dataUrl({ base64: "data:image/png;base64,AAAA" }), "data:image/png;base64,AAAA");
});

// ─────────────────────────────────────────────────────── accepting a capture

test("a capture comes back in the wire shape, with its byte count", () => {
  const capture = acceptCapture({ base64: SMALL, width: 800, height: 600, label: "range" });
  assert.equal(capture.mime, "image/png");
  assert.equal(capture.bytes, 3000);
  assert.equal(capture.width, 800);
  assert.equal(capture.label, "range");
});

test("a capture's prefix is stripped, so the wire carries the data once", () => {
  const capture = acceptCapture({ base64: `data:image/png;base64,${SMALL}` });
  assert.equal(capture.base64, SMALL);
});

test("a capture with no image data is refused with a code the tool result carries", () => {
  try {
    acceptCapture({ label: "slide" });
    assert.fail("should have thrown");
  } catch (err) {
    assert.equal(err.code, "UNSUPPORTED");
    assert.match(err.message, /the slide produced no image data/);
  }
});

test("an image over the limit is refused, and the refusal says what to do", () => {
  const huge = "A".repeat(Math.ceil((MAX_IMAGE_BYTES * 4) / 3) + 4000);
  try {
    acceptCapture({ base64: huge });
    assert.fail("should have thrown");
  } catch (err) {
    assert.equal(err.code, "TOO_LARGE");
    assert.match(err.message, /over the 768 KB limit/);
    assert.match(err.message, /capture a smaller range or a lower width/);
  }
});

test("an image exactly at the limit is accepted", () => {
  const exact = "A".repeat((MAX_IMAGE_BYTES * 4) / 3);
  assert.equal(acceptCapture({ base64: exact }).bytes, MAX_IMAGE_BYTES);
});

// ─────────────────────────────────────────────────────── the message that carries it

test("a capture becomes a user message with a text part and an image part", () => {
  const message = imageMessage(acceptCapture({ base64: SMALL, width: 10, height: 20 }));
  assert.equal(message.role, "user");
  assert.equal(message.content[0].type, "text");
  assert.equal(message.content[1].type, "image_url");
  assert.match(message.content[1].image_url.url, /^data:image\/png;base64,/);
});

test("the caption tells the model to judge from the image, not from hope", () => {
  const message = imageMessage(acceptCapture({ base64: SMALL }));
  assert.match(textOf(message.content), /Judge the formatting from this image rather than assuming the change worked/);
});

test("a caption the caller supplies replaces the default one", () => {
  const message = imageMessage(acceptCapture({ base64: SMALL }), { caption: "Here is the header." });
  assert.equal(message.content[0].text, "Here is the header.");
});

test("canSee answers no for an unknown model, so an image is never silently dropped", () => {
  assert.equal(canSee(null), false);
  assert.equal(canSee(undefined), false);
  assert.equal(canSee({}), false);
  assert.equal(canSee({ vision: true }), true);
});

test("the refusal for a blind model says what to do instead", () => {
  const message = cannotSeeMessage("llama-local");
  assert.match(message, /^llama-local cannot see images/);
  assert.match(message, /say that you have not seen it rendered/);
});

test("a capture describes itself in one line, for the transcript", () => {
  const capture = acceptCapture({ base64: SMALL, width: 640, height: 480, label: "chart" });
  assert.equal(describeCapture(capture), "chart · 640×480 px · 3 KB");
});

test("a capture with unknown dimensions says so rather than inventing them", () => {
  assert.match(describeCapture(acceptCapture({ base64: SMALL })), /\?×\? px/);
});

// ─────────────────────────────────────────────────────── message content

test("textOf reads a plain string unchanged", () => {
  assert.equal(textOf("hello"), "hello");
});

test("textOf reads only the text parts of a mixed message", () => {
  assert.equal(textOf([{ type: "text", text: "a" }, { type: "image_url", image_url: { url: "u" } }]), "a");
});

test("textOf never produces [object Object] or a megabyte of base64", () => {
  assert.equal(textOf({ not: "a part" }), "");
  assert.equal(textOf([{ type: "image_url", image_url: { url: "A".repeat(5000) } }]), "");
});

test("imagesOf collects the data URLs and drops anything else", () => {
  const content = [
    { type: "text", text: "x" },
    { type: "image_url", image_url: { url: "data:a" } },
    { type: "image_url", image_url: {} },
  ];
  assert.deepEqual(imagesOf(content), ["data:a"]);
  assert.deepEqual(imagesOf("not an array"), []);
});

test("a pane capture and a user attachment are told apart by the caption", () => {
  const capture = imageMessage(acceptCapture({ base64: SMALL }));
  const attached = attachmentMessage("what is this?", ["data:image/png;base64,AAAA"]);
  assert.equal(isCapture(capture), true);
  assert.equal(isCapture(attached), false);
});

test("userText is what the user typed, and null for a pane capture", () => {
  assert.equal(userText({ role: "user", content: "hello" }), "hello");
  assert.equal(userText({ role: "assistant", content: "hello" }), null);
  assert.equal(userText(imageMessage(acceptCapture({ base64: SMALL }))), null);
});

test("an attachment message is plain text when there are no pictures", () => {
  assert.deepEqual(attachmentMessage("hello", []), { role: "user", content: "hello" });
});

test("an attachment message carries each picture beside the text", () => {
  const message = attachmentMessage("what is this?", ["data:image/png;base64,AA"]);
  assert.equal(message.content.length, 2);
  assert.equal(message.content[1].image_url.url, "data:image/png;base64,AA");
});

// ─────────────────────────────────────────────────────── attached text files

test("an attached file is named and fenced as code", () => {
  const text = attachedText("notes.csv", "a,b");
  assert.match(text, /^\[Attached file: notes\.csv\]\n```csv\n/);
  assert.match(text, /\n```$/);
});

test("a markdown file is fenced as markdown, and anything else with no language", () => {
  assert.match(attachedText("readme.md", "# hi"), /```markdown/);
  assert.match(attachedText("data.txt", "x"), /```\n/);
});

test("the fence is longer than any run of backticks in the file", () => {
  const text = attachedText("fence.md", "````\ncode\n````");
  assert.match(text, /`````markdown/);
});

test("a file longer than the limit is cut, and says how much is missing", () => {
  const body = "x".repeat(MAX_ATTACHED_TEXT + 50);
  const text = attachedText("big.txt", body);
  assert.match(text, /\(50 more characters not included\)/);
});

test("carriage returns are normalised, so a Windows file does not corrupt the fence", () => {
  assert.ok(!attachedText("w.txt", "a\r\nb").includes("\r"));
});

test("the pictures the user attached are collected oldest first, captures excluded", () => {
  const messages = [
    attachmentMessage("one", ["data:one"]),
    imageMessage(acceptCapture({ base64: SMALL })),
    attachmentMessage("two", ["data:two"]),
  ];
  assert.deepEqual(attachedPictures(messages), ["data:one", "data:two"]);
});

// ─────────────────────────────────────────────────────── naming an attachment

test("a model names a picture by number, and the pane supplies the data", () => {
  const messages = [attachmentMessage("one", ["data:image/png;base64,ZZ"])];
  assert.deepEqual(resolveAttachment({ attachment: 1 }, messages), {
    attachment: 1,
    base64: "ZZ",
  });
});

test("arguments that already carry data are left alone", () => {
  assert.deepEqual(resolveAttachment({ base64: "abc" }, []), { base64: "abc" });
});

test("arguments that name no attachment are left alone", () => {
  assert.deepEqual(resolveAttachment({ query: "x" }, []), { query: "x" });
});

test("a number the user never attached is refused, saying how many there were", () => {
  const messages = [attachmentMessage("one", ["data:image/png;base64,ZZ"])];
  try {
    resolveAttachment({ attachment: 5 }, messages);
    assert.fail("should have thrown");
  } catch (err) {
    assert.equal(err.code, "INVALID_ARGUMENT");
    assert.match(err.message, /the user attached 1 \(numbered from 1\)/);
  }
});

test("no attachments at all is its own sentence, because the repair is different", () => {
  try {
    resolveAttachment({ attachment: 1 }, []);
    assert.fail("should have thrown");
  } catch (err) {
    assert.match(err.message, /ask them to attach one/);
  }
});
