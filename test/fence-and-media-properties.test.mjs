// The write-path fence and the image limits, under generated input.
//
// Two rules that must hold for anything a model sends: a write is refused *exactly* when its
// arguments contain something that would make Office fetch from somewhere else — no more (a legal
// memo is not a data feed) and no less (a formula is an argument like any other) — and an image is
// refused exactly when it is over the size the model server will accept.

import assert from "node:assert/strict";
import test from "node:test";
import { externalReferencesIn, externalReferenceIn, refusalFor } from "../src/core/external.js";
import { MAX_IMAGE_BYTES, acceptCapture, byteLength, dataUrl, imagesOf } from "../src/core/vision.js";

/** mulberry32: the same sequence every run. */
function seeded(seed) {
  let state = seed >>> 0;
  return () => {
    state = (state + 0x6d2b79f5) >>> 0;
    let t = state;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}
const random = seeded(0xfe4ce);
const pick = (list) => list[Math.floor(random() * list.length)];
const between = (lo, hi) => lo + Math.floor(random() * (hi - lo + 1));
const repeat = (n, make) => Array.from({ length: n }, (_, i) => make(i));

const HOSTS = ["excel", "word", "powerpoint", "outlook"];

// ─────────────────────────────────────────────────────── the fence

const DANGEROUS = [
  ['=WEBSERVICE("https://api.example/x")', "excel"],
  ['=IMAGE("https://example.com/a.png")', "excel"],
  ['=RTD("prog.id",,"topic")', "excel"],
  ["=[Book2.xlsx]Sheet1!A1", "excel"],
  ["file:///tmp/secrets.csv", "excel"],
  ["\\\\server\\share\\book.xlsx", "excel"],
  ['{INCLUDETEXT "C:\\\\a.docx"}', "word"],
  ['{INCLUDEPICTURE "https://x/a.png"}', "word"],
  ["{DDE excel|sheet!a1}", "word"],
  ['<Relationship TargetMode="External" Id="r1"/>', "word"],
  ['<img src="https://tracker.example/pixel.png">', "outlook"],
];
const HARMLESS = [
  "Revenue grew 12% in the north",
  "=SUM(B2:B9)/$C$1",
  "[[1,2],[3,4]]",
  "<w:p><w:r><w:t>hello</w:t></w:r></w:p>",
  "Q1 Sales",
  '=IFERROR(A1/B1,"n/a")',
  "<p>Dear Ann, see the attached figures.</p>",
  '<img src="cid:image001.png">',
  "a\tb\n1\t2",
];

for (const [index, [text, host]] of DANGEROUS.entries()) {
  test(`fence #${index + 1}: ${host} refuses ${JSON.stringify(text.slice(0, 34))}`, () => {
    const hit = externalReferenceIn(text, host);
    assert.ok(hit, "no rule matched");
    assert.equal(typeof hit.what, "string");
    assert.ok(hit.what.length > 10, hit.what);
  });
}

for (const [index, text] of HARMLESS.entries()) {
  test(`fence plain #${index + 1}: ${JSON.stringify(text.slice(0, 34))} is not refused in any app`, () => {
    for (const host of HOSTS) assert.equal(externalReferenceIn(text, host), null, `${host} refused it`);
  });
}

/** An argument tree with random nesting, half of the leaves dangerous. */
function argTree() {
  const leaf = () => (random() < 0.4 ? pick(DANGEROUS)[0] : pick(HARMLESS));
  const shape = pick(["flat", "nested", "list"]);
  if (shape === "flat") return { values: [[leaf(), leaf()]], note: leaf() };
  if (shape === "nested") return { chart: { title: leaf(), series: [{ name: leaf() }] } };
  return { rows: [{ text: leaf() }, { text: leaf() }], header: leaf() };
}

const TREES = repeat(30, () => argTree());

for (const [index, args] of TREES.entries()) {
  test(`fence tree #${index + 1}: the refusal exists exactly when a hit does`, () => {
    for (const host of HOSTS) {
      const verb = host === "word" ? "word.insert_ooxml" : `${host}.write`;
      const hits = externalReferencesIn(args, { host, verb });
      const message = refusalFor({ host, verb, args });
      assert.equal(Boolean(message), hits.length > 0, `${hits.length} hits but the message was ${message ? "present" : "absent"}`);
      if (message) {
        assert.match(message, /will not be asked to fetch anything from outside this file/);
        assert.ok(message.length > 100, "a refusal should say what to do instead");
      }
    }
  });
}

for (const [index, args] of TREES.entries()) {
  test(`fence tree #${index + 1}: every hit names where in the arguments it was found`, () => {
    for (const hit of externalReferencesIn(args, { host: "excel" })) {
      assert.match(hit.path, /^args(\.|\[)/, hit.path);
      assert.equal(typeof hit.value, "string");
      assert.ok(hit.id, "a hit names its rule");
    }
  });
}

test("the same markup is a link in an email draft and a fetched part in a document", () => {
  const markup = '<a href="https://example.com/report">the report</a>';
  // Outlook may carry it: a hyperlink in a draft is only followed when somebody clicks it.
  assert.equal(externalReferenceIn(markup, "outlook"), null);
  // Excel, Word and PowerPoint read it as an OOXML part that points somewhere else, which is what
  // the fence exists to stop.
  for (const host of ["excel", "word", "powerpoint"]) assert.equal(externalReferenceIn(markup, host)?.id, "ooxml-remote-target", host);
});

test("a hyperlink written by the hyperlink verb is not an OOXML part and passes the fence", () => {
  // The verb takes a url argument of its own; the fence must not refuse the address itself.
  for (const host of HOSTS) assert.equal(externalReferenceIn("https://example.com/report", host), null, host);
});

test("a string argument is scanned wherever it sits, including three levels down", () => {
  const deep = { a: { b: { c: ['=WEBSERVICE("https://x")'] } } };
  const hits = externalReferencesIn(deep, { host: "excel" });
  assert.equal(hits.length, 1);
  assert.equal(hits[0].path, "args.a.b.c[0]");
});

// ─────────────────────────────────────────────────────── the image limits

/** Random unpadded base64 of a given byte length. */
function base64Of(bytes) {
  const raw = Buffer.alloc(bytes, 0x41);
  return raw.toString("base64");
}

const SIZES = repeat(20, () => between(0, 600));
for (const [index, bytes] of SIZES.entries()) {
  test(`image size #${index + 1}: byteLength agrees with a real base64 decoder (${bytes} bytes)`, () => {
    const encoded = base64Of(bytes);
    assert.equal(byteLength(encoded), bytes);
    assert.equal(byteLength(`data:image/png;base64,${encoded}`), bytes);
  });
}

for (const [index, bytes] of SIZES.slice(0, 10).entries()) {
  test(`image capture #${index + 1}: a ${bytes}-byte image is accepted and round-trips`, () => {
    const capture = acceptCapture({ base64: base64Of(bytes), width: 10, height: 10 });
    assert.equal(capture.bytes, bytes);
    assert.equal(capture.width, 10);
    assert.equal(dataUrl(capture).startsWith("data:image/png;base64,"), true);
    assert.deepEqual(imagesOf([{ type: "image_url", image_url: { url: dataUrl(capture) } }]).length, 1);
  });
}

test("an image exactly at the limit is accepted and one byte over is refused", () => {
  const atLimit = base64Of(MAX_IMAGE_BYTES);
  assert.equal(acceptCapture({ base64: atLimit }).bytes, MAX_IMAGE_BYTES);
  try {
    acceptCapture({ base64: base64Of(MAX_IMAGE_BYTES + 1) });
    assert.fail("should have been refused");
  } catch (err) {
    assert.equal(err.code, "TOO_LARGE");
    assert.match(err.message, /over the 768 KB limit/);
  }
});

test("a capture with no data at all is refused with the code a tool result carries", () => {
  for (const empty of [undefined, null, ""]) {
    try {
      acceptCapture({ base64: empty });
      assert.fail("should have been refused");
    } catch (err) {
      assert.equal(err.code, "UNSUPPORTED");
    }
  }
});

test("a data URL's mime type survives every shape a capture may arrive in", () => {
  for (const mime of ["image/png", "image/jpeg", "image/webp"]) {
    assert.equal(dataUrl({ mime, base64: "AAAA" }), `data:${mime};base64,AAAA`);
    assert.equal(dataUrl({ mime, base64: `data:${mime};base64,AAAA` }), `data:${mime};base64,AAAA`);
  }
});

test("imagesOf ignores everything that is not an image part", () => {
  const content = [
    { type: "text", text: "a" },
    { type: "image_url", image_url: { url: "data:a" } },
    { type: "image_url" },
    { type: "input_audio", input_audio: { data: "x" } },
    null,
  ];
  assert.deepEqual(imagesOf(content), ["data:a"]);
  assert.deepEqual(imagesOf("not an array"), []);
});
