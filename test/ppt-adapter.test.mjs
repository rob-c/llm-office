// The PowerPoint adapter's verbs, driven through a fake deck.
//
// Slides are addressed by index and shapes by name, and neither is stable while a deck is being
// edited — so the adapter's job is to say exactly what it did, in the terms the model used.
// Everything here is a shape of a result or a refusal, since those are what the model reads next.

import assert from "node:assert/strict";
import test from "node:test";
import { CODES } from "../src/core/errors.js";
import { createPptAdapter } from "../src/hosts/powerpoint/index.js";
import { fakePpt } from "../support/fake-hosts.mjs";

const adapter = (options) => {
  const made = fakePpt(options);
  return { pt: createPptAdapter({ PowerPoint: made.PowerPoint }), ...made };
};
const run = (pt, verb, args = {}) => pt.execute({ verb, args });

// ─────────────────────────────────────────────────────── what the deck is

test("the snapshot is a list of slide titles and shape counts, not the slides themselves", async () => {
  const { pt } = adapter();
  const snapshot = await run(pt, "ppt.snapshot");
  assert.equal(snapshot.count, 2);
  assert.equal(snapshot.outline[0].index, 0);
  assert.equal(typeof snapshot.outline[0].shapes, "number");
});

test("the deck's statistics are the two numbers a person asks for", async () => {
  const { pt } = adapter();
  const stats = await run(pt, "ppt.read_document_stats");
  assert.equal(stats.slides, 2);
  assert.equal(stats.shapes, 4);
});

test("one slide reads back with its shapes and their text", async () => {
  const { pt } = adapter();
  const slide = await run(pt, "ppt.read_slide", { slide: 0 });
  assert.equal(slide.index, 0);
  assert.equal(slide.shapes[0].name, "Title 1");
  assert.match(slide.shapes[0].text, /Slide 1/);
});

test("the shapes of a slide can be listed by name alone, which is how they are addressed", async () => {
  const { pt } = adapter();
  assert.deepEqual((await run(pt, "ppt.list_shapes", { slide: 0 })).shapes.map((s) => s.name), ["Title 1", "Content Placeholder 2"]);
});

test("the deck's layouts are listed with the names a slide can be added with", async () => {
  const { pt } = adapter();
  const listed = await run(pt, "ppt.list_layouts");
  assert.ok(listed.layouts.length >= 3);
  assert.ok(listed.layouts.some((l) => l.name === "Title and Content"));
});

test("the theme reports the layouts and colours it could read", async () => {
  const { pt } = adapter();
  const theme = await run(pt, "ppt.read_theme");
  assert.ok(theme.layouts.includes("Title and Content"));
  assert.ok("colours" in theme);
});

test("the slide's geometry gives the canvas and where each shape sits on it", async () => {
  const { pt } = adapter();
  const geometry = await run(pt, "ppt.read_slide_geometry", { slide: 0 });
  assert.deepEqual(geometry.canvas, { width: 960, height: 540 });
  assert.equal(geometry.shapes[0].name, "Title 1");
});

test("searching the deck finds nothing when nothing matches, and says how much it searched", async () => {
  const { pt } = adapter();
  const found = await run(pt, "ppt.find_text", { query: "hello" });
  assert.deepEqual(found.hits, []);
  assert.equal(found.slides, 2);
});

// ─────────────────────────────────────────────────────── edits

test("a new slide reports its index, its layout and its title", async () => {
  const { pt } = adapter();
  const added = await run(pt, "ppt.add_slide", { layout: "Title and Content", title: "A title" });
  assert.equal(added.index, 1);
  assert.equal(added.layout, "Title and Content");
  assert.equal(added.title, "A title");
});

test("a new slide says plainly that its notes were not written, when this build cannot write them", async () => {
  const { pt } = adapter();
  const added = await run(pt, "ppt.add_slide", { layout: "Title and Content", notes: "say this" });
  assert.match(String(added.notes), /not written: this version/);
});

test("deleting a slide reports which one went, counted the way a person counts", async () => {
  const { pt } = adapter();
  assert.deepEqual(await run(pt, "ppt.delete_slide", { slide: 0 }), { index: 0, deleted: 1 });
});

test("setting a shape's text reports the text it replaced and an anchor for a citation", async () => {
  const { pt } = adapter();
  const set = await run(pt, "ppt.set_shape_text", { slide: 0, shape: "Title 1", text: "Hello" });
  assert.equal(set.before, "Slide 1");
  assert.equal(set.anchor, "ppt:0/Title 1");
});

test("setting bullets reports how many bullets there are now", async () => {
  const { pt } = adapter();
  assert.equal((await run(pt, "ppt.set_shape_bullets", { slide: 0, shape: "Title 1", items: ["one", "two"] })).bullets, 2);
});

test("deleting a shape names the shape, not a number nobody can check", async () => {
  const { pt } = adapter();
  assert.deepEqual(await run(pt, "ppt.delete_shape", { slide: 0, shape: "Title 1" }), { slide: 0, deleted: "Title 1" });
});

test("arranging a shape reports its place in the stack before and after", async () => {
  const { pt } = adapter();
  const arranged = await run(pt, "ppt.arrange_shape", { slide: 0, shape: "Title 1", order: "back" });
  assert.equal(arranged.order, "back");
  assert.equal(typeof arranged.before, "number");
});

test("moving a shape reports the box it had and the box it has", async () => {
  const { pt } = adapter();
  const moved = await run(pt, "ppt.move_shape", { slide: 0, shape: "Title 1", left: 100, top: 100 });
  assert.equal(moved.before.left, 40);
  assert.equal(moved.after.left, 100);
});

test("a slide background is a full-bleed shape sent to the back, so nothing is covered", async () => {
  const { pt } = adapter();
  const background = await run(pt, "ppt.set_slide_background", { slide: 0, color: "#1B5E20" });
  assert.deepEqual([background.left, background.top, background.width, background.height], [0, 0, 960, 540]);
});

test("replacing text everywhere reports how many shapes changed", async () => {
  const { pt } = adapter();
  const replaced = await run(pt, "ppt.replace_text_everywhere", { query: "hello", replace: "goodbye" });
  assert.equal(typeof replaced.changed, "number");
});

test("a deck audit is a list of the things a reviewer would notice", async () => {
  const { pt } = adapter();
  const audit = await run(pt, "ppt.deck_audit", {});
  assert.equal(audit.slides_audited, 2, "the whole deck, not one slide");
  for (const key of ["untitled_slides", "dense_slides", "overlaps", "placeholders"]) {
    assert.ok(Array.isArray(audit[key]), key);
  }
});

test("a rehearsal script is built from the notes, not from the slide pictures", async () => {
  const { pt } = adapter();
  const script = await run(pt, "ppt.export_rehearsal_script", {});
  assert.ok(script.total_words >= 0);
  assert.ok(script.words_per_minute > 0);
  assert.ok(Array.isArray(script.script));
});

// ─────────────────────────────────────────────────────── arguments, refused before anything moves

test("a callout card needs a real box, and says the minimums", async () => {
  const { pt } = adapter();
  await assert.rejects(
    () => run(pt, "ppt.add_callout_card", { slide: 0, metric: "12%", label: "x", left: -1, top: 0 }),
    /needs finite left\/top >= 0/,
  );
});

test("aligning needs at least two shape names to align", async () => {
  const { pt } = adapter();
  await assert.rejects(
    () => run(pt, "ppt.align_shapes", { slide: 0, mode: "left", shapes: ["Title 1"] }),
    /needs at least 2 distinct shape names/,
  );
});

test("a card grid needs two to four items, and says so", async () => {
  const { pt } = adapter();
  await assert.rejects(() => run(pt, "ppt.add_card_grid", { slide: 0, items: ["one"] }), /takes 2 to 4 items/);
});

test("a process flow needs two to six steps", async () => {
  const { pt } = adapter();
  await assert.rejects(() => run(pt, "ppt.add_process_flow", { slide: 0, steps: ["one"] }), /takes 2 to 6 steps/);
});

test("an outline colour that is not a colour is refused", async () => {
  const { pt } = adapter();
  await assert.rejects(() => run(pt, "ppt.add_shape", { slide: 0, shape_type: "rectangle", outline: "blue" }), /outline must be a colour like #1B5E20/);
});

test("a font size that is not positive is refused", async () => {
  const { pt } = adapter();
  await assert.rejects(() => run(pt, "ppt.format_table_cell", { slide: 0, row: 0, col: 0, font_size: 0 }), /font_size must be a positive number/);
});

// ─────────────────────────────────────────────────────── what this build cannot do

const UNSUPPORTED = [
  ["ppt.read_notes", { slide: 0 }, /no speaker-notes API/],
  ["ppt.set_notes", { slide: 0, text: "x" }, /no speaker-notes API/],
  ["ppt.capture_slide", { slide: 0 }, /cannot render a slide as an image/],
  ["ppt.duplicate_slide", { index: 0 }, /needs PowerPointApi 1\.8/],
  ["ppt.move_slide", { from: 0, to: 1 }, /requires PowerPointApi 1\.8/],
  ["ppt.apply_layout", { slide: 0, layout: "Blank" }, /needs PowerPointApi 1\.8/],
  ["ppt.get_selection", {}, /requires PowerPointApi 1\.5/],
  ["ppt.hide_slide", { slide: 0 }, /does not expose slide visibility/],
];
for (const [verb, args, pattern] of UNSUPPORTED) {
  test(`${verb} says which PowerPoint version it needs instead of silently doing nothing`, async () => {
    const { pt } = adapter();
    await assert.rejects(() => run(pt, verb, args), (err) => {
      assert.equal(err.code, CODES.UNSUPPORTED);
      assert.match(err.message, pattern);
      return true;
    });
  });
}

test("a verb that does not exist is refused as unsupported, by name", async () => {
  const { pt } = adapter();
  await assert.rejects(() => run(pt, "ppt.teleport", {}), /ppt\.teleport is not implemented for PowerPoint in this build/);
});

// ─────────────────────────────────────────────────────── the door

test("plain slide text quoting OOXML markup is allowed through the external-write fence", async () => {
  const { pt } = adapter();
  const res = await run(pt, "ppt.add_text_box", { slide: 0, text: '<Relationship TargetMode="External"/>' });
  assert.equal(res.slide, 0);
  assert.match(res.text, /TargetMode="External"/);
});

test("every mutating verb moves the version once", async () => {
  const { pt } = adapter();
  const before = pt.version();
  await run(pt, "ppt.delete_slide", { slide: 0 });
  assert.equal(pt.version(), before + 1);
  await run(pt, "ppt.read_document_stats", {});
  assert.equal(pt.version(), before + 1, "a read changes nothing");
});

test("the adapter reports itself as PowerPoint, which is what the prompt and the catalogue key on", async () => {
  const { pt } = adapter();
  const caps = await pt.capabilities();
  assert.equal(pt.kind, "powerpoint");
  assert.equal(caps.kind, "powerpoint");
});
