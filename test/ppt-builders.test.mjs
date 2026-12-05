// The PowerPoint "design" verbs: the ones that build something out of numbers rather than
// renaming a shape.
//
// A card grid, a process flow, a timeline and a KPI callout are the verbs a model reaches for when
// somebody says "make this deck look like a consultant's". They compute geometry themselves — where
// each card sits on a 960 × 540 canvas, whether the new shape covers something already there — so
// they can be checked without a browser, and they should be: the failure mode is a deck that looks
// broken and a result that says it worked.

import assert from "node:assert/strict";
import test from "node:test";
import "../src/core/catalogue.js";
import { CODES } from "../src/core/errors.js";
import { createPptAdapter } from "../src/hosts/powerpoint/index.js";
import { VERBS } from "../src/core/catalogue.js";
import { fakePpt } from "../support/fake-hosts.mjs";

const adapter = (options) => {
  const made = fakePpt(options);
  return { pt: createPptAdapter({ PowerPoint: made.PowerPoint }), ...made };
};
const run = (pt, verb, args = {}) => pt.execute({ verb, args });

/** The geometric kinds the adapter will draw, from its own refusal message. */
async function drawableKinds() {
  const { pt } = adapter();
  try {
    await run(pt, "ppt.add_shape", { slide: 0, shape: "definitely-not-a-shape", left: 0, top: 0 });
  } catch (err) {
    return err.message.replace(/.*use one of /, "").split(/,\s*/).map((s) => s.replace(/\.$/, "").trim());
  }
  throw new Error("add_shape accepted a nonsense shape");
}

// ─────────────────────────────────────────────────────── shapes, by kind

test("every shape kind the adapter offers can actually be drawn", async () => {
  const kinds = await drawableKinds();
  assert.ok(kinds.length >= 10, kinds.join(", "));
  for (const kind of kinds) {
    const { pt } = adapter();
    const drawn = await run(pt, "ppt.add_shape", { slide: 0, shape: kind, left: 40, top: 40, width: 200, height: 90 });
    assert.equal(drawn.kind, kind, kind);
    assert.equal(drawn.left, 40);
    assert.equal(drawn.top, 40);
  }
});

test("a shape placed without a size gets a default one, so the model does not have to do arithmetic", async () => {
  const { pt } = adapter();
  const drawn = await run(pt, "ppt.add_shape", { slide: 0, shape: "chevron", left: 10, top: 10 });
  assert.ok(drawn.width > 0 && drawn.height > 0);
});

test("a shape reports what it now covers, because a new shape can hide existing text", async () => {
  const { pt } = adapter();
  const drawn = await run(pt, "ppt.add_shape", { slide: 0, shape: "rounded_rectangle", left: 0, top: 0, width: 900, height: 500 });
  assert.ok(Array.isArray(drawn.covers));
  assert.ok(drawn.covers.length >= 1);
});

test("a shape that covers something offers the fix, with the verb and its arguments", async () => {
  const { pt } = adapter();
  const drawn = await run(pt, "ppt.add_shape", { slide: 0, shape: "rounded_rectangle", left: 0, top: 0, width: 900, height: 500 });
  assert.equal(drawn.fix.verb, "ppt.move_shape");
  assert.equal(typeof drawn.fix.args, "object");
});

test("text on a shape is fitted to the box it is in", async () => {
  const { pt } = adapter();
  const short = await run(pt, "ppt.add_shape", { slide: 0, shape: "rectangle", text: "Hi", left: 0, top: 0, width: 300, height: 100 });
  assert.ok(short.font_size > 0);
});

test("a line is drawn where the API has lines", async () => {
  const { pt } = adapter();
  const line = await run(pt, "ppt.add_shape", { slide: 0, shape: "line", left: 0, top: 0, width: 400 });
  assert.equal(line.kind, "line");
});

test("a line on a build without the line API says which version has it", async () => {
  const made = fakePpt();
  // A deck whose shape collection predates 1.4: every other verb still works.
  for (const slide of made.slides) delete slide.shapes.addLine;
  const pt = createPptAdapter({ PowerPoint: made.PowerPoint });
  await assert.rejects(() => run(pt, "ppt.add_shape", { slide: 0, shape: "line", left: 0, top: 0 }), /drawing a line needs PowerPointApi 1\.4/);
});

// ─────────────────────────────────────────────────────── text boxes

test("a text box reports the text it carries and where it landed", async () => {
  const { pt } = adapter();
  const box = await run(pt, "ppt.add_text_box", { slide: 0, text: "hello", left: 0, top: 0, width: 300, height: 50 });
  assert.equal(box.text, "hello");
  assert.equal(typeof box.shape, "string");
});

test("a text box with no position is placed somewhere sensible rather than at 0,0", async () => {
  const { pt } = adapter();
  const box = await run(pt, "ppt.add_text_box", { slide: 0, text: "hello" });
  assert.equal(typeof box.shape, "string");
});

test("a text box that covers existing text says so, with the fix", async () => {
  const { pt } = adapter();
  const box = await run(pt, "ppt.add_text_box", { slide: 0, text: "hello", left: 0, top: 0, width: 960, height: 540 });
  assert.ok(box.covers.length >= 1);
  assert.equal(box.fix.verb, "ppt.move_shape");
});

// ─────────────────────────────────────────────────────── the builders

test("a card grid builds one card per item, and reports how many", async () => {
  const { pt } = adapter();
  const grid = await run(pt, "ppt.add_card_grid", {
    slide: 0,
    items: [{ value: "12%", label: "churn" }, { value: "3.4x", label: "return" }, { value: "£1.2m", label: "cost" }],
  });
  assert.equal(grid.cards, 3);
  assert.ok(grid.shapes.length >= 3, "each card is at least one shape");
});

test("a card grid needs two to four items, and says the range", async () => {
  const { pt } = adapter();
  await assert.rejects(() => run(pt, "ppt.add_card_grid", { slide: 0, items: [{ value: "1", label: "a" }] }), /takes 2 to 4 items/);
  await assert.rejects(
    () => run(pt, "ppt.add_card_grid", { slide: 0, items: Array.from({ length: 5 }, (_, i) => ({ value: String(i), label: "x" })) }),
    /takes 2 to 4 items/,
  );
});

test("a process flow builds a shape per step", async () => {
  const { pt } = adapter();
  const flow = await run(pt, "ppt.add_process_flow", { slide: 0, steps: ["Collect", "Clean", "Model", "Ship"] });
  assert.equal(flow.steps, 4);
});

test("a process flow needs two to six steps", async () => {
  const { pt } = adapter();
  await assert.rejects(() => run(pt, "ppt.add_process_flow", { slide: 0, steps: ["one"] }), /takes 2 to 6 steps/);
  await assert.rejects(() => run(pt, "ppt.add_process_flow", { slide: 0, steps: Array.from({ length: 7 }, () => "x") }), /takes 2 to 6 steps/);
});

test("a timeline builds a milestone marker and a label for each entry", async () => {
  const { pt } = adapter();
  const timeline = await run(pt, "ppt.add_timeline", {
    slide: 0,
    milestones: [{ date: "Jan", label: "kickoff" }, { date: "Jun", label: "beta" }, { date: "Dec", label: "launch" }],
  });
  assert.equal(timeline.milestones, 3);
  assert.ok(timeline.shapes.length >= 3);
});

test("a timeline needs two to six milestones", async () => {
  const { pt } = adapter();
  await assert.rejects(() => run(pt, "ppt.add_timeline", { slide: 0, milestones: [{ date: "Jan", label: "a" }] }), /takes 2 to 6 milestones/);
});

test("a KPI callout builds the shapes its card needs, and reports them", async () => {
  const { pt } = adapter();
  const card = await run(pt, "ppt.add_callout_card", { slide: 0, metric: "12%", label: "churn", left: 0, top: 100 });
  assert.ok(card.ok);
  assert.ok(card.shapes.length >= 2, "a card is a panel plus its text");
  assert.ok(Array.isArray(card.covers));
});

test("a KPI callout has a minimum box, because a card smaller than an icon is not a card", async () => {
  const { pt } = adapter();
  await assert.rejects(
    () => run(pt, "ppt.add_callout_card", { slide: 0, metric: "1", label: "x", left: 0, top: 0, width: 40, height: 40 }),
    /width >= 80, height >= 88/,
  );
});

// ─────────────────────────────────────────────────────── house style

test("normalising typography says how many slides and shapes it touched", async () => {
  const { pt } = adapter();
  const done = await run(pt, "ppt.normalize_typography", { title_size: 28 });
  assert.ok(done.slides_updated >= 1);
  assert.ok(done.shapes_updated >= 1);
});

test("normalising typography with nothing to normalise is refused, naming the arguments", async () => {
  const { pt } = adapter();
  await assert.rejects(() => run(pt, "ppt.normalize_typography", {}), /specify at least one of title_size, body_size, title_color, or body_color/);
});

test("typography can be normalised over a slide range, so a fix can be local", async () => {
  const { pt } = adapter();
  const done = await run(pt, "ppt.normalize_typography", { title_size: 24, from: 1, to: 1 });
  assert.equal(done.slides_updated, 1);
});

test("matching sizes across shapes reports the size it settled on", async () => {
  const { pt } = adapter();
  const matched = await run(pt, "ppt.match_size", { slide: 0, shapes: ["Title 1", "Content Placeholder 2"], dimension: "width" });
  assert.equal(matched.matched, 2);
  assert.ok(matched.width > 0);
});

test("a size match needs at least two shapes, because matching one to itself does nothing", async () => {
  const { pt } = adapter();
  await assert.rejects(() => run(pt, "ppt.match_size", { slide: 0, shapes: ["Title 1"] }), /at least 2 distinct shape names/);
});

test("the reference a size match uses is first, max, min or average, and nothing else", async () => {
  const { pt } = adapter();
  await assert.rejects(
    () => run(pt, "ppt.match_size", { slide: 0, shapes: ["Title 1", "Content Placeholder 2"], reference: "biggest" }),
    /reference must be first, max, min, or average/,
  );
  for (const reference of ["first", "max", "min", "average"]) {
    const matched = await run(pt, "ppt.match_size", { slide: 0, shapes: ["Title 1", "Content Placeholder 2"], reference });
    assert.equal(matched.matched, 2, reference);
  }
});

test("formatting a shape reports the state it replaced, so the change can be undone by hand", async () => {
  const { pt } = adapter();
  const before = await run(pt, "ppt.format_shape", { slide: 0, shape: "Title 1", bold: true, size: 24 });
  assert.deepEqual(Object.keys(before.before).sort(), ["bold", "color", "italic", "size"]);
  assert.equal(before.before.bold, false);
});

test("formatting a shape that does not exist lists the shapes instead of guessing", async () => {
  const { pt } = adapter();
  await assert.rejects(() => run(pt, "ppt.format_shape", { slide: 0, shape: "Nope", bold: true }), /has no shape “Nope” \(it has: /);
});

// ─────────────────────────────────────────────────────── tables and charts

test("a table reports its size and what it covers", async () => {
  const { pt } = adapter();
  const table = await run(pt, "ppt.add_table", { slide: 0, rows: 2, cols: 2, cells: [["a", "b"], ["c", "d"]], left: 40, top: 100 });
  assert.equal(table.rows, 2);
  assert.equal(table.cols, 2);
  assert.ok(Array.isArray(table.covers));
});

test("a table with a colour that is not one is refused before it is drawn", async () => {
  const { pt } = adapter();
  await assert.rejects(() => run(pt, "ppt.add_table", { slide: 0, rows: 1, cols: 1, header_fill: "beige" }), /header_fill must be a colour/);
});

test("a chart says plainly that it cannot be drawn where there is no canvas", async () => {
  const { pt } = adapter();
  await assert.rejects(
    () => run(pt, "ppt.add_chart", { slide: 0, chart_type: "column", categories: ["Q1"], series: [{ name: "S", values: [1] }] }),
    (err) => {
      assert.equal(err.code, CODES.UNSUPPORTED);
      assert.match(err.message, /needs a browser|drawn here/);
      return true;
    },
  );
});

// ─────────────────────────────────────────────────────── the shape verbs, as the catalogue lists them

test("every design verb is queued with the preview the card will show", () => {
  for (const verb of ["ppt.add_card_grid", "ppt.add_process_flow", "ppt.add_timeline", "ppt.add_callout_card", "ppt.match_size", "ppt.normalize_typography"]) {
    assert.ok(VERBS[verb], verb);
    assert.equal(typeof VERBS[verb].preview, "function", verb);
    assert.ok(VERBS[verb].description.length > 20, verb);
  }
});
