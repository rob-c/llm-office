// A chart for a slide, drawn as a picture.
//
// PowerPoint's JavaScript API has no chart object, so an add-in cannot create the native,
// editable kind. What it can do is draw one here — as SVG text, testable anywhere — and let the
// adapter turn it into a PNG. Two halves: `chartSpec` refuses what a slide cannot show, with a
// message the model can act on, and `chartSvg` draws what it accepted.

import assert from "node:assert/strict";
import test from "node:test";
import { CHART_TYPES, DEFAULT_PALETTE, chartSpec, chartSvg, compact, niceTicks } from "../src/hosts/powerpoint/chart.js";

const spec = (over = {}) => chartSpec({ categories: ["Jan", "Feb", "Mar"], series: [{ name: "Revenue", values: [10, 20, 30] }], ...over });
const throws = (args) => {
  try {
    chartSpec(args);
    return null;
  } catch (err) {
    return err.message;
  }
};

// ─────────────────────────────────────────────────────── compact numbers

const COMPACT = [
  [0, "0"],
  [1, "1"],
  [1.5, "1.5"],
  [999, "999"],
  [1000, "1000"],
  [12345, "12.3k"],
  [1500000, "1.5M"],
  [2500000000, "2.5B"],
  [-1500000, "-1.5M"],
];
for (const [value, shown] of COMPACT) {
  test(`compact(${value}) reads as ${shown}`, () => {
    assert.equal(compact(value), shown);
  });
}

test("a small fraction keeps its significant digits rather than becoming zero", () => {
  assert.equal(compact(0.005), "0.005");
});

test("a whole million loses its pointless decimal", () => {
  assert.equal(compact(2000000), "2M");
});

// ─────────────────────────────────────────────────────── axis ticks

test("ticks are round numbers covering the range", () => {
  assert.deepEqual(niceTicks(0, 10), [0, 2, 4, 6, 8, 10]);
  assert.deepEqual(niceTicks(0, 100), [0, 20, 40, 60, 80, 100]);
});

test("a range that crosses zero keeps zero as a tick", () => {
  const ticks = niceTicks(-5, 5, 4);
  assert.ok(ticks.includes(0));
  assert.equal(ticks[0], -5);
  assert.equal(ticks.at(-1), 5);
});

test("an empty range still gets an axis rather than an infinite loop", () => {
  assert.ok(niceTicks(3, 3).length >= 2);
});

test("the tick count is a hint, and the axis still ends on the top of the range", () => {
  const ticks = niceTicks(0, 1, 10);
  assert.ok(ticks.length >= 10);
  assert.equal(ticks[0], 0);
  assert.equal(ticks.at(-1), 1);
});

// ─────────────────────────────────────────────────────── what a chart must have

test("the four chart types are the four a slide can show", () => {
  assert.deepEqual(CHART_TYPES, ["column", "bar", "line", "pie"]);
});

test("a chart with no type is a column chart", () => {
  assert.equal(spec().type, "column");
});

test("an unknown type is refused with the list of real ones", () => {
  assert.equal(throws({ chart_type: "donut", categories: ["A"], series: [{ values: [1] }] }), "chart_type is one of column, bar, line, pie");
});

test("a chart needs categories, and the refusal says what they are", () => {
  assert.match(throws({ series: [{ values: [1] }] }), /a chart needs categories: the labels along the axis/);
});

test("a chart needs a series, and the refusal gives its shape", () => {
  assert.match(throws({ categories: ["A"] }), /a chart needs at least one series: \{name, values\}/);
});

test("a series shorter than the categories is refused, naming both counts", () => {
  assert.equal(
    throws({ categories: ["A", "B"], series: [{ name: "Sales", values: [1] }] }),
    "series “Sales” has 1 values for 2 categories",
  );
});

test("a value that is not a number is refused rather than drawn as NaN", () => {
  assert.match(throws({ categories: ["A"], series: [{ name: "S", values: ["north"] }] }), /has a value that is not a number/);
});

test("a numeric string is accepted, because a model writes numbers as strings", () => {
  assert.deepEqual(spec({ series: [{ name: "S", values: ["1", "2", "3"] }] }).series[0].values, [1, 2, 3]);
});

test("an unnamed series is named by its position", () => {
  assert.equal(spec({ series: [{ values: [1, 2, 3] }] }).series[0].name, "Series 1");
});

test("categories are stringified, so a date or a number reads as a label", () => {
  assert.deepEqual(spec({ categories: [1, 2, 3] }).categories, ["1", "2", "3"]);
});

// ─────────────────────────────────────────────────────── the pie's own rules

test("a pie chart refuses a second series, and offers the alternative", () => {
  assert.match(
    throws({ chart_type: "pie", categories: ["A"], series: [{ values: [1] }, { values: [2] }] }),
    /a pie chart shows one series; give one, or use a column chart/,
  );
});

test("a pie chart refuses negative values", () => {
  assert.match(throws({ chart_type: "pie", categories: ["A"], series: [{ values: [-1] }] }), /cannot show negative values/);
});

test("a pie chart needs something to divide", () => {
  assert.match(throws({ chart_type: "pie", categories: ["A"], series: [{ values: [0] }] }), /needs at least one value above zero/);
});

// ─────────────────────────────────────────────────────── size limits

test("twenty-four categories is the limit, because a slide is read from a distance", () => {
  const categories = Array.from({ length: 25 }, (_, i) => `c${i}`);
  assert.match(throws({ categories, series: [{ values: categories.map(() => 1) }] }), /24 categories at most/);
  assert.equal(spec({ categories: categories.slice(0, 24), series: [{ values: Array.from({ length: 24 }, () => 1) }] }).categories.length, 24);
});

test("six series is the limit", () => {
  assert.match(
    throws({ categories: ["A"], series: Array.from({ length: 7 }, () => ({ values: [1] })) }),
    /six series at most/,
  );
});

test("a title is optional and kept as given", () => {
  assert.equal(spec({ title: "Q1 revenue" }).title, "Q1 revenue");
  assert.equal(spec().title, "");
});

// ─────────────────────────────────────────────────────── drawing it

test("the drawing is an SVG document with the requested size", () => {
  const svg = chartSvg(spec(), { width: 800, height: 400 });
  assert.match(svg, /^<svg width="800" height="400" viewBox="0 0 800 400">/);
  assert.match(svg, /<\/svg>$/);
});

test("the drawing carries no xmlns, because it is inlined rather than served as a file", () => {
  assert.equal(chartSvg(spec()).includes("xmlns"), false);
});

test("the paper is painted first, so a transparent PNG cannot happen", () => {
  assert.match(chartSvg(spec()), /^<svg[^>]*><rect width="640" height="360" fill="#FFFFFF"\/>/);
});

test("a title is drawn, and escaped, so a title cannot inject markup", () => {
  const svg = chartSvg(spec({ title: "<b>Q1 & Q2</b>" }));
  assert.match(svg, /&lt;b&gt;Q1 &amp; Q2&lt;\/b&gt;/);
  assert.equal(svg.includes("<b>"), false);
});

test("a long title is clipped, because there is no room for it", () => {
  const svg = chartSvg(spec({ title: "t".repeat(200) }));
  assert.ok(svg.includes("…"));
});

test("a single-series chart has no legend, because the bars are the only thing to name", () => {
  const svg = chartSvg(spec());
  assert.equal(svg.includes(">Revenue<"), false);
});

test("a multi-series chart gets a legend, one entry per series", () => {
  const svg = chartSvg(
    chartSpec({ categories: ["A", "B"], series: [{ name: "One", values: [1, 2] }, { name: "Two", values: [2, 1] }] }),
  );
  assert.match(svg, />One</);
  assert.match(svg, />Two</);
});

test("a pie chart's legend is its categories, since each slice is one", () => {
  const svg = chartSvg(chartSpec({ chart_type: "pie", categories: ["Rent", "Pay"], series: [{ values: [60, 40] }] }));
  assert.match(svg, />Rent</);
  assert.match(svg, />Pay</);
});

test("a line chart is a polyline with a dot per value", () => {
  const svg = chartSvg(spec({ chart_type: "line" }));
  assert.match(svg, /<polyline /);
  assert.equal((svg.match(/<circle /g) ?? []).length, 3);
});

test("a column chart draws a rectangle per value", () => {
  assert.equal((chartSvg(spec()).match(/<rect x=/g) ?? []).length, 3);
});

test("a bar chart is the same drawing turned on its side", () => {
  assert.match(chartSvg(spec({ chart_type: "bar" })), /<rect x=/);
});

test("one slice that is the whole pie is a circle, because an arc to itself draws nothing", () => {
  const svg = chartSvg(chartSpec({ chart_type: "pie", categories: ["All"], series: [{ values: [5] }] }));
  assert.match(svg, /<circle [^>]*r="1[0-9][0-9]"/);
});

test("a slice big enough to read shows its share as a percentage", () => {
  const svg = chartSvg(chartSpec({ chart_type: "pie", categories: ["Rent", "Pay"], series: [{ values: [60, 40] }] }));
  assert.match(svg, />60%</);
  assert.match(svg, />40%</);
});

test("a single series with few categories is labelled with its numbers", () => {
  assert.match(chartSvg(spec()), />30</);
});

test("a palette is cycled, so a seventh series still has a colour", () => {
  const categories = ["A"];
  const series = Array.from({ length: 6 }, (_, i) => ({ name: `S${i}`, values: [i + 1] }));
  const svg = chartSvg(chartSpec({ categories, series }), { palette: ["#111111", "#222222"] });
  assert.match(svg, /#111111/);
  assert.match(svg, /#222222/);
});

test("an empty palette falls back to the default, rather than drawing nothing", () => {
  assert.match(chartSvg(spec(), { palette: [] }), new RegExp(DEFAULT_PALETTE[0]));
});

test("the ink and paper colours are the caller's to set", () => {
  const svg = chartSvg(spec(), { ink: "#000000", paper: "#EEEEEE" });
  assert.match(svg, /fill="#EEEEEE"/);
  assert.match(svg, /fill="#000000"/);
});

test("bars start at zero even when every value is large, because a bar that starts elsewhere lies", () => {
  const svg = chartSvg(chartSpec({ categories: ["A", "B"], series: [{ values: [1000, 1010] }] }));
  assert.match(svg, />0</, "zero is on the axis");
});

test("a line chart is not forced to zero, so the shape is visible", () => {
  const svg = chartSvg(chartSpec({ chart_type: "line", categories: ["A", "B"], series: [{ values: [1000, 1010] }] }));
  assert.equal(svg.includes(">0<"), false);
});
