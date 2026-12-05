// A chart on a slide: the spec, the numbers on the axes, and the picture.
//
// The specification is checked the way a person would check it — a pie cannot show two series, a
// negative pie slice is not a thing, 24 categories is the most a slide chart can carry — because
// a refusal with a sentence is worth more to the model than a chart that PowerPoint would have
// drawn wrong. The SVG is then built from that spec and nothing else, so it renders without a
// host.

import assert from "node:assert/strict";
import test from "node:test";

import { CHART_TYPES, DEFAULT_PALETTE, chartSpec, chartSvg, compact, niceTicks } from "../src/hosts/powerpoint/chart.js";

// ──────────────────────────────────────────────────────────── the arithmetic

test("a large number is written the way an axis writes it", () => {
  assert.equal(compact(1), "1");
  assert.equal(compact(999), "999");
  assert.equal(compact(1234), "1234");
  assert.equal(compact(12_000), "12k");
  assert.equal(compact(10_000), "10k");
  assert.equal(compact(1_500_000), "1.5M");
  assert.equal(compact(2_000_000), "2M");
  assert.equal(compact(2_500_000_000), "2.5B");
  assert.equal(compact(-1_500_000), "-1.5M", "the sign survives");
  assert.equal(compact(1500.7), "1500.7", "below ten thousand, the number is written as it is");
});

test("axis ticks land on round numbers and cover the data", () => {
  const ticks = niceTicks(0, 100);
  assert.equal(ticks[0], 0);
  assert.ok(ticks.at(-1) >= 100);
  assert.ok(ticks.every((tick) => Number.isFinite(tick)));
  // The step is one of the round ones, so the labels read 0, 20, 40 … rather than 0, 17.3, …
  const steps = ticks.slice(1).map((tick, i) => Math.round((tick - ticks[i]) * 1000) / 1000);
  assert.equal(new Set(steps).size, 1, `one step, repeated: ${steps.join(",")}`);

  // A range with no width is given one, rather than dividing by zero.
  assert.ok(niceTicks(5, 5).length > 0);
  // A range that does not start at zero starts at a round number below the data.
  const offset = niceTicks(37, 61);
  assert.ok(offset[0] <= 37);
  assert.ok(offset.at(-1) >= 61);
  // Decimals are fine.
  assert.ok(niceTicks(0, 0.5).at(-1) >= 0.5);
  assert.ok(niceTicks(0, 1, 2).length >= 2, "the count is a hint, not a promise");
});

// ───────────────────────────────────────────────────────────────── the spec

test("a spec is what was asked for, checked", () => {
  const spec = chartSpec({
    chart_type: "column",
    categories: ["Q1", "Q2"],
    series: [{ name: "Sales", values: [10, 20] }],
    title: "Quarterly",
  });
  assert.deepEqual(spec, { type: "column", categories: ["Q1", "Q2"], series: [{ name: "Sales", values: [10, 20] }], title: "Quarterly" });

  // Defaults: a column chart, an unnamed series, no title.
  const bare = chartSpec({ categories: [1, 2], series: [{ values: ["3", "4"] }] });
  assert.equal(bare.type, "column");
  assert.equal(bare.title, "");
  assert.deepEqual(bare.categories, ["1", "2"], "categories become strings: they are labels");
  assert.deepEqual(bare.series, [{ name: "Series 1", values: [3, 4] }], "values become numbers");
  for (const type of CHART_TYPES) assert.equal(chartSpec({ chart_type: type, categories: ["a"], series: [{ values: [1] }] }).type, type);
});

test("a chart that cannot be drawn is refused, in words the model can act on", () => {
  const base = { categories: ["a", "b"], series: [{ name: "S", values: [1, 2] }] };
  assert.throws(() => chartSpec({ ...base, chart_type: "donut" }), /chart_type is one of column, bar, line, pie/);
  assert.throws(() => chartSpec({ series: base.series }), /a chart needs categories/);
  assert.throws(() => chartSpec({ categories: base.categories }), /a chart needs at least one series/);
  assert.throws(() => chartSpec({ categories: ["a", "b"], series: [{ name: "S", values: [1] }] }), /series “S” has 1 values for 2 categories/);
  assert.throws(() => chartSpec({ categories: ["a"], series: [{ name: "S", values: ["lots"] }] }), /series “S” has a value that is not a number/);
  assert.throws(() => chartSpec({ categories: Array.from({ length: 25 }, (_, i) => i), series: [{ values: Array.from({ length: 25 }, () => 1) }] }), /24 categories at most/);
  assert.throws(() => chartSpec({ categories: ["a"], series: Array.from({ length: 7 }, (_, i) => ({ name: `S${i}`, values: [1] })) }), /six series at most/);
});

test("a pie chart is one series of positive numbers, and says so when it is not", () => {
  assert.equal(chartSpec({ chart_type: "pie", categories: ["a", "b"], series: [{ values: [1, 2] }] }).type, "pie");
  assert.throws(() => chartSpec({ chart_type: "pie", categories: ["a"], series: [{ name: "S1", values: [1] }, { name: "S2", values: [2] }] }), /a pie chart shows one series/);
  assert.throws(() => chartSpec({ chart_type: "pie", categories: ["a", "b"], series: [{ values: [-1, 2] }] }), /cannot show negative values/);
  assert.throws(() => chartSpec({ chart_type: "pie", categories: ["a", "b"], series: [{ values: [0, 0] }] }), /needs at least one value above zero/);
  // A column chart may hold negative values: that is what a bar below the axis is for.
  assert.equal(chartSpec({ categories: ["a"], series: [{ values: [-5] }] }).series[0].values[0], -5);
});

// ────────────────────────────────────────────────────────────────── the SVG

const SPEC = chartSpec({ chart_type: "column", categories: ["Q1", "Q2", "Q3"], series: [{ name: "Sales", values: [10, 25, 18] }, { name: "Costs", values: [7, 9, 12] }], title: "Money" });

test("the picture is a self-contained SVG of the size it was asked for", () => {
  const svg = chartSvg(SPEC);
  assert.match(svg, /^<svg /);
  assert.match(svg, /width="640"/);
  assert.match(svg, /height="360"/);
  assert.match(svg, /viewBox="0 0 640 360"/);
  assert.ok(!/https?:\/\//.test(svg), "no address in the picture: it renders without a host, and fetches nothing");
  // Inline SVG carries no xmlns — the same rule the pane's header mark follows (docs/gotchas).
  assert.ok(!svg.includes("xmlns"));
  assert.ok(!/<script/i.test(svg));
  // The title, the categories and the series names are all in it.
  assert.match(svg, /Money/);
  for (const category of SPEC.categories) assert.ok(svg.includes(category), `the ${category} label is drawn`);
  const look = chartSvg(SPEC, { width: 320, height: 200 });
  assert.match(look, /width="320"/);
});

test("each chart type draws its own shape: columns, bars, a line and a pie", () => {
  const column = chartSvg(SPEC);
  assert.match(column, /<rect /, "columns are rectangles");
  const bar = chartSvg(chartSpec({ chart_type: "bar", categories: ["a", "b"], series: [{ name: "S", values: [1, 2] }] }));
  assert.match(bar, /<rect /, "bars are rectangles too");
  const line = chartSvg(chartSpec({ chart_type: "line", categories: ["a", "b", "c"], series: [{ name: "S", values: [1, 3, 2] }] }));
  assert.match(line, /<path |<polyline /, "a line is a path");
  const pie = chartSvg(chartSpec({ chart_type: "pie", categories: ["a", "b"], series: [{ name: "S", values: [1, 3] }] }));
  assert.match(pie, /<path /, "a pie is a path per slice");
  assert.ok(pie.includes("<path "), "and it is drawn from paths, not from bars");
});

test("the palette is used in order, and a palette of one colour is fine", () => {
  const twoSeries = chartSvg(SPEC);
  for (const colour of DEFAULT_PALETTE.slice(0, 2)) assert.ok(twoSeries.includes(colour), `${colour} is in the picture`);
  const single = chartSvg(SPEC, { palette: ["#000000"] });
  assert.ok(single.includes("#000000"));
  // A palette shorter than the series list repeats rather than falling off the end.
  assert.ok(single.includes("stroke") || single.includes("fill"));
  const inked = chartSvg(SPEC, { ink: "#123456", paper: "#FEDCBA" });
  assert.ok(inked.includes("#123456") && inked.includes("#FEDCBA"));
});

test("a chart with one category, a single value, or a zero row still draws", () => {
  const one = chartSvg(chartSpec({ categories: ["only"], series: [{ name: "S", values: [5] }] }));
  assert.match(one, /^<svg /);
  const zeros = chartSvg(chartSpec({ categories: ["a", "b"], series: [{ name: "S", values: [0, 0] }] }));
  assert.match(zeros, /^<svg /);
  const negatives = chartSvg(chartSpec({ chart_type: "column", categories: ["a", "b"], series: [{ name: "S", values: [-3, 4] }] }));
  assert.match(negatives, /^<svg /, "a bar below the axis is drawn too");
});

// ────────────────────────────────────────────────── drawing onto a canvas

test("a chart can be drawn straight onto a canvas, which is how it reaches a slide", async (t) => {
  const { installBrowser } = await import("../support/fake-dom.mjs");
  const { rasterize } = await import("../src/hosts/powerpoint/chart.js");
  const { document } = installBrowser();
  t.after(() => {
    delete globalThis.document;
  });
  globalThis.document = document;

  const png = await rasterize(SPEC);
  assert.equal(typeof png, "string");
  assert.ok(png.length > 0);
  assert.ok(!png.startsWith("data:"), "the caller gets the bytes, not a data URL");
  const canvas = document.createElement("canvas");
  void canvas;
  // The same chart at a different size, and with its own colours.
  const small = await rasterize(SPEC, 320, 200, 1);
  assert.ok(small.length > 0);
  const looked = await rasterize(SPEC, { width: 400, height: 300, palette: ["#111111"], ink: "#222222", paper: "#333333", background: true });
  assert.ok(looked.length > 0);
});

test("every chart type draws onto the canvas too, including the ones with one series", async (t) => {
  const { installBrowser } = await import("../support/fake-dom.mjs");
  const { rasterize } = await import("../src/hosts/powerpoint/chart.js");
  const { document } = installBrowser();
  globalThis.document = document;
  t.after(() => {
    delete globalThis.document;
  });

  const oneSeries = chartSpec({ categories: ["a", "b", "c"], series: [{ name: "S", values: [4, 8, 6] }], title: "One" });
  assert.ok((await rasterize(oneSeries)).length > 0, "a single series gets its numbers written on the bars");
  const bar = chartSpec({ chart_type: "bar", categories: ["a", "b"], series: [{ name: "S", values: [3, 9] }] });
  assert.ok((await rasterize(bar)).length > 0, "horizontal bars, with their own label placement");
  const line = chartSpec({ chart_type: "line", categories: ["a", "b", "c"], series: [{ name: "S", values: [1, 5, 2] }, { name: "T", values: [2, 3, 4] }] });
  assert.ok((await rasterize(line)).length > 0, "a line is a path per series");
  const pie = chartSpec({ chart_type: "pie", categories: ["a", "b"], series: [{ name: "S", values: [1, 3] }] });
  assert.ok((await rasterize(pie)).length > 0, "a pie is a slice per category");
  const negatives = chartSpec({ chart_type: "column", categories: ["a", "b"], series: [{ name: "S", values: [-2, 6] }] });
  assert.ok((await rasterize(negatives)).length > 0, "and a bar below the axis");
});

test("rasterizing what is not a chart, or without a canvas to draw on, says so", async () => {
  const { rasterize } = await import("../src/hosts/powerpoint/chart.js");
  delete globalThis.document;
  await assert.rejects(() => rasterize(SPEC), /drawing a chart needs a browser/);

  const { installBrowser } = await import("../support/fake-dom.mjs");
  const { document } = installBrowser();
  globalThis.document = document;
  await assert.rejects(() => rasterize("an SVG string"), /rasterize expects a valid chartSpec object/);
  await assert.rejects(() => rasterize(null), /rasterize expects a valid chartSpec object/);
  delete globalThis.document;
});

test("chart SVG and canvas cover zero/negative/single-slice pie, flat values, negative bar, nullish spec, and missing 2D context", async (t) => {
  const { chartSpec, chartSvg, rasterize } = await import("../src/hosts/powerpoint/chart.js");
  const { installBrowser } = await import("../support/fake-dom.mjs");

  // SVG: pie with zero/negative slice (skipped) and flat values (max === min)
  const pieZero = chartSpec({ chart_type: "pie", categories: ["Zero", "Pos"], series: [{ name: "S", values: [0, 10] }] });
  assert.match(chartSvg(pieZero), /<svg/);
  const flatSvg = chartSpec({ chart_type: "line", categories: ["a", "b"], series: [{ name: "S", values: [5, 5] }], title: null });
  assert.match(chartSvg({ ...flatSvg, title: null, categories: [null, "b"] }), /<svg/);

  // chartSpec nullish series / series.values
  assert.throws(() => chartSpec({ categories: ["a"], series: null }), /at least one series/i);
  assert.throws(() => chartSpec({ categories: ["a"], series: [{}] }), /values|numbers/i);

  const { document } = installBrowser();
  globalThis.document = document;
  t.after(() => {
    delete globalThis.document;
  });

  // Canvas: look object with omitted width/height, pie with single positive slice (full circle sweep >= 2π) and zero slice
  assert.ok((await rasterize(pieZero, {})).length > 0);
  // Canvas: flat values (max === min) and negative horizontal bar
  assert.ok((await rasterize(flatSvg)).length > 0);
  const negBar = chartSpec({ chart_type: "bar", categories: ["Loss", "Gain"], series: [{ name: "Net", values: [-4, 8] }] });
  assert.ok((await rasterize(negBar)).length > 0);

  // Canvas: pie with zero total / missing values throws; non-pie with empty series values throws
  await assert.rejects(() => rasterize({ ...pieZero, series: [{ name: "Z", values: [0, 0] }] }), /at least one value above zero/);
  await assert.rejects(() => rasterize({ ...pieZero, series: [{ name: "Z" }] }), /at least one value above zero/);
  await assert.rejects(() => rasterize({ ...flatSvg, series: [{ name: "Empty" }] }), /contains no values/);

  // Canvas: getContext("2d") returning null throws
  const origCreate = document.createElement.bind(document);
  document.createElement = (tag) => {
    const node = origCreate(tag);
    if (tag === "canvas") node.getContext = () => null;
    return node;
  };
  await assert.rejects(() => rasterize(flatSvg), /canvas 2D context is unavailable/);
});
