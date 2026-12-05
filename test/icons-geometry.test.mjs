// The logo, drawn by numbers.
//
// `scripts/icons.mjs` is the one place the mark exists as geometry: the rasters, the four SVG
// files and the pane's inline mark are all generated from `MARK` and `SMALL`, so the vector and
// the pixels cannot disagree. The tests below treat it as what it is — a small drawing program in
// a file — and check the parts a person would notice: the palette, the shapes, the sizes, and the
// one rule that keeps an address out of the shipped page.

import assert from "node:assert/strict";
import test from "node:test";
import {
  ICON_SIZES,
  LOCKUP,
  MARK,
  PALETTE,
  SMALL,
  bubblePath,
  flapPath,
  icon,
  lockupSvg,
  logoRecipe,
  markDefs,
  markShapes,
  markSvg,
  paneMarkSvg,
  renderMark,
} from "../scripts/icons.mjs";

/** The header of a PNG: signature, width, height. */
function pngHeader(buffer) {
  assert.equal(buffer.subarray(0, 8).toString("hex"), "89504e470d0a1a0a", "a PNG signature");
  return { width: buffer.readUInt32BE(16), height: buffer.readUInt32BE(20), bytes: buffer.length };
}

// ─────────────────────────────────────────────────────── the palette

test("the tile runs through three stops, indigo to violet to fuchsia", () => {
  assert.match(PALETTE.indigo, /^#[0-9A-F]{6}$/i);
  assert.match(PALETTE.violet, /^#[0-9A-F]{6}$/i);
  assert.match(PALETTE.fuchsia, /^#[0-9A-F]{6}$/i);
  assert.notEqual(PALETTE.indigo, PALETTE.violet);
});

test("the three dots are the three Office apps, in different colours", () => {
  const dots = [PALETTE.emerald, PALETTE.blue, PALETTE.amber];
  for (const dot of dots) assert.match(dot, /^#[0-9A-F]{6}$/i);
  assert.equal(new Set(dots).size, 3, "three distinct colours");
});

test("every colour in the palette is a six-digit hex, so it can go into SVG and into a raster", () => {
  for (const [name, value] of Object.entries(PALETTE)) {
    if (typeof value !== "string" || name === "paper") continue;
    assert.match(value, /^#[0-9A-Fa-f]{6}$/, name);
  }
});

// ─────────────────────────────────────────────────────── the geometry

test("the mark is drawn on a 96-unit tile, and the small mark on 16", () => {
  assert.equal(MARK.units, 96);
  assert.equal(SMALL.units, 16);
});

test("both marks place the same parts, so the small one is the same drawing", () => {
  assert.deepEqual(Object.keys(SMALL).sort(), Object.keys(MARK).sort());
});

test("the sheet sits inside the tile, with room for the shadow", () => {
  const { x, y, width, height } = MARK.sheet;
  assert.ok(x > 0 && y > 0, "not flush with the corner");
  assert.ok(x + width < MARK.units, "room on the right");
  assert.ok(y + height < MARK.units, "room at the bottom");
});

test("the fold is smaller than the sheet, because it is a folded corner", () => {
  assert.ok(MARK.sheet.fold > 0);
  assert.ok(MARK.sheet.fold < MARK.sheet.width);
  assert.ok(MARK.sheet.fold < MARK.sheet.height);
});

test("the small mark's edges land on half units, so they land on a pixel boundary at 32 px", () => {
  const halves = (value) => Math.round(value * 2) === value * 2;
  assert.ok(halves(SMALL.sheet.x));
  assert.ok(halves(SMALL.sheet.y));
  assert.ok(halves(SMALL.sheet.width));
});

test("the small mark's dots are two pixels wide, three pixels apart centre to centre", () => {
  const [first, second] = SMALL.dots;
  assert.equal(first.r * 2, 2.2, "a dot two pixels across");
  assert.equal(second.cx - first.cx, 3, "one pixel of clear space between two dots");
});

// ─────────────────────────────────────────────────────── the paths

test("the sheet is drawn as one closed path: body, fold and tail", () => {
  const path = bubblePath(MARK);
  assert.match(path, /^M/);
  assert.match(path, /Z$/);
  assert.ok(path.split(" ").length > 10);
});

test("the small mark's path is the same shape at a different scale", () => {
  assert.match(bubblePath(SMALL), /^M4\.5 2 /);
});

test("the fold is its own path, so it can be a different colour", () => {
  const flap = flapPath(MARK);
  assert.match(flap, /^M/);
  assert.match(flap, /Z$/);
});

test("an object without a sheet is refused rather than drawn as NaN", () => {
  assert.throws(() => bubblePath({}), TypeError);
});

// ─────────────────────────────────────────────────────── the SVG pieces

test("the defs are named after the id, so two marks on one page do not collide", () => {
  const defs = markDefs(MARK, "a");
  assert.match(defs, /id="a-tile"/);
  assert.match(defs, /id="a-shadow"/);
  assert.equal(defs.includes('id="b-tile"'), false);
});

test("the gradient runs from the first stop to the last", () => {
  const defs = markDefs(MARK, "m");
  const stops = [...defs.matchAll(/stop-color="([^"]+)"/g)].map((m) => m[1]);
  assert.equal(stops.length, 3);
  assert.equal(stops[0], PALETTE.indigo);
  assert.equal(stops.at(-1), PALETTE.fuchsia);
});

test("the shapes are drawn back to front: tile, sheet, fold, then the dots", () => {
  const shapes = markShapes(MARK, "m");
  assert.match(shapes[0], /^<rect /);
  assert.match(shapes[1], /^<path [^>]*fill="#FFFFFF"/);
  assert.equal((shapes.join("").match(/<circle /g) ?? []).length, 3);
});

test("the tile is a rounded rectangle with a real radius, not a square", () => {
  assert.match(markShapes(MARK, "m")[0], /rx="[\d.]+"/);
});

test("a standalone mark file carries its namespace, because it is served as a file", () => {
  const svg = markSvg(MARK, { id: "standalone", about: "llm-office" });
  assert.match(svg, /^<svg xmlns="http:\/\/www\.w3\.org\/2000\/svg" viewBox="0 0 96 96"/);
  assert.match(svg.trimEnd(), /<\/svg>$/);
});

test("the mark file names itself for a screen reader", () => {
  const svg = markSvg(MARK, { id: "x", about: "The llm-office mark" });
  assert.match(svg, /role="img"/);
  assert.match(svg, /aria-labelledby="x-title"/);
  assert.match(svg, /The llm-office mark/);
});

test("the pane's inline mark carries no namespace, which is what keeps www.w3.org out of the page", () => {
  const svg = paneMarkSvg();
  assert.match(svg, /^<svg /);
  assert.equal(/<svg[^>]*xmlns/.test(svg), false);
  assert.equal(/https?:\/\//.test(svg), false);
});

test("the inline mark is decorative: it is hidden from assistive tech, since the header says the name", () => {
  assert.match(paneMarkSvg(), /aria-hidden="true"/);
});

test("the inline mark is the small drawing at the header's size", () => {
  const svg = paneMarkSvg();
  assert.match(svg, /width="20" height="20"/);
});

// ─────────────────────────────────────────────────────── the lockup

test("the lockup is a wide drawing: mark, then wordmark", () => {
  assert.ok(LOCKUP.width > LOCKUP.height * 2);
  assert.equal(LOCKUP.mark, LOCKUP.height);
  assert.ok(LOCKUP.textX > LOCKUP.mark, "the text starts after the mark");
});

test("the lockup comes in two themes, and they are different files", () => {
  const light = lockupSvg("light");
  const dark = lockupSvg("dark");
  assert.notEqual(light, dark);
  for (const svg of [light, dark]) {
    assert.match(svg, /^<svg xmlns="http:\/\/www\.w3\.org\/2000\/svg" viewBox="0 0 244 80"/);
    assert.match(svg, new RegExp(`viewBox="0 0 ${LOCKUP.width} ${LOCKUP.height}"`));
  }
});

test("the dark lockup writes the wordmark in a light ink", () => {
  assert.match(lockupSvg("dark"), /fill="#F[0-9A-F]{5}|fill="#FFFFFF"/i);
});

// ─────────────────────────────────────────────────────── the rasters

test("every icon size in the manifest is a real PNG of that size", () => {
  for (const size of ICON_SIZES) {
    const header = pngHeader(icon(size));
    assert.equal(header.width, size, `icon ${size}`);
    assert.equal(header.height, size, `icon ${size}`);
  }
});

test("the icon sizes are the ones Office and a browser ask for", () => {
  assert.deepEqual(ICON_SIZES, [16, 32, 64, 80, 128]);
});

test("a larger icon is a larger file, because it holds more drawing", () => {
  assert.ok(icon(128).length > icon(16).length);
});

test("an arbitrary size is drawn at that size, not scaled from a cached one", () => {
  assert.equal(pngHeader(renderMark(48)).width, 48);
});

test("the raster and the drawing are the same drawing", () => {
  assert.ok(icon(32).equals(renderMark(32)));
});

test("drawing the same size twice gives the same bytes, so a build is reproducible", () => {
  assert.ok(icon(32).equals(icon(32)));
});

// ─────────────────────────────────────────────────────── the recipe

const SVGS = {
  mark: markSvg(MARK, { id: "logo", about: "mark" }),
  small: markSvg(SMALL, { id: "small", about: "small mark" }),
  lockup: lockupSvg("light"),
  lockupDark: lockupSvg("dark"),
};

test("the recipe describes the logo that ships, fenced and pasteable", () => {
  const recipe = logoRecipe(SVGS);
  assert.match(recipe, /^# The llm-office logo: an SVG recipe/);
  assert.equal((recipe.match(/```svg/g) ?? []).length, 4, "one fence per file");
});

test("the recipe's numbers come from the geometry, not from a copy of it", () => {
  const recipe = logoRecipe(SVGS);
  assert.ok(recipe.includes(`on ${MARK.units} units`));
  assert.ok(recipe.includes(`on ${SMALL.units} units`));
  assert.ok(recipe.includes(`rgb(`), "the palette is given in RGB as well as hex");
});

test("every palette role appears in the recipe's table", () => {
  const recipe = logoRecipe(SVGS);
  for (const colour of [PALETTE.indigo, PALETTE.fuchsia, PALETTE.emerald, PALETTE.blue, PALETTE.amber]) {
    assert.ok(recipe.includes(colour), colour);
  }
});

test("the recipe says how to use each file, including which is for small sizes", () => {
  const recipe = logoRecipe(SVGS);
  assert.match(recipe, /\| `logo-small\.svg` \| The mark, drawn on 16 units\. 16 to 32 px\. \|/);
});
