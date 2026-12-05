// The logo, checked as a fact about the files rather than as a promise: the four SVGs are
// self-contained, the five PNGs in dist/ are the sizes the manifest names and are actually
// drawn (a transparent corner, a white sheet, a gradient tile, three coloured dots), the
// manifest points at all of them through the one Pages placeholder, the page carries the mark
// without fetching it, and the preview sheet exists.
//
// The SVG files and the pane's inline mark are written by `npm run logo` from the geometry in
// scripts/icons.mjs, the same numbers the PNGs are rasterised from. The last tests fail when a
// generated file is stale, which is what keeps the vector and the pixels one drawing.

import assert from "node:assert/strict";
import test from "node:test";
import { createHash } from "node:crypto";
import { existsSync, mkdtempSync, readFileSync, rmSync } from "node:fs";
import { inflateSync } from "node:zlib";
import { tmpdir } from "node:os";
import { join } from "node:path";

import { ICON_SIZES, LOCKUP as LOCKUP_BOX, MARK, PALETTE, SMALL, logoFiles, paneMarkSvg } from "../scripts/icons.mjs";
import { MANIFEST_FILE, PAGES_PLACEHOLDER, ROOT, build } from "../scripts/build.mjs";
import { renderManifest } from "../scripts/manifest.mjs";
import { contentSecurityPolicy } from "../src/core/csp.js";

const scratchDir = mkdtempSync(join(tmpdir(), "llm-office-logo-"));
process.on("exit", () => rmSync(scratchDir, { recursive: true, force: true }));
const built = build({ outDir: join(scratchDir, "bundle") });

const ASSETS = join(ROOT, "assets");
const MARK_SVG = readFileSync(join(ASSETS, "logo.svg"), "utf8");
const SMALL_SVG = readFileSync(join(ASSETS, "logo-small.svg"), "utf8");
const LOCKUP = readFileSync(join(ASSETS, "logo-lockup.svg"), "utf8");
const LOCKUP_DARK = readFileSync(join(ASSETS, "logo-lockup-dark.svg"), "utf8");
const PAGE_LOGO = readFileSync(join(ROOT, "src/ui/logo.js"), "utf8");

/** A PNG as pixels: 8-bit RGB or RGBA, not interlaced, every filter type. */
function decodePng(buffer, what) {
  assert.equal(buffer.subarray(0, 8).toString("hex"), "89504e470d0a1a0a", `${what}: not a PNG`);
  let at = 8;
  let width = 0;
  let height = 0;
  let depth = 0;
  let colourType = 0;
  let interlace = 0;
  const data = [];
  while (at < buffer.length) {
    const length = buffer.readUInt32BE(at);
    const type = buffer.subarray(at + 4, at + 8).toString("ascii");
    const body = buffer.subarray(at + 8, at + 8 + length);
    at += 12 + length;
    if (type === "IHDR") {
      width = body.readUInt32BE(0);
      height = body.readUInt32BE(4);
      depth = body[8];
      colourType = body[9];
      interlace = body[12];
    } else if (type === "IDAT") data.push(body);
    else if (type === "IEND") break;
  }
  assert.equal(depth, 8, `${what}: 8 bits a channel`);
  assert.equal(interlace, 0, `${what}: not interlaced`);
  assert.ok(colourType === 6 || colourType === 2, `${what}: RGB or RGBA, not colour type ${colourType}`);
  const channels = colourType === 6 ? 4 : 3;
  const stride = width * channels;
  const raw = inflateSync(Buffer.concat(data));
  const out = Buffer.alloc(stride * height);
  let pos = 0;
  for (let y = 0; y < height; y += 1) {
    const filter = raw[pos];
    pos += 1;
    const row = y * stride;
    for (let i = 0; i < stride; i += 1) {
      const a = i >= channels ? out[row + i - channels] : 0;
      const b = y > 0 ? out[row - stride + i] : 0;
      const c = y > 0 && i >= channels ? out[row - stride + i - channels] : 0;
      let value = raw[pos + i];
      if (filter === 1) value += a;
      else if (filter === 2) value += b;
      else if (filter === 3) value += (a + b) >> 1;
      else if (filter === 4) {
        const p = a + b - c;
        const pa = Math.abs(p - a);
        const pb = Math.abs(p - b);
        const pc = Math.abs(p - c);
        value += pa <= pb && pa <= pc ? a : pb <= pc ? b : c;
      }
      out[row + i] = value & 0xff;
    }
    pos += stride;
  }
  const pixel = (x, y) => {
    const o = y * stride + x * channels;
    return [out[o], out[o + 1], out[o + 2], channels === 4 ? out[o + 3] : 255];
  };
  return { width, height, pixel };
}

const rgb = (colour) => [1, 3, 5].map((at) => parseInt(colour.slice(at, at + 2), 16));
/** Is this pixel, near enough, that palette colour? Antialiased edges are not. */
const near = (pixel, colour, slack = 28) => rgb(colour).every((channel, i) => Math.abs(pixel[i] - channel) <= slack);

// ─────────────────────────────────────────────────────── C1: four self-contained SVGs

const SVGS = [
  ["assets/logo.svg", MARK_SVG],
  ["assets/logo-small.svg", SMALL_SVG],
  ["assets/logo-lockup.svg", LOCKUP],
  ["assets/logo-lockup-dark.svg", LOCKUP_DARK],
];

test("every logo SVG is well-formed and fetches nothing", () => {
  for (const [name, svg] of SVGS) {
    assert.match(svg, /^<svg xmlns="http:\/\/www\.w3\.org\/2000\/svg"/, `${name}: an SVG root with the one namespace declaration`);
    assert.match(svg.trimEnd(), /<\/svg>$/, `${name}: closes its root element`);
    assert.ok(svg.includes("<title"), `${name}: has a title, so a screen reader has something to say`);
    // The namespace is a name, not a fetch. Anything else that looks like an address is one.
    const addresses = [...svg.matchAll(/https?:\/\/[^\s"'<>)]+/g)].map((match) => match[0]);
    assert.deepEqual(addresses, ["http://www.w3.org/2000/svg"], `${name}: the only address in it is the SVG namespace`);
    for (const forbidden of [/<script/i, /<image\b/i, /<foreignObject/i, /@import/i, /url\(\s*["']?https?:/i, /xlink:href/i, /<iframe/i]) {
      assert.ok(!forbidden.test(svg), `${name}: contains ${forbidden}`);
    }
    // Every internal reference lands on an id the same file defines.
    const ids = new Set([...svg.matchAll(/\sid="([^"]+)"/g)].map((match) => match[1]));
    for (const [, id] of svg.matchAll(/url\(#([^)]+)\)/g)) assert.ok(ids.has(id), `${name}: url(#${id}) has no definition`);
    for (const [, id] of svg.matchAll(/href="#([^"]+)"/g)) assert.ok(ids.has(id), `${name}: href="#${id}" has no definition`);
  }
});

test("the lockups are the mark plus a wordmark: semibold, then regular, in a system font stack", () => {
  for (const [name, svg] of [
    ["assets/logo-lockup.svg", LOCKUP],
    ["assets/logo-lockup-dark.svg", LOCKUP_DARK],
  ]) {
    assert.ok(svg.includes(`viewBox="0 0 ${LOCKUP_BOX.width} ${LOCKUP_BOX.height}"`), `${name}: the lockup's box`);
    assert.equal([...svg.matchAll(/<circle /g)].length, 3, `${name}: carries the mark, three dots and all`);
    assert.ok(svg.includes('font-weight="600">llm<') && svg.includes('font-weight="400">-office<'), `${name}: "llm" semibold, "-office" regular`);
    assert.ok(/font-family="[^"]*system-ui/.test(svg), `${name}: a system-ui font stack, so no font is fetched`);
    assert.ok(!/font-face/i.test(svg), `${name}: no embedded or imported font`);
  }
  assert.ok(LOCKUP.includes('fill="#0F172A"'), "the light lockup's wordmark is near-black");
  assert.ok(LOCKUP_DARK.includes('fill="#F1F5F9"'), "the dark lockup's wordmark is near-white");
});

// ─────────────────────────────────────────── C2: five PNGs, drawn, in the built bundle

test("the bundle carries the mark at 16, 32, 64, 80 and 128 px", () => {
  assert.deepEqual(ICON_SIZES, [16, 32, 64, 80, 128]);
  for (const size of ICON_SIZES) {
    const png = decodePng(readFileSync(join(built.outDir, `icon-${size}.png`)), `icon-${size}.png`);
    assert.equal(png.width, size, `icon-${size}.png is ${size} px wide`);
    assert.equal(png.height, size, `icon-${size}.png is ${size} px tall`);
  }
});

test("an icon is drawn, not filled: transparent corners, a white sheet, a gradient tile, three dots", () => {
  const png = decodePng(readFileSync(join(built.outDir, "icon-128.png")), "icon-128.png");
  // Outside the rounded tile, nothing at all.
  for (const [x, y] of [[0, 0], [127, 0], [0, 127], [127, 127]]) {
    assert.equal(png.pixel(x, y)[3], 0, `pixel ${x},${y} is outside the tile and must be transparent`);
  }
  // The sheet: white, in the middle.
  const sheet = png.pixel(64, 30);
  assert.ok(sheet[0] > 245 && sheet[1] > 245 && sheet[2] > 245 && sheet[3] === 255, `the sheet at 64,30 is white, not ${sheet}`);
  // The tile: indigo at the top left, fuchsia at the bottom right, and the two are not the same colour.
  const topLeft = png.pixel(20, 20);
  const bottomRight = png.pixel(108, 108);
  assert.equal(topLeft[3], 255);
  assert.equal(bottomRight[3], 255);
  assert.ok(topLeft[2] > topLeft[0] + 100, `the top left is indigo: ${topLeft}`);
  assert.ok(bottomRight[0] - topLeft[0] > 50, `the tile runs from indigo to fuchsia: ${topLeft} → ${bottomRight}`);
  assert.ok(bottomRight[1] < topLeft[1], "the green channel falls across the diagonal");
  // The three dots, each at its centre, each its own colour: spreadsheet, document, slides.
  const scale = 128 / MARK.units;
  const seen = MARK.dots.map((dot) => {
    const pixel = png.pixel(Math.round(dot.cx * scale), Math.round(dot.cy * scale));
    assert.ok(near(pixel, dot.colour, 2), `the dot at ${dot.cx},${dot.cy} is ${dot.colour}, not ${pixel}`);
    return dot.colour;
  });
  assert.deepEqual(seen, [PALETTE.emerald, PALETTE.blue, PALETTE.amber], "emerald, blue, amber, left to right");
  // Somewhere in the grid
  const colours = new Set();
  for (let y = 4; y < 124; y += 4) for (let x = 4; x < 124; x += 4) colours.add(png.pixel(x, y).join(","));
  assert.ok(colours.size > 20, `a gradient, not one flat colour: ${colours.size} distinct samples`);
});

test("16 and 32 px are the small drawing: tile, sheet, fold and three dots, still legible", () => {
  const png = decodePng(readFileSync(join(built.outDir, "icon-32.png")), "icon-32.png");
  const count = (image, colour) => {
    let found = 0;
    for (let y = 0; y < image.height; y += 1) {
      for (let x = 0; x < image.width; x += 1) {
        const pixel = image.pixel(x, y);
        if (pixel[3] >= 200 && near(pixel, colour)) found += 1;
      }
    }
    return found;
  };
  const white = count(png, PALETTE.paper);
  assert.ok(white > 150, `the sheet is present at 32 px (${white} white pixels)`);
  for (const dot of SMALL.dots) {
    const found = count(png, dot.colour);
    assert.ok(found >= 9, `the ${dot.colour} dot is present at 32 px (${found} pixels)`);
  }
  assert.ok(count(png, PALETTE.flap) >= 6, "the fold is present at 32 px");

  const small = decodePng(readFileSync(join(built.outDir, "icon-16.png")), "icon-16.png");
  assert.equal(small.width, 16);
  // At 16 px each dot is the two-by-two block of pixels its geometry was placed on.
  for (const dot of SMALL.dots) {
    const found = count(small, dot.colour);
    assert.ok(found >= 4, `the ${dot.colour} dot survives at 16 px (${found} pixels)`);
  }
  assert.equal(small.pixel(0, 0)[3], 0, "the tile's corner is cut at 16 px too");
  assert.equal(small.pixel(15, 15)[3], 0);
  assert.equal(small.pixel(7, 7)[3], 255, "and the middle is opaque");
});

// ────────────────────────────────── C3: the manifest names the new icons, one placeholder

test("the manifest points at the new icons through the one Pages placeholder", () => {
  const source = readFileSync(join(ROOT, "manifests", MANIFEST_FILE), "utf8");
  const xml = readFileSync(join(built.outDir, MANIFEST_FILE), "utf8");
  const files = new Set();
  for (const [, address] of source.matchAll(/__PAGES_URL__(icon-[0-9]+\.png)/g)) files.add(address);
  assert.deepEqual([...files].sort(), ["icon-128.png", "icon-16.png", "icon-32.png", "icon-64.png", "icon-80.png"]);
  // The template names every icon through the placeholder and nothing else.
  const iconAddresses = [...xml.matchAll(/https:\/\/[^\s"'<>]*?icon-[0-9]+\.png/g)].map((match) => match[0]);
  assert.equal(iconAddresses.length, 7, "two top-level icons and five ribbon resources");
  assert.deepEqual([...new Set(iconAddresses.map((address) => address.slice(address.lastIndexOf("/") + 1)))].sort(), [
    "icon-128.png",
    "icon-16.png",
    "icon-32.png",
    "icon-64.png",
    "icon-80.png",
  ]);
  for (const address of iconAddresses) assert.ok(address.startsWith(`${built.pagesUrl}icon-`), `under the one Pages URL: ${address}`);
  assert.ok(!xml.includes(PAGES_PLACEHOLDER), "no __PAGES_URL__ survives the build");

  assert.match(xml, /<IconUrl DefaultValue="https:\/\/[^"]*icon-32\.png" \/>/, "the add-in's icon is the new 32 px one");
  assert.match(xml, /<HighResolutionIconUrl DefaultValue="https:\/\/[^"]*icon-128\.png" \/>/, "the high-resolution icon is the new 128 px one");
  // The ribbon asks for 16, 32 and 80, on the group and on the button, in all three hosts.
  const ribbon = xml.slice(xml.indexOf("<VersionOverrides"));
  for (const size of [16, 32, 80]) {
    const uses = [...ribbon.matchAll(new RegExp(`<bt:Image size="${size}" resid="Icon\\.${size}" />`, "g"))].length;
    assert.equal(uses, 6, `size ${size} is on the group and the button in all three hosts`);
    assert.ok(xml.includes(`<bt:Image id="Icon.${size}" DefaultValue="${built.pagesUrl}icon-${size}.png" />`), `the resource for ${size} px`);
  }
  // Every resource a ribbon asks for is a file the build wrote.
  for (const size of [16, 32, 80, 128]) assert.ok(existsSync(join(built.outDir, `icon-${size}.png`)), `icon-${size}.png exists`);
  // And the sideloader renders the same addresses from the same template.
  assert.ok(renderManifest({ pagesUrl: "https://you.github.io/llm-office/", source }).includes("icon-128.png"));
});

// ─────────────────────────────── C4: the page shows the mark without contacting anybody

test("the page has the mark as favicon and as its header, and its policy is not loosened", () => {
  const page = readFileSync(built.page, "utf8");
  const favicons = [...page.matchAll(/<link rel="icon"[^>]*href="(data:image\/png;base64,[^"]+)"/g)].map((match) => match[1]);
  assert.equal(favicons.length, 2, "a 16 px and a 32 px favicon");
  for (const href of favicons) assert.ok(href.length > 200, "both are inline PNGs, not files to fetch");
  assert.ok(!/<link rel="icon"[^>]*href="(?!data:)/.test(page), "no favicon is fetched");

  // The header mark is inlined too: the pane's script carries the drawing, not a URL.
  assert.ok(page.includes("pane-mark-tile"), "the header mark's gradient is in the page");
  assert.ok(page.includes(JSON.stringify(paneMarkSvg())), "the header mark is the small drawing, as generated");
  assert.ok(!page.includes("www.w3.org"), "an inline <svg> needs no namespace address");

  // The policy is what this tree computes: still no inline script by keyword, and images are
  // still data: only, which is what lets the favicon live inside the page.
  const csp = page.match(/<meta http-equiv="Content-Security-Policy" content="([^"]+)"/)[1];
  const script = page.match(/<script type="module">([\s\S]*?)<\/script>/)[1];
  const digest = createHash("sha256").update(script, "utf8").digest("base64");
  assert.equal(csp, contentSecurityPolicy({ scriptHash: digest }), "the policy still pins this exact script");
  assert.ok(csp.includes("img-src data:"), "images are data: only");
  assert.ok(!/img-src[^;]*https?:/.test(csp), "no image origin was added");
  assert.ok(!csp.includes("unsafe-eval"), "no eval");
  assert.ok(!/<img\b/i.test(page), "the favicon is a link element, not an <img> that could point anywhere");
});

// ───────────────────────────────────────────────── C5: the contact sheet, and the drawing

test("docs/logo-preview.png is the contact sheet: five sizes, light and dark", () => {
  const file = join(ROOT, "docs/logo-preview.png");
  assert.ok(existsSync(file), "docs/logo-preview.png exists — run `npm run preview`");
  const png = decodePng(readFileSync(file), "docs/logo-preview.png");
  assert.ok(png.width >= 800 && png.height >= 400, `the sheet is large enough to read (${png.width}×${png.height})`);
  let light = 0;
  let dark = 0;
  for (let y = 0; y < png.height; y += 2) {
    for (let x = 0; x < png.width; x += 2) {
      const [r, g, b] = png.pixel(x, y);
      if (r > 248 && g > 248 && b > 248) light += 1;
      if (r < 30 && g < 34 && b < 56) dark += 1;
    }
  }
  assert.ok(light > 500, `a light panel (${light} near-white samples)`);
  assert.ok(dark > 500, `a dark panel (${dark} near-black samples)`);
});

test("every generated logo file is what scripts/icons.mjs writes today", () => {
  for (const [path, content] of Object.entries(logoFiles())) {
    assert.equal(readFileSync(join(ROOT, path), "utf8"), content, `${path} is stale — run \`npm run logo\``);
  }
  // One gradient, stop for stop, in every file that draws the tile.
  for (const [name, svg] of [...SVGS, ["src/ui/logo.js", PAGE_LOGO]]) {
    for (const stop of MARK.gradient) {
      assert.ok(svg.includes(`stop-color=\\"${stop.colour}\\"`) || svg.includes(`stop-color="${stop.colour}"`), `${name}: gradient stop ${stop.colour}`);
    }
  }
});

test("the geometry is the design: a centred bubble, a fold, a tail and three dots inside the sheet", () => {
  assert.equal(MARK.tile.radius, 21.12, "the tile's corner radius is 22% of its side");
  for (const g of [MARK, SMALL]) {
    const { sheet, tail, dots, units } = g;
    const right = sheet.x + sheet.width;
    const bottom = sheet.y + sheet.height;
    // The silhouette — sheet plus tail — sits in the middle of the tile, within half a unit
    // of the full grid (a sixteenth of the small one).
    const slack = units / 32;
    assert.ok(Math.abs((sheet.x + right) / 2 - units / 2) <= slack, `${units}: centred across`);
    assert.ok(Math.abs((sheet.y + bottom + tail.height) / 2 - units / 2) <= slack, `${units}: centred down, tail included`);
    assert.ok(sheet.fold > sheet.radius, `${units}: the fold is larger than the corner it replaces`);
    assert.ok(tail.x >= sheet.x + sheet.radius && tail.x + tail.width <= right - sheet.radius, `${units}: the tail hangs from the straight part of the bottom edge`);
    // Three dots, one row, evenly spaced, clear of each other, the fold and the sheet's edges.
    assert.equal(dots.length, 3);
    assert.deepEqual(dots.map((dot) => dot.colour), [PALETTE.emerald, PALETTE.blue, PALETTE.amber]);
    assert.equal(new Set(dots.map((dot) => dot.cy)).size, 1, `${units}: one row`);
    assert.equal(dots[1].cx - dots[0].cx, dots[2].cx - dots[1].cx, `${units}: evenly spaced`);
    assert.ok(dots[1].cx - dots[0].cx > 2 * dots[0].r, `${units}: the dots do not touch`);
    assert.equal(dots[1].cx, units / 2, `${units}: the middle dot is on the centre line`);
    for (const dot of dots) {
      assert.ok(dot.cx - dot.r > sheet.x && dot.cx + dot.r < right, `${units}: dot inside the sheet across`);
      assert.ok(dot.cy - dot.r > sheet.y + sheet.fold && dot.cy + dot.r < bottom, `${units}: dot below the fold and above the bottom edge`);
    }
  }
  // The small drawing lives on half units: pixel boundaries at 32 px.
  const onHalf = (value) => Number.isInteger(value * 2);
  const { sheet, tail, dots } = SMALL;
  for (const value of [sheet.x, sheet.y, sheet.width, sheet.height, sheet.fold, tail.x, tail.width, tail.height]) assert.ok(onHalf(value), `${value} is on a half unit`);
  for (const dot of dots) assert.ok(Number.isInteger(dot.cx) && Number.isInteger(dot.cy), "a small dot is centred on a pixel corner, so it fills a two-by-two block at 16 px");
});

test("the page's copy of the mark is the small drawing, not a fourth version of it", () => {
  const paths = (svg) => [...svg.replaceAll('\\"', '"').matchAll(/\sd="([^"]+)"/g)].map((match) => match[1]).sort();
  assert.deepEqual(paths(PAGE_LOGO), paths(SMALL_SVG), "the same two paths: the bubble and the fold");
  assert.ok(PAGE_LOGO.includes(JSON.stringify(paneMarkSvg())), "src/ui/logo.js carries exactly the generated mark");
  assert.ok(paneMarkSvg().includes('viewBox="0 0 16 16"'));
  assert.ok(!/<svg[^>]*xmlns/.test(paneMarkSvg()), "an inline <svg> in HTML takes the namespace from the parser, not from an address");
});

// ──────────────────────────── the parts of the drawing engine no icon reaches

test("an empty payload still makes a valid zlib stream", async () => {
  const { zlibStore } = await import("../scripts/icons.mjs");
  const stream = zlibStore(Buffer.alloc(0));
  // A zlib header, one final stored block with no data, and the ADLER32 of nothing.
  assert.deepEqual([...stream.subarray(0, 2)], [0x78, 0x01]);
  assert.equal(stream.length, 11);
  assert.equal(stream[2], 0x01, "the one block is also the last one");
  assert.deepEqual([...stream.subarray(3, 5)], [0, 0], "a stored block of no bytes");
});

test("a point outside the tile is not in it, on every side", async () => {
  const { inTile } = await import("../scripts/icons.mjs");
  const drawing = { units: 10, tile: { radius: 2 } };
  assert.equal(inTile(drawing, 5, 5), true);
  assert.equal(inTile(drawing, -0.5, 5), false, "left");
  assert.equal(inTile(drawing, 5, -0.5), false, "above");
  assert.equal(inTile(drawing, 10.5, 5), false, "right");
  assert.equal(inTile(drawing, 5, 10.5), false, "below");
});

test("two gradient stops in the same place hold the earlier colour instead of dividing by nothing", async () => {
  const { gradientTable } = await import("../scripts/icons.mjs");
  const table = gradientTable({ gradient: [{ at: 0, colour: "#000000" }, { at: 1, colour: "#ffffff" }] });
  assert.deepEqual([...table.subarray(0, 3)], [0, 0, 0]);
  assert.deepEqual([...table.subarray(255 * 3, 256 * 3)], [255, 255, 255]);

  const flat = gradientTable({ gradient: [{ at: 0.5, colour: "#ff0000" }, { at: 0.5, colour: "#0000ff" }] });
  for (let step = 0; step < 256; step += 1) {
    assert.deepEqual([...flat.subarray(step * 3, step * 3 + 3)], [255, 0, 0], `stop ${step}: no span means no blend`);
  }
});

test("an icon size that is not one of the five is refused, with the list", async () => {
  const { ICON_SIZES, icon } = await import("../scripts/icons.mjs");
  assert.deepEqual(ICON_SIZES, [16, 32, 64, 80, 128]);
  assert.throws(() => icon(17), /17px is not one of the icon sizes \(16, 32, 64, 80, 128\)/);
  for (const size of ICON_SIZES) assert.ok(icon(size).length > 0);
});
