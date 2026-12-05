// The mark, once: its geometry as numbers, and everything drawn from those numbers.
//
//   · the manifest's PNG icons, rasterised here so the build needs no SVG renderer and no
//     dependency, and writes the same bytes every time (dist/ is compared with a fresh build);
//   · the SVG files in assets/ and the pane's inline header mark in src/ui/logo.js, written by
//     scripts/logo.mjs from the same numbers (`npm run logo`), so the vector and the pixels
//     cannot drift apart. test/logo.test.mjs fails when a generated file is stale;
//   · assets/logo-recipe.md, the same numbers as steps a person can follow in any drawing
//     tool, with the finished SVG to paste. It is for brand work, and it is generated too.
//
// The mark is a document that is also a speech bubble: a white sheet with its top-right corner
// folded over and a tail at the bottom left, on a rounded tile that runs from indigo through
// violet to fuchsia. On the sheet, three dots — a model typing — in emerald, blue and amber:
// a spreadsheet, a document and slides, said by colour alone. No letters, no outlines.
//
// Two grids, because one drawing cannot serve both ends of the range:
//   · MARK  — 96 units, as designed. Used for 64, 80 and 128 px.
//   · SMALL — 16 units, every edge on a half unit, which is a pixel boundary at 32 px and, for
//             the whole units, at 16 px. The same shapes, proportioned for few pixels: a
//             bigger fold, and dots two pixels wide with a pixel between them.


const SIGNATURE = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);

const CRC_TABLE = (() => {
  const table = new Int32Array(256);
  for (let n = 0; n < 256; n += 1) {
    let c = n;
    for (let k = 0; k < 8; k += 1) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    table[n] = c;
  }
  return table;
})();

function crc32(buffer) {
  let c = 0xffffffff;
  for (const byte of buffer) c = CRC_TABLE[(c ^ byte) & 0xff] ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
}

function chunk(type, data) {
  const length = Buffer.alloc(4);
  length.writeUInt32BE(data.length, 0);
  const body = Buffer.concat([Buffer.from(type, "ascii"), data]);
  const crc = Buffer.alloc(4);
  crc.writeUInt32BE(crc32(body), 0);
  return Buffer.concat([length, body, crc]);
}

/**
 * Deterministic RFC 1950 zlib stream using stored DEFLATE blocks so PNG bytes do not vary
 * across zlib versions. Exported because it is the one part of the encoder that has a case no
 * icon reaches: an empty payload still has to be a valid stream.
 */
export function zlibStore(data) {
  const parts = [Buffer.from([0x78, 0x01])];
  const maxBlock = 0xffff;
  for (let at = 0; at < data.length || at === 0; at += maxBlock) {
    const slice = data.subarray(at, Math.min(at + maxBlock, data.length));
    const isLast = at + slice.length >= data.length;
    const header = Buffer.alloc(5);
    header[0] = isLast ? 0x01 : 0x00;
    header.writeUInt16LE(slice.length, 1);
    header.writeUInt16LE((~slice.length) & 0xffff, 3);
    parts.push(header, slice);
    if (isLast) break;
  }
  let s1 = 1;
  let s2 = 0;
  for (const byte of data) {
    s1 = (s1 + byte) % 65521;
    s2 = (s2 + s1) % 65521;
  }
  const adler = Buffer.alloc(4);
  adler.writeUInt32BE(((s2 << 16) | s1) >>> 0, 0);
  parts.push(adler);
  return Buffer.concat(parts);
}

/** A 8-bit RGBA PNG from a pixel function `(x, y) => [r, g, b, a]`. */
function png(size, pixel) {
  const header = Buffer.alloc(13);
  header.writeUInt32BE(size, 0);
  header.writeUInt32BE(size, 4);
  header[8] = 8; // bit depth
  header[9] = 6; // colour type: RGBA
  const rows = [];
  for (let y = 0; y < size; y += 1) {
    const row = Buffer.alloc(1 + size * 4);
    row[0] = 0; // filter: none
    for (let x = 0; x < size; x += 1) {
      const [r, g, b, a] = pixel(x, y);
      row[1 + x * 4] = r;
      row[2 + x * 4] = g;
      row[3 + x * 4] = b;
      row[4 + x * 4] = a;
    }
    rows.push(row);
  }
  return Buffer.concat([
    SIGNATURE,
    chunk("IHDR", header),
    chunk("IDAT", zlibStore(Buffer.concat(rows))),
    chunk("IEND", Buffer.alloc(0)),
  ]);
}

// ─────────────────────────────────────────────────────────────────────── the palette

/** Tile: indigo → violet → fuchsia. Dots: spreadsheet, document, slides — by colour, never by letter. */
export const PALETTE = Object.freeze({
  indigo: "#4F46E5",
  violet: "#7C3AED",
  fuchsia: "#C026D3",
  emerald: "#10B981",
  blue: "#3B82F6",
  amber: "#F59E0B",
  flap: "#C4B5FD",
  paper: "#FFFFFF",
  shadow: "#1E1B4B",
  ink: "#0F172A",
  inkOnDark: "#F1F5F9",
});

const rgb = (hex) => [1, 3, 5].map((at) => parseInt(hex.slice(at, at + 2), 16));

// ───────────────────────────────────────────────────────────────────── the geometry

const GRADIENT = Object.freeze([
  { at: 0, colour: PALETTE.indigo },
  { at: 0.5, colour: PALETTE.violet },
  { at: 1, colour: PALETTE.fuchsia },
]);

const dot = (cx, cy, r, colour) => ({ cx, cy, r, colour });

/**
 * The full mark on a 96-unit grid. The tile's corner radius is 22% of its side. The sheet and
 * its tail together span 20–76 across and 15–80 down, which centres the silhouette on the tile.
 */
export const MARK = Object.freeze({
  units: 96,
  tile: { radius: 21.12 },
  gradient: GRADIENT,
  sheet: { x: 20, y: 15, width: 56, height: 53, radius: 8, fold: 15, flapRadius: 3 },
  // The tail hangs from the sheet's bottom edge: a right triangle, upright on its left side.
  tail: { x: 30, width: 13, height: 12 },
  shadow: { dy: 2, blur: 4, alpha: 0.26 },
  dots: [dot(34, 45, 5.6, PALETTE.emerald), dot(48, 45, 5.6, PALETTE.blue), dot(62, 45, 5.6, PALETTE.amber)],
});

/** The same mark at 16 units, for 16 and 32 px. */
export const SMALL = Object.freeze({
  units: 16,
  tile: { radius: 3.5 },
  gradient: GRADIENT,
  sheet: { x: 3, y: 2, width: 10, height: 9, radius: 1.5, fold: 3, flapRadius: 0.5 },
  tail: { x: 5, width: 2.5, height: 2.5 },
  shadow: { dy: 0.4, blur: 0.8, alpha: 0.26 },
  dots: [dot(5, 7, 1.1, PALETTE.emerald), dot(8, 7, 1.1, PALETTE.blue), dot(11, 7, 1.1, PALETTE.amber)],
});

/** The corners that matter, named once: both the pixels and the paths are cut from these. */
function corners(g) {
  const { x, y, width, height, fold, flapRadius } = g.sheet;
  const right = x + width;
  const bottom = y + height;
  return {
    left: x,
    top: y,
    right,
    bottom,
    foldX: right - fold, // where the top edge stops and the cut begins
    foldY: y + fold, // where the cut meets the right edge
    flapRadius,
    tail: [
      [g.tail.x, bottom],
      [g.tail.x + g.tail.width, bottom],
      [g.tail.x, bottom + g.tail.height],
    ],
  };
}

// ──────────────────────────────────────────────────────────────────── the shapes

/**
 * Rounded rectangle, the tile: every corner at `radius`. Exported so the answer for a point
 * outside the tile can be asserted rather than assumed.
 */
export function inTile(g, x, y) {
  const n = g.units;
  if (x < 0 || y < 0 || x > n || y > n) return false;
  const r = g.tile.radius;
  const dx = Math.max(r - x, 0, x - (n - r));
  const dy = Math.max(r - y, 0, y - (n - r));
  return dx * dx + dy * dy <= r * r;
}

/** Signed distance to the sheet's rounded rectangle, negative inside. */
function sheetDistance(g, x, y) {
  const { x: x0, y: y0, width, height, radius: r } = g.sheet;
  const cx = Math.min(Math.max(x, x0 + r), x0 + width - r);
  const cy = Math.min(Math.max(y, y0 + r), y0 + height - r);
  return Math.max(Math.hypot(x - cx, y - cy) - r, Math.max(x0 - x, y0 - y, x - (x0 + width), y - (y0 + height)));
}

function inTriangle([a, b, c], x, y) {
  const side = (p, q) => (q[0] - p[0]) * (y - p[1]) - (q[1] - p[1]) * (x - p[0]);
  const s1 = side(a, b);
  const s2 = side(b, c);
  const s3 = side(c, a);
  return (s1 >= 0 && s2 >= 0 && s3 >= 0) || (s1 <= 0 && s2 <= 0 && s3 <= 0);
}

/** Distance from a point to the nearest edge of a triangle (unsigned). */
function triangleDistance(points, x, y) {
  let best = Infinity;
  for (let i = 0; i < 3; i += 1) {
    const [ax, ay] = points[i];
    const [bx, by] = points[(i + 1) % 3];
    const dx = bx - ax;
    const dy = by - ay;
    const t = Math.min(Math.max(((x - ax) * dx + (y - ay) * dy) / (dx * dx + dy * dy), 0), 1);
    best = Math.min(best, Math.hypot(x - ax - t * dx, y - ay - t * dy));
  }
  return best;
}

/**
 * How far outside the bubble (sheet and tail together) a point is; zero or less inside. Only
 * the shadow asks, and a shadow does not notice the corner the fold cut off.
 */
function bubbleDistance(g, c, x, y) {
  const tail = inTriangle(c.tail, x, y) ? 0 : triangleDistance(c.tail, x, y);
  return Math.min(sheetDistance(g, x, y), tail);
}

/** White paper: the rounded rectangle less the corner the fold cut away, plus the tail. */
function inBubble(g, c, x, y) {
  if (sheetDistance(g, x, y) <= 0) {
    // The cut runs from (foldX, top) to (right, foldY); beyond it there is no paper.
    return !(x > c.foldX && y < c.foldY && x - c.foldX > y - c.top);
  }
  return inTriangle(c.tail, x, y);
}

/** The turned-over corner: the triangle under the cut, its inner corner rounded. */
function inFlap(c, x, y) {
  if (x < c.foldX || y > c.foldY || x - c.foldX > y - c.top) return false;
  const cx = c.foldX + c.flapRadius;
  const cy = c.foldY - c.flapRadius;
  return !(x < cx && y > cy && Math.hypot(x - cx, y - cy) > c.flapRadius);
}

// ────────────────────────────────────────────────────────────────────── the paint

const PAPER = rgb(PALETTE.paper);
const FLAP = rgb(PALETTE.flap);
const SHADOW_RGB = rgb(PALETTE.shadow);

/**
 * The diagonal ramp, sampled 256 times: one table per drawing, not one array per pixel.
 * Exported so the two cases no drawing uses can be asserted: stops in the same place, and a
 * sample before the first stop.
 */
export function gradientTable(g) {
  const table = new Uint8Array(256 * 3);
  const stops = g.gradient.map((stop) => ({ at: stop.at, colour: rgb(stop.colour) }));
  for (let step = 0; step < 256; step += 1) {
    const t = step / 255;
    let from = 0;
    for (let i = 0; i < stops.length - 1; i += 1) if (t >= stops[i].at) from = i;
    const at = stops[from];
    const next = stops[Math.min(from + 1, stops.length - 1)];
    const span = next.at - at.at;
    const k = span > 0 ? Math.min(Math.max((t - at.at) / span, 0), 1) : 0;
    for (let channel = 0; channel < 3; channel += 1) {
      table[step * 3 + channel] = Math.round(at.colour[channel] + (next.colour[channel] - at.colour[channel]) * k);
    }
  }
  return table;
}

/**
 * One sample of the mark, in grid units, painted into `out`. Returns false when the sample
 * falls outside the tile, which is the only transparent thing in the drawing.
 */
function sample(g, c, dots, x, y, table, out) {
  if (!inTile(g, x, y)) return false;

  const t = Math.min(Math.max((x + y) / (2 * g.units), 0), 1);
  const at = Math.round(t * 255) * 3;
  out[0] = table[at];
  out[1] = table[at + 1];
  out[2] = table[at + 2];

  let colour = null;
  for (const d of dots) {
    if (Math.hypot(x - d.cx, y - d.cy) <= d.r) colour = d.colour;
  }
  if (!colour && inBubble(g, c, x, y)) colour = inFlap(c, x, y) ? FLAP : PAPER;
  if (colour) {
    out[0] = colour[0];
    out[1] = colour[1];
    out[2] = colour[2];
    return true;
  }

  // A soft shadow under the bubble, so it sits on the tile rather than in it: a smooth ramp
  // outward from the bubble's edge, pushed down by the shadow's offset.
  const depth = bubbleDistance(g, c, x, y - g.shadow.dy);
  if (depth < g.shadow.blur) {
    const ramp = Math.min(Math.max(1 - depth / g.shadow.blur, 0), 1);
    const alpha = g.shadow.alpha * ramp * ramp * (3 - 2 * ramp);
    for (let channel = 0; channel < 3; channel += 1) out[channel] = out[channel] * (1 - alpha) + SHADOW_RGB[channel] * alpha;
  }
  return true;
}

/** One size of the mark, supersampled: 8 samples a side is plenty at every size here. */
function render(g, size, samples = 8) {
  const c = corners(g);
  const dots = g.dots.map((d) => ({ ...d, colour: rgb(d.colour) }));
  const table = gradientTable(g);
  const scale = g.units / size;
  const tint = new Float64Array(3);
  return png(size, (px, py) => {
    let r = 0;
    let green = 0;
    let b = 0;
    let covered = 0;
    for (let sy = 0; sy < samples; sy += 1) {
      for (let sx = 0; sx < samples; sx += 1) {
        const x = (px + (sx + 0.5) / samples) * scale;
        const y = (py + (sy + 0.5) / samples) * scale;
        if (!sample(g, c, dots, x, y, table, tint)) continue;
        r += tint[0];
        green += tint[1];
        b += tint[2];
        covered += 1;
      }
    }
    if (!covered) return [0, 0, 0, 0];
    // Straight RGBA out: the colour is the average of the covered samples, and the alpha is
    // the fraction of the pixel they cover. Uncovered samples contribute to neither.
    return [Math.round(r / covered), Math.round(green / covered), Math.round(b / covered), Math.round((255 * covered) / (samples * samples))];
  });
}

/** The five sizes the manifest and the bundle use. 32 and below get the small drawing. */
export const ICON_SIZES = [16, 32, 64, 80, 128];

/** The drawing at any size: the five icon sizes use `icon`, this is for looking closely. */
export function renderMark(size) {
  return size <= 32 ? render(SMALL, size, 8) : render(MARK, size, 8);
}

/** The icon at `size` pixels, as PNG bytes. 16 and 32 use the small drawing. */
export function icon(size) {
  if (!ICON_SIZES.includes(size)) throw new Error(`${size}px is not one of the icon sizes (${ICON_SIZES.join(", ")})`);
  return renderMark(size);
}

// ─────────────────────────────────────────────────────────────────────── the vector

const n = (value) => String(Math.round(value * 100) / 100);

/** The bubble's outline: sheet, cut corner and tail as one closed path. */
export function bubblePath(g) {
  const c = corners(g);
  const r = n(g.sheet.radius);
  const arc = `A${r} ${r} 0 0 1`;
  return (
    `M${n(c.left + g.sheet.radius)} ${n(c.top)} H${n(c.foldX)} L${n(c.right)} ${n(c.foldY)} V${n(c.bottom - g.sheet.radius)} ` +
    `${arc} ${n(c.right - g.sheet.radius)} ${n(c.bottom)} H${n(c.tail[1][0])} L${n(c.tail[2][0])} ${n(c.tail[2][1])} V${n(c.bottom)} ` +
    `H${n(c.left + g.sheet.radius)} ${arc} ${n(c.left)} ${n(c.bottom - g.sheet.radius)} V${n(c.top + g.sheet.radius)} ` +
    `${arc} ${n(c.left + g.sheet.radius)} ${n(c.top)} Z`
  );
}

/** The turned-over corner. */
export function flapPath(g) {
  const c = corners(g);
  const r = n(c.flapRadius);
  return `M${n(c.foldX)} ${n(c.top)} L${n(c.right)} ${n(c.foldY)} H${n(c.foldX + c.flapRadius)} A${r} ${r} 0 0 1 ${n(c.foldX)} ${n(c.foldY - c.flapRadius)} Z`;
}

/** The gradient and the shadow, with ids under `id` so two marks can share a page. */
export function markDefs(g, id) {
  const stops = g.gradient.map((stop) => `<stop offset="${stop.at}" stop-color="${stop.colour}"/>`).join("");
  return (
    `<linearGradient id="${id}-tile" x1="0" y1="0" x2="1" y2="1">${stops}</linearGradient>` +
    `<filter id="${id}-shadow" x="-30%" y="-30%" width="160%" height="170%">` +
    `<feDropShadow dx="0" dy="${n(g.shadow.dy)}" stdDeviation="${n(g.shadow.blur / 2)}" flood-color="${PALETTE.shadow}" flood-opacity="${g.shadow.alpha}"/>` +
    `</filter>`
  );
}

/** The mark's shapes, back to front: tile, bubble, flap, dots. */
export function markShapes(g, id) {
  return [
    `<rect width="${g.units}" height="${g.units}" rx="${n(g.tile.radius)}" fill="url(#${id}-tile)"/>`,
    `<path d="${bubblePath(g)}" fill="${PALETTE.paper}" filter="url(#${id}-shadow)"/>`,
    `<path d="${flapPath(g)}" fill="${PALETTE.flap}"/>`,
    ...g.dots.map((d) => `<circle cx="${n(d.cx)}" cy="${n(d.cy)}" r="${n(d.r)}" fill="${d.colour}"/>`),
  ];
}

const XMLNS = "http://www.w3.org/2000/svg";
const GENERATED = "Written by `npm run logo` from the geometry in scripts/icons.mjs: change the numbers there, not this file.";

/** A standalone SVG file of the mark: assets/logo.svg (MARK) and assets/logo-small.svg (SMALL). */
export function markSvg(g, { id, about }) {
  return [
    `<svg xmlns="${XMLNS}" viewBox="0 0 ${g.units} ${g.units}" width="${g.units}" height="${g.units}" role="img" aria-labelledby="${id}-title">`,
    `  <title id="${id}-title">llm-office</title>`,
    `  <!-- ${about}`,
    `       ${GENERATED} -->`,
    `  <defs>${markDefs(g, id)}</defs>`,
    ...markShapes(g, id).map((shape) => `  ${shape}`),
    `</svg>`,
    ``,
  ].join("\n");
}

export const LOCKUP = Object.freeze({ width: 244, height: 80, mark: 80, textX: 98, baseline: 51, fontSize: 31 });
const FONT_STACK = "-apple-system, BlinkMacSystemFont, 'Segoe UI', system-ui, Roboto, 'Helvetica Neue', Arial, sans-serif";

/** The horizontal lockup: the mark, then "llm" in semibold and "-office" in regular weight. */
export function lockupSvg(theme) {
  const dark = theme === "dark";
  const id = dark ? "llm-lockup-dark" : "llm-lockup";
  const ink = dark ? PALETTE.inkOnDark : PALETTE.ink;
  return [
    `<svg xmlns="${XMLNS}" viewBox="0 0 ${LOCKUP.width} ${LOCKUP.height}" width="${LOCKUP.width}" height="${LOCKUP.height}" role="img" aria-labelledby="${id}-title">`,
    `  <title id="${id}-title">llm-office</title>`,
    `  <!-- The lockup for ${dark ? "dark" : "light"} backgrounds: the mark, then the wordmark in the system UI font, so no font`,
    `       is fetched or embedded. ${GENERATED} -->`,
    `  <defs>${markDefs(MARK, id)}</defs>`,
    `  <g transform="scale(${n(LOCKUP.mark / MARK.units)})">`,
    ...markShapes(MARK, id).map((shape) => `    ${shape}`),
    `  </g>`,
    `  <text x="${LOCKUP.textX}" y="${LOCKUP.baseline}" font-family="${FONT_STACK}" font-size="${LOCKUP.fontSize}" letter-spacing="-0.4" fill="${ink}"><tspan font-weight="600">llm</tspan><tspan font-weight="400">-office</tspan></text>`,
    `</svg>`,
    ``,
  ].join("\n");
}

/**
 * The pane's header mark: the small drawing as one line of inline SVG. No xmlns — the HTML
 * parser supplies the namespace, and an xmlns attribute would put an address into the page
 * that the network contract does not account for.
 */
export function paneMarkSvg() {
  const id = "pane-mark";
  return (
    `<svg viewBox="0 0 ${SMALL.units} ${SMALL.units}" width="20" height="20" aria-hidden="true" focusable="false">` +
    `<defs>${markDefs(SMALL, id)}</defs>${markShapes(SMALL, id).join("")}</svg>`
  );
}

// ────────────────────────────────────────────────────────────────────── the recipe

/** Every colour in the mark and the lockup, by the job it does. */
const PALETTE_ROLES = [
  ["Tile gradient, start (top left)", "indigo", PALETTE.indigo, ""],
  ["Tile gradient, middle", "violet", PALETTE.violet, ""],
  ["Tile gradient, end (bottom right)", "fuchsia", PALETTE.fuchsia, ""],
  ["Sheet and tail", "white", PALETTE.paper, ""],
  ["Fold", "pale violet", PALETTE.flap, ""],
  ["Dot 1: the spreadsheet", "emerald", PALETTE.emerald, ""],
  ["Dot 2: the document", "blue", PALETTE.blue, ""],
  ["Dot 3: the slides", "amber", PALETTE.amber, ""],
  ["Shadow under the sheet", "deep indigo", PALETTE.shadow, `at ${Math.round(MARK.shadow.alpha * 100)}% opacity`],
  ["Wordmark on a light background", "ink", PALETTE.ink, ""],
  ["Wordmark on a dark background", "near-white", PALETTE.inkOnDark, ""],
];

/** One drawing as numbered steps, every number read from its geometry. */
function recipeSteps(g) {
  const c = corners(g);
  const { sheet, tile, shadow, dots, units } = g;
  const at = (x, y) => `(${n(x)}, ${n(y)})`;
  const stops = g.gradient.map((stop) => `\`${stop.colour}\` at ${Math.round(stop.at * 100)}%`).join(", ");
  return [
    `1. **Canvas.** A square of ${units} × ${units} units, origin at the top left, y pointing down.`,
    `2. **Tile.** A rounded square that fills the canvas, corner radius ${n(tile.radius)} (${n((100 * tile.radius) / units)}% of the side). ` +
      `Fill it with a linear gradient from the top-left corner to the bottom-right corner: ${stops}.`,
    `3. **Sheet.** A rectangle from ${at(c.left, c.top)} to ${at(c.right, c.bottom)}, ${n(sheet.width)} wide and ${n(sheet.height)} tall, ` +
      `corners rounded at radius ${n(sheet.radius)}. The top-right corner is not rounded: it is cut off by a straight line ` +
      `from ${at(c.foldX, c.top)} to ${at(c.right, c.foldY)}.`,
    `4. **Tail.** A right triangle hanging from the sheet's bottom edge, upright side on the left: ` +
      `${at(...c.tail[0])}, ${at(...c.tail[1])} and the tip at ${at(...c.tail[2])}. Sheet and tail are one shape.`,
    `5. **Fill and shadow.** Fill that shape \`${PALETTE.paper}\`. Under it, a drop shadow: no sideways offset, ${n(shadow.dy)} down, ` +
      `Gaussian blur of standard deviation ${n(shadow.blur / 2)}, colour \`${PALETTE.shadow}\` at ${Math.round(shadow.alpha * 100)}% opacity.`,
    `6. **Fold.** The turned-over corner: the triangle ${at(c.foldX, c.top)}, ${at(c.right, c.foldY)}, ${at(c.foldX, c.foldY)}, ` +
      `with its inner corner at ${at(c.foldX, c.foldY)} rounded at radius ${n(c.flapRadius)}. Fill \`${PALETTE.flap}\`, no shadow.`,
    `7. **Dots.** Three circles of radius ${n(dots[0].r)} on one row, drawn last: ` +
      dots.map((d) => `\`${d.colour}\` centred at ${at(d.cx, d.cy)}`).join(", ") +
      `. Left to right they are always emerald, blue, amber.`,
    ``,
    `The sheet and tail as one SVG path, and the fold as another:`,
    ``,
    "```text",
    bubblePath(g),
    flapPath(g),
    "```",
  ];
}

/**
 * assets/logo-recipe.md: how to redraw the logo from nothing, and how to use it. The numbers
 * are read from MARK, SMALL, LOCKUP and PALETTE and the SVG blocks are the generated files, so
 * the recipe cannot describe a logo other than the one that ships.
 */
export function logoRecipe(svgs) {
  const fence = (svg) => ["```svg", svg.trimEnd(), "```"];
  const hex = (colour) => `rgb(${rgb(colour).join(", ")})`;
  const scale = n(LOCKUP.mark / MARK.units);
  return [
    `# The llm-office logo: an SVG recipe`,
    ``,
    `<!-- ${GENERATED} -->`,
    ``,
    `Everything needed to redraw the llm-office logo exactly, in any tool that draws vectors, and`,
    `the rules for using it. The finished files are beside this one; the recipe is for when a file`,
    `is not enough: a brand sheet, a slide master, a sticker, a sign, another drawing program.`,
    ``,
    `| File | Use it for |`,
    `| --- | --- |`,
    `| \`logo.svg\` | The mark, drawn on ${MARK.units} units. Anything larger than 32 px. |`,
    `| \`logo-small.svg\` | The mark, drawn on ${SMALL.units} units. 16 to 32 px. |`,
    `| \`logo-lockup.svg\` | The mark and the wordmark, on light backgrounds. |`,
    `| \`logo-lockup-dark.svg\` | The mark and the wordmark, on dark backgrounds. |`,
    ``,
    `## The idea`,
    ``,
    `A document that is also a speech bubble: a white sheet with its top-right corner folded over`,
    `and a tail at the bottom left, on a rounded tile that runs from indigo through violet to`,
    `fuchsia. On the sheet, three dots, a model typing, in emerald, blue and amber: a spreadsheet,`,
    `a document and slides, said by colour alone. No letters in the mark, no outlines, flat shapes.`,
    ``,
    `## Palette`,
    ``,
    `| Role | Colour | Hex | RGB |`,
    `| --- | --- | --- | --- |`,
    ...PALETTE_ROLES.map(([role, name, colour, note]) => `| ${role} | ${name} | \`${colour}\` | \`${hex(colour)}\`${note ? ` ${note}` : ""} |`),
    ``,
    `## The mark, on ${MARK.units} units`,
    ``,
    `Draw back to front, in this order.`,
    ``,
    ...recipeSteps(MARK),
    ``,
    `The whole drawing as one file (\`logo.svg\`). Paste it as it is:`,
    ``,
    ...fence(svgs.mark),
    ``,
    `## The small mark, on ${SMALL.units} units`,
    ``,
    `The same shapes, proportioned for few pixels: a bigger fold, and dots two pixels wide with a`,
    `pixel between them at 16 px. Every edge is on a half unit, so it lands on a pixel boundary at`,
    `32 px. Use it at 32 px and below; scaling the full mark down instead gives a blurred fold and`,
    `dots that run together.`,
    ``,
    ...recipeSteps(SMALL),
    ``,
    `The whole drawing as one file (\`logo-small.svg\`):`,
    ``,
    ...fence(svgs.small),
    ``,
    `## The lockup`,
    ``,
    `The mark with the name beside it.`,
    ``,
    `1. **Box.** ${LOCKUP.width} × ${LOCKUP.height} units.`,
    `2. **Mark.** The ${MARK.units}-unit mark at the left edge, scaled by ${scale} so that it is as tall as the box.`,
    `3. **Wordmark.** The text \`llm-office\`, all lower case, starting at x = ${LOCKUP.textX} with its baseline at y = ${LOCKUP.baseline}, ` +
      `${LOCKUP.fontSize} units high, letter spacing -0.4. \`llm\` is semibold (weight 600) and \`-office\` is regular (weight 400).`,
    `4. **Typeface.** The viewer's own interface font, so no font is fetched or embedded: \`${FONT_STACK}\`. ` +
      `For print, or anywhere the letterforms must not vary, set the wordmark in one face from that list and convert it to outlines.`,
    `5. **Colour.** \`${PALETTE.ink}\` on light backgrounds, \`${PALETTE.inkOnDark}\` on dark ones. The mark itself does not change.`,
    ``,
    `For light backgrounds (\`logo-lockup.svg\`):`,
    ``,
    ...fence(svgs.lockup),
    ``,
    `For dark backgrounds (\`logo-lockup-dark.svg\`):`,
    ``,
    ...fence(svgs.lockupDark),
    ``,
    `## Using it`,
    ``,
    `- **Size.** The small mark at 32 px and below, the full mark above that. Nothing smaller than 16 px.`,
    `- **Clear space.** Keep a margin of at least a quarter of the tile's side clear on every side of the mark, ` +
      `and a quarter of the box's height around the lockup.`,
    `- **Backgrounds.** The mark carries its own tile, so it sits on any background. Choose the lockup by the background's lightness.`,
    `- **Raster copies.** \`npm run build\` writes PNGs at ${ICON_SIZES.join(", ")} px into \`dist/\`. For any other size, export from the SVG that suits that size.`,
    `- **One colour.** There is no one-colour version of the mark. Where only one ink is available, set the name in type and leave the mark out.`,
    ``,
    `Do not recolour the tile or the dots, reorder the dots, stretch, rotate or skew the mark, add an`,
    `outline or a second shadow, remove the fold, the tail or a dot, put letters on the sheet, crop the`,
    `tile, or redraw the wordmark in capitals.`,
    ``,
    `## Changing it`,
    ``,
    `The geometry lives once, as numbers, in \`scripts/icons.mjs\`. Change the numbers there, then run`,
    `\`npm run logo\` (the SVG files, the pane's header mark and this recipe) and \`npm run build\` (the`,
    `PNG icons). \`test/logo.test.mjs\` fails if any of them is left stale.`,
    ``,
    `## Licence`,
    ``,
    `The logo is part of llm-office and is covered by the \`LICENSE\` file at the root of the`,
    `repository. That licence requires every fork, re-make, re-hash and directly inspired work to`,
    `keep this logo and to thank the author it names. Read it before using the logo for anything`,
    `that is not llm-office itself.`,
    ``,
  ].join("\n");
}

/** Every generated file, by path from the repository root. scripts/logo.mjs writes them. */
export function logoFiles() {
  const svgs = {
    mark: markSvg(MARK, { id: "llm-logo", about: "The llm-office mark at 96 units: a document that is also a speech bubble, and a model typing in it." }),
    small: markSvg(SMALL, { id: "llm-logo-small", about: "The llm-office mark at 16 units, for 16 and 32 px: every edge on a pixel boundary." }),
    lockup: lockupSvg("light"),
    lockupDark: lockupSvg("dark"),
  };
  return {
    "assets/logo.svg": svgs.mark,
    "assets/logo-small.svg": svgs.small,
    "assets/logo-lockup.svg": svgs.lockup,
    "assets/logo-lockup-dark.svg": svgs.lockupDark,
    "assets/logo-recipe.md": logoRecipe(svgs),
    "src/ui/logo.js": [
      `// The mark in the pane's header: the small drawing (assets/logo-small.svg) as inline SVG, so`,
      `// the header draws itself out of this file and the pane fetches nothing to show its logo.`,
      `// There is no xmlns on the <svg> and there must not be one: the HTML parser supplies the`,
      `// namespace, and the attribute would put an address into the page that the network contract`,
      `// does not account for.`,
      `//`,
      `// ${GENERATED}`,
      ``,
      `export const LOGO_MARK_SVG = ${JSON.stringify(paneMarkSvg())};`,
      ``,
    ].join("\n"),
  };
}
