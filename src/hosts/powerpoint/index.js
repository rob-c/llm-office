// PowerPoint host adapter.
//
// The thinnest Office.js surface of the four hosts. Template fidelity comes from
// duplicating an existing slide and substituting text, not from building slides
// from scratch — which is why `duplicate_slide` is a first-class verb.

import { HostError, CODES, asHostError } from "../../core/errors.js";
import { normaliseColour, normaliseColours } from "../../core/colour.js";
import { VERBS, asBoolean } from "../../core/verbs.js";
import { refuseExternalWrite } from "../../core/external.js";
import "./verbs.js"; // this host's part of the catalogue
import { pptAnchor, parseAnchor } from "../../core/citations.js";
import { fitToBudget, snapshotText, clip } from "../../core/snapshot.js";
import { pngDimensions } from "../../core/vision.js";

// How many slides to load per PowerPoint.run() chunk in outlineOf: avoids PowerPoint RichApi
// payload/COM failures on real multi-slide decks, and isolates any failure to a fresh context.
const OUTLINE_CHUNK = 8;
const READ_SLIDES_MAX = 20;
const READ_SLIDES_DEFAULT = 10;

export const LIMITS = { slides: 5, chars: 4000, shapes: 40 };
// How big a deck gets before it is handled differently (docs/09 §4.6): past `warn` the
// user and the model are told whole-deck work will be slow; past `refuse` a whole-deck
// verb must be given a range. `outline` is how many slides the per-turn snapshot lists.
export const DECK = { warn: 100, refuse: 200, outline: 40 };

// A standard widescreen slide, in points. A shape placed or moved here has to stay inside it.
export const SLIDE = { width: 960, height: 540 };

/** Parse a non-negative integer (number or digit-only string), or return null. */
function parseNonNegInt(value) {
  if (typeof value === "number") return Number.isInteger(value) && value >= 0 ? value : null;
  if (typeof value === "string" && /^\d+$/.test(value.trim())) return Number(value.trim());
  return null;
}

/** Parse a finite numeric coordinate/size, rejecting "", booleans, and NaN. */
function parseCoord(raw, fallback, name) {
  if (raw === undefined || raw === null) return fallback;
  if (typeof raw === "boolean" || (typeof raw === "string" && raw.trim() === "")) {
    throw new HostError(CODES.INVALID, `${name} must be a finite number; got ${JSON.stringify(raw)}`);
  }
  const n = Number(raw);
  if (!Number.isFinite(n)) {
    throw new HostError(CODES.INVALID, `${name} must be a finite number; got ${JSON.stringify(raw)}`);
  }
  return n;
}

/** Validate a font size in points: null/undefined/"" -> undefined; else finite 1..4000. */
function normaliseFontSize(value, name = "font_size") {
  if (value === undefined || value === null || (typeof value === "string" && value.trim() === "")) return undefined;
  const n = typeof value === "boolean" ? NaN : Number(value);
  if (!Number.isFinite(n) || n < 1 || n > 4000) {
    throw new HostError(CODES.INVALID, `${name} must be a positive number between 1 and 4000 points; got ${JSON.stringify(value)}`);
  }
  return n;
}

/**
 * The slides a whole-deck verb covers: all of them, or `from`…`to` (indexes from 0,
 * inclusive). A span of more than DECK.refuse slides is refused with the way to ask
 * for less — every slide costs a round trip to PowerPoint, and a model that has read
 * 300 slides has no room left to think about them.
 */
export function deckSpan(total, args = {}, what = "this") {
  const whole = args.from == null && args.to == null;
  const from = args.from == null ? 0 : parseNonNegInt(args.from);
  const rawTo = args.to == null ? total - 1 : parseNonNegInt(args.to);
  if (from === null || (args.to != null && rawTo === null)) {
    throw new HostError(CODES.INVALID, `from and to are slide indexes from 0, with from no greater than to; the deck has ${total} slides`);
  }
  const to = Math.min(total - 1, rawTo);
  if (total > 0 && from > to) {
    throw new HostError(CODES.INVALID, `from and to are slide indexes from 0, with from no greater than to; the deck has ${total} slides`);
  }
  if (to - from + 1 > DECK.refuse) {
    throw new HostError(CODES.TOO_LARGE, `${whole ? `this deck has ${total} slides` : `slides ${from + 1}–${to + 1} are ${to - from + 1} slides`}, and ${what} covers at most ${DECK.refuse} at a time. Give a range with from and to (slide indexes from 0), for example from: 0, to: ${DECK.refuse - 1}, and work through the deck in parts.`);
  }
  return { from, to, whole };
}

// PowerPoint.ThemeColor, the ones a theme defines.
const THEME_COLOURS = ["Dark1", "Light1", "Dark2", "Light2", "Accent1", "Accent2", "Accent3", "Accent4", "Accent5", "Accent6", "Hyperlink", "FollowedHyperlink"];

// Verbs that add one named shape to a slide: undone by deleting that shape.
const ADDS_SHAPE = new Set(["ppt.add_text_box", "ppt.add_table", "ppt.add_shape", "ppt.set_slide_background", "ppt.add_image", "ppt.add_chart"]);
// Composite builder verbs that add multiple shapes to a slide: undone by deleting all of them.
const ADDS_SHAPES = new Set(["ppt.add_callout_card", "ppt.add_card_grid", "ppt.add_process_flow", "ppt.add_timeline"]);

// The catalogue's shape names → PowerPoint.GeometricShapeType.
const GEOMETRY = {
  rectangle: "Rectangle",
  rounded_rectangle: "RoundRectangle",
  ellipse: "Ellipse",
  diamond: "Diamond",
  triangle: "Triangle",
  right_arrow: "RightArrow",
  left_arrow: "LeftArrow",
  up_arrow: "UpArrow",
  down_arrow: "DownArrow",
  chevron: "Chevron",
  pentagon_arrow: "HomePlate",
  hexagon: "Hexagon",
  pentagon: "Pentagon",
  octagon: "Octagon",
  parallelogram: "Parallelogram",
  trapezoid: "Trapezoid",
  star: "Star5",
  heart: "Heart",
  cloud: "Cloud",
  donut: "Donut",
  plaque: "Plaque",
};

/** Normalise #RRGGBB, #RGB, or #AARRGGBB (rejecting alpha < ~15%) to #RRGGBB, or null. */
function normaliseHex6(color) {
  const str = String(color ?? "").trim().replace(/^#/, "");
  if (/^[0-9a-f]{6}$/i.test(str)) return `#${str.toUpperCase()}`;
  if (/^[0-9a-f]{3}$/i.test(str)) {
    return `#${str[0]}${str[0]}${str[1]}${str[1]}${str[2]}${str[2]}`.toUpperCase();
  }
  if (/^[0-9a-f]{8}$/i.test(str)) {
    if (parseInt(str.slice(0, 2), 16) < 38) return null;
    return `#${str.slice(2).toUpperCase()}`;
  }
  return null;
}

/** WCAG relative luminance of a hex colour (#RRGGBB, #RGB, #AARRGGBB), or null if invalid. */
function luminance(color) {
  const norm = normaliseHex6(color);
  if (!norm) return null;
  const hex = norm.slice(1);
  const lin = (i) => {
    const c = parseInt(hex.slice(i, i + 2), 16) / 255;
    return c <= 0.03928 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4;
  };
  return 0.2126 * lin(0) + 0.7152 * lin(2) + 0.0722 * lin(4);
}

/**
 * Black or white, whichever reads better on the fill (WCAG contrast). Without it a shape's
 * text keeps the theme's colour — white on a pale fill was unreadable in real PowerPoint.
 */
export function readableOn(fill) {
  const L = luminance(fill);
  if (L === null) return null;
  const DARK = "#1F1F1F"; // its luminance is about 0.0137
  return 1.05 / (L + 0.05) >= (L + 0.05) / (0.0137 + 0.05) ? "#FFFFFF" : DARK;
}

/** The WCAG contrast ratio of two colours: 1 (the same colour) to 21 (black on white). */
function contrastRatio(a, b) {
  const la = luminance(a);
  const lb = luminance(b);
  if (la === null || lb === null) return null;
  const [hi, lo] = la >= lb ? [la, lb] : [lb, la];
  return (hi + 0.05) / (lo + 0.05);
}

// Below this a text colour cannot be read on its fill (WCAG AA for large text).
const MIN_CONTRAST = 3;
// How far below the text it covers a moved shape is put, in points.
const COVER_GAP = 12;
// How much of a text shape's box a new shape has to cover before it is hiding the text.
const COVERED = 0.25;

// A bullet glyph typed into the text itself, which the placeholder then draws again:
// "• Uses labeled data" came out as "• • Uses labeled data" (seen live, 2026-12-01).
const TYPED_BULLET = /^[\s\u00a0]*[•·▪◦●▸‣■][\s\u00a0]*/;
// "-", "*", "–", and "—" are only bullets when whitespace follows, so "-5% growth" and
// "–12% YoY" keep their negative signs.
const TYPED_DASH = /^[\s\u00a0]*[-*–—][\s\u00a0]+/;

/**
 * One paragraph of bullet text without the glyph the model typed in front of it.
 *
 * Stripped once, and again while another glyph is still there: the live case was a line
 * that had been bulleted twice. A placeholder that draws its own bullet then shows one.
 */
function withoutTypedBullet(line) {
  let text = String(line ?? "");
  for (let pass = 0; pass < 3; pass++) {
    const next = text.replace(TYPED_BULLET, "").replace(TYPED_DASH, "");
    if (next === text) break;
    text = next;
  }
  return text.trim();
}

/** Split text into paragraph UTF-16 spans, advancing by 2 for \r\n and 1 for \r or \n. */
function paragraphSpans(text) {
  const s = String(text);
  const spans = [];
  const re = /\r\n|\r|\n/g;
  let start = 0;
  let m;
  while ((m = re.exec(s)) !== null) {
    spans.push({ offset: start, length: m.index - start });
    start = m.index + m[0].length;
  }
  spans.push({ offset: start, length: s.length - start });
  return spans;
}

const ALIGN_MAP = { left: "Left", center: "Center", centre: "Center", right: "Right", justify: "Justify" };

/** Normalise horizontal text alignment to a valid Office.js ParagraphHorizontalAlignment. */
function normaliseAlign(value) {
  if (value === undefined || value === null) return undefined;
  const mapped = ALIGN_MAP[String(value).trim().toLowerCase()];
  if (!mapped) throw new HostError(CODES.INVALID, `align must be Left, Center, Right, or Justify; got ${JSON.stringify(value)}`);
  return mapped;
}

/** Text colour, size and weight, and the border, as add_shape and add_text_box take them. */
function styleText(shape, { text_color, font_size, bold, fill }) {
  const font = shape.textFrame.textRange.font;
  const color = text_color ?? (fill ? readableOn(fill) : null);
  if (color) font.color = color;
  const size = normaliseFontSize(font_size, "font_size");
  if (size !== undefined) font.size = size;
  const isBold = asBoolean(bold, "bold");
  if (isBold !== undefined) font.bold = isBold;
}

/**
 * Keep a shape's text inside the shape, shrinking it rather than breaking a word in half.
 *
 * Live, 2026-12-01: "Measure / Reduce" in chevrons came out as "Measu/re" and "Reduc/e" —
 * the text did not fit and PowerPoint broke the words wherever the box ended. Because
 * Office.js defers property validation until `ctx.sync()`, each property is synced in its
 * own isolated try/catch *after* the shape itself has been committed so an unsupported
 * ShapeAutoSize on older builds never rolls back shape creation.
 */
async function fitTextInside(ctx, shape) {
  try {
    shape.textFrame.wordWrap = true;
    await ctx.sync();
  } catch { /* an older build: nothing to wrap with */ }
  try {
    shape.textFrame.autoSizeSetting = "AutoSizeTextToFitShape";
    await ctx.sync();
  } catch { /* no ShapeAutoSize here: the words can still wrap */ }
}
/** One TableCellProperties per cell: a header row, banded body rows, readable text on both. */
function tableCells(rows, cols, args) {
  const fontSize = normaliseFontSize(args.font_size, "font_size");
  return Array.from({ length: rows }, (_, r) => {
    const head = r === 0 && (args.header_fill !== undefined || args.header_text_color !== undefined);
    const fill = head ? args.header_fill : r > 0 && args.band_fill && r % 2 === 0 ? args.band_fill : undefined;
    const font = {};
    const color = head ? args.header_text_color ?? readableOn(fill) : args.text_color ?? (fill ? readableOn(fill) : null);
    if (color) font.color = color;
    if (head) font.bold = true;
    if (fontSize !== undefined) font.size = fontSize;
    const cell = {};
    if (fill) cell.fill = { color: fill };
    if (Object.keys(font).length) cell.font = font;
    return Array.from({ length: cols }, () => ({ ...cell, ...(cell.font ? { font: { ...cell.font } } : {}) }));
  });
}

function styleOutline(shape, outline) {
  if (outline === undefined) return;
  if (String(outline).toLowerCase() === "none") shape.lineFormat.visible = false;
  else {
    shape.lineFormat.visible = true;
    shape.lineFormat.color = String(outline);
  }
}

const NO_NOTES = "this version of PowerPoint has no speaker-notes API; put the point on the slide, or tell the user what to paste into the notes";
/** A slide without one is the commonest way a deck ends up unreadable (docs/09 §4.7). */
const NO_TITLE = "this slide has no title: give it one, because a slide a reader meets on its own says nothing without it. Use a layout with a title placeholder (list_layouts) for the next one, or put the title on with ppt.add_text_box";

/** A character is about 0.6 em wide, and a shape keeps 0.1 in (7.2 pt) clear on each side. */
const GLYPH_EM = 0.6;
const SHAPE_TEXT_INSET = 7.2;
/** Body text is 18 pt; below 9 pt a label is unreadable. */
const SHAPE_TEXT_MAX = 18;
const SHAPE_TEXT_MIN = 9;

/**
 * The font size to give a shape's text so its longest word still fits, and no smaller than
 * a person can read (docs/09 §4.7).
 *
 * Live, 2026-12-01: "Measure / Reduce" in chevrons came out "Measu/re", "Reduc/e" even with
 * the shrink-on-overflow setting on — real PowerPoint only applies ShapeAutoSize while the
 * shape is being edited, so the labels broke on the slide. The longest word decides the
 * size: a 160-point box holds an 18 pt "Measure" and nothing wider.
 */
const SHAPE_INSET = { chevron: 18, pentagon_arrow: 16, diamond: 20, triangle: 18 };
const CHROME_OR_MEDIA = /^(date|footer|slide\s*number|picture|image|chart|table|media)/i;
const TITLE_NAME = /(?:^|[^a-z])(title|headline|header)/i;
const TITLE_PRIORITY_TYPE = /^(textbox|placeholder)$/i;
const TITLE_CANDIDATE_LIMIT = 8;
const KPI_TOKEN = /^[$€£¥+\-–—]?\d[\d.,]*\s*(?:%|k|m|b|t|x|ms|s|hrs?|pts?)?$/i;

function fitFontSize(text, width, kind = null, height = null) {
  const paragraphs = String(text).split(/\r\n|\r|\n/);
  const longest = String(text)
    .split(/\s+/)
    .reduce((n, word) => Math.max(n, word.length), 0);
  const inset = SHAPE_INSET[kind] ?? SHAPE_TEXT_INSET;
  const inner = Number(width) - 2 * inset;
  // Nothing to fit (an empty label) or a box with no room inside it: the size it would have
  // had without this, so the result does not claim a shrink it did not make.
  if (!longest || !(inner > 0)) return null;
  let size = Math.max(SHAPE_TEXT_MIN, Math.min(SHAPE_TEXT_MAX, Math.floor(inner / (GLYPH_EM * longest))));
  if (height != null) {
    const innerH = Number(height) - 2 * SHAPE_TEXT_INSET;
    if (innerH > 0) {
      const linesAt = (pt) => {
        const cpl = Math.max(1, Math.floor(inner / (GLYPH_EM * pt)));
        return paragraphs.reduce((sum, p) => sum + Math.max(1, Math.ceil(p.trim().length / cpl)), 0);
      };
      while (size > SHAPE_TEXT_MIN && linesAt(size) * size * 1.25 > innerH) size -= 1;
    }
  }
  return size;
}

export function createPptAdapter({ PowerPoint = globalThis.PowerPoint, documentUrl = null, office = globalThis.Office, rasterize = null, imageTimeoutMs = 15000 } = {}) {
  const proto = PowerPoint?.Slide?.prototype;
  const notesMissing = Boolean(proto) && !("notesSlide" in proto);
  if (!PowerPoint) throw new Error("Office.js is not loaded (PowerPoint global is missing)");

  let version = 1;
  let queue = Promise.resolve();

  /**
   * Which slide did the caller mean?
   *
   * The catalogue names the same thing two ways: `read_slide`/`read_notes`/`duplicate_slide`
   * take `index`, and `set_notes`/`apply_layout`/`add_*` take `slide`. Both are zero-based
   * (`S.index` says so), so neither is wrong — but a model that sends the other name should
   * not be met with "there is no slide 2". Either name is accepted, same base, and `null`
   * means "nothing valid was named".
   */
  const targetIndex = (args = {}) => {
    const raw = args.index !== undefined && args.index !== null ? args.index : args.slide;
    return parseNonNegInt(raw);
  };

  const requireSlideIndex = (args = {}, field = "slide") => {
    const idx = targetIndex(args);
    if (idx === null) {
      const raw = args.index !== undefined && args.index !== null ? args.index : args.slide;
      throw new HostError(CODES.INVALID, `${field} must be a non-negative integer slide index; got ${JSON.stringify(raw)}`);
    }
    return idx;
  };

  const shapeIdOf = (shape) => (shape?.id !== undefined && shape?.id !== null && shape?.id !== "" ? String(shape.id) : null);
  const withId = (id) => (id ? { id } : {});
  const withShapeId = (id) => (id ? { shapeId: id } : {});
  const withSlideId = (id) => (id ? { slideId: id } : {});
  const shapeRef = (res) => ({ shape: res.shape, ...withId(res.id) });

  const toNull = () => null;

  const findShapeIndex = (items, target, targetId = null) => {
    const id = targetId !== undefined && targetId !== null ? String(targetId) : null;
    if (id !== null) {
      const byId = items.findIndex((s) => shapeIdOf(s) === id);
      if (byId >= 0) return byId;
      if (items.some((s) => shapeIdOf(s) !== null)) return -1;
    }
    if (target !== undefined && target !== null) {
      const byTargetId = items.findIndex((s) => shapeIdOf(s) === String(target));
      if (byTargetId >= 0) return byTargetId;
      return items.findIndex((s) => s.name === target);
    }
    return -1;
  };

  const resolveSlide = (slides, index, slideId = null) => {
    if (slideId) {
      const idx = slides.items.findIndex((s) => s.id === slideId);
      if (idx >= 0) return { slide: slides.items[idx], index: idx };
      if (slides.items.some((s) => s?.id !== undefined && s?.id !== null && s?.id !== "")) {
        return { slide: undefined, index: -1 };
      }
    }
    return { slide: slides.items[index], index };
  };

  const run = async (fn) => {
    try {
      return await PowerPoint.run(async (ctx) => fn(ctx));
    } catch (err) {
      throw asHostError(err);
    }
  };

  const readItems = (slide) => {
    try {
      return slide.shapes?.items ?? [];
    } catch {
      return [];
    }
  };

  const shapeName = (shape) => {
    try {
      return String(shape?.name ?? "");
    } catch {
      return "";
    }
  };

  const textOf = (shape) => {
    try {
      return String(shape?.textFrame?.textRange?.text ?? "").trim();
    } catch {
      return "";
    }
  };

  const titleCandidates = (shapes) => {
    const indexes = [];
    for (let i = 0; i < shapes.length; i += 1) {
      if (!textless(shapes[i]) && !CHROME_OR_MEDIA.test(shapeName(shapes[i]))) indexes.push(i);
    }
    const named = [];
    const textBoxes = [];
    const rest = [];
    for (const i of indexes) {
      const name = shapeName(shapes[i]);
      const kind = kindOf(shapes[i]);
      if (TITLE_NAME.test(name)) named.push(i);
      else if (TITLE_PRIORITY_TYPE.test(kind) || /^text\s*box|placeholder/i.test(name)) textBoxes.push(i);
      else rest.push(i);
    }
    return [...named, ...textBoxes, ...rest];
  };

  /**
   * Read one chunk of slides in a single fresh PowerPoint.run(). If anything in this batch
   * throws (e.g. a shape without a textFrame or an unreadable slide), this context is
   * discarded and the caller falls back to fresh per-slide PowerPoint.run() calls.
   */
  async function readOutlineChunk(from, to) {
    return run(async (ctx) => {
      const slides = ctx.presentation.slides;
      slides.load("items/id");
      await ctx.sync();
      const batch = slides.items.slice(from, to + 1);
      for (const s of batch) s.shapes.load("items/name,items/type");
      await ctx.sync();
      const slideShapes = batch.map(readItems);
      const slideCandidates = slideShapes.map((shapes) => titleCandidates(shapes).slice(0, TITLE_CANDIDATE_LIMIT).map((idx) => shapes[idx]));
      const toLoad = slideCandidates.flat();
      if (toLoad.length) {
        for (const shape of toLoad) shape.load?.("textFrame/textRange/text");
        await ctx.sync();
      }
      return batch.map((_, n) => ({
        index: from + n,
        title: slideCandidates[n].map(textOf).find(Boolean) || "(untitled)",
        shapes: slideShapes[n].length,
      }));
    });
  }

  /**
   * Resilient single-slide reader: each Office.js sync runs in its own fresh PowerPoint.run()
   * so a failed sync never poisons subsequent slides or shapes.
   */
  async function readOutlineSlide(index) {
    let shapeInfo = null;
    for (const props of ["items/name,items/type", "items/name"]) {
      try {
        shapeInfo = await run(async (ctx) => {
          const slides = ctx.presentation.slides;
          slides.load("items/id");
          await ctx.sync();
          const slide = slides.items[index];
          if (!slide) return { count: 0, candidates: [] };
          slide.shapes.load(props);
          await ctx.sync();
          const shapes = readItems(slide);
          return { count: shapes.length, candidates: titleCandidates(shapes).slice(0, TITLE_CANDIDATE_LIMIT) };
        });
        break;
      } catch { /* try narrower shape load in a fresh context */ }
    }
    if (!shapeInfo) return { index, title: "(untitled)", shapes: 0 };

    let title = "";
    for (const shapeIdx of shapeInfo.candidates) {
      try {
        const text = await run(async (ctx) => {
          const slides = ctx.presentation.slides;
          slides.load("items/id");
          await ctx.sync();
          const slide = slides.items[index];
          slide.shapes.load("items/name");
          await ctx.sync();
          const shape = readItems(slide)[shapeIdx];
          if (!shape) return "";
          shape.load?.("textFrame/textRange/text");
          await ctx.sync();
          return textOf(shape);
        });
        if (text) {
          title = text;
          break;
        }
      } catch { /* this shape has no readable textFrame; try the next candidate in a fresh context */ }
    }
    return { index, title: title || "(untitled)", shapes: shapeInfo.count };
  }

  /**
   * Titles and shape counts for a run of slides. `count` is always the whole deck's.
   *
   * @param {{from?: number, to?: number}} args
   * @param {{clamp?: number}} [o]  take at most this many from the start instead of refusing
   */
  async function outlineOf(args = {}, { clamp = 0 } = {}) {
    const total = await run(async (ctx) => {
      const slides = ctx.presentation.slides;
      slides.load("items/id");
      await ctx.sync();
      return slides.items.length;
    });
    const span = clamp ? { from: 0, to: Math.min(total, clamp) - 1, whole: true } : deckSpan(total, args, "the outline");
    const outline = [];
    for (let start = span.from; start <= span.to; start += OUTLINE_CHUNK) {
      const end = Math.min(span.to, start + OUTLINE_CHUNK - 1);
      try {
        outline.push(...(await readOutlineChunk(start, end)));
      } catch {
        for (let i = start; i <= end; i += 1) {
          outline.push(await readOutlineSlide(i));
        }
      }
    }
    return { count: total, outline, ...(span.whole && outline.length === total ? {} : { from: span.from, to: span.to }) };
  }

  const impl = {
    async "ppt.snapshot"(args = {}) {
      return outlineOf(args);
    },

    async "ppt.read_slide"(args = {}) {
      const index = requireSlideIndex(args, "index");
      const includeNotes = asBoolean(args.include_notes, "include_notes") ?? false;
      return run(async (ctx) => {
        const slides = ctx.presentation.slides;
        slides.load("items/id");
        await ctx.sync();
        const slide = slides.items[index];
        if (!slide) throw new HostError(CODES.BOUNDS, `there is no slide ${index + 1}`);
        const allItems = await namedShapes(ctx, slide);
        const truncated = allItems.length > LIMITS.shapes;
        const items = allItems.slice(0, LIMITS.shapes);
        const texts = await textsOf(ctx, items);
        const shapes = [];
        for (let i = 0; i < items.length; i += 1) {
          const s = items[i];
          if (texts[i] !== null) {
            shapes.push({ name: s.name, text: clip(texts[i], LIMITS.chars) });
            continue;
          }
          const kind = kindOf(s);
          if (kind === "table") {
            const rows = await tableValuesOf(ctx, s);
            if (rows) {
              const joined = rows.map((row) => row.join(" | ")).join("\n");
              shapes.push({ name: s.name, kind, rows, text: clip(joined, LIMITS.chars) });
              continue;
            }
          }
          if (kind === "group") {
            const children = await groupTextsOf(ctx, s);
            if (children?.length) {
              shapes.push({ name: s.name, kind, children, text: clip(children.map((c) => c.text).join("\n"), LIMITS.chars) });
              continue;
            }
          }
          shapes.push({ name: s.name, kind, text: "" });
        }
        let notes = null;
        if (includeNotes && slide.notesSlide) {
          try {
            slide.notesSlide.load("body/text");
            await ctx.sync();
            notes = slide.notesSlide.body?.text ?? "";
          } catch {
            notes = null;
          }
        }
        return {
          index,
          shapes,
          notes,
          anchor: pptAnchor(index),
          ...(truncated ? { total_shapes: allItems.length, truncated: true } : {}),
        };
      });
    },

    async "ppt.read_slides"(args = {}) {
      const includeNotes = asBoolean(args.include_notes, "include_notes") ?? false;
      const total = await run(async (ctx) => {
        const slides = ctx.presentation.slides;
        slides.load("items/id");
        await ctx.sync();
        return slides.items.length;
      });
      if (total === 0) return { count: 0, from: 0, to: -1, slides: [] };
      const from = args.from == null ? 0 : parseNonNegInt(args.from);
      const rawTo = args.to != null ? parseNonNegInt(args.to) : from !== null ? Math.min(total - 1, from + READ_SLIDES_DEFAULT - 1) : null;
      if (from === null || rawTo === null || from >= total || rawTo < from) {
        throw new HostError(CODES.INVALID, `from and to must be valid slide indexes (0..${total - 1}) with from <= to`);
      }
      const to = Math.min(total - 1, rawTo);
      if (to - from + 1 > READ_SLIDES_MAX) {
        throw new HostError(
          CODES.TOO_LARGE,
          `ppt.read_slides reads at most ${READ_SLIDES_MAX} slides per call (asked for ${to - from + 1}); pass from: ${from}, to: ${from + READ_SLIDES_MAX - 1} and continue in chunks.`,
        );
      }
      const slides = [];
      for (let i = from; i <= to; i += 1) {
        try {
          slides.push(await impl["ppt.read_slide"]({ index: i, include_notes: includeNotes }));
        } catch (err) {
          slides.push({ index: i, shapes: [], notes: null, anchor: pptAnchor(i), error: err?.message ?? String(err) });
        }
      }
      return {
        count: total,
        from,
        to,
        slides,
        ...(to < total - 1 ? { next_from: to + 1 } : {}),
      };
    },

    async "ppt.list_layouts"() {
      return run(async (ctx) => {
        const { masters, entries } = await allLayouts(ctx);
        const multi = masters.length > 1;
        return {
          layouts: entries.map(({ master, layout }, index) => ({
            index,
            id: layout.id,
            name: layout.name,
            ...(multi ? { master: master.name ?? master.id } : {}),
          })),
        };
      });
    },

    async "ppt.list_shapes"(args = {}) {
      const index = requireSlideIndex(args, "index");
      return run(async (ctx) => {
        const slides = ctx.presentation.slides;
        slides.load("items/id");
        await ctx.sync();
        const slide = slides.items[index];
        if (!slide) throw new HostError(CODES.BOUNDS, `there is no slide ${index + 1}`);
        slide.shapes.load("items/id,items/name,items/type");
        await ctx.sync();
        return {
          index,
          shapes: slide.shapes.items.map((s) => {
            const id = shapeIdOf(s);
            return { ...withId(id), name: s.name, type: s.type };
          }),
        };
      });
    },

    async "ppt.read_notes"(args = {}) {
      const slideIdx = requireSlideIndex(args, "index");
      return run(async (ctx) => {
        const slide = await slideAt(ctx, slideIdx);
        if (!slide.notesSlide) throw new HostError(CODES.UNSUPPORTED, NO_NOTES);
        try {
          slide.notesSlide.load("body/text");
          await ctx.sync();
        } catch {
          throw new HostError(CODES.UNSUPPORTED, NO_NOTES);
        }
        if (!slide.notesSlide.body) throw new HostError(CODES.UNSUPPORTED, NO_NOTES);
        return { slide: slideIdx, notes: slide.notesSlide.body.text ?? "" };
      });
    },

    async "ppt.read_theme"() {
      return run(async (ctx) => {
        const { masters, entries } = await allLayouts(ctx);
        const master = masters[0];
        const colours = await themeColours(ctx, master);
        let multiMasters = null;
        if (masters.length > 1) {
          multiMasters = [];
          for (let idx = 0; idx < masters.length; idx += 1) {
            const m = masters[idx];
            multiMasters.push({
              id: m.id,
              name: m.name ?? null,
              layouts: (m.layouts.items ?? []).map((l) => l.name),
              colours: idx === 0 ? colours : await themeColours(ctx, m),
            });
          }
        }
        return {
          master: master.name ?? null,
          layouts: entries.map(({ layout }) => layout.name),
          ...(multiMasters ? { masters: multiMasters } : {}),
          colours,
          fonts: null,
          note: colours ? "Theme fonts are not exposed to add-ins; read_slide shows the text as it is." : "This version of PowerPoint does not expose theme colours to add-ins (it needs PowerPointApi 1.10).",
        };
      });
    },

    async "ppt.apply_layout"(args = {}) {
      const slideIdx = requireSlideIndex(args, "slide");
      return run(async (ctx) => {
        const slide = await slideAt(ctx, slideIdx, args.slideId);
        if (typeof slide.applyLayout !== "function") throw new HostError(CODES.UNSUPPORTED, "changing a slide's layout needs PowerPointApi 1.8");
        slide.layout.load("id,name");
        await ctx.sync();
        const before = slide.layout.name;
        let masterId = null;
        try {
          slide.slideMaster?.load?.("id");
          await ctx.sync();
          masterId = slide.slideMaster?.id ?? null;
        } catch { /* older build without slide.slideMaster */ }
        const preferredMasterId = args.master_id ?? masterId;
        const { layout } = await layoutNamed(ctx, args.layout, {
          preferredMasterId,
          layoutId: args.layout_id,
          sameMasterOnly: Boolean(preferredMasterId),
        });
        slide.applyLayout(layout);
        await ctx.sync();
        return { slide: slideIdx, layout: layout.name, before };
      });
    },

    async "ppt.add_chart"(args = {}) {
      // Validate target slide index before doing any chart rendering work.
      const slideIdx = requireSlideIndex(args, "slide");
      // The chart drawing code arrives with the first chart: most decks never ask for one.
      const { chartSpec, chartSvg, rasterize: drawPng } = await import("./chart.js");
      let spec;
      try {
        spec = chartSpec(args);
      } catch (err) {
        throw new HostError(CODES.INVALID, err.message);
      }
      const size = await getSlideSize();
      const width = Math.round(parseCoord(args.width, Math.min(640, size.width - 80), "width"));
      const height = Math.round(parseCoord(args.height, Math.min(360, size.height - 160), "height"));
      if (!(width >= 160 && width <= size.width) || !(height >= 120 && height <= size.height)) {
        throw new HostError(CODES.INVALID, `a chart is 160–${size.width} points wide and 120–${size.height} high: a slide is ${size.width} by ${size.height}`);
      }
      const left = args.left !== undefined && args.left !== null ? parseCoord(args.left, 0, "left") : Math.max(0, Math.round((size.width - width) / 2));
      const top = args.top !== undefined && args.top !== null ? parseCoord(args.top, 0, "top") : Math.max(0, Math.min(120, size.height - height));
      if (left < 0 || top < 0 || left + width > size.width || top + height > size.height) {
        throw new HostError(CODES.INVALID, `chart placement (${left}, ${top}, ${width}×${height}) must fit inside the ${size.width}×${size.height} slide`);
      }
      // Colours as the model wrote them ("1B5E20", "#1b5e20", "#7B4") — refused, with the
      // shape to use, only when they are not a colour at all.
      const asked = normaliseColours(args.colors, "colors") ?? [];
      const background = normaliseColour(args.background, "background");
      const ink = normaliseColour(args.text_color, "text_color");
      // The colours asked for; else the target slide's master accents (falling back to masters[0]).
      const colours = asked.length
        ? null
        : await run(async (ctx) => {
            const masters = await allMasters(ctx);
            let targetMaster = masters[0];
            try {
              const slide = await slideAt(ctx, slideIdx);
              if (slide.slideMaster?.load) {
                slide.slideMaster.load("id");
                await ctx.sync();
                const matched = masters.find((m) => m.id === slide.slideMaster.id);
                if (matched) targetMaster = matched;
              }
            } catch { /* fall back to masters[0] */ }
            return themeColours(ctx, targetMaster);
          }).catch(toNull);
      const palette = asked.length ? asked : colours ? ["accent1", "accent2", "accent3", "accent4", "accent5", "accent6"].map((k) => colours[k]).filter(Boolean) : [];
      const look = {
        width,
        height,
        ...(asked.length || palette.length >= 3 ? { palette } : {}),
        ...(background ? { paper: background } : {}),
        ...(ink ? { ink } : background ? { ink: readableOn(background) } : {}),
      };
      const svg = chartSvg(spec, look);
      let base64;
      try {
        base64 = await (rasterize ? rasterize(svg, width, height) : drawPng(spec, look));
      } catch (err) {
        throw new HostError(CODES.UNSUPPORTED, `the chart could not be drawn here: ${err.message}`);
      }
      const placed = await impl["ppt.add_image"]({ slide: slideIdx, base64, left, top, width, height });
      // A chart is a picture: it covers what a picture covers, and says so the same way.
      return {
        slide: placed.slide,
        ...withSlideId(placed.slideId),
        ...(placed.id ? { id: placed.id } : {}),
        ...(placed.shape ? { shape: placed.shape } : {}),
        chart_type: spec.type,
        categories: spec.categories.length,
        series: spec.series.length,
        as: "picture",
        colours: asked.length ? "as asked" : palette.length >= 3 ? "the deck's theme" : "default",
        ...(placed.covers ? { covers: placed.covers, ...(placed.fix ? { fix: placed.fix } : {}), hint: placed.hint } : {}),
      };
    },

    async "ppt.find_text"(args = {}) {
      const query = String(args.query ?? "");
      if (!query) throw new HostError(CODES.INVALID, "find_text needs something to look for");
      let max = 30;
      if (args.max !== undefined && args.max !== null) {
        const rawMax = parseNonNegInt(args.max);
        if (rawMax === null || rawMax < 1) {
          throw new HostError(CODES.INVALID, `max must be a positive integer (>= 1); got ${JSON.stringify(args.max)}`);
        }
        max = Math.min(rawMax, 100);
      }
      const total = await run(async (ctx) => {
        const slides = ctx.presentation.slides;
        slides.load("items/id");
        await ctx.sync();
        return slides.items.length;
      });
      const span = deckSpan(total, args, "a search");
      const hits = [];
      const errors = [];
      const completed = new Set();
      const lowerQuery = query.toLowerCase();

      const searchSlideInCtx = async (ctx, slide, index) => {
        const items = [...(await namedShapes(ctx, slide))];
        const texts = await textsOf(ctx, items);
        const slideHits = [];
        const remaining = () => max - hits.length - slideHits.length;
        for (let n = 0; n < items.length && remaining() > 0; n += 1) {
          const shape = items[n];
          if (texts[n] !== null) {
            const text = texts[n];
            const at = text.toLowerCase().indexOf(lowerQuery);
            if (at !== -1) {
              slideHits.push({ slide: index, shape: shape.name, text: clip(text.slice(Math.max(0, at - 40)), 160), anchor: pptAnchor(index, shape.name) });
            }
          } else if (kindOf(shape) === "table") {
            const rows = await tableValuesOf(ctx, shape);
            if (!rows) continue;
            for (let r = 0; r < rows.length && remaining() > 0; r += 1) {
              for (let c = 0; c < rows[r].length && remaining() > 0; c += 1) {
                const cellText = rows[r][c];
                const at = cellText.toLowerCase().indexOf(lowerQuery);
                if (at !== -1) {
                  slideHits.push({
                    slide: index,
                    shape: shape.name,
                    row: r,
                    col: c,
                    text: clip(cellText.slice(Math.max(0, at - 40)), 160),
                    anchor: pptAnchor(index, shape.name),
                  });
                }
              }
            }
          } else if (kindOf(shape) === "group") {
            const children = await groupTextsOf(ctx, shape);
            if (!children) continue;
            for (const child of children) {
              if (remaining() <= 0) break;
              const at = child.text.toLowerCase().indexOf(lowerQuery);
              if (at !== -1) {
                slideHits.push({
                  slide: index,
                  shape: shape.name,
                  child: child.name,
                  text: clip(child.text.slice(Math.max(0, at - 40)), 160),
                  anchor: pptAnchor(index, shape.name),
                });
              }
            }
          }
        }
        hits.push(...slideHits);
        completed.add(index);
      };

      for (let start = span.from; start <= span.to && hits.length < max; start += OUTLINE_CHUNK) {
        const end = Math.min(span.to, start + OUTLINE_CHUNK - 1);
        try {
          await run(async (ctx) => {
            const slides = ctx.presentation.slides;
            slides.load("items/id");
            await ctx.sync();
            for (let index = start; index <= end && hits.length < max; index += 1) {
              if (!completed.has(index) && slides.items[index]) await searchSlideInCtx(ctx, slides.items[index], index);
            }
          });
        } catch {
          for (let index = start; index <= end && hits.length < max; index += 1) {
            if (completed.has(index)) continue;
            try {
              await run(async (ctx) => {
                const slides = ctx.presentation.slides;
                slides.load("items/id");
                await ctx.sync();
                if (slides.items[index]) await searchSlideInCtx(ctx, slides.items[index], index);
              });
            } catch (err) {
              errors.push({ slide: index, error: err?.message ?? String(err) });
            }
          }
        }
      }
      return {
        query,
        hits,
        slides: total,
        ...(span.whole ? {} : { from: span.from, to: span.to }),
        ...(errors.length ? { errors } : {}),
      };
    },

    async "ppt.capture_slide"(args = {}) {
      const index = requireSlideIndex(args, "index");
      let width = 960;
      if (args.width !== undefined && args.width !== null) {
        const rawW = parseCoord(args.width, NaN, "width");
        if (rawW < 64) throw new HostError(CODES.INVALID, `width must be a finite number >= 64; got ${JSON.stringify(args.width)}`);
        width = Math.min(Math.round(rawW), 2048);
      }
      return run(async (ctx) => {
        const slides = ctx.presentation.slides;
        slides.load("items/id");
        await ctx.sync();
        const slide = slides.items[index];
        if (!slide) throw new HostError(CODES.BOUNDS, `there is no slide ${index + 1}`);
        if (typeof slide.getImageAsBase64 !== "function") {
          throw new HostError(CODES.UNSUPPORTED, "this PowerPoint build cannot render a slide as an image (needs PowerPointApi 1.8 with getImageAsBase64)");
        }
        const out = slide.getImageAsBase64({ width });
        await ctx.sync();
        const base64 = out.value ?? out;
        const dims = pngDimensions(base64);
        return {
          label: `slide ${index + 1}`,
          base64,
          mime: "image/png",
          width: dims ? dims.width : width,
          ...(dims ? { height: dims.height } : {}),
        };
      });
    },

    async "ppt.read_document_stats"() {
      const snap = await outlineOf({}, { clamp: DECK.refuse });
      const partial = snap.count > snap.outline.length;
      return { slides: snap.count, shapes: snap.outline.reduce((n, s) => n + s.shapes, 0), ...(partial ? { shapes_counted_on: `the first ${snap.outline.length} slides` } : {}) };
    },

    async "ppt.add_slide"(args = {}) {
      if (args.bullets !== undefined && args.bullets !== null && !Array.isArray(args.bullets)) {
        throw new HostError(CODES.INVALID, "bullets must be an array of strings");
      }
      let position = null;
      if (args.position !== undefined && args.position !== null) {
        position = parseNonNegInt(args.position);
        if (position === null) {
          throw new HostError(CODES.INVALID, `position must be a non-negative integer; got ${JSON.stringify(args.position)}`);
        }
      }
      const hasTitle = args.title !== undefined && args.title !== null && String(args.title) !== "";
      const titleStr = hasTitle ? String(args.title) : null;
      const hasBullets = Boolean(args.bullets?.length);
      return run(async (ctx) => {
        const presentation = ctx.presentation;
        const { master, layout } = await layoutNamed(ctx, args.layout, { allowDefault: true });
        // SlideCollection.add() returns nothing in PowerPoint: the new slide is appended,
        // so it is read back as the last one.
        const slides = presentation.slides;
        slides.add({ layoutId: layout.id, slideMasterId: master.id });
        await ctx.sync();
        slides.load("items/id");
        await ctx.sync();
        const slide = slides.items[slides.items.length - 1];
        const placedAs = {};
        if (hasTitle || hasBullets) {
          const size = await slideSizeOf(ctx);
          const shapes = await namedShapes(ctx, slide);
          // Skip textless shapes (logos/images/lines) and chrome/media placeholders so titles
          // and bullets never crash or spill into Date/Footer/Slide Number/Picture boxes.
          const textShapes = shapes.filter((s) => !textless(s) && !CHROME_OR_MEDIA.test(s.name));
          const namedTitle = textShapes.find((s) => TITLE_NAME.test(s.name));
          // Only claim a non-Title fallback shape when a title is actually being placed, so
          // a bullet-only slide never steals Content Placeholder 1 as an unused title slot.
          const titleShape = namedTitle ?? (hasTitle ? textShapes[0] : undefined);
          const bodyCandidates = textShapes.filter((s) => s !== titleShape);
          const bodyShape =
            bodyCandidates.find((s) => /content|body|subtitle|text\s*placeholder/i.test(s.name)) ??
            (shapes[1] && shapes[1] !== titleShape && !textless(shapes[1]) && !CHROME_OR_MEDIA.test(shapes[1].name) ? shapes[1] : undefined);
          // A layout without the placeholder (Blank, Title Only) used to drop the text without
          // a word, and the model reported a title that was not there (seen live, 2026-12-01).
          if (hasTitle) {
            if (titleShape) titleShape.textFrame.textRange.text = titleStr;
            else {
              const box = slide.shapes.addTextBox(titleStr, { left: 48, top: 28, width: size.width - 96, height: 64 });
              Object.assign(box.textFrame.textRange.font, { size: 36, bold: true });
              placedAs.title = "a text box (the layout has no title placeholder)";
            }
          }
          if (hasBullets) {
            // The placeholder draws its own bullet, so a typed one would be doubled; use "\r"
            // so PowerPoint creates one bulleted paragraph per item instead of soft line breaks.
            const bullets = args.bullets.map((item) => withoutTypedBullet(item).replace(/\r\n|\r|\n/g, " "));
            if (bodyShape) bodyShape.textFrame.textRange.text = bullets.join("\r");
            else {
              const box = slide.shapes.addTextBox(bullets.map((b) => `• ${b}`).join("\r"), { left: 48, top: 110, width: size.width - 96, height: Math.max(120, size.height - 160) });
              box.textFrame.textRange.font.size = 24;
              placedAs.bullets = "a text box (the layout has no body placeholder)";
            }
          }
          await ctx.sync();
          if (hasBullets && bodyShape) {
            try {
              bodyShape.textFrame.textRange.paragraphFormat.bulletFormat.visible = true;
              await ctx.sync();
            } catch { /* older build without bulletFormat */ }
          }
        }
        // Speaker notes, where this PowerPoint has an API for them. Where it does not,
        // say so in the result: a slide "with notes" that has none is the worst outcome.
        let notes = null;
        if (args.notes !== undefined && args.notes !== null && String(args.notes) !== "") {
          if (slide.notesSlide?.body) {
            try {
              slide.notesSlide.body.text = String(args.notes);
              await ctx.sync();
              notes = "written";
            } catch {
              notes = `not written: ${NO_NOTES}`;
            }
          } else {
            notes = `not written: ${NO_NOTES}`;
          }
        }
        // add() always appends; a position is honoured by moving the new slide there.
        let index = slides.items.length - 1;
        let positionNote = null;
        if (position !== null && position < index) {
          if (typeof slide.moveTo === "function") {
            slide.moveTo(position);
            await ctx.sync();
            index = position;
          } else {
            positionNote = "slide was added at the end because moving slides requires PowerPointApi 1.8";
          }
        }
        return {
          index,
          ...withSlideId(slide.id),
          layout: layout.name,
          title: titleStr,
          // A slide nobody titled reads as an unfinished one — the live deck built only of
          // shapes came out with no title at all and nothing said so (2026-12-01).
          ...(hasTitle ? {} : { note: NO_TITLE }),
          ...(Object.keys(placedAs).length ? { placed_as: placedAs } : {}),
          ...(notes ? { notes } : {}),
          ...(positionNote ? { position_note: positionNote } : {}),
        };
      });
    },

    async "ppt.duplicate_slide"(args = {}) {
      const from = requireSlideIndex(args, "index");
      let position = null;
      if (args.position !== undefined && args.position !== null) {
        position = parseNonNegInt(args.position);
        if (position === null) {
          throw new HostError(CODES.INVALID, `position must be a non-negative integer; got ${JSON.stringify(args.position)}`);
        }
      }
      return run(async (ctx) => {
        const slides = ctx.presentation.slides;
        slides.load("items/id");
        await ctx.sync();
        const source = slides.items[from];
        if (!source) throw new HostError(CODES.BOUNDS, `there is no slide ${from + 1}`);
        // There is no Slide.duplicate: a slide is copied by exporting it and inserting
        // the export straight after the original.
        if (typeof source.exportAsBase64 !== "function") {
          throw new HostError(CODES.UNSUPPORTED, "duplicating a slide needs PowerPointApi 1.8; add a new slide with the same layout instead");
        }
        const beforeIds = new Set(slides.items.map((s) => s.id));
        const exported = source.exportAsBase64();
        await ctx.sync();
        const payload = exported?.value ?? exported;
        ctx.presentation.insertSlidesFromBase64(payload, { formatting: "KeepSourceFormatting", targetSlideId: source.id });
        await ctx.sync();
        slides.load("items/id");
        await ctx.sync();
        const insertedIdx = slides.items.findIndex((s) => !beforeIds.has(s.id));
        let index = insertedIdx >= 0 ? insertedIdx : from + 1;
        const copy = slides.items[index];
        let positionNote = null;
        if (position !== null && position !== index && copy) {
          if (typeof copy.moveTo === "function") {
            const target = Math.min(position, slides.items.length - 1);
            copy.moveTo(target);
            await ctx.sync();
            index = target;
          } else {
            positionNote = "slide was duplicated after the source because moving slides requires PowerPointApi 1.8";
          }
        }
        return {
          from,
          index,
          ...withSlideId(copy?.id),
          ...(positionNote ? { position_note: positionNote } : {}),
        };
      });
    },

    async "ppt.delete_slide"(args = {}) {
      const requested = args.slideId ? targetIndex(args) : requireSlideIndex(args, "index");
      return run(async (ctx) => {
        const slides = ctx.presentation.slides;
        slides.load("items/id");
        await ctx.sync();
        const { slide, index } = resolveSlide(slides, requested, args.slideId);
        if (!slide) throw new HostError(CODES.BOUNDS, `there is no slide ${(requested ?? 0) + 1}`);
        slide.delete();
        await ctx.sync();
        return { index, deleted: index + 1 };
      });
    },

    async "ppt.move_slide"(args = {}) {
      const from = requireSlideIndex({ index: args.from }, "from");
      const rawTo = parseNonNegInt(args.to);
      if (rawTo === null) {
        throw new HostError(CODES.INVALID, `to must be a non-negative integer slide index; got ${JSON.stringify(args.to)}`);
      }
      return run(async (ctx) => {
        const slides = ctx.presentation.slides;
        slides.load("items/id");
        await ctx.sync();
        const slide = slides.items[from];
        if (!slide) throw new HostError(CODES.BOUNDS, `there is no slide ${from + 1}`);
        if (typeof slide.moveTo !== "function") {
          throw new HostError(CODES.UNSUPPORTED, "moving slides requires PowerPointApi 1.8");
        }
        const to = Math.min(slides.items.length - 1, rawTo);
        slide.moveTo(to);
        await ctx.sync();
        return { from, to };
      });
    },

    async "ppt.set_shape_text"(args = {}) {
      const slideIdx = requireSlideIndex(args, "slide");
      const text = args.text != null ? String(args.text) : "";
      return run(async (ctx) => {
        const shape = await shapeOn(ctx, slideIdx, args.shape, args.shapeId, args.slideId);
        assertTextShape(shape, "set_shape_text");
        shape.load("textFrame/textRange/text");
        await ctx.sync();
        const before = shape.textFrame.textRange.text;
        shape.textFrame.textRange.text = text;
        await ctx.sync();
        return { slide: slideIdx, shape: shape.name, before: clip(before, 120), anchor: pptAnchor(slideIdx, shape.name) };
      });
    },

    async "ppt.set_shape_bullets"(args = {}) {
      const slideIdx = requireSlideIndex(args, "slide");
      if (args._restore && typeof args._restore === "object") {
        return run(async (ctx) => {
          const shape = await shapeOn(ctx, slideIdx, args.shape, args.shapeId, args.slideId);
          assertTextShape(shape, "set_shape_bullets");
          const range = shape.textFrame.textRange;
          range.text = String(args._restore.text ?? "");
          await ctx.sync();
          if (typeof args._restore.bulletVisible === "boolean") {
            try {
              range.paragraphFormat.bulletFormat.visible = args._restore.bulletVisible;
              await ctx.sync();
            } catch { /* older build without bulletFormat */ }
          }
          if (Array.isArray(args._restore.levels) && args._restore.levels.length) {
            try {
              const spans = paragraphSpans(args._restore.text ?? "");
              spans.forEach(({ offset, length }, i) => {
                if (length && Number.isInteger(args._restore.levels[i])) {
                  range.getSubstring(offset, length).paragraphFormat.indentLevel = args._restore.levels[i];
                }
              });
              await ctx.sync();
            } catch { /* older build without indentLevel */ }
          }
          return { slide: slideIdx, shape: shape.name, restored: true };
        });
      }
      if (args.items !== undefined && !Array.isArray(args.items)) {
        throw new HostError(CODES.INVALID, "items must be an array of strings");
      }
      return run(async (ctx) => {
        const shape = await shapeOn(ctx, slideIdx, args.shape, args.shapeId);
        assertTextShape(shape, "set_shape_bullets");
        // A typed bullet glyph is stripped: the placeholder draws its own, and the model's
        // text arrived as "• • Uses labeled data" (seen live, 2026-12-01). Embedded newlines
        // are normalised to spaces so PowerPoint's CRLF collapse never shifts paragraph offsets.
        const items = (args.items ?? []).map((t) => withoutTypedBullet(t).replace(/\r\n|\r|\n/g, " "));
        const range = shape.textFrame.textRange;
        range.text = items.join("\r");
        await ctx.sync();
        // Ensure native bullet formatting matches items presence (hide bullets when clearing).
        try {
          range.paragraphFormat.bulletFormat.visible = items.length > 0;
          await ctx.sync();
        } catch { /* older build without bulletFormat */ }
        // Sub-points: each paragraph's indent level is set on its own stretch of the text
        // (PowerPointApi 1.10). When levels/level are omitted, reset indentLevel = 0 best-effort.
        const hasLevels = args.levels !== undefined || args.level !== undefined;
        const levels = items.map((_, i) => Math.max(0, Math.min(4, Number((Array.isArray(args.levels) ? args.levels[i] : args.level) ?? 0) || 0)));
        let indented = null;
        if (items.length) {
          try {
            let offset = 0;
            items.forEach((text, i) => {
              if (text.length) range.getSubstring(offset, text.length).paragraphFormat.indentLevel = levels[i];
              offset += text.length + 1;
            });
            await ctx.sync();
            if (hasLevels) indented = levels.filter((n) => n > 0).length;
          } catch {
            if (hasLevels) indented = "not applied: indenting bullets needs PowerPointApi 1.10";
          }
        }
        return { slide: slideIdx, shape: shape.name, bullets: items.length, ...(indented !== null ? { indented } : {}) };
      });
    },

    async "ppt.format_shape"(args = {}) {
      const slideIdx = requireSlideIndex(args, "slide");
      const colour = normaliseColour(args.color, "color");
      const fontSize = normaliseFontSize(args.size, "size");
      const bold = asBoolean(args.bold, "bold");
      const italic = asBoolean(args.italic, "italic");
      const align = normaliseAlign(args.align);
      return run(async (ctx) => {
        const shape = await shapeOn(ctx, slideIdx, args.shape, args.shapeId, args.slideId);
        assertTextShape(shape, "format_shape");
        shape.load("textFrame/textRange/font/bold,textFrame/textRange/font/italic,textFrame/textRange/font/size,textFrame/textRange/font/color");
        await ctx.sync();
        const font = shape.textFrame.textRange.font;
        const before = { bold: font.bold, italic: font.italic, size: font.size, color: font.color };
        if (bold !== undefined) font.bold = bold;
        if (italic !== undefined) font.italic = italic;
        if (fontSize !== undefined) font.size = fontSize;
        if (colour !== undefined) font.color = colour;
        // Alignment belongs to the text's paragraphs, not to the frame around them.
        if (align !== undefined) shape.textFrame.textRange.paragraphFormat.horizontalAlignment = align;
        await ctx.sync();
        // A colour can be unreadable on what the shape sits on: the slide's own background
        // is invisible to the model, and so is the banner it put there an hour ago.
        const warning = colour !== undefined
          ? await lowContrast(ctx, await slideAt(ctx, slideIdx, args.slideId), shape.name, colour, shapeIdOf(shape))
          : undefined;
        return { slide: slideIdx, shape: shape.name, before, ...(warning ?? {}) };
      });
    },

    async "ppt.delete_shape"(args = {}) {
      const slideIdx = requireSlideIndex(args, "slide");
      if (Array.isArray(args._shapes)) {
        return run(async (ctx) => {
          const slide = await shapesOf(ctx, slideIdx, args.slideId);
          const items = [...(await namedShapes(ctx, slide))];
          const deleted = [];
          for (const ref of [...args._shapes].reverse()) {
            const target = typeof ref === "object" && ref !== null ? ref.shape : ref;
            const targetId = typeof ref === "object" && ref !== null ? ref.id : null;
            const at = findShapeIndex(items, target, targetId);
            if (at >= 0) {
              items[at].delete();
              deleted.push(items[at].name);
              items.splice(at, 1);
            }
          }
          if (deleted.length) await ctx.sync();
          return { slide: slideIdx, deleted };
        });
      }
      return run(async (ctx) => {
        const shape = await shapeOn(ctx, slideIdx, args.shape, args.shapeId, args.slideId);
        shape.delete();
        await ctx.sync();
        return { slide: slideIdx, deleted: args.shape };
      });
    },

    async "ppt.add_text_box"(args = {}) {
      const slideIdx = requireSlideIndex(args, "slide");
      const fill = normaliseColour(args.fill, "fill");
      const textColour = normaliseColour(args.color ?? args.text_color, args.color !== undefined ? "color" : "text_color");
      const fontSize = normaliseFontSize(args.font_size, "font_size");
      const align = normaliseAlign(args.align);
      const bold = asBoolean(args.bold, "bold");
      const text = args.text != null ? String(args.text) : "";
      const box = {
        left: parseCoord(args.left, 40, "left"),
        top: parseCoord(args.top, 200, "top"),
        width: parseCoord(args.width, 400, "width"),
        height: parseCoord(args.height, 80, "height"),
      };
      if (box.left < 0 || box.top < 0 || !(box.width > 0) || !(box.height > 0)) {
        throw new HostError(CODES.INVALID, `text box needs left/top >= 0 and width/height > 0; got (${box.left}, ${box.top}, ${box.width}×${box.height})`);
      }
      return run(async (ctx) => {
        const size = await slideSizeOf(ctx);
        if (box.left + box.width > size.width || box.top + box.height > size.height) {
          throw new HostError(CODES.BOUNDS, `text box (${box.left}, ${box.top}, ${box.width}×${box.height}) must fit inside the ${size.width}×${size.height} slide`);
        }
        const slide = await shapesOf(ctx, slideIdx);
        if (typeof slide.shapes.addTextBox !== "function") {
          throw new HostError(CODES.UNSUPPORTED, "adding a text box needs PowerPointApi 1.4");
        }
        // Position and size are options of the call, in points.
        const shape = slide.shapes.addTextBox(text, box);
        if (fill) shape.fill.setSolidColor(fill);
        styleText(shape, { text_color: textColour, font_size: fontSize, bold, fill });
        shape.load("id,name");
        await ctx.sync();
        if (align) {
          try {
            shape.textFrame.textRange.paragraphFormat.horizontalAlignment = align;
            await ctx.sync();
          } catch { /* PowerPointApi 1.4-1.9 without horizontalAlignment */ }
        }
        // Text that does not fit breaks a word in half ("Measu/re"): wrap and shrink in
        // isolated post-sync calls so unsupported ShapeAutoSize never aborts shape creation.
        if (text) await fitTextInside(ctx, shape);
        const sid = shapeIdOf(shape);
        const report = await coverReport(ctx, slide, shape.name, slideIdx, sid);
        // A text box is a shape with text: its colour is checked against what is beneath it.
        const warning = text ? await lowContrast(ctx, slide, shape.name, await textColourOf(ctx, shape), sid) : undefined;
        return { slide: slideIdx, ...withSlideId(slide.id), ...withId(sid), shape: shape.name, text: clip(text, 80), ...(report ?? {}), ...(warning ?? {}) };
      });
    },

    async "ppt.add_shape"(args = {}) {
      const slideIdx = requireSlideIndex(args, "slide");
      const kind = args.shape;
      const fill = normaliseColour(args.fill, "fill");
      // "none" switches an outline off; anything else has to be a colour.
      const outline = normaliseColour(args.outline, "outline", { none: true });
      const textColour = normaliseColour(args.text_color ?? args.color, args.text_color !== undefined ? "text_color" : "color");
      const fontSize = normaliseFontSize(args.font_size, "font_size");
      const align = normaliseAlign(args.align);
      const bold = asBoolean(args.bold, "bold");
      const sendToBack = asBoolean(args.send_to_back, "send_to_back") ?? false;
      const hasText = args.text !== undefined && args.text !== null && String(args.text) !== "";
      const textStr = hasText ? String(args.text) : "";
      const box = {
        left: parseCoord(args.left, 40, "left"),
        top: parseCoord(args.top, 120, "top"),
        width: parseCoord(args.width, 160, "width"),
        height: parseCoord(args.height, kind === "line" ? 0 : 80, "height"),
      };
      if (kind !== "line" && !GEOMETRY[kind]) {
        throw new HostError(CODES.INVALID, `${kind} is not a shape this add-in can draw; use one of ${Object.keys(GEOMETRY).join(", ")}, line`);
      }
      if (
        box.left < 0 ||
        box.top < 0 ||
        (kind === "line" ? box.width < 0 || box.height < 0 || (box.width === 0 && box.height === 0) : !(box.width > 0) || !(box.height > 0))
      ) {
        throw new HostError(CODES.INVALID, `shape geometry needs finite non-negative coordinates and positive size; got (${box.left}, ${box.top}, ${box.width}×${box.height})`);
      }
      // A size chosen to fit the label, when the caller did not choose one: the shape cannot
      // rely on PowerPoint shrinking the text (docs/09 §4.7), so the longest word and height decide.
      const fitting = fontSize === undefined && hasText ? fitFontSize(textStr, box.width, kind, box.height) : null;
      return run(async (ctx) => {
        const size = await slideSizeOf(ctx);
        if (box.left + box.width > size.width || box.top + box.height > size.height) {
          throw new HostError(CODES.BOUNDS, `shape (${box.left}, ${box.top}, ${box.width}×${box.height}) must fit inside the ${size.width}×${size.height} slide`);
        }
        const slide = await shapesOf(ctx, slideIdx, args.slideId);
        const shapes = slide.shapes;
        let shape;
        if (kind === "line") {
          if (typeof shapes.addLine !== "function") throw new HostError(CODES.UNSUPPORTED, "drawing a line needs PowerPointApi 1.4");
          shape = shapes.addLine("Straight", box);
          styleOutline(shape, outline);
        } else {
          const type = GEOMETRY[kind];
          if (typeof shapes.addGeometricShape !== "function") throw new HostError(CODES.UNSUPPORTED, "drawing shapes needs PowerPointApi 1.4");
          shape = shapes.addGeometricShape(type, box);
          if (fill) shape.fill.setSolidColor(fill);
          if (hasText) {
            shape.textFrame.textRange.text = textStr;
            styleText(shape, { text_color: textColour, font_size: fitting ?? fontSize, bold, fill });
          }
          styleOutline(shape, outline);
        }
        if (sendToBack && typeof shape.setZOrder !== "function") {
          shape.delete();
          throw new HostError(CODES.UNSUPPORTED, "this PowerPoint cannot send a shape behind others (Shape.setZOrder); put the text inside the shape instead of behind it");
        }
        // Behind everything else on the slide: a banner behind a title, a slide-wide background.
        if (sendToBack) shape.setZOrder("SendToBack");
        shape.load("id,name");
        await ctx.sync();
        // Alignment and text-fit run in isolated post-sync blocks so PowerPointApi 1.4-1.9
        // builds without verticalAlignment / horizontalAlignment / autoSize never abort creation.
        if (kind !== "line" && hasText) {
          try {
            shape.textFrame.verticalAlignment = "Middle";
            await ctx.sync();
          } catch { /* older build without verticalAlignment */ }
          try {
            shape.textFrame.textRange.paragraphFormat.horizontalAlignment = align ?? "Center";
            await ctx.sync();
          } catch { /* older build without horizontalAlignment */ }
          await fitTextInside(ctx, shape);
        }
        const sid = shapeIdOf(shape);
        // What it was drawn on top of: a shape sent to the back is on top of nothing.
        const report = sendToBack ? null : await coverReport(ctx, slide, shape.name, slideIdx, sid);
        // …and whether the text in it can be read against what it sits on.
        const warning = kind !== "line" && hasText ? await lowContrast(ctx, slide, shape.name, await textColourOf(ctx, shape), sid) : undefined;
        return {
          slide: slideIdx,
          ...withSlideId(slide.id),
          ...withId(sid),
          shape: shape.name,
          kind,
          ...box,
          ...(fitting ? { font_size: fitting } : {}),
          ...(sendToBack ? { order: "behind everything else on the slide" } : {}),
          ...(report ?? {}),
          ...(warning ?? {}),
        };
      });
    },

    /**
     * Move one shape through the slide's stacking order.
     *
     * The model cannot see what is on top of what: sending a banner behind a title it has
     * already drawn is one call instead of delete-and-redraw, and undo puts the order back
     * (the previous stacking index is captured before the move).
     */
    async "ppt.arrange_shape"(args = {}) {
      const slideIdx = requireSlideIndex(args, "slide");
      const steps = { back: "SendToBack", front: "BringToFront", backward: "SendBackward", forward: "BringForward" };
      const hasAt = args.at !== undefined && args.at !== null;
      const atVal = hasAt ? parseNonNegInt(args.at) : null;
      const order = args.order !== undefined && args.order !== null ? String(args.order).trim().toLowerCase() : null;
      if (hasAt) {
        if (atVal === null) throw new HostError(CODES.INVALID, `at must be a non-negative integer; got ${JSON.stringify(args.at)}`);
      } else if (!order || !steps[order]) {
        throw new HostError(CODES.INVALID, `${args.order} is not a stacking order; use one of ${Object.keys(steps).join(", ")}`);
      }
      return run(async (ctx) => {
        const slide = await shapesOf(ctx, slideIdx, args.slideId);
        const items = await shapesOn(ctx, slide);
        const before = findShapeIndex(items, args.shape, args.shapeId);
        if (before < 0) {
          const names = items.map((s) => s.name).join(", ");
          throw new HostError(CODES.INVALID, `slide ${slideIdx + 1} has no shape “${args.shape}” (it has: ${names})`);
        }
        const shape = items[before];
        if (typeof shape.setZOrder !== "function") {
          throw new HostError(CODES.UNSUPPORTED, "this PowerPoint cannot reorder shapes (Shape.setZOrder); delete the shape and draw it again in the right order");
        }
        // `at` is the undo path only: the stacking index captured before the move, put back
        // one step at a time, because PowerPoint's API takes no index (a model never needs it).
        if (hasAt) {
          const target = Math.min(items.length - 1, atVal);
          for (let i = before; i < target; i++) shape.setZOrder("BringForward");
          for (let i = before; i > target; i--) shape.setZOrder("SendBackward");
        } else {
          shape.setZOrder(steps[order]);
        }
        await ctx.sync();
        // Where it ended up, read back: an index from 0 at the back of the slide.
        const sid = shapeIdOf(shape);
        const after = findShapeIndex(await shapesOn(ctx, slide), args.shape, sid);
        return { slide: slideIdx, shape: args.shape, order: hasAt ? "restored" : order, before, after };
      });
    },

    /**
     * Move or resize a shape already on the slide.
     *
     * Live, 2026-12-01: told that a new shape covered a title, a model could only delete and
     * redraw it — and left the overlap. Any of left, top, width, height may be given; the
     * rest stay as they are, so "sitting a little lower" is one number. Undo captures the
     * old box before the move and puts it back through the same verb.
     */
    async "ppt.move_shape"(args = {}) {
      const slideIdx = requireSlideIndex(args, "slide");
      if (Array.isArray(args._restore)) {
        return run(async (ctx) => {
          const slide = await shapesOf(ctx, slideIdx, args.slideId);
          const items = await shapesOn(ctx, slide);
          let restored = 0;
          for (const entry of args._restore) {
            const at = findShapeIndex(items, entry.shape, entry.shapeId);
            if (at < 0) continue;
            const s = items[at];
            if (entry.left !== undefined) s.left = entry.left;
            if (entry.top !== undefined) s.top = entry.top;
            if (entry.width !== undefined) s.width = entry.width;
            if (entry.height !== undefined) s.height = entry.height;
            restored += 1;
          }
          if (restored) await ctx.sync();
          return { slide: slideIdx, restored };
        });
      }
      const BOX = ["left", "top", "width", "height"];
      const wanted = BOX.filter((key) => args[key] !== undefined && args[key] !== null);
      if (!wanted.length) {
        throw new HostError(CODES.INVALID, "move_shape needs at least one of left, top, width or height, in points from the slide's top-left corner");
      }
      const parsed = {};
      for (const key of wanted) {
        const value = parseCoord(args[key], NaN, key);
        if (value < 0) {
          throw new HostError(CODES.INVALID, `${key} must be a distance in points from the slide's edge, 0 or more; got ${JSON.stringify(args[key])}`);
        }
        parsed[key] = value;
      }
      return run(async (ctx) => {
        const size = await slideSizeOf(ctx);
        const slide = await shapesOf(ctx, slideIdx, args.slideId);
        const items = await shapesOn(ctx, slide);
        const at = findShapeIndex(items, args.shape, args.shapeId);
        if (at < 0) {
          const names = items.map((s) => s.name).join(", ");
          throw new HostError(CODES.INVALID, `slide ${slideIdx + 1} has no shape “${args.shape}” (it has: ${names})`);
        }
        const shape = items[at];
        const before = rectOf(shape);
        if (!before) {
          throw new HostError(CODES.UNSUPPORTED, `this PowerPoint cannot read where “${args.shape}” is, so it cannot be moved`);
        }
        const after = { ...before, ...parsed };
        const isLine = kindOf(shape) === "line";
        if (!isLine && (!(after.width > 0) || !(after.height > 0))) {
          throw new HostError(CODES.INVALID, `width and height must be positive for non-line shapes; got ${after.width}×${after.height}`);
        }
        if (after.left >= size.width || after.top >= size.height || after.left + after.width > size.width || after.top + after.height > size.height) {
          throw new HostError(CODES.BOUNDS, `that would put “${args.shape}” off the slide: a slide is ${size.width} by ${size.height} points, and its top-left corner is left 0, top 0`);
        }
        for (const key of wanted) shape[key] = after[key];
        await ctx.sync();
        // Where it is now, read back: the move is reported as it happened, not as asked.
        const sid = shapeIdOf(shape);
        const latest = await shapesOn(ctx, slide);
        const nowIdx = findShapeIndex(latest, args.shape, sid);
        const now = (nowIdx >= 0 ? rectOf(latest[nowIdx]) : null) ?? after;
        return { slide: slideIdx, shape: args.shape, before, after: now, anchor: pptAnchor(slideIdx, args.shape) };
      });
    },

    /**
     * PowerPoint's own API cannot put a picture on a named slide. The Office-wide one
     * inserts an image into whatever is selected, so the slide is selected first.
     */
    async "ppt.add_image"(args = {}) {
      const slideIdx = requireSlideIndex(args, "slide");
      if (!args.base64) throw new HostError(CODES.INVALID, "add_image needs a picture: `attachment` (one the user attached) or `base64`; a URL is never fetched");
      const base64 = String(args.base64).replace(/^data:[^;]+;base64,/i, "").replace(/\s+/g, "");
      if (!base64 || base64.length % 4 !== 0 || !/^[A-Za-z0-9+/]+={0,2}$/.test(base64)) {
        throw new HostError(CODES.INVALID, "base64 must be valid base64-encoded image data");
      }
      const left = args.left !== undefined && args.left !== null ? parseCoord(args.left, NaN, "left") : undefined;
      const top = args.top !== undefined && args.top !== null ? parseCoord(args.top, NaN, "top") : undefined;
      const width = args.width !== undefined && args.width !== null ? parseCoord(args.width, NaN, "width") : undefined;
      const height = args.height !== undefined && args.height !== null ? parseCoord(args.height, NaN, "height") : undefined;
      if ((left !== undefined && left < 0) || (top !== undefined && top < 0) || (width !== undefined && !(width > 0)) || (height !== undefined && !(height > 0))) {
        throw new HostError(CODES.INVALID, "image placement needs left/top >= 0 and width/height > 0");
      }
      const pad = base64.endsWith("==") ? 2 : base64.endsWith("=") ? 1 : 0;
      const bytes = Math.floor((base64.length * 3) / 4) - pad;
      const doc = office?.context?.document;
      return run(async (ctx) => {
        const size = await slideSizeOf(ctx);
        if (
          (left !== undefined && left >= size.width) ||
          (top !== undefined && top >= size.height) ||
          (width !== undefined && (left ?? 0) + width > size.width) ||
          (height !== undefined && (top ?? 0) + height > size.height)
        ) {
          throw new HostError(CODES.BOUNDS, `image placement must fit inside the ${size.width}×${size.height} slide`);
        }
        const slides = ctx.presentation.slides;
        slides.load("items/id");
        await ctx.sync();
        const slide = slides.items[slideIdx];
        if (!slide) throw new HostError(CODES.BOUNDS, `there is no slide ${slideIdx + 1}`);
        if (typeof doc?.setSelectedDataAsync !== "function" || typeof ctx.presentation.setSelectedSlides !== "function") {
          throw new HostError(CODES.UNSUPPORTED, "this version of PowerPoint cannot insert a picture from an add-in (it needs PowerPointApi 1.5)");
        }
        const beforeItems = await shapesOn(ctx, slide);
        const beforeCount = beforeItems.length;
        const beforeIds = new Set(beforeItems.map(shapeIdOf).filter(Boolean));
        const beforeNames = new Set(beforeItems.map((s) => s.name));
        ctx.presentation.setSelectedSlides([slide.id]);
        await ctx.sync();
        const options = { coercionType: "image" };
        if (left !== undefined) options.imageLeft = left;
        if (top !== undefined) options.imageTop = top;
        if (width !== undefined) options.imageWidth = width;
        if (height !== undefined) options.imageHeight = height;
        await new Promise((resolve, reject) => {
          let done = false;
          const finish = (fn, arg) => {
            if (done) return;
            done = true;
            clearTimeout(timer);
            fn(arg);
          };
          const timer = setTimeout(
            () => finish(reject, new HostError(CODES.UNSUPPORTED, "PowerPoint timed out while inserting the image")),
            imageTimeoutMs,
          );
          try {
            doc.setSelectedDataAsync(base64, options, (result) => {
              if (result?.status === "succeeded") finish(resolve);
              else finish(reject, new HostError(CODES.INVALID, `PowerPoint did not accept the image: ${result?.error?.message ?? "unknown error"}`));
            });
          } catch (err) {
            finish(reject, err);
          }
        });
        // The picture is the shape that was not there before it was inserted (match by unique id first).
        const after = await shapesOn(ctx, slide);
        const added =
          after.find((s) => {
            const id = shapeIdOf(s);
            return id && !beforeIds.has(id);
          }) ??
          after.find((s) => !beforeNames.has(s.name)) ??
          (after.length > beforeCount ? after[after.length - 1] : null);
        const name = added?.name ?? null;
        const sid = shapeIdOf(added);
        const report = name ? await coverReport(ctx, slide, name, slideIdx, sid) : null;
        return { slide: slideIdx, ...withSlideId(slide.id), bytes, ...withId(sid), ...(name ? { shape: name } : {}), ...(report ?? {}) };
      });
    },

    async "ppt.add_table"(args = {}) {
      const slideIdx = requireSlideIndex(args, "slide");
      const rows = parseNonNegInt(args.rows);
      const cols = parseNonNegInt(args.cols);
      if (rows === null || rows < 1 || cols === null || cols < 1 || rows > 50 || cols > 20) {
        throw new HostError(CODES.INVALID, `rows must be 1..50 and cols must be 1..20; got (${args.rows}, ${args.cols})`);
      }
      const left = parseCoord(args.left, 40, "left");
      const top = parseCoord(args.top, 120, "top");
      const width = args.width !== undefined && args.width !== null ? parseCoord(args.width, NaN, "width") : undefined;
      const height = args.height !== undefined && args.height !== null ? parseCoord(args.height, NaN, "height") : undefined;
      if (left < 0 || top < 0 || (width !== undefined && !(width > 0)) || (height !== undefined && !(height > 0))) {
        throw new HostError(CODES.INVALID, "table placement needs left/top >= 0 and positive width/height");
      }
      if (args.cells !== undefined && args.cells !== null) {
        if (!Array.isArray(args.cells) || args.cells.some((r) => !Array.isArray(r))) {
          throw new HostError(CODES.INVALID, "cells must be a 2D array of strings (each row must be an array)");
        }
        const maxCols = args.cells.reduce((m, r) => Math.max(m, r.length), 0);
        if (args.cells.length > rows || maxCols > cols) {
          throw new HostError(CODES.INVALID, `cells (${args.cells.length}×${maxCols}) exceeds table dimensions (${rows}×${cols})`);
        }
      }
      // The table's colours, as the model wrote them: the same normaliser as every other
      // colour argument, so "1B5E20" colours a header instead of being refused.
      const paints = {
        header_fill: normaliseColour(args.header_fill, "header_fill"),
        header_text_color: normaliseColour(args.header_text_color, "header_text_color"),
        band_fill: normaliseColour(args.band_fill, "band_fill"),
        text_color: normaliseColour(args.text_color, "text_color"),
        font_size: normaliseFontSize(args.font_size, "font_size"),
      };
      return run(async (ctx) => {
        const size = await slideSizeOf(ctx);
        if (left >= size.width || top >= size.height || (width !== undefined && left + width > size.width) || (height !== undefined && top + height > size.height)) {
          throw new HostError(CODES.BOUNDS, `table placement must fit inside the ${size.width}×${size.height} slide`);
        }
        const slides = ctx.presentation.slides;
        slides.load("items/id");
        await ctx.sync();
        const slide = slides.items[slideIdx];
        if (!slide) throw new HostError(CODES.BOUNDS, `there is no slide ${slideIdx + 1}`);
        if (typeof slide.shapes.addTable !== "function") {
          throw new HostError(CODES.UNSUPPORTED, "tables need PowerPointApi 1.8; put the figures in a text box instead");
        }
        // The cell text goes in with the table: `values` is rows of strings, every row
        // the full width.
        const options = { left, top };
        if (Array.isArray(args.cells)) {
          options.values = Array.from({ length: rows }, (_, r) => Array.from({ length: cols }, (_, c) => String(args.cells[r]?.[c] ?? "")));
        }
        if (width !== undefined) options.width = width;
        if (height !== undefined) options.height = height;
        const styled = ["header_fill", "header_text_color", "band_fill", "text_color", "font_size"].some((k) => paints[k] !== undefined);
        if (styled) options.specificCellProperties = tableCells(rows, cols, paints);
        let shape;
        let styleNote = null;
        try {
          shape = slide.shapes.addTable(rows, cols, options);
          shape.load("id,name");
          await ctx.sync();
        } catch (err) {
          if (!styled) throw err;
          delete options.specificCellProperties;
          shape = slide.shapes.addTable(rows, cols, options);
          shape.load("id,name");
          await ctx.sync();
          styleNote = "table created without cell styling because specificCellProperties requires PowerPointApi 1.9";
        }
        const sid = shapeIdOf(shape);
        const report = await coverReport(ctx, slide, shape.name, slideIdx, sid);
        return {
          slide: slideIdx,
          ...withSlideId(slide.id),
          ...withId(sid),
          shape: shape.name,
          rows,
          cols,
          ...(styleNote ? { style_note: styleNote } : {}),
          ...(report ?? {}),
        };
      });
    },

    async "ppt.replace_text_everywhere"(args = {}) {
      // Lossless Undo path: restore exact pre-edit text recorded in result.before.
      if (Array.isArray(args._restore)) {
        if (!args._restore.length) return { changed: 0, restored: true };
        return run(async (ctx) => {
          const slides = ctx.presentation.slides;
          slides.load("items/id");
          await ctx.sync();
          let restored = 0;
          const bySlide = new Map();
          for (const entry of args._restore) {
            const key = entry.slideId ? `id:${entry.slideId}` : `idx:${entry.slide}`;
            if (!bySlide.has(key)) bySlide.set(key, { slideIdx: entry.slide, slideId: entry.slideId ?? null, entries: [] });
            bySlide.get(key).entries.push(entry);
          }
          for (const { slideIdx, slideId, entries } of bySlide.values()) {
            const { slide } = resolveSlide(slides, slideIdx, slideId);
            if (!slide) continue;
            const items = [...(await namedShapes(ctx, slide))];
            const tableEntries = [];
            const groupEntries = [];
            // First commit plain shape restores before touching groups or fallible table APIs.
            for (const entry of entries) {
              const at = findShapeIndex(items, entry.shape, entry.shapeId);
              if (at < 0) continue;
              const shape = items[at];
              if (entry.childPath !== undefined || entry.childId !== undefined) {
                groupEntries.push({ shape, entry });
              } else if (entry.row !== undefined && entry.col !== undefined) {
                tableEntries.push({ shape, entry });
              } else {
                shape.textFrame.textRange.text = entry.text;
                restored += 1;
              }
            }
            await ctx.sync();
            let groupTextRestored = false;
            for (const { shape, entry } of groupEntries) {
              const leaves = await collectGroupTextShapes(ctx, shape);
              const hit = leaves.find((l) => (entry.childId && l.id === entry.childId) || l.path === entry.childPath);
              if (!hit) continue;
              if (entry.row !== undefined && entry.col !== undefined) {
                tableEntries.push({ shape: hit.shape, entry });
              } else {
                hit.shape.textFrame.textRange.text = entry.text;
                restored += 1;
                groupTextRestored = true;
              }
            }
            if (groupTextRestored) await ctx.sync();
            const tableUpdates = new Map();
            for (const { shape, entry } of tableEntries) {
              if (typeof shape.getTable !== "function") continue;
              const table = shape.getTable();
              if (typeof table.getCellOrNullObject === "function") {
                const cell = table.getCellOrNullObject(entry.row, entry.col);
                cell.load("isNullObject");
                await ctx.sync();
                if (!cell.isNullObject) {
                  cell.text = entry.text;
                  restored += 1;
                }
              } else {
                let rows = tableUpdates.get(shape);
                if (!rows) {
                  rows = await tableValuesOf(ctx, shape);
                  if (!rows) continue;
                  tableUpdates.set(shape, rows);
                }
                if (rows[entry.row] && entry.col < rows[entry.row].length) {
                  rows[entry.row][entry.col] = entry.text;
                  restored += 1;
                }
              }
            }
            for (const [shape, rows] of tableUpdates) shape.getTable().values = rows;
            if (tableEntries.length) await ctx.sync();
          }
          return { changed: restored, restored: true };
        });
      }
      if (typeof args.query !== "string" || !args.query) {
        throw new HostError(CODES.INVALID, "query must be a non-empty string");
      }
      const replacement = args.replace != null ? String(args.replace) : "";
      const matchCase = asBoolean(args.match_case, "match_case") ?? true;
      const pattern = matchCase ? null : new RegExp(args.query.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"), "gi");
      const matches = (text) => (matchCase ? text.includes(args.query) : (pattern.lastIndex = 0, pattern.test(text)));
      const swap = (text) => (matchCase ? text.split(args.query).join(replacement) : text.replace(pattern, () => replacement));
      const total = await run(async (ctx) => {
        const slides = ctx.presentation.slides;
        slides.load("items/id");
        await ctx.sync();
        return slides.items.length;
      });
      const span = deckSpan(total, args, "a replacement");
      let changed = 0;
      const before = [];
      const errors = [];
      const completed = new Set();

      const replaceTableInCtx = async (ctx, tableShape, baseMeta) => {
        const rows = await tableValuesOf(ctx, tableShape);
        if (!rows) return;
        const table = tableShape.getTable();
        const hasCellApi = typeof table.getCellOrNullObject === "function";
        let tableMutated = false;
        let cellMutated = false;
        const pending = [];
        for (let r = 0; r < rows.length; r += 1) {
          for (let c = 0; c < rows[r].length; c += 1) {
            const cellText = rows[r][c];
            if (!matches(cellText)) continue;
            const nextText = swap(cellText);
            if (nextText === cellText) continue;
            if (hasCellApi) {
              const cell = table.getCellOrNullObject(r, c);
              cell.load("isNullObject");
              await ctx.sync();
              if (cell.isNullObject) continue;
              pending.push({ ...baseMeta, row: r, col: c, text: cellText });
              cell.text = nextText;
              cellMutated = true;
            } else {
              pending.push({ ...baseMeta, row: r, col: c, text: cellText });
              rows[r][c] = nextText;
              tableMutated = true;
            }
          }
        }
        if (tableMutated) table.values = rows;
        if (tableMutated || cellMutated) {
          await ctx.sync();
          before.push(...pending);
          changed += pending.length;
        }
      };

      const replaceSlideInCtx = async (ctx, slide, i) => {
        const slideMeta = withSlideId(slide.id);
        const items = [...(await namedShapes(ctx, slide))];
        const texts = await textsOf(ctx, items);
        const groups = [];
        const tables = [];
        const shapePending = [];
        for (const [n, shape] of items.entries()) {
          const text = texts[n];
          if (text !== null) {
            if (!matches(text)) continue;
            const nextText = swap(text);
            if (nextText === text) continue;
            const sid = shapeIdOf(shape);
            shapePending.push({ slide: i, ...slideMeta, shape: shape.name, ...withShapeId(sid), text });
            shape.textFrame.textRange.text = nextText;
            continue;
          }
          const kind = kindOf(shape);
          if (kind === "group") groups.push(shape);
          else if (kind === "table" && typeof shape.getTable === "function") tables.push(shape);
        }
        // Flush top-level shape writes before reading/mutating groups or fallible tables
        // so a table fallback sync error never rolls back shape replacements.
        if (shapePending.length) {
          await ctx.sync();
          before.push(...shapePending);
          changed += shapePending.length;
        }
        for (const grp of groups) {
          const leaves = await collectGroupTextShapes(ctx, grp);
          if (!leaves.length) continue;
          const gid = shapeIdOf(grp);
          const textLeaves = leaves.filter((l) => l.kind !== "table");
          const tableLeaves = leaves.filter((l) => l.kind === "table");
          if (textLeaves.length) {
            const leafTexts = await textsOf(ctx, textLeaves.map((l) => l.shape));
            const grpPending = [];
            for (let k = 0; k < textLeaves.length; k += 1) {
              const text = leafTexts[k];
              if (text === null || !matches(text)) continue;
              const nextText = swap(text);
              if (nextText === text) continue;
              const leaf = textLeaves[k];
              grpPending.push({
                slide: i,
                ...slideMeta,
                shape: grp.name,
                ...withShapeId(gid),
                childPath: leaf.path,
                ...(leaf.id ? { childId: leaf.id } : {}),
                text,
              });
              leaf.shape.textFrame.textRange.text = nextText;
            }
            if (grpPending.length) {
              await ctx.sync();
              before.push(...grpPending);
              changed += grpPending.length;
            }
          }
          for (const leaf of tableLeaves) {
            await replaceTableInCtx(ctx, leaf.shape, {
              slide: i,
              ...slideMeta,
              shape: grp.name,
              ...withShapeId(gid),
              childPath: leaf.path,
              ...(leaf.id ? { childId: leaf.id } : {}),
            });
          }
        }
        for (const shape of tables) {
          const sid = shapeIdOf(shape);
          await replaceTableInCtx(ctx, shape, { slide: i, ...slideMeta, shape: shape.name, ...withShapeId(sid) });
        }
        completed.add(i);
      };

      for (let start = span.from; start <= span.to; start += OUTLINE_CHUNK) {
        const end = Math.min(span.to, start + OUTLINE_CHUNK - 1);
        try {
          await run(async (ctx) => {
            const slides = ctx.presentation.slides;
            slides.load("items/id");
            await ctx.sync();
            for (let i = start; i <= end; i += 1) {
              if (!completed.has(i) && slides.items[i]) await replaceSlideInCtx(ctx, slides.items[i], i);
            }
          });
        } catch {
          for (let i = start; i <= end; i += 1) {
            if (completed.has(i)) continue;
            try {
              await run(async (ctx) => {
                const slides = ctx.presentation.slides;
                slides.load("items/id");
                await ctx.sync();
                if (slides.items[i]) await replaceSlideInCtx(ctx, slides.items[i], i);
              });
            } catch (err) {
              errors.push({ slide: i, error: err?.message ?? String(err) });
            }
          }
        }
      }
      return { changed, before, ...(errors.length ? { errors } : {}) };
    },

    async "ppt.set_notes"(args = {}) {
      const slideIdx = requireSlideIndex(args, "slide");
      const textVal = args.text != null ? String(args.text) : "";
      return run(async (ctx) => {
        const slide = await slideAt(ctx, slideIdx, args.slideId);
        if (!slide.notesSlide?.body) throw new HostError(CODES.UNSUPPORTED, NO_NOTES);
        try {
          slide.notesSlide.body.text = textVal;
          await ctx.sync();
        } catch {
          throw new HostError(CODES.UNSUPPORTED, NO_NOTES);
        }
        return { slide: slideIdx, notes: clip(textVal, 120) };
      });
    },

    // ── power-user & audit verbs beyond standard Office add-ins

    async "ppt.get_selection"() {
      return run(async (ctx) => {
        if (typeof ctx.presentation.getSelectedSlides !== "function") {
          throw new HostError(CODES.UNSUPPORTED, "reading selection requires PowerPointApi 1.5");
        }
        const allSlides = ctx.presentation.slides;
        allSlides.load("items/id");
        const selSlides = ctx.presentation.getSelectedSlides();
        selSlides.load("items/id");
        await ctx.sync();
        const idToIndex = new Map(allSlides.items.map((s, i) => [s.id, i]));
        let shapes = [];
        if (typeof ctx.presentation.getSelectedShapes === "function") {
          try {
            const selShapes = ctx.presentation.getSelectedShapes();
            selShapes.load("items/id,items/name,items/type");
            await ctx.sync();
            shapes = selShapes.items.map((s) => {
              const id = shapeIdOf(s);
              return { ...withId(id), name: s.name, type: s.type };
            });
          } catch {
            shapes = [];
          }
        }
        return {
          slides: selSlides.items
            .map((s) => idToIndex.get(s.id))
            .filter((i) => i !== undefined)
            .sort((a, b) => a - b),
          shapes,
        };
      });
    },

    async "ppt.set_slide_background"(args = {}) {
      const slideIdx = requireSlideIndex(args, "slide");
      const color = normaliseColour(args.color, "color");
      if (!color) throw new HostError(CODES.INVALID, "color is required (#RRGGBB)");
      const existing = await run(async (ctx) => {
        const size = await slideSizeOf(ctx);
        const slide = await shapesOf(ctx, slideIdx, args.slideId);
        const items = await shapesOn(ctx, slide);
        const texts = await textsOf(ctx, items);
        const found = fullBackdropOf(items, size, texts);
        if (!found) return { size, updated: null };
        found.shape.fill.setSolidColor(color);
        styleOutline(found.shape, "none");
        if (found.index > 0 && typeof found.shape.setZOrder === "function") found.shape.setZOrder("SendToBack");
        await ctx.sync();
        try {
          found.shape.fill.transparency = 0;
          await ctx.sync();
        } catch { /* older host or read-only transparency */ }
        const sid = shapeIdOf(found.shape);
        return {
          size,
          updated: {
            slide: slideIdx,
            ...withSlideId(slide.id),
            ...withId(sid),
            shape: found.shape.name,
            kind: "rectangle",
            left: 0,
            top: 0,
            width: size.width,
            height: size.height,
            order: "behind everything else on the slide",
            replaced_color: found.color,
          },
        };
      });
      const res = existing.updated ?? await impl["ppt.add_shape"]({
        slide: slideIdx,
        ...withSlideId(args.slideId),
        shape: "rectangle",
        left: 0,
        top: 0,
        width: existing.size.width,
        height: existing.size.height,
        fill: color,
        outline: "none",
        send_to_back: true,
      });
      const readable = readableOn(color);
      const lowContrastShapes = await run(async (ctx) => {
        const slide = await shapesOf(ctx, slideIdx, res.slideId ?? args.slideId);
        const allItems = await shapesOn(ctx, slide);
        const bgIdx = findShapeIndex(allItems, res.shape, res.id);
        const items = allItems.filter((_, idx) => idx !== bgIdx);
        const texts = await textsOf(ctx, items);
        const flagged = [];
        for (let i = 0; i < items.length; i += 1) {
          if (!String(texts[i] ?? "").trim()) continue;
          const effBg = effectiveBgOf(items, i) ?? color;
          const fg = await textColourOf(ctx, items[i]);
          const ratio = fg ? contrastRatio(fg, effBg) : null;
          if (ratio !== null ? ratio < MIN_CONTRAST : effBg === color && readable === "#FFFFFF") {
            flagged.push(items[i].name);
          }
        }
        return flagged;
      });
      const tone = readable === "#FFFFFF" ? "Dark" : "Light";
      const contrastWarning = lowContrastShapes.length
        ? `${tone} background ${color} sits behind low-contrast text (${lowContrastShapes.slice(0, 6).join(", ")}); set their font color to ${readable} with ppt.format_shape so they stay readable.`
        : null;
      return {
        ...res,
        background: color,
        recommended_text_color: readable,
        ...(contrastWarning ? { contrast_warning: contrastWarning } : {}),
      };
    },

    async "ppt.set_shape_style"(args = {}) {
      const slideIdx = requireSlideIndex(args, "slide");
      const fill = normaliseColour(args.fill, "fill", { none: true });
      const outline = normaliseColour(args.outline, "outline", { none: true });
      let outlineWeight;
      if (args.outline_weight !== undefined && args.outline_weight !== null) {
        outlineWeight = parseCoord(args.outline_weight, NaN, "outline_weight");
        if (!(outlineWeight > 0)) {
          throw new HostError(CODES.INVALID, `outline_weight must be a positive number; got ${JSON.stringify(args.outline_weight)}`);
        }
      }
      let transparency;
      if (args.transparency !== undefined && args.transparency !== null) {
        const rawT =
          typeof args.transparency === "boolean" || (typeof args.transparency === "string" && args.transparency.trim() === "")
            ? NaN
            : Number(args.transparency);
        if (!Number.isFinite(rawT) || rawT < 0 || rawT > 1) {
          throw new HostError(CODES.INVALID, `transparency must be a number between 0 and 1; got ${JSON.stringify(args.transparency)}`);
        }
        transparency = rawT;
      }
      if (fill === undefined && outline === undefined && outlineWeight === undefined && transparency === undefined) {
        throw new HostError(CODES.INVALID, "set_shape_style needs at least one of fill, outline, outline_weight, or transparency");
      }
      return run(async (ctx) => {
        const slide = await shapesOf(ctx, slideIdx);
        const items = await shapesOn(ctx, slide);
        const at = findShapeIndex(items, args.shape, args.shapeId);
        if (at < 0) throw new HostError(CODES.INVALID, `slide ${slideIdx + 1} has no shape “${args.shape}”`);
        const shape = items[at];
        if ((fill !== undefined || transparency !== undefined) && (textless(shape) || !shape.fill)) {
          throw new HostError(CODES.INVALID, `shape “${shape.name}” (${kindOf(shape)}) does not support fill or transparency`);
        }
        if ((outline !== undefined || outlineWeight !== undefined) && !shape.lineFormat) {
          throw new HostError(CODES.INVALID, `shape “${shape.name}” (${kindOf(shape)}) does not support outline styling`);
        }
        if (fill === "none") shape.fill.clear();
        else if (fill) shape.fill.setSolidColor(fill);
        if (transparency !== undefined && fill !== "none") {
          shape.fill.transparency = transparency;
        }
        if (outline === "none") shape.lineFormat.visible = false;
        else if (outline) {
          shape.lineFormat.visible = true;
          shape.lineFormat.color = outline;
        }
        if (outlineWeight !== undefined) {
          if (outline !== "none") shape.lineFormat.visible = true;
          shape.lineFormat.weight = outlineWeight;
        }
        await ctx.sync();
        const [shapeText] = fill && fill !== "none" ? await textsOf(ctx, [shape]) : [null];
        const warning =
          fill && fill !== "none" && String(shapeText ?? "").trim()
            ? await lowContrast(ctx, slide, shape.name, await textColourOf(ctx, shape), shapeIdOf(shape))
            : undefined;
        return { ok: true, slide: slideIdx, shape: shape.name, ...(warning ?? {}) };
      });
    },

    async "ppt.format_table_cell"(args = {}) {
      const slideIdx = requireSlideIndex(args, "slide");
      const row = parseNonNegInt(args.row);
      const col = parseNonNegInt(args.col);
      if (row === null || col === null) {
        throw new HostError(CODES.INVALID, `row and col must be non-negative integers; got (${args.row}, ${args.col})`);
      }
      const fontSize = normaliseFontSize(args.font_size, "font_size");
      const fill = args.fill ? normaliseColour(args.fill, "fill") : null;
      const textColor = args.text_color ? normaliseColour(args.text_color, "text_color") : null;
      const bold = asBoolean(args.bold, "bold");
      return run(async (ctx) => {
        const slide = await shapesOf(ctx, slideIdx);
        const items = await shapesOn(ctx, slide);
        const at = findShapeIndex(items, args.shape, args.shapeId);
        if (at < 0) throw new HostError(CODES.INVALID, `slide ${slideIdx + 1} has no shape “${args.shape}”`);
        const shape = items[at];
        if (kindOf(shape) !== "table" || typeof shape.getTable !== "function") {
          throw new HostError(CODES.INVALID, `shape “${args.shape}” on slide ${slideIdx + 1} is not a table`);
        }
        const table = shape.getTable();
        if (typeof table.getCellOrNullObject !== "function") {
          throw new HostError(CODES.UNSUPPORTED, "formatting individual table cells requires PowerPointApi 1.9");
        }
        const cell = table.getCellOrNullObject(row, col);
        cell.load("isNullObject");
        await ctx.sync();
        if (cell.isNullObject) {
          let merged = false;
          try {
            table.load(["rowCount", "columnCount"]);
            await ctx.sync();
            if (row < Number(table.rowCount) && col < Number(table.columnCount)) merged = true;
          } catch { /* fall back to BOUNDS */ }
          if (merged) {
            throw new HostError(CODES.INVALID, `table cell (${row}, ${col}) is part of a merged cell and cannot be addressed directly`);
          }
          throw new HostError(CODES.BOUNDS, `no table cell at (${row}, ${col})`);
        }
        if (args.text !== undefined && args.text !== null) cell.text = String(args.text);
        if (fill) {
          if (!cell.fill || typeof cell.fill.setSolidColor !== "function") {
            throw new HostError(CODES.UNSUPPORTED, "setting table cell fill requires PowerPointApi 1.9");
          }
          cell.fill.setSolidColor(fill);
        }
        if (textColor || bold !== undefined || fontSize !== undefined) {
          if (!cell.font) throw new HostError(CODES.UNSUPPORTED, "formatting table cell font requires PowerPointApi 1.9");
          if (textColor) cell.font.color = textColor;
          if (bold !== undefined) cell.font.bold = bold;
          if (fontSize !== undefined) cell.font.size = fontSize;
        }
        await ctx.sync();
        const contrastWarning =
          fill && !textColor && readableOn(fill) === "#FFFFFF"
            ? `Dark cell fill ${fill} was set without text_color; pass text_color: "#FFFFFF" so text stays readable.`
            : null;
        return {
          ok: true,
          slide: slideIdx,
          shape: args.shape,
          row,
          col,
          ...(contrastWarning ? { contrast_warning: contrastWarning } : {}),
        };
      });
    },

    async "ppt.add_callout_card"(args = {}) {
      const slideIdx = requireSlideIndex(args, "slide");
      if (args.metric === undefined || args.metric === null || String(args.metric).trim() === "") {
        throw new HostError(CODES.INVALID, "metric is required for add_callout_card");
      }
      if (args.label === undefined || args.label === null || String(args.label).trim() === "") {
        throw new HostError(CODES.INVALID, "label is required for add_callout_card");
      }
      const size = await getSlideSize();
      const left = parseCoord(args.left, NaN, "left");
      const top = parseCoord(args.top, NaN, "top");
      const width = parseCoord(args.width, 210, "width");
      const height = parseCoord(args.height, 110, "height");
      if (left < 0 || top < 0 || width < 80 || height < 88 || left + width > size.width || top + height > size.height) {
        throw new HostError(CODES.INVALID, `callout card needs finite left/top >= 0, width >= 80, height >= 88, fitting inside the ${size.width}×${size.height} slide`);
      }
      const fill = normaliseColour(args.fill, "fill") ?? "#F8FAFC";
      const rawAccent = normaliseColour(args.accent, "accent") ?? "#2563EB";
      const accent = contrastRatio(rawAccent, fill) >= MIN_CONTRAST ? rawAccent : readableOn(fill);
      const textColor = normaliseColour(args.text_color, "text_color") ?? readableOn(fill);
      const cardOutline = readableOn(fill) === "#FFFFFF" ? "#334155" : "#CBD5E1";
      const metricBoxW = Math.max(40, width - 20);
      const metricText = String(args.metric).trim();
      const BOLD_GLYPH_EM = 0.68;
      const metricSize = Math.max(11, Math.min(28, Math.floor((metricBoxW - 2 * SHAPE_TEXT_INSET) / (BOLD_GLYPH_EM * metricText.length))));
      const statTop = top + 20;
      const statH = Math.min(40, Math.max(28, Math.round(metricSize * 1.45)));
      const capTop = statTop + statH + 6;
      const capH = Math.max(20, top + height - capTop - 8);

      const refs = [];
      try {
        const card = await impl["ppt.add_shape"]({
          slide: slideIdx,
          shape: "rounded_rectangle",
          left,
          top,
          width,
          height,
          fill,
          outline: cardOutline,
        });
        refs.push(shapeRef(card));
        const bar = await impl["ppt.add_shape"]({
          slide: slideIdx,
          shape: "rectangle",
          left: left + 16,
          top: top + 12,
          width: Math.max(40, width - 32),
          height: 5,
          fill: accent,
          outline: "none",
        });
        refs.push(shapeRef(bar));
        const stat = await impl["ppt.add_text_box"]({
          slide: slideIdx,
          text: String(args.metric),
          left: left + 10,
          top: statTop,
          width: metricBoxW,
          height: statH,
          color: accent,
          font_size: metricSize,
          bold: true,
          align: "Left",
        });
        refs.push(shapeRef(stat));
        const cap = await impl["ppt.add_text_box"]({
          slide: slideIdx,
          text: String(args.label),
          left: left + 10,
          top: capTop,
          width: metricBoxW,
          height: capH,
          color: textColor,
          font_size: 12,
          align: "Left",
        });
        refs.push(shapeRef(cap));
        const warnings = collectWarnings([card, bar, stat, cap]);
        return {
          ok: true,
          slide: slideIdx,
          ...withSlideId(card.slideId),
          shapes: [card.shape, bar.shape, stat.shape, cap.shape].filter(Boolean),
          shape_refs: refs.filter((r) => r.shape),
          ...warnings,
        };
      } catch (err) {
        await cleanupShapes(slideIdx, refs);
        throw err;
      }
    },

    async "ppt.align_shapes"(args = {}) {
      const slideIdx = requireSlideIndex(args, "slide");
      const MODES = new Set(["left", "right", "center", "top", "bottom", "middle", "distribute_h", "distribute_v"]);
      const mode = args.mode;
      if (!MODES.has(mode)) {
        throw new HostError(CODES.INVALID, `mode must be one of ${[...MODES].join(", ")}; got ${JSON.stringify(mode)}`);
      }
      const names = [...new Set((Array.isArray(args.shapes) ? args.shapes : []).map((n) => String(n)).filter(Boolean))];
      if (names.length < 2) throw new HostError(CODES.INVALID, "align_shapes needs at least 2 distinct shape names");
      if ((mode === "distribute_h" || mode === "distribute_v") && names.length < 3) {
        throw new HostError(CODES.INVALID, `${mode} needs at least 3 distinct shapes`);
      }
      return run(async (ctx) => {
        const size = await slideSizeOf(ctx);
        const slide = await shapesOf(ctx, slideIdx);
        const items = await shapesOn(ctx, slide);
        const found = names.map((name) => {
          const at = findShapeIndex(items, name);
          if (at < 0) throw new HostError(CODES.INVALID, `shape “${name}” not found on slide ${slideIdx + 1}`);
          const s = items[at];
          const box = rectOf(s);
          if (!box) throw new HostError(CODES.UNSUPPORTED, `cannot read geometry of “${name}”`);
          return { shape: s, box };
        });
        const clampX = (x, w) => Math.max(0, Math.min(Math.max(0, size.width - w), x));
        const clampY = (y, h) => Math.max(0, Math.min(Math.max(0, size.height - h), y));
        let warning = null;

        if (mode === "left") {
          const ref = Math.min(...found.map((f) => f.box.left));
          for (const f of found) f.shape.left = clampX(ref, f.box.width);
        } else if (mode === "right") {
          const ref = Math.max(...found.map((f) => f.box.left + f.box.width));
          for (const f of found) f.shape.left = clampX(ref - f.box.width, f.box.width);
        } else if (mode === "center") {
          const ref = found.reduce((a, f) => a + f.box.left + f.box.width / 2, 0) / found.length;
          for (const f of found) f.shape.left = clampX(ref - f.box.width / 2, f.box.width);
        } else if (mode === "top") {
          const ref = Math.min(...found.map((f) => f.box.top));
          for (const f of found) f.shape.top = clampY(ref, f.box.height);
        } else if (mode === "bottom") {
          const ref = Math.max(...found.map((f) => f.box.top + f.box.height));
          for (const f of found) f.shape.top = clampY(ref - f.box.height, f.box.height);
        } else if (mode === "middle") {
          const ref = found.reduce((a, f) => a + f.box.top + f.box.height / 2, 0) / found.length;
          for (const f of found) f.shape.top = clampY(ref - f.box.height / 2, f.box.height);
        } else if (mode === "distribute_h") {
          const sorted = [...found].sort((a, b) => a.box.left - b.box.left);
          const first = sorted[0].box.left;
          const lastRight = Math.max(...sorted.map((f) => f.box.left + f.box.width));
          const totalW = sorted.reduce((a, f) => a + f.box.width, 0);
          const rawGap = (lastRight - first - totalW) / (sorted.length - 1);
          const gap = Math.max(0, rawGap);
          let cursor;
          if (rawGap < 0) {
            if (totalW <= size.width) {
              cursor = Math.max(0, Math.min(first, size.width - totalW));
              warning = "shapes overlap the available horizontal span; gap clamped to 0 and shifted to fit on slide";
            } else {
              cursor = 0;
              warning = "shapes overlap and their combined width exceeds the slide width; gap clamped to 0";
            }
          } else {
            cursor = clampX(first, sorted[0].box.width);
          }
          for (const f of sorted) {
            f.shape.left = clampX(cursor, f.box.width);
            cursor += f.box.width + gap;
          }
        } else if (mode === "distribute_v") {
          const sorted = [...found].sort((a, b) => a.box.top - b.box.top);
          const first = sorted[0].box.top;
          const lastBottom = Math.max(...sorted.map((f) => f.box.top + f.box.height));
          const totalH = sorted.reduce((a, f) => a + f.box.height, 0);
          const rawGap = (lastBottom - first - totalH) / (sorted.length - 1);
          const gap = Math.max(0, rawGap);
          let cursor;
          if (rawGap < 0) {
            if (totalH <= size.height) {
              cursor = Math.max(0, Math.min(first, size.height - totalH));
              warning = "shapes overlap the available vertical span; gap clamped to 0 and shifted to fit on slide";
            } else {
              cursor = 0;
              warning = "shapes overlap and their combined height exceeds the slide height; gap clamped to 0";
            }
          } else {
            cursor = clampY(first, sorted[0].box.height);
          }
          for (const f of sorted) {
            f.shape.top = clampY(cursor, f.box.height);
            cursor += f.box.height + gap;
          }
        }
        await ctx.sync();
        return { ok: true, slide: slideIdx, mode, aligned: names.length, ...(warning ? { warning } : {}) };
      });
    },

    async "ppt.deck_audit"(args = {}) {
      const PLACEHOLDER = /\b(TODO|TBD|TBA|FIXME|XXX)\b|click to add/i;
      const { total, size } = await run(async (ctx) => {
        const slides = ctx.presentation.slides;
        slides.load("items/id");
        await ctx.sync();
        return { total: slides.items.length, size: await slideSizeOf(ctx) };
      });
      const span = deckSpan(total, args, "a deck audit");
      const untitled = [];
      const denseSlides = [];
      const overlaps = [];
      const placeholders = [];
      const missingNotes = [];
      const skippedSlides = [];
      const completed = new Set();
      let notesBroken = notesMissing;

      const auditSlideInCtx = async (ctx, slide, i) => {
        const items = await shapesOn(ctx, slide);
        const texts = await textsOf(ctx, items);
        const loadedFontSize = new Set();
        const textShapes = items.filter((s, idx) => texts[idx] !== null && String(texts[idx]).trim() && !CHROME_OR_MEDIA.test(s.name));
        if (textShapes.length) {
          try {
            for (const s of textShapes) s.load?.("textFrame/textRange/font/size");
            await ctx.sync();
            for (const s of textShapes) loadedFontSize.add(s);
          } catch { /* font size unreadable: name & top-band heuristics still apply */ }
        }
        let words = 0;
        let hasTitle = false;
        const textBoxes = [];
        const coverShapes = [];
        const emptyPlaceholders = [];
        const slidePlaceholders = [];

        for (let idx = 0; idx < items.length; idx += 1) {
          const shape = items[idx];
          const kind = kindOf(shape);
          const isChrome = CHROME_OR_MEDIA.test(shape.name);
          let text = String(texts[idx] ?? "").trim();
          if (!text && kind === "table") {
            const rows = await tableValuesOf(ctx, shape);
            if (rows) text = rows.flat().map((c) => c.trim()).filter(Boolean).join(" ");
          } else if (!text && kind === "group") {
            const children = await groupTextsOf(ctx, shape);
            if (children?.length) text = children.map((c) => c.text).join(" ");
          }
          const box = rectOf(shape);
          const isFullBackdropMedia =
            box && isVisualMedia(kind) && box.width >= size.width * 0.85 && box.height >= size.height * 0.85 && idx <= 1;
          const isFullBackdropFill =
            box && box.width >= size.width * 0.85 && box.height >= size.height * 0.85;
          if (!text) {
            if (box && isVisualMedia(kind) && !isFullBackdropMedia) {
              textBoxes.push({ name: shape.name, box });
              coverShapes.push({ name: shape.name, box });
            } else if (box && !isChrome && /title|subtitle|content|body|placeholder/i.test(shape.name)) {
              emptyPlaceholders.push({ name: shape.name, box });
            } else if (box && fillOf(shape) && !isFullBackdropFill) {
              coverShapes.push({ name: shape.name, box });
            }
            continue;
          }
          const wc = text.split(/\s+/).filter(Boolean).length;
          if (!isChrome) words += wc;
          let fontSize = 0;
          if (loadedFontSize.has(shape)) {
            try {
              fontSize = Number(shape.textFrame?.textRange?.font?.size ?? 0);
            } catch {
              fontSize = 0;
            }
          }
          const isKpiToken = KPI_TOKEN.test(text);
          if (
            TITLE_NAME.test(shape.name) ||
            (/^text\s*box/i.test(shape.name) && box && box.top < 120 && wc <= 15 && !isKpiToken) ||
            (!isChrome && !/content|body|placeholder/i.test(shape.name) && box && box.top < size.height * 0.3 && wc <= 12 && fontSize >= 24 && !isKpiToken)
          ) {
            hasTitle = true;
          }
          if (PLACEHOLDER.test(text)) slidePlaceholders.push({ slide: i, slide_number: i + 1, shape: shape.name, text: clip(text, 60) });
          if (box && !isChrome) {
            textBoxes.push({ name: shape.name, box });
            coverShapes.push({ name: shape.name, box });
          }
        }

        for (const ep of emptyPlaceholders) {
          if (coverShapes.some((tb) => Math.max(coveredFraction(tb.box, ep.box), coveredFraction(ep.box, tb.box)) >= 0.25)) {
            slidePlaceholders.push({ slide: i, slide_number: i + 1, shape: ep.name, text: "(empty placeholder behind added shape)" });
          }
        }

        let slideMissingNote = false;
        if (!notesBroken) {
          if (slide.notesSlide) {
            try {
              slide.notesSlide.load("body/text");
              await ctx.sync();
              if (!String(slide.notesSlide.body?.text ?? "").trim()) slideMissingNote = true;
            } catch {
              notesBroken = true;
            }
          } else {
            notesBroken = true;
          }
        }

        const slideOverlaps = [];
        for (let a = 0; a < textBoxes.length; a += 1) {
          for (let b = a + 1; b < textBoxes.length; b += 1) {
            const frac = Math.max(coveredFraction(textBoxes[a].box, textBoxes[b].box), coveredFraction(textBoxes[b].box, textBoxes[a].box));
            if (frac >= 0.25) {
              slideOverlaps.push({ slide: i, slide_number: i + 1, shapes: [textBoxes[a].name, textBoxes[b].name], overlap: Math.round(frac * 100) });
            }
          }
        }

        if (!hasTitle) untitled.push(i);
        if (words > 80) denseSlides.push({ slide: i, slide_number: i + 1, words });
        if (slideMissingNote) missingNotes.push(i);
        placeholders.push(...slidePlaceholders);
        overlaps.push(...slideOverlaps);
        completed.add(i);
      };

      for (let start = span.from; start <= span.to; start += OUTLINE_CHUNK) {
        const end = Math.min(span.to, start + OUTLINE_CHUNK - 1);
        try {
          await run(async (ctx) => {
            const slides = ctx.presentation.slides;
            slides.load("items/id");
            await ctx.sync();
            for (let i = start; i <= end; i += 1) {
              if (!completed.has(i) && slides.items[i]) await auditSlideInCtx(ctx, slides.items[i], i);
            }
          });
        } catch {
          for (let i = start; i <= end; i += 1) {
            if (completed.has(i)) continue;
            try {
              await run(async (ctx) => {
                const slides = ctx.presentation.slides;
                slides.load("items/id");
                await ctx.sync();
                if (slides.items[i]) await auditSlideInCtx(ctx, slides.items[i], i);
              });
            } catch {
              skippedSlides.push(i);
            }
          }
        }
      }

      const overlapsTrunc = overlaps.length > 20;
      const placeholdersTrunc = placeholders.length > 20;
      return {
        slides_audited: completed.size,
        untitled_slides: untitled,
        dense_slides: denseSlides,
        overlaps: overlaps.slice(0, 20),
        placeholders: placeholders.slice(0, 20),
        ...(overlapsTrunc ? { overlaps_total: overlaps.length } : {}),
        ...(placeholdersTrunc ? { placeholders_total: placeholders.length } : {}),
        ...(overlapsTrunc || placeholdersTrunc ? { truncated: true } : {}),
        ...(missingNotes.length ? { missing_notes: missingNotes } : {}),
        ...(notesBroken ? { notes_supported: false } : {}),
        ...(skippedSlides.length ? { skipped_slides: skippedSlides } : {}),
      };
    },

    async "ppt.hide_slide"() {
      // Office.js PowerPoint.Slide has no slide-visibility property in any shipped
      // requirement set; refuse explicitly rather than silently setting an inert proxy field.
      throw new HostError(CODES.UNSUPPORTED, NO_HIDE_SLIDE);
    },

    async "ppt.read_slide_geometry"(args = {}) {
      const idx = requireSlideIndex(args, "index");
      return run(async (ctx) => {
        const size = await slideSizeOf(ctx);
        const slide = await shapesOf(ctx, idx);
        const items = await shapesOn(ctx, slide);
        const texts = await textsOf(ctx, items);
        const shapes = [];
        let headerBottom = 100;
        let footerTop = size.height - 36;
        const bodyBoxes = [];
        for (let i = 0; i < items.length; i += 1) {
          const s = items[i];
          const sid = shapeIdOf(s);
          const kind = kindOf(s);
          const box = rectOf(s);
          let text = String(texts[i] ?? "").trim();
          if (!text && kind === "table") {
            const rows = await tableValuesOf(ctx, s);
            if (rows?.length) text = rows.map((row) => row.join(" | ")).join("\n");
          } else if (!text && kind === "group") {
            const children = await groupTextsOf(ctx, s);
            if (children?.length) text = children.map((c) => c.text).join("\n");
          }
          const fill = fillOf(s);
          if (box) {
            const isBackdrop = box.left <= 1 && box.top <= 1 && box.left + box.width >= size.width - 2 && box.top + box.height >= size.height - 2;
            if (!isBackdrop) {
              if (/(?:^|[^a-z])(title|headline|header)/i.test(s.name) || (text && box.top < 120 && box.top + box.height <= size.height * 0.35)) {
                headerBottom = Math.max(headerBottom, Math.round(box.top + box.height + 16));
              } else if ((CHROME_OR_MEDIA.test(s.name) && box.top >= size.height * 0.8) || (text && box.top >= size.height * 0.85 && box.height <= 60)) {
                footerTop = Math.min(footerTop, Math.round(box.top - 12));
              } else if (text || isVisualMedia(kind) || kind === "group" || fill) {
                bodyBoxes.push(box);
              }
            }
          }
          shapes.push({
            ...withId(sid),
            name: s.name,
            kind,
            z_order: i,
            ...(box ? { left: Math.round(box.left), top: Math.round(box.top), width: Math.round(box.width), height: Math.round(box.height) } : {}),
            ...(fill ? { fill } : {}),
            ...(text ? { text: clip(text, 100) } : {}),
          });
        }
        const contentTop = Math.min(Math.max(90, footerTop - 80), Math.max(90, headerBottom));
        const defaultBox = {
          left: 48,
          top: contentTop,
          width: size.width - 96,
          height: Math.max(80, footerTop - contentTop),
        };
        let suggested = defaultBox;
        if (bodyBoxes.length) {
          const candidates = [];
          const maxBodyBottom = Math.round(Math.max(...bodyBoxes.map((b) => b.top + b.height)));
          if (footerTop - (maxBodyBottom + 16) >= 80) {
            candidates.push({ left: 48, top: maxBodyBottom + 16, width: size.width - 96, height: footerTop - (maxBodyBottom + 16) });
          }
          const maxBodyRight = Math.round(Math.max(...bodyBoxes.map((b) => b.left + b.width)));
          if (size.width - 48 - (maxBodyRight + 16) >= 160 && footerTop - contentTop >= 80) {
            candidates.push({ left: maxBodyRight + 16, top: contentTop, width: size.width - 48 - (maxBodyRight + 16), height: footerTop - contentTop });
          }
          const minBodyLeft = Math.round(Math.min(...bodyBoxes.map((b) => b.left)));
          if (minBodyLeft - 16 - 48 >= 160 && footerTop - contentTop >= 80) {
            candidates.push({ left: 48, top: contentTop, width: minBodyLeft - 16 - 48, height: footerTop - contentTop });
          }
          const clear = candidates.filter((cand) => bodyBoxes.every((b) => coveredFraction(cand, b) === 0));
          if (clear.length) {
            clear.sort((a, b) => b.width * b.height - a.width * a.height);
            suggested = clear[0];
          } else {
            suggested = { ...defaultBox, obstructed: true };
          }
        }
        return {
          slide: idx,
          canvas: { width: size.width, height: size.height },
          shapes,
          suggested_content_box: suggested,
        };
      });
    },

    async "ppt.add_card_grid"(args = {}) {
      const slideIdx = requireSlideIndex(args, "slide");
      const rawItems = Array.isArray(args.items) ? args.items : [];
      if (rawItems.length < 2 || rawItems.length > 4) {
        throw new HostError(CODES.INVALID, "add_card_grid takes 2 to 4 items");
      }
      const size = await getSlideSize();
      const top = parseCoord(args.top, 130, "top");
      const height = parseCoord(args.height, 320, "height");
      if (top < 0 || height < 100 || top + height > size.height) {
        throw new HostError(CODES.INVALID, `card grid must fit inside the ${size.width}×${size.height} slide with height >= 100`);
      }
      const fill = normaliseColour(args.fill, "fill") ?? "#F8FAFC";
      const rawDefaultAccent = normaliseColour(args.accent, "accent") ?? "#2563EB";
      const defaultAccent = contrastRatio(rawDefaultAccent, fill) >= MIN_CONTRAST ? rawDefaultAccent : readableOn(fill);
      const bodyColor = readableOn(fill);
      const cardOutline = bodyColor === "#FFFFFF" ? "#334155" : "#CBD5E1";
      // Validate every card item & colour BEFORE creating any shape.
      const items = rawItems.map((it, i) => {
        if (!it || typeof it !== "object" || Array.isArray(it)) {
          throw new HostError(CODES.INVALID, `items[${i}] must be an object with title and body`);
        }
        const rawTitle = it.title ?? it.value;
        if (rawTitle === undefined || rawTitle === null || String(rawTitle).trim() === "") {
          throw new HostError(CODES.INVALID, `items[${i}] needs a non-empty title`);
        }
        const rawItemAccent = normaliseColour(it.accent, `items[${i}].accent`);
        const accent = rawItemAccent
          ? contrastRatio(rawItemAccent, fill) >= MIN_CONTRAST
            ? rawItemAccent
            : bodyColor
          : defaultAccent;
        return {
          title: String(rawTitle),
          body: String(it.body ?? it.label ?? ""),
          accent,
        };
      });
      const marginX = 48;
      const gap = 18;
      const cardW = Math.floor((size.width - marginX * 2 - gap * (items.length - 1)) / items.length);
      const headingTop = top + 24;
      const headingH = Math.min(44, Math.max(24, Math.floor((height - 32) * 0.42)));
      const bodyTop = headingTop + headingH + 4;
      const bodyH = Math.max(20, top + height - bodyTop - 8);
      const created = [];
      const refs = [];
      const results = [];

      try {
        for (let i = 0; i < items.length; i += 1) {
          const it = items[i];
          const headingSize = Math.max(12, Math.min(16, fitFontSize(it.title, cardW - 24, null, headingH) ?? 16));
          const left = marginX + i * (cardW + gap);
          const card = await impl["ppt.add_shape"]({
            slide: slideIdx,
            shape: "rounded_rectangle",
            left,
            top,
            width: cardW,
            height,
            fill,
            outline: cardOutline,
          });
          refs.push(shapeRef(card));
          const bar = await impl["ppt.add_shape"]({
            slide: slideIdx,
            shape: "rectangle",
            left: left + 24,
            top: top + 14,
            width: Math.max(20, cardW - 48),
            height: 5,
            fill: it.accent,
            outline: "none",
          });
          refs.push(shapeRef(bar));
          const heading = await impl["ppt.add_text_box"]({
            slide: slideIdx,
            text: it.title,
            left: left + 12,
            top: headingTop,
            width: cardW - 24,
            height: headingH,
            color: it.accent,
            font_size: headingSize,
            bold: true,
            align: "Left",
          });
          refs.push(shapeRef(heading));
          created.push(card.shape, bar.shape, heading.shape);
          results.push(card, bar, heading);
          if (it.body.trim()) {
            const body = await impl["ppt.add_text_box"]({
              slide: slideIdx,
              text: it.body,
              left: left + 12,
              top: bodyTop,
              width: cardW - 24,
              height: bodyH,
              color: bodyColor,
              font_size: 13,
              align: "Left",
            });
            refs.push(shapeRef(body));
            created.push(body.shape);
            results.push(body);
          }
        }
        return {
          ok: true,
          slide: slideIdx,
          ...withSlideId(results[0]?.slideId),
          cards: items.length,
          shapes: created.filter(Boolean),
          shape_refs: refs.filter((r) => r.shape),
          ...collectWarnings(results),
        };
      } catch (err) {
        await cleanupShapes(slideIdx, refs);
        throw err;
      }
    },

    async "ppt.add_process_flow"(args = {}) {
      const slideIdx = requireSlideIndex(args, "slide");
      const rawSteps = Array.isArray(args.steps) ? args.steps : [];
      if (rawSteps.length < 2 || rawSteps.length > 6) {
        throw new HostError(CODES.INVALID, "add_process_flow takes 2 to 6 steps");
      }
      // Validate every step (string or { label, detail? }) BEFORE creating any shape.
      const steps = rawSteps.map((st, i) => {
        if (typeof st === "string") {
          const label = st.trim();
          if (!label) throw new HostError(CODES.INVALID, `steps[${i}] needs a non-empty label`);
          return { label, detail: "" };
        }
        if (!st || typeof st !== "object" || Array.isArray(st)) {
          throw new HostError(CODES.INVALID, `steps[${i}] must be a non-empty string or { label, detail? }`);
        }
        const label = String(st.label ?? st.title ?? "").trim();
        if (!label) throw new HostError(CODES.INVALID, `steps[${i}] needs a non-empty label`);
        return { label, detail: st.detail != null ? String(st.detail).trim() : "" };
      });
      const PALETTE = ["#2563EB", "#0891B2", "#059669", "#D97706", "#7C3AED", "#DB2777"];
      const rawColours = normaliseColours(args.colors, "colors");
      const colours = rawColours?.length ? rawColours : PALETTE;
      const size = await getSlideSize();
      const stepH = 72;
      const hasDetail = steps.some((s) => s.detail);
      const maxTop = Math.max(40, size.height - stepH - (hasDetail ? 66 : 24));
      const top = parseCoord(args.top, 170, "top");
      if (top < 40 || top > maxTop) {
        throw new HostError(CODES.INVALID, `top must be between 40 and ${maxTop} points on a ${size.width}×${size.height} slide`);
      }
      const backdrop = await slideBackdropColor(slideIdx);
      const detailColor = backdrop && readableOn(backdrop) === "#FFFFFF" ? "#E2E8F0" : "#334155";
      const marginX = 48;
      const gap = 10;
      const stepW = Math.floor((size.width - marginX * 2 - gap * (steps.length - 1)) / steps.length);
      const capTop = top + stepH + 14;
      const capHeight = Math.min(110, Math.max(40, size.height - capTop - 12));
      const created = [];
      const refs = [];
      const results = [];

      try {
        for (let i = 0; i < steps.length; i += 1) {
          const st = steps[i];
          const left = marginX + i * (stepW + gap);
          const fill = colours[i % colours.length];
          const chev = await impl["ppt.add_shape"]({
            slide: slideIdx,
            shape: i === 0 ? "pentagon_arrow" : "chevron",
            text: st.label,
            left,
            top,
            width: stepW,
            height: stepH,
            fill,
            outline: "none",
            bold: true,
          });
          refs.push(shapeRef(chev));
          created.push(chev.shape);
          results.push(chev);
          if (st.detail) {
            const cap = await impl["ppt.add_text_box"]({
              slide: slideIdx,
              text: st.detail,
              left,
              top: capTop,
              width: stepW,
              height: capHeight,
              color: detailColor,
              font_size: 12,
              align: "Center",
            });
            refs.push(shapeRef(cap));
            created.push(cap.shape);
            results.push(cap);
          }
        }
        return {
          ok: true,
          slide: slideIdx,
          ...withSlideId(results[0]?.slideId),
          steps: steps.length,
          shapes: created.filter(Boolean),
          shape_refs: refs.filter((r) => r.shape),
          ...collectWarnings(results),
        };
      } catch (err) {
        await cleanupShapes(slideIdx, refs);
        throw err;
      }
    },

    async "ppt.add_timeline"(args = {}) {
      const slideIdx = requireSlideIndex(args, "slide");
      const rawMilestones = Array.isArray(args.milestones) ? args.milestones : [];
      if (rawMilestones.length < 2 || rawMilestones.length > 6) {
        throw new HostError(CODES.INVALID, "add_timeline takes 2 to 6 milestones");
      }
      // Validate every milestone BEFORE creating any shape.
      const milestones = rawMilestones.map((m, i) => {
        if (!m || typeof m !== "object" || Array.isArray(m)) {
          throw new HostError(CODES.INVALID, `milestones[${i}] must be an object with date and title`);
        }
        const date = m.date != null ? String(m.date).trim() : "";
        const title = String(m.title ?? m.label ?? "").trim();
        if (!date || !title) {
          throw new HostError(CODES.INVALID, `milestones[${i}] needs a non-empty date and title`);
        }
        return { date, title, detail: m.detail != null ? String(m.detail).trim() : "" };
      });
      const accent = normaliseColour(args.accent, "accent") ?? "#2563EB";
      const size = await getSlideSize();
      const hasDetail = milestones.some((m) => m.detail);
      const maxRailY = Math.max(110, size.height - (hasDetail ? 116 : 70));
      const railY = parseCoord(args.top, 250, "top");
      if (railY < 110 || railY > maxRailY) {
        throw new HostError(CODES.INVALID, `top must be between 110 and ${maxRailY} points on a ${size.width}×${size.height} slide`);
      }
      const backdrop = await slideBackdropColor(slideIdx);
      const effectiveBg = backdrop ?? "#FFFFFF";
      const darkSlide = readableOn(effectiveBg) === "#FFFFFF";
      const dateColor = contrastRatio(accent, effectiveBg) < MIN_CONTRAST ? readableOn(effectiveBg) : accent;
      const titleColor = darkSlide ? "#F8FAFC" : "#0F172A";
      const detailColor = darkSlide ? "#CBD5E1" : "#475569";
      const railColor = darkSlide ? "#475569" : "#CBD5E1";
      const marginX = 72;
      const usableW = size.width - marginX * 2;
      const detailTop = railY + 64;
      const detailH = Math.min(80, Math.max(36, size.height - detailTop - 12));
      const created = [];
      const refs = [];
      const results = [];

      try {
        const rail = await impl["ppt.add_shape"]({
          slide: slideIdx,
          shape: "rectangle",
          left: marginX,
          top: railY,
          width: usableW,
          height: 4,
          fill: railColor,
          outline: "none",
        });
        refs.push(shapeRef(rail));
        created.push(rail.shape);
        results.push(rail);

        const colW = Math.floor(usableW / milestones.length);
        for (let i = 0; i < milestones.length; i += 1) {
          const m = milestones[i];
          const cx = marginX + Math.round(colW * (i + 0.5));
          const node = await impl["ppt.add_shape"]({
            slide: slideIdx,
            shape: "ellipse",
            left: cx - 12,
            top: railY - 10,
            width: 24,
            height: 24,
            fill: accent,
            outline: effectiveBg,
          });
          refs.push(shapeRef(node));
          const dateBox = await impl["ppt.add_text_box"]({
            slide: slideIdx,
            text: m.date,
            left: cx - Math.floor(colW / 2) + 4,
            top: railY - 46,
            width: Math.max(60, colW - 8),
            height: 30,
            color: dateColor,
            font_size: 13,
            bold: true,
            align: "Center",
          });
          refs.push(shapeRef(dateBox));
          const titleBox = await impl["ppt.add_text_box"]({
            slide: slideIdx,
            text: m.title,
            left: cx - Math.floor(colW / 2) + 4,
            top: railY + 22,
            width: Math.max(60, colW - 8),
            height: 36,
            color: titleColor,
            font_size: 13,
            bold: true,
            align: "Center",
          });
          refs.push(shapeRef(titleBox));
          created.push(node.shape, dateBox.shape, titleBox.shape);
          results.push(node, dateBox, titleBox);
          if (m.detail) {
            const detailBox = await impl["ppt.add_text_box"]({
              slide: slideIdx,
              text: m.detail,
              left: cx - Math.floor(colW / 2) + 4,
              top: detailTop,
              width: Math.max(60, colW - 8),
              height: detailH,
              color: detailColor,
              font_size: 11,
              align: "Center",
            });
            refs.push(shapeRef(detailBox));
            created.push(detailBox.shape);
            results.push(detailBox);
          }
        }
        return {
          ok: true,
          slide: slideIdx,
          ...withSlideId(results[0]?.slideId),
          milestones: milestones.length,
          shapes: created.filter(Boolean),
          shape_refs: refs.filter((r) => r.shape),
          ...collectWarnings(results),
        };
      } catch (err) {
        await cleanupShapes(slideIdx, refs);
        throw err;
      }
    },

    async "ppt.match_size"(args = {}) {
      const slideIdx = requireSlideIndex(args, "slide");
      const names = [...new Set((Array.isArray(args.shapes) ? args.shapes : []).map(String).filter(Boolean))];
      if (names.length < 2) throw new HostError(CODES.INVALID, "match_size needs at least 2 distinct shape names");
      const dim = args.dimension ?? "both";
      const ref = args.reference ?? "first";
      if (!["width", "height", "both"].includes(dim)) throw new HostError(CODES.INVALID, `dimension must be width, height, or both`);
      if (!["first", "max", "min", "average"].includes(ref)) throw new HostError(CODES.INVALID, `reference must be first, max, min, or average`);
      return run(async (ctx) => {
        const size = await slideSizeOf(ctx);
        const slide = await shapesOf(ctx, slideIdx);
        const items = await shapesOn(ctx, slide);
        const found = names.map((name) => {
          const at = findShapeIndex(items, name);
          if (at < 0) throw new HostError(CODES.INVALID, `shape “${name}” not found on slide ${slideIdx + 1}`);
          const s = items[at];
          const box = rectOf(s);
          if (!box) throw new HostError(CODES.UNSUPPORTED, `cannot read geometry of “${name}”`);
          return { shape: s, box, isLine: kindOf(s) === "line" };
        });
        const pick = (vals) => {
          if (ref === "max") return Math.max(...vals);
          if (ref === "min") return Math.min(...vals);
          if (ref === "average") return Math.round((vals.reduce((a, b) => a + b, 0) / vals.length) * 10) / 10;
          return vals[0];
        };
        const widthVals = found.filter((f) => !(f.isLine && f.box.width === 0)).map((f) => f.box.width);
        const heightVals = found.filter((f) => !(f.isLine && f.box.height === 0)).map((f) => f.box.height);
        const targetW = widthVals.length ? pick(widthVals) : 0;
        const targetH = heightVals.length ? pick(heightVals) : 0;
        if ((dim === "width" || dim === "both") && !(targetW > 0)) {
          throw new HostError(CODES.INVALID, `target width must be positive; got ${targetW}`);
        }
        if ((dim === "height" || dim === "both") && !(targetH > 0)) {
          throw new HostError(CODES.INVALID, `target height must be positive; got ${targetH}`);
        }
        const appliedW = Math.min(targetW, size.width);
        const appliedH = Math.min(targetH, size.height);
        let clamped = (dim !== "height" && appliedW < targetW) || (dim !== "width" && appliedH < targetH);
        for (const f of found) {
          if ((dim === "width" || dim === "both") && !(f.isLine && f.box.width === 0)) {
            f.shape.width = appliedW;
            if (f.box.left + appliedW > size.width) {
              f.shape.left = Math.max(0, size.width - appliedW);
              clamped = true;
            }
          }
          if ((dim === "height" || dim === "both") && !(f.isLine && f.box.height === 0)) {
            f.shape.height = appliedH;
            if (f.box.top + appliedH > size.height) {
              f.shape.top = Math.max(0, size.height - appliedH);
              clamped = true;
            }
          }
        }
        await ctx.sync();
        return {
          ok: true,
          slide: slideIdx,
          matched: found.length,
          ...(dim !== "height" ? { width: appliedW } : {}),
          ...(dim !== "width" ? { height: appliedH } : {}),
          ...(clamped ? { warning: "one or more shapes were repositioned to stay within slide bounds" } : {}),
        };
      });
    },

    async "ppt.normalize_typography"(args = {}) {
      // Lossless Undo path: restore exact pre-edit font sizes and colours.
      if (Array.isArray(args._restore)) {
        if (!args._restore.length) return { slides_updated: 0, shapes_updated: 0, restored: true };
        const bySlide = new Map();
        for (const entry of args._restore) {
          const key = entry.slideId ? `id:${entry.slideId}` : `idx:${entry.slide}`;
          if (!bySlide.has(key)) bySlide.set(key, { slideIdx: entry.slide, slideId: entry.slideId ?? null, entries: [] });
          bySlide.get(key).entries.push(entry);
        }
        let restored = 0;
        let slidesRestored = 0;
        const groups = [...bySlide.values()];
        for (let start = 0; start < groups.length; start += OUTLINE_CHUNK) {
          const batch = groups.slice(start, start + OUTLINE_CHUNK);
          await run(async (ctx) => {
            const slides = ctx.presentation.slides;
            slides.load("items/id");
            await ctx.sync();
            for (const { slideIdx, slideId, entries } of batch) {
              const { slide } = resolveSlide(slides, slideIdx, slideId);
              if (!slide) continue;
              const items = [...(await namedShapes(ctx, slide))];
              let slideHit = false;
              for (const entry of entries) {
                const at = findShapeIndex(items, entry.shape, entry.shapeId);
                if (at < 0) continue;
                const font = items[at].textFrame?.textRange?.font;
                if (!font) continue;
                if (entry.size !== undefined && entry.size !== null) font.size = entry.size;
                if (entry.color !== undefined && entry.color !== null) font.color = entry.color;
                restored += 1;
                slideHit = true;
              }
              if (slideHit) slidesRestored += 1;
            }
            await ctx.sync();
          });
        }
        return { slides_updated: slidesRestored, shapes_updated: restored, restored: true };
      }

      const titleColor = args.title_color ? normaliseColour(args.title_color, "title_color") : null;
      const bodyColor = args.body_color ? normaliseColour(args.body_color, "body_color") : null;
      const titleSize = normaliseFontSize(args.title_size, "title_size") ?? null;
      const bodySize = normaliseFontSize(args.body_size, "body_size") ?? null;
      if (!titleColor && !bodyColor && titleSize === null && bodySize === null) {
        throw new HostError(CODES.INVALID, "specify at least one of title_size, body_size, title_color, or body_color");
      }
      const { total, size } = await run(async (ctx) => {
        const slides = ctx.presentation.slides;
        slides.load("items/id");
        await ctx.sync();
        return { total: slides.items.length, size: await slideSizeOf(ctx) };
      });
      const span = deckSpan(total, args, "typography normalisation");
      let updated = 0;
      let slidesMutated = 0;
      let skippedLowContrast = 0;
      const before = [];
      const completed = new Set();

      const readFontSize = (f) => {
        try {
          return typeof f.size === "number" ? f.size : null;
        } catch {
          return null;
        }
      };
      const readFontColor = (f) => {
        try {
          return f.color || null;
        } catch {
          return null;
        }
      };

      const normalizeSlideInCtx = async (ctx, slide, i) => {
        const items = await shapesOn(ctx, slide);
        const texts = await textsOf(ctx, items);
        const slideBackdrop = fullBackdropOf(items, size, texts)?.color ?? null;
        const textIdxs = [];
        for (let idx = 0; idx < items.length; idx += 1) {
          if (texts[idx] === null) continue;
          const text = String(texts[idx]).trim();
          if (!text || CHROME_OR_MEDIA.test(items[idx].name)) continue;
          if (!items[idx].textFrame?.textRange?.font) continue;
          textIdxs.push(idx);
        }
        // Load current font size & color to preserve large KPI callouts and capture Undo state.
        if (textIdxs.length) {
          try {
            for (const idx of textIdxs) items[idx].load?.("textFrame/textRange/font/size,textFrame/textRange/font/color");
            await ctx.sync();
          } catch { /* older host or unreadable font: proceed best-effort */ }
        }
        const slideSnaps = [];
        let slideLowContrast = 0;
        for (const idx of textIdxs) {
          const s = items[idx];
          const text = String(texts[idx]).trim();
          const wc = text.split(/\s+/).filter(Boolean).length;
          const box = rectOf(s);
          const font = s.textFrame.textRange.font;
          const curSize = readFontSize(font);
          const curColor = readFontColor(font);
          const isTitle =
            TITLE_NAME.test(s.name) ||
            (/^text\s*box/i.test(s.name) && Boolean(box && box.top < 120) && wc <= 15);
          const isKpiMetric = !isTitle && curSize !== null && curSize >= 22 && wc <= 3 && text.length <= 20;
          const wantSize = isTitle ? titleSize : isKpiMetric ? null : bodySize;
          const wantColor = isTitle ? titleColor : bodyColor;
          const effBg = effectiveBgOf(items, idx) ?? slideBackdrop;
          let applyColor = wantColor;
          if (applyColor && effBg) {
            const ratio = contrastRatio(applyColor, effBg);
            if (ratio !== null && ratio < MIN_CONTRAST) {
              applyColor = null;
              slideLowContrast += 1;
            }
          }
          if (wantSize === null && !applyColor) continue;
          const sid = shapeIdOf(s);
          const snap = { slide: i, ...withSlideId(slide.id), shape: s.name, ...withShapeId(sid) };
          if (wantSize !== null) {
            if (curSize !== null) snap.size = curSize;
            font.size = wantSize;
          }
          if (applyColor) {
            if (curColor) snap.color = curColor;
            font.color = applyColor;
          }
          slideSnaps.push(snap);
        }
        if (slideSnaps.length) await ctx.sync();
        skippedLowContrast += slideLowContrast;
        if (slideSnaps.length) {
          before.push(...slideSnaps);
          updated += slideSnaps.length;
          slidesMutated += 1;
        }
        completed.add(i);
      };

      for (let start = span.from; start <= span.to; start += OUTLINE_CHUNK) {
        const end = Math.min(span.to, start + OUTLINE_CHUNK - 1);
        try {
          await run(async (ctx) => {
            const slides = ctx.presentation.slides;
            slides.load("items/id");
            await ctx.sync();
            for (let i = start; i <= end; i += 1) {
              if (!completed.has(i) && slides.items[i]) await normalizeSlideInCtx(ctx, slides.items[i], i);
            }
          });
        } catch {
          for (let i = start; i <= end; i += 1) {
            if (completed.has(i)) continue;
            try {
              await run(async (ctx) => {
                const slides = ctx.presentation.slides;
                slides.load("items/id");
                await ctx.sync();
                if (slides.items[i]) await normalizeSlideInCtx(ctx, slides.items[i], i);
              });
            } catch { /* isolate unreadable slide */ }
          }
        }
      }
      return {
        slides_updated: slidesMutated,
        shapes_updated: updated,
        ...(skippedLowContrast ? { skipped_low_contrast: skippedLowContrast } : {}),
        before,
      };
    },

    async "ppt.export_rehearsal_script"(args = {}) {
      const wpm = Math.max(60, Math.min(250, Number(args.words_per_minute ?? 130) || 130));
      const total = await run(async (ctx) => {
        const slides = ctx.presentation.slides;
        slides.load("items/id");
        await ctx.sync();
        return slides.items.length;
      });
      const span = deckSpan(total, args, "a rehearsal script");
      const script = [];
      const skippedSlides = [];
      const completed = new Set();
      let totalWords = 0;
      let notesBroken = notesMissing;

      const readScriptSlide = async (ctx, slide, i) => {
        const items = await namedShapes(ctx, slide);
        const texts = await textsOf(ctx, items);
        let titleIdx = items.findIndex((s, n) => TITLE_NAME.test(s.name) && String(texts[n] ?? "").trim());
        if (titleIdx < 0) {
          titleIdx = items.findIndex(
            (s, n) => !CHROME_OR_MEDIA.test(s.name) && /^text\s*box/i.test(s.name) && String(texts[n] ?? "").trim(),
          );
        }
        const title = titleIdx >= 0 ? String(texts[titleIdx]).trim() : `Slide ${i + 1}`;
        let notes = "";
        if (!notesBroken) {
          if (slide.notesSlide) {
            try {
              slide.notesSlide.load("body/text");
              await ctx.sync();
              notes = String(slide.notesSlide.body?.text ?? "").trim();
            } catch {
              notesBroken = true;
              notes = "";
            }
          } else {
            notesBroken = true;
          }
        }
        const wc = notes ? notes.split(/\s+/).filter(Boolean).length : 0;
        totalWords += wc;
        script.push({
          slide: i,
          slide_number: i + 1,
          title: clip(title, 100),
          notes,
          words: wc,
          est_seconds: Math.round((wc / wpm) * 60),
        });
        completed.add(i);
      };

      for (let start = span.from; start <= span.to; start += OUTLINE_CHUNK) {
        const end = Math.min(span.to, start + OUTLINE_CHUNK - 1);
        try {
          await run(async (ctx) => {
            const slides = ctx.presentation.slides;
            slides.load("items/id");
            await ctx.sync();
            for (let i = start; i <= end; i += 1) {
              if (!completed.has(i) && slides.items[i]) await readScriptSlide(ctx, slides.items[i], i);
            }
          });
        } catch {
          for (let i = start; i <= end; i += 1) {
            if (completed.has(i)) continue;
            try {
              await run(async (ctx) => {
                const slides = ctx.presentation.slides;
                slides.load("items/id");
                await ctx.sync();
                if (slides.items[i]) await readScriptSlide(ctx, slides.items[i], i);
              });
            } catch {
              skippedSlides.push(i);
            }
          }
        }
      }

      return {
        slides: script.length,
        words_per_minute: wpm,
        total_words: totalWords,
        est_minutes: Math.round((totalWords / wpm) * 10) / 10,
        ...(notesBroken ? { notes_supported: false, note: NO_NOTES } : {}),
        ...(skippedSlides.length ? { skipped_slides: skippedSlides } : {}),
        script,
      };
    },
  };

  const NO_HIDE_SLIDE = "Office.js does not expose slide visibility in PowerPoint yet; hide or unhide the slide in PowerPoint's slide list instead";

  /** Read a PowerPoint table shape's 2D cell text (PowerPointApi 1.8), or null if unavailable. */
  async function tableValuesOf(ctx, shape) {
    if (typeof shape?.getTable !== "function") return null;
    try {
      const table = shape.getTable();
      table.load("values");
      await ctx.sync();
      if (Array.isArray(table.values)) {
        return table.values.map((row) => (Array.isArray(row) ? row.map((cell) => String(cell ?? "")) : []));
      }
    } catch { /* fall back to row/column cell reads below */ }
    try {
      const table = shape.getTable();
      table.load(["rowCount", "columnCount"]);
      await ctx.sync();
      const rCount = Math.min(Number(table.rowCount) || 0, 50);
      const cCount = Math.min(Number(table.columnCount) || 0, 20);
      if (!rCount || !cCount || typeof table.getCellOrNullObject !== "function") return null;
      const grid = [];
      for (let r = 0; r < rCount; r += 1) {
        const row = [];
        for (let c = 0; c < cCount; c += 1) {
          const cell = table.getCellOrNullObject(r, c);
          cell.load(["isNullObject", "text"]);
          row.push(cell);
        }
        grid.push(row);
      }
      await ctx.sync();
      return grid.map((row) => row.map((cell) => (cell.isNullObject ? "" : String(cell.text ?? ""))));
    } catch {
      return null;
    }
  }

  /** Recursively collect text-capable leaf shapes and tables inside a PowerPoint Group shape. */
  async function collectGroupTextShapes(ctx, shape, prefix = "", depth = 0) {
    if (depth > 5) return [];
    try {
      const children = shape?.group?.shapes;
      if (!children || typeof children.load !== "function") return [];
      children.load("items/id,items/name,items/type");
      await ctx.sync();
      const childItems = children.items ?? [];
      const out = [];
      for (const child of childItems) {
        const path = prefix ? `${prefix}/${child.name}` : child.name;
        const kind = kindOf(child);
        if (kind === "group") {
          out.push(...(await collectGroupTextShapes(ctx, child, path, depth + 1)));
        } else if (kind === "table" && typeof child.getTable === "function") {
          out.push({ shape: child, path, id: shapeIdOf(child), kind: "table" });
        } else if (!textless(child)) {
          out.push({ shape: child, path, id: shapeIdOf(child), kind: "text" });
        }
      }
      return out;
    } catch {
      return [];
    }
  }

  /** Read text of child shapes inside a PowerPoint Group shape (including nested groups & tables), or null. */
  async function groupTextsOf(ctx, shape, depth = 0) {
    if (depth > 5) return null;
    try {
      const children = shape?.group?.shapes;
      if (!children || typeof children.load !== "function") return null;
      children.load("items/name,items/type");
      await ctx.sync();
      const childItems = children.items ?? [];
      if (!childItems.length) return null;
      const childTexts = await textsOf(ctx, childItems);
      const parts = [];
      for (let i = 0; i < childItems.length; i += 1) {
        const child = childItems[i];
        const t = String(childTexts[i] ?? "").trim();
        if (t) {
          parts.push({ name: child.name, text: t });
        } else {
          const kind = kindOf(child);
          if (kind === "group") {
            const nested = await groupTextsOf(ctx, child, depth + 1);
            if (nested?.length) parts.push(...nested);
          } else if (kind === "table") {
            const rows = await tableValuesOf(ctx, child);
            if (rows?.length) {
              const joined = rows.map((r) => r.join(" | ")).join("\n").trim();
              if (joined) parts.push({ name: child.name, text: joined });
            }
          }
        }
      }
      return parts;
    } catch {
      return null;
    }
  }

  /** Clean up partially created shapes if a multi-shape builder fails mid-way. */
  async function cleanupShapes(slideIdx, refs) {
    if (!refs.length) return;
    try {
      await impl["ppt.delete_shape"]({ slide: slideIdx, _shapes: refs });
    } catch { /* best-effort rollback: never mask the original error */ }
  }

  /** Resolve a shape's effective solid background from its own fill or a solid card beneath it. */
  function effectiveBgOf(items, at) {
    const own = fillOf(items[at]);
    if (own) return own;
    const box = rectOf(items[at]);
    if (!box) return null;
    for (let j = at - 1; j >= 0; j -= 1) {
      const colour = fillOf(items[j]);
      if (!colour) continue;
      const other = rectOf(items[j]);
      if (!other || coveredFraction(other, box) < COVERED) continue;
      return colour;
    }
    return null;
  }

  /** Actual slide dimensions in points via presentation.pageSetup, falling back to widescreen 960×540. */
  async function slideSizeOf(ctx) {
    try {
      const setup = ctx.presentation?.pageSetup;
      if (setup && typeof setup.load === "function") {
        setup.load("slideWidth,slideHeight");
        await ctx.sync();
        const w = Number(setup.slideWidth);
        const h = Number(setup.slideHeight);
        if (Number.isFinite(w) && w > 0 && Number.isFinite(h) && h > 0) return { width: w, height: h };
      }
    } catch { /* older PowerPoint build without pageSetup */ }
    return SLIDE;
  }

  const getSlideSize = () => run(slideSizeOf);

  /** Locate an existing textless low-z-order opaque full-bleed solid backdrop shape on the slide, or null. */
  function fullBackdropOf(items, size, texts) {
    // Low z-order scan: stop once a text-bearing shape sits beneath higher layers so a
    // full-bleed overlay drawn on top of slide text is never mistaken for the backdrop.
    for (let i = 0; i < items.length; i += 1) {
      if (String(texts[i] ?? "").trim()) break;
      const s = items[i];
      let transparency;
      try {
        transparency = s.fill?.transparency;
      } catch {
        transparency = undefined;
      }
      if (typeof transparency === "number" && transparency > 0) continue;
      const fill = fillOf(s);
      if (!fill) continue;
      const box = rectOf(s);
      if (!box) continue;
      if (box.left <= 1 && box.top <= 1 && box.left + box.width >= size.width - 2 && box.top + box.height >= size.height - 2) {
        return { shape: s, color: fill, index: i };
      }
    }
    return null;
  }

  /** Solid colour of the slide's full-bleed backdrop (if any), used by builders to adapt to dark slides. */
  async function slideBackdropColor(slideIdx) {
    return run(async (ctx) => {
      const size = await slideSizeOf(ctx);
      const slide = await shapesOf(ctx, slideIdx);
      const items = await shapesOn(ctx, slide);
      const texts = await textsOf(ctx, items);
      return fullBackdropOf(items, size, texts)?.color ?? null;
    }).catch(toNull);
  }

  /** Merge `covers` and `contrast` warnings from child builder shapes into a single return mixin. */
  function collectWarnings(results) {
    const covers = [];
    const seenCover = new Set();
    const contrasts = [];
    const seenContrast = new Set();
    for (const r of results) {
      if (Array.isArray(r?.covers)) {
        for (const c of r.covers) {
          if (!seenCover.has(c.name)) {
            seenCover.add(c.name);
            covers.push(c);
          }
        }
      }
      if (r?.contrast) {
        const key = `${r.contrast.text_color}|${r.contrast.fill}|${r.contrast.on}`;
        if (!seenContrast.has(key)) {
          seenContrast.add(key);
          contrasts.push(r.contrast);
        }
      }
    }
    const hint = covers.length
      ? `This composite group overlaps existing slide content (${covers.map((c) => c.name).slice(0, 4).join(", ")}); undo and re-add it at a clearer position (check ppt.read_slide_geometry) rather than moving a single child shape.`
      : null;
    return {
      ...(covers.length ? { covers, hint } : {}),
      ...(contrasts.length ? { contrast: contrasts[0], contrast_warnings: contrasts } : {}),
    };
  }

  /** A slide's shapes with id, name and type loaded. */
  async function namedShapes(ctx, slide) {
    slide.shapes.load("items/id,items/name,items/type");
    await ctx.sync();
    return slide.shapes.items ?? [];
  }

  const kindOf = (shape) => {
    try {
      return String(shape.type ?? "shape").toLowerCase();
    } catch {
      return "shape";
    }
  };
  // All non-text PowerPoint.ShapeType values: asking for textFrame or fill on these fails batch syncs.
  const textless = (shape) =>
    /^(image|table|group|line|unsupported|chart|smartart|diagram|graphic|media|model3d|ole|ink|contentapp)$/.test(kindOf(shape));
  const isVisualMedia = (kind) => /^(image|table|chart|smartart|diagram|graphic|media)$/.test(kind);

  /**
   * The text of each shape, or null for a shape that has none (a picture, a table).
   * Office.js fails a whole batch if one shape in it has no text frame, so the likely
   * offenders are skipped by type and, if the batch still fails, each is asked alone.
   */
  async function textsOf(ctx, shapes) {
    const read = (shape) => {
      try {
        return shape.textFrame?.textRange?.text ?? "";
      } catch {
        return null;
      }
    };
    const candidates = shapes.filter((shape) => !textless(shape));
    for (const shape of candidates) shape.load("textFrame/textRange/text");
    try {
      await ctx.sync();
      return shapes.map((shape) => (textless(shape) ? null : read(shape)));
    } catch { /* one of them has no text after all */ }
    const out = [];
    for (const shape of shapes) {
      if (textless(shape)) {
        out.push(null);
        continue;
      }
      try {
        shape.load("textFrame/textRange/text");
        await ctx.sync();
        out.push(read(shape));
      } catch {
        out.push(null);
      }
    }
    return out;
  }

  async function shapesOf(ctx, slideIndex, slideId = null) {
    const slides = ctx.presentation.slides;
    slides.load("items/id");
    await ctx.sync();
    const { slide } = resolveSlide(slides, slideIndex, slideId);
    if (!slide) throw new HostError(CODES.BOUNDS, `there is no slide ${(slideIndex ?? 0) + 1}`);
    return slide;
  }

  // ───────────────────────────────── what the model cannot see on the slide

  /**
   * A slide's shapes with the geometry and fill a placement question needs.
   * Geometry is loaded across all shapes first; fill is then loaded only on fillable shapes
   * (skipping tables, images, lines, groups, charts) so a single non-fillable shape on the
   * slide never drops fill/backdrop metadata for every other shape.
   */
  async function shapesOn(ctx, slide) {
    let items = null;
    for (const props of [
      "items/id,items/name,items/type,items/left,items/top,items/width,items/height",
      "items/name,items/type",
    ]) {
      try {
        slide.shapes.load(props);
        await ctx.sync();
        items = slide.shapes.items ?? [];
        break;
      } catch { /* ask for less: the rest of the answer is still worth having */ }
    }
    if (!items) return [];
    const fillable = items.filter((s) => !textless(s));
    if (fillable.length) {
      try {
        for (const s of fillable) s.load?.("fill/type,fill/foregroundColor,fill/transparency");
        await ctx.sync();
      } catch {
        for (const s of fillable) {
          try {
            s.load?.("fill/type,fill/foregroundColor");
            await ctx.sync();
          } catch { /* shape has no readable fill */ }
        }
      }
    }
    return items;
  }

  /** A shape's box in points, or null when it cannot be read. */
  const rectOf = (shape) => {
    try {
      const box = { left: Number(shape.left), top: Number(shape.top), width: Number(shape.width), height: Number(shape.height) };
      return Object.values(box).every(Number.isFinite) ? box : null;
    } catch {
      return null;
    }
  };

  /** A shape's solid fill as #RRGGBB, or null when it has none (or is transparent / unreadable). */
  const fillOf = (shape) => {
    try {
      const fill = shape.fill;
      if (!fill) return null;
      const type = fill.type;
      if (type !== undefined && type !== null && String(type).toLowerCase() !== "solid") return null;
      let transparency;
      try {
        transparency = fill.transparency;
      } catch {
        transparency = undefined;
      }
      if (typeof transparency === "number" && transparency >= 0.85) return null;
      const raw = fill.foregroundColor;
      if (!raw) return null;
      const str = String(raw).trim();
      const norm = normaliseHex6(str);
      return norm ?? (/^#?[0-9a-f]{8}$/i.test(str) ? null : str);
    } catch {
      return null;
    }
  };

  /** How much of `inner`'s box `outer` covers, 0…1; 0 when they do not overlap at all. */
  function coveredFraction(outer, inner) {
    if (!(inner.width > 0 && inner.height > 0)) return 0;
    const w = Math.min(outer.left + outer.width, inner.left + inner.width) - Math.max(outer.left, inner.left);
    const h = Math.min(outer.top + outer.height, inner.top + inner.height) - Math.max(outer.top, inner.top);
    return w > 0 && h > 0 ? (w * h) / (inner.width * inner.height) : 0;
  }

  /**
   * The shapes with text that the shape just added is now sitting on top of.
   *
   * The model cannot see the slide: a banner drawn over an existing title hid it
   * completely, and coloured header boxes drawn over a title half-hid it (both seen live,
   * 2026-12-01). Each one is named, with the first 40 characters of its text, and the
   * report carries a fix it can act on rather than advice it cannot: the `top` that sits
   * just below the lowest text it covers and still fits the 540-point slide, with
   * ppt.move_shape named as the call that uses it. A shape sent to the back covers
   * nothing, because every other shape on the slide — text or not — is in front of it.
   */
  async function coverReport(ctx, slide, shapeName, slideIndex = 0, shapeId = null) {
    const size = await slideSizeOf(ctx);
    const items = await shapesOn(ctx, slide);
    const at = findShapeIndex(items, shapeName, shapeId);
    const mine = at > 0 ? rectOf(items[at]) : null;
    if (!mine) return null;
    const behind = items.slice(0, at);
    const texts = await textsOf(ctx, behind);
    const covers = [];
    const bottoms = [];
    behind.forEach((other, i) => {
      const box = rectOf(other);
      if (!box) return;
      const text = String(texts[i] ?? "").replace(/\s+/g, " ").trim();
      const kind = text ? null : kindOf(other);
      if (kind && isVisualMedia(kind) && box.width >= size.width * 0.85 && box.height >= size.height * 0.85 && i <= 1) return;
      const label = text || (kind && (isVisualMedia(kind) || kind === "group") ? `[${kind}]` : "");
      if (!label) return;
      if (Math.max(coveredFraction(mine, box), coveredFraction(box, mine)) < COVERED) return;
      covers.push({ name: other.name, text: clip(label, 40) });
      bottoms.push(box.top + box.height);
    });
    if (!covers.length) return null;
    // Below the text it covers, or as low as the slide allows when that would not fit.
    const lowest = Math.max(...bottoms);
    const clear = Math.round(lowest + COVER_GAP);
    const fits = clear + mine.height <= size.height;
    const top = fits ? clear : Math.max(0, Math.round(size.height - mine.height));
    const where = fits
      ? `top ${top} sits just below the text it covers and still fits the ${size.height}-point slide`
      : `top ${top} is as low as it can go and still fit the ${size.height}-point slide, so give a smaller height as well`;
    return {
      covers,
      fix: { verb: "ppt.move_shape", args: { slide: slideIndex, shape: shapeName, top } },
      hint: `Move it clear with ppt.move_shape: slide ${slideIndex + 1} (index ${slideIndex}), shape "${shapeName}", ${where} — or send_to_back if it is meant to sit behind the text, or put the text inside the shape.`,
    };
  }

  /**
   * What a shape's text is sitting on: its own solid fill, or else the topmost solid-filled
   * shape beneath it that it overlaps — a slide-sized background rectangle, a coloured
   * header bar. Null when the slide's own background shows through: an add-in cannot read
   * it, and a guess about it is worse than silence.
   */
  async function backdropOf(ctx, slide, shapeName, shapeId = null) {
    const items = await shapesOn(ctx, slide);
    const at = findShapeIndex(items, shapeName, shapeId);
    if (at < 0) return null;
    const own = fillOf(items[at]);
    if (own) return { color: own, on: items[at].name };
    const box = rectOf(items[at]);
    if (!box) return null;
    for (let i = at - 1; i >= 0; i--) {
      const colour = fillOf(items[i]);
      if (!colour) continue;
      const other = rectOf(items[i]);
      if (!other || coveredFraction(other, box) < COVERED) continue;
      return { color: colour, on: items[i].name };
    }
    return null;
  }

  /**
   * A warning when a text colour cannot be read on the fill beneath it, else undefined.
   *
   * "Make every title purple" put purple text on a purple title-slide background (seen
   * live, 2026-12-01): the model changes a colour it cannot see against. Both colours are
   * named, with the ratio and a black-or-white colour that does read.
   */
  async function lowContrast(ctx, slide, shapeName, color, shapeId = null) {
    if (!color) return undefined;
    const backdrop = await backdropOf(ctx, slide, shapeName, shapeId);
    if (!backdrop) return undefined;
    const ratio = contrastRatio(color, backdrop.color);
    if (ratio === null || ratio >= MIN_CONTRAST) return undefined;
    const readable = readableOn(backdrop.color);
    const shown = Math.round(ratio * 10) / 10;
    return {
      contrast: {
        text_color: String(color),
        fill: backdrop.color,
        on: backdrop.on,
        ratio: Math.round(ratio * 100) / 100,
        readable,
        hint: `${color} on ${backdrop.color} (${backdrop.on}) is ${shown}:1, under the ${MIN_CONTRAST}:1 that keeps text readable. Use ${readable}, or put the text on a darker or lighter fill.`,
      },
    };
  }

  /** The colour a shape's text is drawn in, as #RRGGBB, or null where it cannot be read. */
  async function textColourOf(ctx, shape) {
    try {
      shape.load("textFrame/textRange/font/color");
      await ctx.sync();
      const raw = shape.textFrame.textRange.font.color;
      return raw ? normaliseHex6(raw) ?? String(raw).trim() : null;
    } catch {
      return null;
    }
  }

  function assertTextShape(shape, verbLabel) {
    if (!textless(shape)) return;
    const kind = kindOf(shape);
    const hint = kind === "table" ? "; use ppt.format_table_cell to edit or format table cells" : "";
    throw new HostError(CODES.INVALID, `shape “${shape.name}” (${kind}) does not have editable text for ${verbLabel}${hint}`);
  }

  async function shapeOn(ctx, slideIndex, shapeName, shapeId = null, slideId = null) {
    const slides = ctx.presentation.slides;
    slides.load("items/id");
    await ctx.sync();
    const { slide } = resolveSlide(slides, slideIndex, slideId);
    if (!slide) throw new HostError(CODES.BOUNDS, `there is no slide ${(slideIndex ?? 0) + 1}`);
    try {
      slide.shapes.load("items/id,items/name,items/type");
      await ctx.sync();
    } catch {
      slide.shapes.load("items/name");
      await ctx.sync();
    }
    const at = findShapeIndex(slide.shapes.items, shapeName, shapeId);
    if (at < 0) {
      const names = slide.shapes.items.map((s) => s.name).join(", ");
      throw new HostError(CODES.INVALID, `slide ${slideIndex + 1} has no shape “${shapeName}” (it has: ${names})`);
    }
    return slide.shapes.items[at];
  }

  async function execute({ verb, args = {} }) {
    const fn = impl[verb];
    if (!fn) throw new HostError(CODES.UNSUPPORTED, `${verb} is not implemented for PowerPoint in this build`);
    const mutating = Boolean(VERBS[verb] && VERBS[verb].risk !== "read");
    // An OOXML fragment or a linked part could point at a web address: refused before
    // anything is written (core/external.js).
    if (mutating) refuseExternalWrite({ host: "powerpoint", verb, args });
    // asHostError: an argument that would not parse is a HostError with a code, not a bare Error.
    // The adapter owns its version counter: bump in finally so even a partial multi-step
    // mutation invalidates stale changesets in the drift detector.
    let result;
    try {
      result = await fn(args);
    } catch (error) {
      if (mutating) version += 1;
      throw asHostError(error);
    }
    if (mutating) version += 1;
    return result;
  }

  /** One slide by index (or slideId), or a refusal that says how many there are. */
  async function slideAt(ctx, index, slideId = null) {
    const slides = ctx.presentation.slides;
    slides.load("items/id");
    await ctx.sync();
    const { slide } = resolveSlide(slides, index, slideId);
    if (!slide) throw new HostError(CODES.BOUNDS, `there is no slide ${Number(index ?? 0) + 1}; the deck has ${slides.items.length}`);
    return slide;
  }

  /** Load all slideMasters in the presentation, falling back to getItemAt(0) on thin mocks. */
  async function allMasters(ctx) {
    const col = ctx.presentation.slideMasters;
    if (typeof col.load === "function") {
      col.load("items/id,items/name");
      await ctx.sync();
      if (Array.isArray(col.items) && col.items.length) return col.items;
    }
    const first = col.getItemAt(0);
    first.load("id,name");
    await ctx.sync();
    return [first];
  }

  /** Enumerate every layout across all slideMasters. */
  async function allLayouts(ctx) {
    const masters = await allMasters(ctx);
    for (const m of masters) m.layouts.load("items/id,items/name");
    await ctx.sync();
    const entries = [];
    for (const master of masters) {
      for (const layout of master.layouts.items ?? []) {
        entries.push({ master, layout });
      }
    }
    return { masters, entries };
  }

  /** A layout by id, name (any case), or index across all masters; optionally restricted to preferredMasterId. */
  async function layoutNamed(ctx, wanted, { preferredMasterId = null, layoutId = null, allowDefault = false, sameMasterOnly = false } = {}) {
    const { entries } = await allLayouts(ctx);
    const sameMaster = preferredMasterId ? entries.filter((e) => e.master.id === preferredMasterId) : entries;
    const ordered = preferredMasterId
      ? [...sameMaster, ...entries.filter((e) => e.master.id !== preferredMasterId)]
      : entries;
    const trimmed = typeof wanted === "string" ? wanted.trim() : wanted;
    let hit = null;
    if (layoutId) {
      hit = ordered.find((e) => e.layout.id === layoutId) ?? null;
    }
    if (!hit) {
      if (typeof trimmed === "number") {
        hit = entries[trimmed] ?? null;
      } else {
        const str = String(trimmed ?? "");
        const lower = str.toLowerCase();
        hit =
          (str ? ordered.find((e) => e.layout.id === str) : undefined) ??
          ordered.find((e) => e.layout.name === str) ??
          ordered.find((e) => String(e.layout.name).toLowerCase() === lower) ??
          (/^\d+$/.test(str) ? entries[Number(str)] : undefined) ??
          (allowDefault && !str ? ordered[0] : undefined);
      }
    }
    if (!hit) {
      throw new HostError(CODES.INVALID, `there is no layout “${wanted}”; this deck has: ${entries.map((e) => e.layout.name).join(", ")}`);
    }
    if (sameMasterOnly && preferredMasterId && hit.master.id !== preferredMasterId) {
      const available = sameMaster.map((e) => e.layout.name).join(", ");
      throw new HostError(
        CODES.INVALID,
        `layout “${hit.layout.name}” belongs to slide master “${hit.master.name ?? hit.master.id}”, not this slide's master; available layouts on this master: ${available}`,
      );
    }
    return hit;
  }

  /** The master's theme colours as {accent1: "#RRGGBB", …}, or null where they cannot be read. */
  async function themeColours(ctx, master) {
    try {
      const scheme = master.themeColorScheme;
      if (!scheme || typeof scheme.getThemeColor !== "function") return null;
      const read = THEME_COLOURS.map((name) => [name, scheme.getThemeColor(name)]);
      await ctx.sync();
      return Object.fromEntries(
        read.map(([name, result]) => {
          const val = result.value;
          return [name[0].toLowerCase() + name.slice(1), normaliseHex6(val) ?? val];
        }),
      );
    } catch {
      return null; // older PowerPoint: the property is there, the host refuses it
    }
  }

  /** The undo of an added shape or result-dependent op, now that the result is known; undefined otherwise. */
  function completeInverse(change) {
    if (change.verb === "ppt.add_slide" || change.verb === "ppt.duplicate_slide") {
      const index = change.result?.index;
      const slideId = change.result?.slideId;
      return Number.isInteger(index)
        ? { verb: "ppt.delete_slide", args: { index, ...(slideId ? { slideId } : {}) } }
        : null;
    }
    if (change.verb === "ppt.move_slide") {
      const { from, to } = change.result ?? {};
      return Number.isInteger(from) && Number.isInteger(to) ? { verb: "ppt.move_slide", args: { from: to, to: from } } : null;
    }
    if (change.verb === "ppt.replace_text_everywhere") {
      const entries = change.result?.before;
      return Array.isArray(entries)
        ? { verb: "ppt.replace_text_everywhere", args: { _restore: entries } }
        : null;
    }
    if (change.verb === "ppt.normalize_typography") {
      const entries = change.result?.before;
      return Array.isArray(entries)
        ? { verb: "ppt.normalize_typography", args: { _restore: entries } }
        : null;
    }
    if (change.verb === "ppt.set_slide_background" && change.result?.replaced_color) {
      return {
        verb: "ppt.set_slide_background",
        args: {
          slide: change.result.slide ?? targetIndex(change.args),
          ...withSlideId(change.result.slideId),
          color: change.result.replaced_color,
        },
      };
    }
    if (ADDS_SHAPES.has(change.verb)) {
      const refs = Array.isArray(change.result?.shape_refs) && change.result.shape_refs.length
        ? change.result.shape_refs
        : Array.isArray(change.result?.shapes) && change.result.shapes.length
          ? change.result.shapes
          : null;
      return refs
        ? {
            verb: "ppt.delete_shape",
            args: {
              slide: change.result.slide ?? targetIndex(change.args),
              ...withSlideId(change.result?.slideId),
              _shapes: refs,
            },
          }
        : null;
    }
    if (!ADDS_SHAPE.has(change.verb)) return undefined;
    const shape = change.result?.shape;
    const id = change.result?.id;
    return shape
      ? {
          verb: "ppt.delete_shape",
          args: {
            slide: change.result.slide ?? targetIndex(change.args),
            ...withSlideId(change.result?.slideId),
            shape,
            ...(id ? { shapeId: id } : {}),
          },
        }
      : null;
  }

  async function captureInverse(change) {
    const { verb, args } = change;
    if (verb === "ppt.set_shape_text") {
      return run(async (ctx) => {
        const slideIdx = requireSlideIndex(args, "slide");
        const slide = await slideAt(ctx, slideIdx);
        const shape = await shapeOn(ctx, slideIdx, args.shape, args.shapeId);
        shape.load("textFrame/textRange/text");
        await ctx.sync();
        const sid = shapeIdOf(shape);
        return {
          verb: "ppt.set_shape_text",
          args: {
            slide: slideIdx,
            ...withSlideId(slide.id),
            shape: args.shape,
            ...withShapeId(sid),
            text: shape.textFrame.textRange.text ?? "",
          },
        };
      }).catch(toNull);
    }
    if (verb === "ppt.set_shape_bullets") {
      return run(async (ctx) => {
        const slideIdx = requireSlideIndex(args, "slide");
        const slide = await slideAt(ctx, slideIdx);
        const shape = await shapeOn(ctx, slideIdx, args.shape, args.shapeId);
        shape.load("textFrame/textRange/text");
        await ctx.sync();
        const text = shape.textFrame.textRange.text ?? "";
        let bulletVisible;
        try {
          shape.load("textFrame/textRange/paragraphFormat/bulletFormat/visible");
          await ctx.sync();
          const vis = shape.textFrame.textRange.paragraphFormat?.bulletFormat?.visible;
          if (typeof vis === "boolean") bulletVisible = vis;
        } catch { /* older build without bulletFormat */ }
        let levels;
        try {
          const range = shape.textFrame.textRange;
          if (text && typeof range.getSubstring === "function") {
            const spans = paragraphSpans(text);
            const subs = [];
            for (const { offset, length } of spans) {
              if (length) {
                const sub = range.getSubstring(offset, length);
                sub.load?.("paragraphFormat/indentLevel");
                subs.push(sub);
              } else {
                subs.push(null);
              }
            }
            await ctx.sync();
            const readLevels = subs.map((s) => (s && Number.isInteger(s.paragraphFormat?.indentLevel) ? s.paragraphFormat.indentLevel : null));
            if (readLevels.some((n) => n !== null)) levels = readLevels;
          }
        } catch { /* older build without indentLevel */ }
        const sid = shapeIdOf(shape);
        return {
          verb: "ppt.set_shape_bullets",
          args: {
            slide: slideIdx,
            ...withSlideId(slide.id),
            shape: args.shape,
            ...withShapeId(sid),
            _restore: {
              text,
              ...(bulletVisible !== undefined ? { bulletVisible } : {}),
              ...(levels ? { levels } : {}),
            },
          },
        };
      }).catch(toNull);
    }
    if (verb === "ppt.set_notes") {
      return run(async (ctx) => {
        const slideIdx = requireSlideIndex(args, "slide");
        const slide = await slideAt(ctx, slideIdx);
        if (!slide.notesSlide) return null;
        slide.notesSlide.load("body/text");
        await ctx.sync();
        return {
          verb: "ppt.set_notes",
          args: { slide: slideIdx, ...withSlideId(slide.id), text: slide.notesSlide.body?.text ?? "" },
        };
      }).catch(toNull);
    }
    if (verb === "ppt.apply_layout") {
      const before = await run(async (ctx) => {
        const slideIdx = requireSlideIndex(args, "slide");
        const slide = await slideAt(ctx, slideIdx);
        slide.layout.load("id,name");
        await ctx.sync();
        let masterId = null;
        try {
          slide.slideMaster?.load?.("id");
          await ctx.sync();
          masterId = slide.slideMaster?.id ?? null;
        } catch { /* older build without slide.slideMaster */ }
        return {
          slideIdx,
          layout: slide.layout.name,
          layoutId: slide.layout.id ?? null,
          masterId,
          slideId: slide.id ?? null,
        };
      }).catch(toNull);
      return before?.layout
        ? {
            verb: "ppt.apply_layout",
            args: {
              slide: before.slideIdx,
              ...withSlideId(before.slideId),
              layout: before.layout,
              ...(before.layoutId ? { layout_id: before.layoutId } : {}),
              ...(before.masterId ? { master_id: before.masterId } : {}),
            },
          }
        : null;
    }
    if (verb === "ppt.move_slide") {
      return { verb: "ppt.move_slide", args: { from: args.to ?? 0, to: args.from ?? 0 } };
    }
    if (verb === "ppt.arrange_shape") {
      // Where the shape sat in the stacking order, from 0 at the back. Undo re-sends it there
      // (`at`), because the reverse of "send to back" depends on what was in front of it.
      return run(async (ctx) => {
        const slideIdx = requireSlideIndex(args, "slide");
        const slide = await shapesOf(ctx, slideIdx);
        const items = await shapesOn(ctx, slide);
        const at = findShapeIndex(items, args.shape, args.shapeId);
        if (at < 0) return null;
        const sid = shapeIdOf(items[at]);
        return {
          verb: "ppt.arrange_shape",
          args: {
            slide: slideIdx,
            ...withSlideId(slide.id),
            shape: args.shape,
            ...withShapeId(sid),
            at,
          },
        };
      }).catch(toNull);
    }
    if (verb === "ppt.move_shape") {
      // Where the shape was: the whole box, captured before the move, so undo is the same
      // verb with the old geometry (left, top, width, height) rather than a guess at it.
      return run(async (ctx) => {
        const slideIdx = requireSlideIndex(args, "slide");
        const slide = await shapesOf(ctx, slideIdx);
        const items = await shapesOn(ctx, slide);
        const at = findShapeIndex(items, args.shape, args.shapeId);
        if (at < 0) return null;
        const box = rectOf(items[at]);
        const sid = shapeIdOf(items[at]);
        return box
          ? {
              verb: "ppt.move_shape",
              args: {
                slide: slideIdx,
                ...withSlideId(slide.id),
                shape: args.shape,
                ...withShapeId(sid),
                ...box,
              },
            }
          : null;
      }).catch(toNull);
    }
    if (verb === "ppt.align_shapes" || verb === "ppt.match_size") {
      const names = [...new Set((Array.isArray(args.shapes) ? args.shapes : []).map(String).filter(Boolean))];
      if (names.length < 2) return null;
      let keys;
      if (verb === "ppt.align_shapes") {
        if (["left", "right", "center", "distribute_h"].includes(args.mode)) keys = ["left"];
        else if (["top", "bottom", "middle", "distribute_v"].includes(args.mode)) keys = ["top"];
        else return null;
      } else {
        const dim = args.dimension ?? "both";
        if (dim === "width") keys = ["left", "width"];
        else if (dim === "height") keys = ["top", "height"];
        else if (dim === "both") keys = ["left", "top", "width", "height"];
        else return null;
      }
      return run(async (ctx) => {
        const slideIdx = requireSlideIndex(args, "slide");
        const slide = await shapesOf(ctx, slideIdx);
        const items = await shapesOn(ctx, slide);
        const boxes = [];
        for (const name of names) {
          const at = findShapeIndex(items, name);
          if (at < 0) return null;
          const box = rectOf(items[at]);
          if (!box) return null;
          const sid = shapeIdOf(items[at]);
          const entry = { shape: items[at].name, ...withShapeId(sid) };
          for (const k of keys) entry[k] = box[k];
          boxes.push(entry);
        }
        return {
          verb: "ppt.move_shape",
          args: { slide: slideIdx, ...withSlideId(slide.id), _restore: boxes },
        };
      }).catch(toNull);
    }
    if (verb === "ppt.replace_text_everywhere") {
      // Exact before-text snapshots are captured during execution (result.before) and
      // completed in completeInverse so Undo never corrupts colliding text or drops deletions.
      return { verb: "ppt.replace_text_everywhere", args: { _restore: null } };
    }
    if (verb === "ppt.normalize_typography") {
      return { verb: "ppt.normalize_typography", args: { _restore: null } };
    }
    if (verb === "ppt.format_shape") {
      // The formatting as it is now — that is what undo has to put back.
      return run(async (ctx) => {
        const slideIdx = requireSlideIndex(args, "slide");
        const slide = await slideAt(ctx, slideIdx);
        const shape = await shapeOn(ctx, slideIdx, args.shape, args.shapeId);
        shape.load("textFrame/textRange/font/bold,textFrame/textRange/font/italic,textFrame/textRange/font/size,textFrame/textRange/font/color");
        await ctx.sync();
        const font = shape.textFrame.textRange.font;
        let align = null;
        if (args.align !== undefined) {
          try {
            shape.load("textFrame/textRange/paragraphFormat/horizontalAlignment");
            await ctx.sync();
            const rawAlign = shape.textFrame.textRange.paragraphFormat?.horizontalAlignment;
            if (rawAlign && ALIGN_MAP[String(rawAlign).trim().toLowerCase()]) {
              align = ALIGN_MAP[String(rawAlign).trim().toLowerCase()];
            }
          } catch { /* older host without horizontalAlignment */ }
        }
        const captured = {};
        if (args.bold !== undefined && typeof font.bold === "boolean") captured.bold = font.bold;
        if (args.italic !== undefined && typeof font.italic === "boolean") captured.italic = font.italic;
        if (args.size !== undefined && font.size) captured.size = font.size;
        if (args.color !== undefined && font.color) captured.color = font.color;
        if (align) captured.align = align;
        if (!Object.keys(captured).length) return null;
        const sid = shapeIdOf(shape);
        return {
          verb: "ppt.format_shape",
          args: {
            slide: slideIdx,
            ...withSlideId(slide.id),
            shape: shape.name,
            ...withShapeId(sid),
            ...captured,
          },
        };
      }).catch(toNull);
    }
    // The shape's name is PowerPoint's to give: finished from the result (completeInverse).
    if (ADDS_SHAPE.has(verb)) return { verb: "ppt.delete_shape", args: { slide: targetIndex(args), shape: null } };
    if (ADDS_SHAPES.has(verb)) return { verb: "ppt.delete_shape", args: { slide: targetIndex(args), _shapes: null } };
    if (verb === "ppt.add_slide" || verb === "ppt.duplicate_slide") {
      // Where the new slide ends up is only known once it exists — a duplicate lands
      // after its original, and either can be given a position — so the undo is
      // finished from the result (completeInverse). Assuming "the end of the deck", as
      // this used to, deleted the user's last slide instead of the copy.
      return { verb: "ppt.delete_slide", args: { index: null } };
    }
    return null;
  }

  /** Which slide is selected, for the chip in the composer. */
  async function selection() {
    try {
      return await run(async (ctx) => {
        if (typeof ctx.presentation.getSelectedSlides !== "function") return null;
        const selected = ctx.presentation.getSelectedSlides();
        selected.load("items/id");
        const slides = ctx.presentation.slides;
        slides.load("items/id");
        await ctx.sync();
        const indexes = selected.items
          .map((s) => slides.items.findIndex((x) => x.id === s.id))
          .filter((i) => i >= 0)
          .sort((a, b) => a - b);
        if (!indexes.length) return null;
        const first = indexes[0];
        const contiguous = indexes.every((v, i) => i === 0 || v === indexes[i - 1] + 1);
        const label =
          indexes.length === 1
            ? `slide ${first + 1}`
            : contiguous
              ? `slides ${first + 1}–${indexes[indexes.length - 1] + 1}`
              : `slides ${indexes.map((i) => i + 1).join(", ")}`;
        return { label, slide: first, slides: indexes, detail: `of ${slides.items.length}` };
      });
    } catch {
      return null;
    }
  }

  /** The slides a person can name with @. */
  async function mentionables() {
    const snap = await outlineOf({}, { clamp: DECK.refuse });
    return { slides: snap.outline.map((s) => ({ index: s.index, title: s.title })) };
  }

  async function facts() {
    const snap = await outlineOf({}, { clamp: DECK.refuse });
    return { slides: snap.count, slideTitles: snap.outline.map((s) => s.title) };
  }

  async function capabilities() {
    // Only the count: opening the pane on a long deck must not read every slide.
    const stats = await run(async (ctx) => {
      const slides = ctx.presentation.slides;
      slides.load("items/id");
      await ctx.sync();
      return { slides: slides.items.length };
    });
    return {
      kind: "powerpoint",
      requirements: { PowerPointApi: "1.1" },
      // Speaker notes exist in some versions of PowerPoint's API and not in others;
      // where the Slide class has no notesSlide the verb is not offered at all.
      unavailable: {
        ...(notesMissing ? { "ppt.set_notes": NO_NOTES, "ppt.read_notes": NO_NOTES } : {}),
        "ppt.hide_slide": NO_HIDE_SLIDE,
      },
      documentId: docIdFrom(documentUrl),
      url: documentUrl,
      readOnly: false,
      size: { unit: "slides", value: stats.slides },
      // What the pane says once about a long deck (docs/09 §4.6).
      large: stats.slides > DECK.refuse ? "refuse" : stats.slides > DECK.warn ? "warn" : null,
      limits: { maxRead: LIMITS.chars, maxWrite: LIMITS.chars, deckWarn: DECK.warn, deckRefuse: DECK.refuse },
    };
  }

  function titleFromUrl(url) {
    if (!url) return "presentation";
    const stripped = String(url).split(/[?#]/)[0];
    const seg = stripped.split("/").filter(Boolean).pop();
    if (!seg) return "presentation";
    try {
      return decodeURIComponent(seg);
    } catch {
      return seg;
    }
  }

  async function snapshot({ budgetTokens = 900 } = {}) {
    const snap = await outlineOf({}, { clamp: DECK.outline });
    const sel = await selection().catch(toNull);
    const data = {
      title: titleFromUrl(documentUrl),
      outline: snap.outline,
      current: sel?.slide ?? null,
      size: { unit: "slides", value: snap.count },
      large: snap.count > DECK.refuse
        ? `Very large deck: the whole-deck tools (ppt.snapshot, ppt.find_text, ppt.replace_text_everywhere, ppt.deck_audit, ppt.normalize_typography, ppt.export_rehearsal_script) are refused here unless given from and to covering at most ${DECK.refuse} slides. Work through it in parts.`
        : snap.count > DECK.warn
          ? "Large deck: whole-deck tools are slow here. Give from and to where a tool takes them, and work on the slides the user names."
          : null,
    };
    return fitToBudget(data, { budgetTokens, render: (d) => snapshotText("ppt", d) });
  }

  async function navigate(anchor) {
    const parsed = parseAnchor(anchor);
    if (!parsed || parsed.kind !== "ppt" || typeof parsed.slide !== "number") return;
    await run(async (ctx) => {
      const slides = ctx.presentation.slides;
      slides.load("items/id");
      await ctx.sync();
      const slide = slides.items[parsed.slide];
      if (!slide) return;
      // Show the slide itself: a citation of "slide 3" used to do nothing at all.
      if (typeof ctx.presentation.setSelectedSlides === "function") {
        ctx.presentation.setSelectedSlides([slide.id]);
        await ctx.sync();
      }
      if (parsed.shape) {
        slide.shapes.load("items/id,items/name");
        await ctx.sync();
        const at = findShapeIndex(slide.shapes.items, parsed.shape);
        const shape = at >= 0 ? slide.shapes.items[at] : null;
        if (shape) {
          if (typeof slide.setSelectedShapes === "function" && shape.id) {
            try {
              slide.setSelectedShapes([shape.id]);
              await ctx.sync();
            } catch {
              shape.select?.();
              await ctx.sync();
            }
          } else {
            shape.select?.();
            await ctx.sync();
          }
        }
      }
    });
  }

  return {
    kind: "powerpoint",
    documentUrl,
    capabilities,
    facts,
    snapshot,
    selection,
    mentionables,
    execute,
    captureInverse,
    completeInverse,
    navigate,
    preview: (change) => change.preview,
    version: () => version,
    bumpVersion: () => (version += 1),
    withLock(fn) {
      const next = queue.then(fn, fn);
      queue = next.catch(() => {});
      return next;
    },
    __impl: impl,
  };
}

function docIdFrom(url) {
  const base = String(url ?? "untitled-deck");
  let h = 0x811c9dc5;
  for (let i = 0; i < base.length; i++) {
    h ^= base.charCodeAt(i);
    h = Math.imul(h, 0x01000193) >>> 0;
  }
  return `doc_${h.toString(36)}`;
}
