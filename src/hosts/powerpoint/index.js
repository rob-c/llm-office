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

/**
 * The slides a whole-deck verb covers: all of them, or `from`…`to` (indexes from 0,
 * inclusive). A span of more than DECK.refuse slides is refused with the way to ask
 * for less — every slide costs a round trip to PowerPoint, and a model that has read
 * 300 slides has no room left to think about them.
 */
export function deckSpan(total, args = {}, what = "this") {
  const whole = args.from == null && args.to == null;
  const from = Math.max(0, Number(args.from ?? 0));
  const to = Math.min(total - 1, Number(args.to ?? total - 1));
  if (!Number.isInteger(from) || !Number.isInteger(to) || (total > 0 && from > to)) {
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
const ADDS_SHAPE = new Set(["ppt.add_text_box", "ppt.add_table", "ppt.add_shape", "ppt.set_slide_background"]);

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

/** WCAG relative luminance of a #RRGGBB colour, or null if it is not one. */
function luminance(color) {
  const hex = String(color ?? "").replace(/^#/, "");
  if (!/^[0-9a-f]{6}$/i.test(hex)) return null;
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
  if (font_size !== undefined) font.size = Number(font_size);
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
  return Array.from({ length: rows }, (_, r) => {
    const head = r === 0 && (args.header_fill !== undefined || args.header_text_color !== undefined);
    const fill = head ? args.header_fill : args.band_fill && r % 2 === 0 ? args.band_fill : undefined;
    const font = {};
    const color = head ? args.header_text_color ?? readableOn(fill) : args.text_color ?? (fill ? readableOn(fill) : null);
    if (color) font.color = color;
    if (head) font.bold = true;
    if (args.font_size !== undefined) font.size = Number(args.font_size);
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

function fitFontSize(text, width, kind = null) {
  const longest = String(text)
    .split(/\s+/)
    .reduce((n, word) => Math.max(n, word.length), 0);
  const inset = SHAPE_INSET[kind] ?? SHAPE_TEXT_INSET;
  const inner = Number(width) - 2 * inset;
  // Nothing to fit (an empty label) or a box with no room inside it: the size it would have
  // had without this, so the result does not claim a shrink it did not make.
  if (!longest || !(inner > 0)) return null;
  return Math.max(SHAPE_TEXT_MIN, Math.min(SHAPE_TEXT_MAX, Math.floor(inner / (GLYPH_EM * longest))));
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
    if (typeof raw === "number") return Number.isInteger(raw) ? raw : null;
    if (typeof raw === "string" && /^-?\d+$/.test(raw.trim())) return Number(raw.trim());
    return null;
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
      if (!textless(shapes[i])) indexes.push(i);
    }
    const named = indexes.filter((i) => /^title/i.test(shapeName(shapes[i])));
    const rest = indexes.filter((i) => !named.includes(i));
    return [...named, ...rest];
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
      const titleShapes = slideShapes.map((shapes) => {
        const candidates = titleCandidates(shapes);
        return candidates.length ? shapes[candidates[0]] : null;
      });
      const toLoad = titleShapes.filter(Boolean);
      if (toLoad.length) {
        for (const shape of toLoad) shape.load?.("textFrame/textRange/text");
        await ctx.sync();
      }
      return batch.map((_, n) => ({
        index: from + n,
        title: textOf(titleShapes[n]) || "(untitled)",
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
          return { count: shapes.length, candidates: titleCandidates(shapes).slice(0, 3) };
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
      return run(async (ctx) => {
        const slides = ctx.presentation.slides;
        slides.load("items/id");
        await ctx.sync();
        const index = targetIndex(args);
        const slide = slides.items[index];
        if (!slide) throw new HostError(CODES.BOUNDS, `there is no slide ${(index ?? 0) + 1}`);
        const items = (await namedShapes(ctx, slide)).slice(0, LIMITS.shapes);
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
        if (args.include_notes && slide.notesSlide) {
          try {
            slide.notesSlide.load("body/text");
            await ctx.sync();
            notes = slide.notesSlide.body?.text ?? "";
          } catch {
            notes = null;
          }
        }
        return { index, shapes, notes, anchor: pptAnchor(index) };
      });
    },

    async "ppt.read_slides"(args = {}) {
      const total = await run(async (ctx) => {
        const slides = ctx.presentation.slides;
        slides.load("items/id");
        await ctx.sync();
        return slides.items.length;
      });
      if (total === 0) return { count: 0, from: 0, to: -1, slides: [] };
      const from = Number(args.from ?? 0);
      const rawTo = args.to != null ? Number(args.to) : Math.min(total - 1, from + READ_SLIDES_DEFAULT - 1);
      if (!Number.isInteger(from) || !Number.isInteger(rawTo) || from < 0 || from >= total || rawTo < from) {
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
          slides.push(await impl["ppt.read_slide"]({ index: i, include_notes: Boolean(args.include_notes) }));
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
        const layouts = ctx.presentation.slideMasters.getItemAt(0).layouts;
        layouts.load("items/id,items/name");
        await ctx.sync();
        return { layouts: layouts.items.map((l, index) => ({ index, id: l.id, name: l.name })) };
      });
    },

    async "ppt.list_shapes"(args = {}) {
      return run(async (ctx) => {
        const slides = ctx.presentation.slides;
        slides.load("items/id");
        await ctx.sync();
        const index = targetIndex(args);
        const slide = slides.items[index];
        if (!slide) throw new HostError(CODES.BOUNDS, `there is no slide ${(index ?? 0) + 1}`);
        slide.shapes.load("items/name,items/type");
        await ctx.sync();
        return { index, shapes: slide.shapes.items.map((s) => ({ name: s.name, type: s.type })) };
      });
    },

    async "ppt.read_notes"(args = {}) {
      return run(async (ctx) => {
        const slide = await slideAt(ctx, targetIndex(args));
        if (!slide.notesSlide) throw new HostError(CODES.UNSUPPORTED, NO_NOTES);
        slide.notesSlide.load("body/text");
        await ctx.sync();
        return { slide: targetIndex(args), notes: slide.notesSlide.body?.text ?? "" };
      });
    },

    async "ppt.read_theme"() {
      return run(async (ctx) => {
        const master = ctx.presentation.slideMasters.getItemAt(0);
        master.load("id,name");
        master.layouts.load("items/name");
        await ctx.sync();
        const colours = await themeColours(ctx, master);
        return {
          master: master.name ?? null,
          layouts: master.layouts.items.map((l) => l.name),
          colours,
          fonts: null,
          note: colours ? "Theme fonts are not exposed to add-ins; read_slide shows the text as it is." : "This version of PowerPoint does not expose theme colours to add-ins (it needs PowerPointApi 1.10).",
        };
      });
    },

    async "ppt.apply_layout"(args = {}) {
      return run(async (ctx) => {
        const slide = await slideAt(ctx, targetIndex(args));
        if (typeof slide.applyLayout !== "function") throw new HostError(CODES.UNSUPPORTED, "changing a slide's layout needs PowerPointApi 1.8");
        const { layout } = await layoutNamed(ctx, args.layout);
        slide.layout.load("name");
        await ctx.sync();
        const before = slide.layout.name;
        slide.applyLayout(layout);
        await ctx.sync();
        return { slide: targetIndex(args), layout: layout.name, before };
      });
    },

    async "ppt.add_chart"(args = {}) {
      // The chart drawing code arrives with the first chart: most decks never ask for one.
      const { chartSpec, chartSvg, rasterize: drawPng } = await import("./chart.js");
      let spec;
      try {
        spec = chartSpec(args);
      } catch (err) {
        throw new HostError(CODES.INVALID, err.message);
      }
      const size = await getSlideSize();
      const width = Math.round(args.width ?? Math.min(640, size.width - 80));
      const height = Math.round(args.height ?? Math.min(360, size.height - 160));
      if (!(width >= 160 && width <= size.width) || !(height >= 120 && height <= size.height)) {
        throw new HostError(CODES.INVALID, `a chart is 160–${size.width} points wide and 120–${size.height} high: a slide is ${size.width} by ${size.height}`);
      }
      const left = args.left !== undefined ? Number(args.left) : Math.max(0, Math.min(160, size.width - width));
      const top = args.top !== undefined ? Number(args.top) : Math.max(0, Math.min(120, size.height - height));
      if (!Number.isFinite(left) || !Number.isFinite(top) || left < 0 || top < 0 || left + width > size.width || top + height > size.height) {
        throw new HostError(CODES.INVALID, `chart placement (${left}, ${top}, ${width}×${height}) must fit inside the ${size.width}×${size.height} slide`);
      }
      // Colours as the model wrote them ("1B5E20", "#1b5e20", "#7B4") — refused, with the
      // shape to use, only when they are not a colour at all.
      const asked = normaliseColours(args.colors, "colors") ?? [];
      const background = normaliseColour(args.background, "background");
      const ink = normaliseColour(args.text_color, "text_color");
      // The colours asked for; else the deck's own accents where they can be read, so the chart belongs to it.
      const colours = asked.length ? null : await run(async (ctx) => themeColours(ctx, ctx.presentation.slideMasters.getItemAt(0))).catch(() => null);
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
      const slideIdx = targetIndex(args);
      const placed = await impl["ppt.add_image"]({ slide: slideIdx, base64, left, top, width, height });
      // A chart is a picture: it covers what a picture covers, and says so the same way.
      return {
        slide: placed.slide,
        ...(placed.shape ? { shape: placed.shape } : {}),
        chart_type: spec.type,
        categories: spec.categories.length,
        series: spec.series.length,
        as: "picture",
        colours: asked.length ? "as asked" : palette.length >= 3 ? "the deck's theme" : "default",
        ...(placed.covers ? { covers: placed.covers, hint: placed.hint } : {}),
      };
    },

    async "ppt.find_text"(args = {}) {
      const query = String(args.query ?? "");
      if (!query) throw new HostError(CODES.INVALID, "find_text needs something to look for");
      const max = Math.min(Number(args.max ?? 30), 100);
      return run(async (ctx) => {
        const slides = ctx.presentation.slides;
        slides.load("items/id");
        await ctx.sync();
        const hits = [];
        const span = deckSpan(slides.items.length, args, "a search");
        for (let index = span.from; index <= span.to; index++) {
          const slide = slides.items[index];
          if (hits.length >= max) break;
          const items = await namedShapes(ctx, slide);
          const texts = await textsOf(ctx, items);
          const lowerQuery = query.toLowerCase();
          for (let n = 0; n < items.length; n += 1) {
            if (hits.length >= max) break;
            const shape = items[n];
            if (texts[n] !== null) {
              const text = texts[n];
              const at = text.toLowerCase().indexOf(lowerQuery);
              if (at !== -1) {
                hits.push({ slide: index, shape: shape.name, text: clip(text.slice(Math.max(0, at - 40)), 160), anchor: pptAnchor(index, shape.name) });
              }
            } else if (kindOf(shape) === "table") {
              const rows = await tableValuesOf(ctx, shape);
              if (!rows) continue;
              for (let r = 0; r < rows.length && hits.length < max; r += 1) {
                for (let c = 0; c < rows[r].length && hits.length < max; c += 1) {
                  const cellText = rows[r][c];
                  const at = cellText.toLowerCase().indexOf(lowerQuery);
                  if (at !== -1) {
                    hits.push({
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
                if (hits.length >= max) break;
                const at = child.text.toLowerCase().indexOf(lowerQuery);
                if (at !== -1) {
                  hits.push({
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
        }
        return { query, hits, slides: slides.items.length, ...(span.whole ? {} : { from: span.from, to: span.to }) };
      });
    },

    async "ppt.capture_slide"(args = {}) {
      const width = Math.min(Number(args.width ?? 960), 2048);
      return run(async (ctx) => {
        const slides = ctx.presentation.slides;
        slides.load("items/id");
        await ctx.sync();
        const index = targetIndex(args);
        const slide = slides.items[index];
        if (!slide) throw new HostError(CODES.BOUNDS, `there is no slide ${(index ?? 0) + 1}`);
        if (typeof slide.getImageAsBase64 !== "function") {
          throw new HostError(CODES.UNSUPPORTED, "this PowerPoint build cannot render a slide as an image (needs PowerPointApi 1.8 with getImageAsBase64)");
        }
        const out = slide.getImageAsBase64({ width });
        await ctx.sync();
        return { label: `slide ${index + 1}`, base64: out.value ?? out, mime: "image/png", width };
      });
    },

    async "ppt.read_document_stats"() {
      const snap = await outlineOf({}, { clamp: DECK.refuse });
      const partial = snap.count > snap.outline.length;
      return { slides: snap.count, shapes: snap.outline.reduce((n, s) => n + s.shapes, 0), ...(partial ? { shapes_counted_on: `the first ${snap.outline.length} slides` } : {}) };
    },

    async "ppt.add_slide"(args = {}) {
      return run(async (ctx) => {
        const presentation = ctx.presentation;
        const master = presentation.slideMasters.getItemAt(0);
        const layouts = master.layouts;
        master.load("id");
        layouts.load("items/id,items/name");
        await ctx.sync();
        const layout =
          typeof args.layout === "number"
            ? layouts.items[args.layout]
            : layouts.items.find((l) => l.name === args.layout) ??
              layouts.items.find((l) => String(l.name).toLowerCase() === String(args.layout ?? "").toLowerCase()) ??
              (/^\d+$/.test(String(args.layout ?? "")) ? layouts.items[Number(args.layout)] : undefined) ??
              (args.layout ? undefined : layouts.items[0]);
        // A layout that does not exist is an error the model can fix (list_layouts), not
        // a reason to quietly use the first one and produce the wrong kind of slide.
        if (!layout) {
          throw new HostError(CODES.INVALID, `there is no layout “${args.layout}”; this deck has: ${layouts.items.map((l) => l.name).join(", ")}`);
        }
        // SlideCollection.add() returns nothing in PowerPoint: the new slide is appended,
        // so it is read back as the last one.
        const slides = presentation.slides;
        slides.add({ layoutId: layout.id, slideMasterId: master.id });
        await ctx.sync();
        slides.load("items/id");
        await ctx.sync();
        const slide = slides.items[slides.items.length - 1];
        const placedAs = {};
        if (args.title || args.bullets) {
          const size = await slideSizeOf(ctx);
          const shapes = await namedShapes(ctx, slide);
          // Skip textless shapes (logos/images/lines) and chrome/media placeholders so titles
          // and bullets never crash or spill into Date/Footer/Slide Number/Picture boxes.
          const textShapes = shapes.filter((s) => !textless(s) && !CHROME_OR_MEDIA.test(s.name));
          const titleShape = textShapes.find((s) => /^title/i.test(s.name)) ?? textShapes[0];
          const bodyCandidates = textShapes.filter((s) => s !== titleShape);
          const bodyShape =
            bodyCandidates.find((s) => /content|body|subtitle|text\s*placeholder/i.test(s.name)) ??
            (shapes[1] && shapes[1] !== titleShape && !textless(shapes[1]) && !CHROME_OR_MEDIA.test(shapes[1].name) ? shapes[1] : undefined);
          // A layout without the placeholder (Blank, Title Only) used to drop the text without
          // a word, and the model reported a title that was not there (seen live, 2026-12-01).
          if (args.title) {
            if (titleShape) titleShape.textFrame.textRange.text = args.title;
            else {
              const box = slide.shapes.addTextBox(String(args.title), { left: 48, top: 28, width: size.width - 96, height: 64 });
              Object.assign(box.textFrame.textRange.font, { size: 36, bold: true });
              placedAs.title = "a text box (the layout has no title placeholder)";
            }
          }
          if (args.bullets?.length) {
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
        }
        // Speaker notes, where this PowerPoint has an API for them. Where it does not,
        // say so in the result: a slide "with notes" that has none is the worst outcome.
        let notes = null;
        if (args.notes) {
          if (slide.notesSlide) {
            slide.notesSlide.body.text = args.notes;
            await ctx.sync();
            notes = "written";
          } else {
            notes = `not written: ${NO_NOTES}`;
          }
        }
        // add() always appends; a position is honoured by moving the new slide there.
        let index = slides.items.length - 1;
        if (Number.isInteger(args.position) && args.position >= 0 && args.position < index && typeof slide.moveTo === "function") {
          slide.moveTo(args.position);
          await ctx.sync();
          index = args.position;
        }
        return {
          index,
          layout: layout.name,
          title: args.title ?? null,
          // A slide nobody titled reads as an unfinished one — the live deck built only of
          // shapes came out with no title at all and nothing said so (2026-12-01).
          ...(args.title ? {} : { note: NO_TITLE }),
          ...(Object.keys(placedAs).length ? { placed_as: placedAs } : {}),
          ...(notes ? { notes } : {}),
        };
      });
    },

    async "ppt.duplicate_slide"(args = {}) {
      return run(async (ctx) => {
        const slides = ctx.presentation.slides;
        slides.load("items/id");
        await ctx.sync();
        const from = targetIndex(args);
        const source = slides.items[from];
        if (!source) throw new HostError(CODES.BOUNDS, `there is no slide ${(from ?? 0) + 1}`);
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
        if (Number.isInteger(args.position) && args.position >= 0 && args.position !== index) {
          const copy = slides.items[index];
          if (copy && typeof copy.moveTo === "function") {
            const target = Math.min(args.position, slides.items.length - 1);
            copy.moveTo(target);
            await ctx.sync();
            index = target;
          }
        }
        return { from, index };
      });
    },

    async "ppt.delete_slide"(args = {}) {
      return run(async (ctx) => {
        const slides = ctx.presentation.slides;
        slides.load("items/id");
        await ctx.sync();
        const index = targetIndex(args);
        const slide = slides.items[index];
        if (!slide) throw new HostError(CODES.BOUNDS, `there is no slide ${(index ?? 0) + 1}`);
        slide.delete();
        await ctx.sync();
        return { deleted: index + 1 };
      });
    },

    async "ppt.move_slide"(args = {}) {
      return run(async (ctx) => {
        const slides = ctx.presentation.slides;
        slides.load("items/id");
        await ctx.sync();
        const from = targetIndex({ index: args.from });
        const slide = slides.items[from];
        if (!slide) throw new HostError(CODES.BOUNDS, `there is no slide ${(from ?? 0) + 1}`);
        if (typeof slide.moveTo !== "function") {
          throw new HostError(CODES.UNSUPPORTED, "moving slides requires PowerPointApi 1.8");
        }
        const rawTo = args.to === undefined ? 0 : Number(args.to);
        if (!Number.isFinite(rawTo)) throw new HostError(CODES.INVALID, `to must be a slide index from 0; got ${JSON.stringify(args.to)}`);
        const to = Math.max(0, Math.min(slides.items.length - 1, Math.trunc(rawTo)));
        slide.moveTo(to);
        await ctx.sync();
        return { from, to };
      });
    },

    async "ppt.set_shape_text"(args = {}) {
      return run(async (ctx) => {
        const slideIdx = targetIndex(args);
        const shape = await shapeOn(ctx, slideIdx, args.shape);
        shape.load("textFrame/textRange/text");
        await ctx.sync();
        const before = shape.textFrame.textRange.text;
        shape.textFrame.textRange.text = args.text ?? "";
        await ctx.sync();
        return { slide: slideIdx, shape: args.shape, before: clip(before, 120), anchor: pptAnchor(slideIdx, args.shape) };
      });
    },

    async "ppt.set_shape_bullets"(args = {}) {
      if (args.items !== undefined && !Array.isArray(args.items)) {
        throw new HostError(CODES.INVALID, "items must be an array of strings");
      }
      return run(async (ctx) => {
        const slideIdx = targetIndex(args);
        const shape = await shapeOn(ctx, slideIdx, args.shape);
        // A typed bullet glyph is stripped: the placeholder draws its own, and the model's
        // text arrived as "• • Uses labeled data" (seen live, 2026-12-01). Embedded newlines
        // are normalised to spaces so PowerPoint's CRLF collapse never shifts paragraph offsets.
        const items = (args.items ?? []).map((t) => withoutTypedBullet(t).replace(/\r\n|\r|\n/g, " "));
        const range = shape.textFrame.textRange;
        range.text = items.join("\r");
        await ctx.sync();
        // Ensure native bullet formatting is visible even on plain TextBoxes (PowerPointApi 1.10).
        if (items.length) {
          try {
            range.paragraphFormat.bulletFormat.visible = true;
            await ctx.sync();
          } catch { /* older build without bulletFormat */ }
        }
        // Sub-points: each paragraph's indent level is set on its own stretch of the text
        // (PowerPointApi 1.10). Explicit levels/level (including 0) are applied so callers
        // can reset stale indents back to top-level bullets.
        const hasLevels = args.levels !== undefined || args.level !== undefined;
        const levels = items.map((_, i) => Math.max(0, Math.min(4, Number((Array.isArray(args.levels) ? args.levels[i] : args.level) ?? 0) || 0)));
        let indented = null;
        if (hasLevels && items.length) {
          try {
            let offset = 0;
            items.forEach((text, i) => {
              if (text.length) range.getSubstring(offset, text.length).paragraphFormat.indentLevel = levels[i];
              offset += text.length + 1;
            });
            await ctx.sync();
            indented = levels.filter((n) => n > 0).length;
          } catch {
            indented = "not applied: indenting bullets needs PowerPointApi 1.10";
          }
        }
        return { slide: slideIdx, shape: args.shape, bullets: items.length, ...(indented !== null ? { indented } : {}) };
      });
    },

    async "ppt.format_shape"(args = {}) {
      const colour = normaliseColour(args.color, "color");
      const bold = asBoolean(args.bold, "bold");
      const italic = asBoolean(args.italic, "italic");
      const align = normaliseAlign(args.align);
      return run(async (ctx) => {
        const slideIdx = targetIndex(args);
        const shape = await shapeOn(ctx, slideIdx, args.shape);
        shape.load("textFrame/textRange/font/bold,textFrame/textRange/font/italic,textFrame/textRange/font/size,textFrame/textRange/font/color");
        await ctx.sync();
        const font = shape.textFrame.textRange.font;
        const before = { bold: font.bold, italic: font.italic, size: font.size, color: font.color };
        if (bold !== undefined) font.bold = bold;
        if (italic !== undefined) font.italic = italic;
        if (args.size !== undefined) font.size = args.size;
        if (colour !== undefined) font.color = colour;
        // Alignment belongs to the text's paragraphs, not to the frame around them.
        if (align !== undefined) shape.textFrame.textRange.paragraphFormat.horizontalAlignment = align;
        await ctx.sync();
        // A colour can be unreadable on what the shape sits on: the slide's own background
        // is invisible to the model, and so is the banner it put there an hour ago.
        const warning = colour !== undefined
          ? await lowContrast(ctx, await slideAt(ctx, slideIdx), args.shape, colour)
          : undefined;
        return { slide: slideIdx, shape: args.shape, before, ...(warning ?? {}) };
      });
    },

    async "ppt.delete_shape"(args = {}) {
      return run(async (ctx) => {
        const slideIdx = targetIndex(args);
        const shape = await shapeOn(ctx, slideIdx, args.shape);
        shape.delete();
        await ctx.sync();
        return { slide: slideIdx, deleted: args.shape };
      });
    },

    async "ppt.add_text_box"(args = {}) {
      const fill = normaliseColour(args.fill, "fill");
      const textColour = normaliseColour(args.color, "color");
      const align = normaliseAlign(args.align);
      const bold = asBoolean(args.bold, "bold");
      return run(async (ctx) => {
        const slideIdx = targetIndex(args);
        const slide = await shapesOf(ctx, slideIdx);
        // Position and size are options of the call, in points.
        const shape = slide.shapes.addTextBox(args.text ?? "", {
          left: args.left ?? 40,
          top: args.top ?? 200,
          width: args.width ?? 400,
          height: args.height ?? 80,
        });
        if (fill) shape.fill.setSolidColor(fill);
        styleText(shape, { text_color: textColour, font_size: args.font_size, bold, fill });
        if (align) shape.textFrame.textRange.paragraphFormat.horizontalAlignment = align;
        shape.load("name");
        await ctx.sync();
        // Text that does not fit breaks a word in half ("Measu/re"): wrap and shrink in
        // isolated post-sync calls so unsupported ShapeAutoSize never aborts shape creation.
        if (args.text) await fitTextInside(ctx, shape);
        const report = await coverReport(ctx, slide, shape.name, slideIdx);
        // A text box is a shape with text: its colour is checked against what is beneath it.
        const warning = args.text ? await lowContrast(ctx, slide, shape.name, await textColourOf(ctx, shape)) : undefined;
        return { slide: slideIdx, shape: shape.name, text: clip(args.text, 80), ...(report ?? {}), ...(warning ?? {}) };
      });
    },

    async "ppt.add_shape"(args = {}) {
      const kind = args.shape;
      const fill = normaliseColour(args.fill, "fill");
      // "none" switches an outline off; anything else has to be a colour.
      const outline = normaliseColour(args.outline, "outline", { none: true });
      const textColour = normaliseColour(args.text_color, "text_color");
      const align = normaliseAlign(args.align);
      const bold = asBoolean(args.bold, "bold");
      const box = { left: args.left ?? 40, top: args.top ?? 120, width: args.width ?? 160, height: args.height ?? (kind === "line" ? 0 : 80) };
      // A size chosen to fit the label, when the caller did not choose one: the shape cannot
      // rely on PowerPoint shrinking the text (docs/09 §4.7), so the longest word decides.
      const fitting = args.font_size === undefined && args.text ? fitFontSize(args.text, box.width, kind) : null;
      return run(async (ctx) => {
        const slideIdx = targetIndex(args);
        const slide = await shapesOf(ctx, slideIdx);
        const shapes = slide.shapes;
        let shape;
        if (kind === "line") {
          if (typeof shapes.addLine !== "function") throw new HostError(CODES.UNSUPPORTED, "drawing a line needs PowerPointApi 1.4");
          shape = shapes.addLine("Straight", box);
          styleOutline(shape, outline);
        } else {
          const type = GEOMETRY[kind];
          if (!type) throw new HostError(CODES.INVALID, `${kind} is not a shape this add-in can draw; use one of ${Object.keys(GEOMETRY).join(", ")}, line`);
          if (typeof shapes.addGeometricShape !== "function") throw new HostError(CODES.UNSUPPORTED, "drawing shapes needs PowerPointApi 1.4");
          shape = shapes.addGeometricShape(type, box);
          if (fill) shape.fill.setSolidColor(fill);
          if (args.text) {
            shape.textFrame.textRange.text = String(args.text);
            styleText(shape, { text_color: textColour, font_size: fitting ?? args.font_size, bold, fill });
            // In the middle, unless told otherwise: some layouts anchor shape text top-left.
            shape.textFrame.verticalAlignment = "Middle";
            shape.textFrame.textRange.paragraphFormat.horizontalAlignment = align ?? "Center";
          }
          styleOutline(shape, outline);
        }
        if (args.send_to_back && typeof shape.setZOrder !== "function") {
          shape.delete();
          throw new HostError(CODES.UNSUPPORTED, "this PowerPoint cannot send a shape behind others (Shape.setZOrder); put the text inside the shape instead of behind it");
        }
        // Behind everything else on the slide: a banner behind a title, a slide-wide background.
        if (args.send_to_back) shape.setZOrder("SendToBack");
        shape.load("name");
        await ctx.sync();
        // A word that does not fit in the shape is broken mid-word in real PowerPoint:
        // "Measure" in a chevron came out as "Measu/re" (live, 2026-12-01).
        if (kind !== "line" && args.text) await fitTextInside(ctx, shape);
        // What it was drawn on top of: a shape sent to the back is on top of nothing.
        const report = args.send_to_back ? null : await coverReport(ctx, slide, shape.name, slideIdx);
        // …and whether the text in it can be read against what it sits on.
        const warning = kind !== "line" && args.text ? await lowContrast(ctx, slide, shape.name, await textColourOf(ctx, shape)) : undefined;
        return { slide: slideIdx, shape: shape.name, kind, ...box, ...(fitting ? { font_size: fitting } : {}), ...(args.send_to_back ? { order: "behind everything else on the slide" } : {}), ...(report ?? {}), ...(warning ?? {}) };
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
      const steps = { back: "SendToBack", front: "BringToFront", backward: "SendBackward", forward: "BringForward" };
      if (args.order !== undefined && !steps[args.order]) {
        throw new HostError(CODES.INVALID, `${args.order} is not a stacking order; use one of ${Object.keys(steps).join(", ")}`);
      }
      return run(async (ctx) => {
        const slideIdx = targetIndex(args);
        const slide = await shapesOf(ctx, slideIdx);
        const items = await shapesOn(ctx, slide);
        const before = items.findIndex((s) => s.name === args.shape);
        if (before < 0) {
          const names = items.map((s) => s.name).join(", ");
          throw new HostError(CODES.INVALID, `slide ${(slideIdx ?? 0) + 1} has no shape “${args.shape}” (it has: ${names})`);
        }
        const shape = items[before];
        if (typeof shape.setZOrder !== "function") {
          throw new HostError(CODES.UNSUPPORTED, "this PowerPoint cannot reorder shapes (Shape.setZOrder); delete the shape and draw it again in the right order");
        }
        // `at` is the undo path only: the stacking index captured before the move, put back
        // one step at a time, because PowerPoint's API takes no index (a model never needs it).
        if (args.at !== undefined) {
          const target = Math.max(0, Math.min(items.length - 1, Math.trunc(Number(args.at))));
          for (let i = before; i < target; i++) shape.setZOrder("BringForward");
          for (let i = before; i > target; i--) shape.setZOrder("SendBackward");
        } else {
          shape.setZOrder(steps[args.order]);
        }
        await ctx.sync();
        // Where it ended up, read back: an index from 0 at the back of the slide.
        const after = (await shapesOn(ctx, slide)).findIndex((s) => s.name === args.shape);
        return { slide: slideIdx, shape: args.shape, order: args.at !== undefined ? "restored" : args.order, before, after };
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
      const BOX = ["left", "top", "width", "height"];
      const wanted = BOX.filter((key) => args[key] !== undefined && args[key] !== null);
      if (!wanted.length) {
        throw new HostError(CODES.INVALID, "move_shape needs at least one of left, top, width or height, in points from the slide's top-left corner");
      }
      for (const key of wanted) {
        const value = Number(args[key]);
        if (!Number.isFinite(value) || value < 0) {
          throw new HostError(CODES.INVALID, `${key} must be a distance in points from the slide's edge, 0 or more; got ${JSON.stringify(args[key])}`);
        }
      }
      return run(async (ctx) => {
        const slideIdx = targetIndex(args);
        const size = await slideSizeOf(ctx);
        const slide = await shapesOf(ctx, slideIdx);
        const items = await shapesOn(ctx, slide);
        const shape = items.find((s) => s.name === args.shape);
        if (!shape) {
          const names = items.map((s) => s.name).join(", ");
          throw new HostError(CODES.INVALID, `slide ${(slideIdx ?? 0) + 1} has no shape “${args.shape}” (it has: ${names})`);
        }
        const before = rectOf(shape);
        if (!before) {
          throw new HostError(CODES.UNSUPPORTED, `this PowerPoint cannot read where “${args.shape}” is, so it cannot be moved`);
        }
        const after = { ...before };
        for (const key of wanted) after[key] = Number(args[key]);
        if (after.left >= size.width || after.top >= size.height) {
          throw new HostError(CODES.BOUNDS, `that would put “${args.shape}” off the slide: a slide is ${size.width} by ${size.height} points, and its top-left corner is left 0, top 0`);
        }
        for (const key of wanted) shape[key] = after[key];
        await ctx.sync();
        // Where it is now, read back: the move is reported as it happened, not as asked.
        const now = rectOf((await shapesOn(ctx, slide)).find((s) => s.name === args.shape)) ?? after;
        return { slide: slideIdx, shape: args.shape, before, after: now, anchor: pptAnchor(slideIdx, args.shape) };
      });
    },

    /**
     * PowerPoint's own API cannot put a picture on a named slide. The Office-wide one
     * inserts an image into whatever is selected, so the slide is selected first.
     */
    async "ppt.add_image"(args = {}) {
      if (!args.base64) throw new HostError(CODES.INVALID, "add_image needs a picture: `attachment` (one the user attached) or `base64`; a URL is never fetched");
      const base64 = String(args.base64).replace(/^data:[^;]+;base64,/, "");
      const doc = office?.context?.document;
      return run(async (ctx) => {
        const slideIdx = targetIndex(args);
        const slides = ctx.presentation.slides;
        slides.load("items/id");
        await ctx.sync();
        const slide = slides.items[slideIdx];
        if (!slide) throw new HostError(CODES.BOUNDS, `there is no slide ${(slideIdx ?? 0) + 1}`);
        if (typeof doc?.setSelectedDataAsync !== "function" || typeof ctx.presentation.setSelectedSlides !== "function") {
          throw new HostError(CODES.UNSUPPORTED, "this version of PowerPoint cannot insert a picture from an add-in (it needs PowerPointApi 1.5)");
        }
        const beforeItems = await shapesOn(ctx, slide);
        const beforeCount = beforeItems.length;
        const beforeNames = new Set(beforeItems.map((s) => s.name));
        ctx.presentation.setSelectedSlides([slide.id]);
        await ctx.sync();
        const options = { coercionType: "image" };
        if (args.left !== undefined) options.imageLeft = args.left;
        if (args.top !== undefined) options.imageTop = args.top;
        if (args.width !== undefined) options.imageWidth = args.width;
        if (args.height !== undefined) options.imageHeight = args.height;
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
          doc.setSelectedDataAsync(base64, options, (result) => {
            if (result?.status === "succeeded") finish(resolve);
            else finish(reject, new HostError(CODES.INVALID, `PowerPoint did not accept the image: ${result?.error?.message ?? "unknown error"}`));
          });
        });
        // The picture is the shape that was not there before it was inserted.
        const after = await shapesOn(ctx, slide);
        const added = after.find((s) => !beforeNames.has(s.name)) ?? (after.length > beforeCount ? after[after.length - 1] : null);
        const name = added?.name ?? null;
        const report = name ? await coverReport(ctx, slide, name, slideIdx) : null;
        return { slide: slideIdx, bytes: base64.length, ...(name ? { shape: name } : {}), ...(report ?? {}) };
      });
    },

    async "ppt.add_table"(args = {}) {
      // The table's colours, as the model wrote them: the same normaliser as every other
      // colour argument, so "1B5E20" colours a header instead of being refused.
      const paints = {
        header_fill: normaliseColour(args.header_fill, "header_fill"),
        header_text_color: normaliseColour(args.header_text_color, "header_text_color"),
        band_fill: normaliseColour(args.band_fill, "band_fill"),
        text_color: normaliseColour(args.text_color, "text_color"),
        font_size: args.font_size,
      };
      return run(async (ctx) => {
        const slides = ctx.presentation.slides;
        slides.load("items/id");
        await ctx.sync();
        const slide = slides.items[targetIndex(args)];
        if (!slide) throw new HostError(CODES.BOUNDS, `there is no slide ${(targetIndex(args) ?? 0) + 1}`);
        if (typeof slide.shapes.addTable !== "function") {
          throw new HostError(CODES.UNSUPPORTED, "tables need PowerPointApi 1.8; put the figures in a text box instead");
        }
        // The cell text goes in with the table: `values` is rows of strings, every row
        // the full width.
        const rows = Number(args.rows);
        const cols = Number(args.cols);
        const options = { left: args.left ?? 40, top: args.top ?? 120 };
        if (Array.isArray(args.cells)) {
          options.values = Array.from({ length: rows }, (_, r) => Array.from({ length: cols }, (_, c) => String(args.cells[r]?.[c] ?? "")));
        }
        if (args.width) options.width = Number(args.width);
        if (args.height) options.height = Number(args.height);
        const styled = ["header_fill", "header_text_color", "band_fill", "text_color", "font_size"].some((k) => paints[k] !== undefined);
        if (styled) options.specificCellProperties = tableCells(rows, cols, paints);
        const shape = slide.shapes.addTable(rows, cols, options);
        shape.load("name");
        await ctx.sync();
        const report = await coverReport(ctx, slide, shape.name, targetIndex(args));
        return { slide: targetIndex(args), shape: shape.name, rows, cols, ...(report ?? {}) };
      });
    },

    async "ppt.replace_text_everywhere"(args = {}) {
      // Lossless Undo path: restore exact pre-edit text recorded in result.before.
      if (Array.isArray(args._restore)) {
        return run(async (ctx) => {
          const slides = ctx.presentation.slides;
          slides.load("items/id");
          await ctx.sync();
          let restored = 0;
          const bySlide = new Map();
          for (const entry of args._restore) {
            if (!bySlide.has(entry.slide)) bySlide.set(entry.slide, []);
            bySlide.get(entry.slide).push(entry);
          }
          for (const [slideIdx, entries] of bySlide) {
            const slide = slides.items[slideIdx];
            if (!slide) continue;
            const items = await namedShapes(ctx, slide);
            const tableUpdates = new Map();
            for (const entry of entries) {
              const shape = items.find((s) => s.name === entry.shape);
              if (!shape) continue;
              if (entry.row !== undefined && entry.col !== undefined) {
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
              } else {
                shape.textFrame.textRange.text = entry.text;
                restored += 1;
              }
            }
            for (const [shape, rows] of tableUpdates) shape.getTable().values = rows;
          }
          await ctx.sync();
          return { changed: restored, restored: true };
        });
      }
      if (typeof args.query !== "string" || !args.query) {
        throw new HostError(CODES.INVALID, "query must be a non-empty string");
      }
      const replacement = args.replace ?? "";
      const matchCase = asBoolean(args.match_case, "match_case") ?? true;
      const pattern = matchCase ? null : new RegExp(args.query.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"), "gi");
      const matches = (text) => (matchCase ? text.includes(args.query) : (pattern.lastIndex = 0, pattern.test(text)));
      const swap = (text) => (matchCase ? text.split(args.query).join(replacement) : text.replace(pattern, () => replacement));
      return run(async (ctx) => {
        const slides = ctx.presentation.slides;
        slides.load("items/id");
        await ctx.sync();
        let changed = 0;
        const before = [];
        const span = deckSpan(slides.items.length, args, "a replacement");
        for (let i = span.from; i <= span.to; i++) {
          const slide = slides.items[i];
          const items = await namedShapes(ctx, slide);
          const texts = await textsOf(ctx, items);
          for (const [n, shape] of items.entries()) {
            const text = texts[n];
            if (text !== null) {
              if (!matches(text)) continue;
              before.push({ slide: i, shape: shape.name, text });
              shape.textFrame.textRange.text = swap(text);
              changed += 1;
              continue;
            }
            if (kindOf(shape) === "table" && typeof shape.getTable === "function") {
              const rows = await tableValuesOf(ctx, shape);
              if (!rows) continue;
              const table = shape.getTable();
              const hasCellApi = typeof table.getCellOrNullObject === "function";
              let tableMutated = false;
              for (let r = 0; r < rows.length; r += 1) {
                for (let c = 0; c < rows[r].length; c += 1) {
                  const cellText = rows[r][c];
                  if (!matches(cellText)) continue;
                  const nextText = swap(cellText);
                  if (hasCellApi) {
                    const cell = table.getCellOrNullObject(r, c);
                    cell.load("isNullObject");
                    await ctx.sync();
                    if (cell.isNullObject) continue;
                    before.push({ slide: i, shape: shape.name, row: r, col: c, text: cellText });
                    cell.text = nextText;
                  } else {
                    before.push({ slide: i, shape: shape.name, row: r, col: c, text: cellText });
                    rows[r][c] = nextText;
                    tableMutated = true;
                  }
                  changed += 1;
                }
              }
              if (tableMutated) table.values = rows;
            }
          }
        }
        await ctx.sync();
        return { changed, before };
      });
    },

    async "ppt.set_notes"(args = {}) {
      return run(async (ctx) => {
        const slides = ctx.presentation.slides;
        slides.load("items/id");
        await ctx.sync();
        const slide = slides.items[targetIndex(args)];
        if (!slide) throw new HostError(CODES.BOUNDS, `there is no slide ${(targetIndex(args) ?? 0) + 1}`);
        if (!slide.notesSlide) throw new HostError(CODES.UNSUPPORTED, NO_NOTES);
        slide.notesSlide.body.text = args.text ?? "";
        await ctx.sync();
        return { slide: targetIndex(args), notes: clip(args.text, 120) };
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
            selShapes.load("items/name,items/type");
            await ctx.sync();
            shapes = selShapes.items.map((s) => ({ name: s.name, type: s.type }));
          } catch {
            shapes = [];
          }
        }
        return {
          slides: selSlides.items.map((s) => idToIndex.get(s.id)).filter((i) => i !== undefined),
          shapes,
        };
      });
    },

    async "ppt.set_slide_background"(args = {}) {
      const color = normaliseColour(args.color, "color");
      if (!color) throw new HostError(CODES.INVALID, "color is required (#RRGGBB)");
      const slideIdx = targetIndex(args);
      const existing = await run(async (ctx) => {
        const size = await slideSizeOf(ctx);
        const slide = await shapesOf(ctx, slideIdx);
        const items = await shapesOn(ctx, slide);
        const texts = await textsOf(ctx, items);
        const found = fullBackdropOf(items, size, texts);
        if (!found) return { size, updated: null };
        found.shape.fill.setSolidColor(color);
        styleOutline(found.shape, "none");
        if (found.index > 0 && typeof found.shape.setZOrder === "function") found.shape.setZOrder("SendToBack");
        await ctx.sync();
        return {
          size,
          updated: {
            slide: slideIdx,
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
        const slide = await shapesOf(ctx, slideIdx);
        const items = (await shapesOn(ctx, slide)).filter((s) => s.name !== res.shape);
        const texts = await textsOf(ctx, items);
        const flagged = [];
        for (let i = 0; i < items.length; i += 1) {
          if (!String(texts[i] ?? "").trim()) continue;
          const fg = await textColourOf(ctx, items[i]);
          const ratio = fg ? contrastRatio(fg, color) : null;
          if (ratio !== null ? ratio < MIN_CONTRAST : readable === "#FFFFFF") flagged.push(items[i].name);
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
      const fill = normaliseColour(args.fill, "fill", { none: true });
      const outline = normaliseColour(args.outline, "outline", { none: true });
      if (args.outline_weight !== undefined && (!Number.isFinite(Number(args.outline_weight)) || Number(args.outline_weight) <= 0)) {
        throw new HostError(CODES.INVALID, `outline_weight must be a positive number; got ${JSON.stringify(args.outline_weight)}`);
      }
      if (args.transparency !== undefined && !Number.isFinite(Number(args.transparency))) {
        throw new HostError(CODES.INVALID, `transparency must be a number between 0 and 1; got ${JSON.stringify(args.transparency)}`);
      }
      return run(async (ctx) => {
        const slideIdx = targetIndex(args);
        const slide = await shapesOf(ctx, slideIdx);
        const items = await shapesOn(ctx, slide);
        const shape = items.find((s) => s.name === args.shape);
        if (!shape) throw new HostError(CODES.INVALID, `slide ${slideIdx + 1} has no shape “${args.shape}”`);
        if (fill === "none") shape.fill.clear();
        else if (fill) shape.fill.setSolidColor(fill);
        if (args.transparency !== undefined && fill !== "none" && shape.fill) {
          shape.fill.transparency = Math.min(1, Math.max(0, Number(args.transparency)));
        }
        if (outline === "none") shape.lineFormat.visible = false;
        else if (outline) {
          shape.lineFormat.visible = true;
          shape.lineFormat.color = outline;
        }
        if (args.outline_weight !== undefined) shape.lineFormat.weight = Number(args.outline_weight);
        await ctx.sync();
        return { ok: true, slide: slideIdx, shape: args.shape };
      });
    },

    async "ppt.format_table_cell"(args = {}) {
      const row = Number(args.row);
      const col = Number(args.col);
      if (!Number.isInteger(row) || row < 0 || !Number.isInteger(col) || col < 0) {
        throw new HostError(CODES.INVALID, `row and col must be non-negative integers; got (${args.row}, ${args.col})`);
      }
      if (args.font_size !== undefined && (!Number.isFinite(Number(args.font_size)) || Number(args.font_size) <= 0)) {
        throw new HostError(CODES.INVALID, `font_size must be a positive number; got ${JSON.stringify(args.font_size)}`);
      }
      const fill = args.fill ? normaliseColour(args.fill, "fill") : null;
      const textColor = args.text_color ? normaliseColour(args.text_color, "text_color") : null;
      const bold = asBoolean(args.bold, "bold");
      return run(async (ctx) => {
        const slideIdx = targetIndex(args);
        const slide = await shapesOf(ctx, slideIdx);
        const items = await shapesOn(ctx, slide);
        const shape = items.find((s) => s.name === args.shape);
        if (!shape) throw new HostError(CODES.INVALID, `slide ${slideIdx + 1} has no shape “${args.shape}”`);
        if (kindOf(shape) !== "table" || typeof shape.getTable !== "function") {
          throw new HostError(CODES.INVALID, `shape “${args.shape}” on slide ${slideIdx + 1} is not a table`);
        }
        const table = shape.getTable();
        const cell = table.getCellOrNullObject(row, col);
        cell.load("isNullObject");
        await ctx.sync();
        if (cell.isNullObject) throw new HostError(CODES.BOUNDS, `no table cell at (${row}, ${col})`);
        if (args.text !== undefined) cell.text = String(args.text);
        if (fill) {
          if (!cell.fill || typeof cell.fill.setSolidColor !== "function") {
            throw new HostError(CODES.UNSUPPORTED, "setting table cell fill requires PowerPointApi 1.9");
          }
          cell.fill.setSolidColor(fill);
        }
        if (textColor || bold !== undefined || args.font_size !== undefined) {
          if (!cell.font) throw new HostError(CODES.UNSUPPORTED, "formatting table cell font requires PowerPointApi 1.9");
          if (textColor) cell.font.color = textColor;
          if (bold !== undefined) cell.font.bold = bold;
          if (args.font_size !== undefined) cell.font.size = Number(args.font_size);
        }
        await ctx.sync();
        return { ok: true, slide: slideIdx, shape: args.shape, row, col };
      });
    },

    async "ppt.add_callout_card"(args = {}) {
      if (args.metric === undefined || args.metric === null || String(args.metric).trim() === "") {
        throw new HostError(CODES.INVALID, "metric is required for add_callout_card");
      }
      if (args.label === undefined || args.label === null || String(args.label).trim() === "") {
        throw new HostError(CODES.INVALID, "label is required for add_callout_card");
      }
      const size = await getSlideSize();
      const left = Number(args.left);
      const top = Number(args.top);
      const width = Number(args.width ?? 210);
      const height = Number(args.height ?? 110);
      if (![left, top, width, height].every(Number.isFinite) || left < 0 || top < 0 || width < 80 || height < 88 || left + width > size.width || top + height > size.height) {
        throw new HostError(CODES.INVALID, `callout card needs finite left/top >= 0, width >= 80, height >= 88, fitting inside the ${size.width}×${size.height} slide`);
      }
      const fill = normaliseColour(args.fill, "fill") ?? "#F8FAFC";
      const accent = normaliseColour(args.accent, "accent") ?? (contrastRatio("#2563EB", fill) >= 3 ? "#2563EB" : readableOn(fill));
      const textColor = normaliseColour(args.text_color, "text_color") ?? readableOn(fill);
      const slideIdx = targetIndex(args);
      const metricBoxW = Math.max(40, width - 20);
      const metricText = String(args.metric).trim();
      const metricSize = Math.max(14, Math.min(28, Math.floor((metricBoxW - 2 * SHAPE_TEXT_INSET) / (GLYPH_EM * metricText.length))));

      const card = await impl["ppt.add_shape"]({
        slide: slideIdx,
        shape: "rounded_rectangle",
        left,
        top,
        width,
        height,
        fill,
        outline: "#CBD5E1",
      });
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
      const stat = await impl["ppt.add_text_box"]({
        slide: slideIdx,
        text: String(args.metric),
        left: left + 10,
        top: top + 20,
        width: metricBoxW,
        height: 44,
        color: accent,
        font_size: metricSize,
        bold: true,
        align: "Left",
      });
      const cap = await impl["ppt.add_text_box"]({
        slide: slideIdx,
        text: String(args.label),
        left: left + 10,
        top: top + 64,
        width: metricBoxW,
        height: Math.max(24, height - 72),
        color: textColor,
        font_size: 12,
        align: "Left",
      });
      const warnings = collectWarnings([card, stat, cap]);
      return { ok: true, slide: slideIdx, shapes: [card.shape, bar.shape, stat.shape, cap.shape].filter(Boolean), ...warnings };
    },

    async "ppt.align_shapes"(args = {}) {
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
        const slideIdx = targetIndex(args);
        const slide = await shapesOf(ctx, slideIdx);
        const items = await shapesOn(ctx, slide);
        const found = names.map((name) => {
          const s = items.find((x) => x.name === name);
          if (!s) throw new HostError(CODES.INVALID, `shape “${name}” not found on slide ${slideIdx + 1}`);
          const box = rectOf(s);
          if (!box) throw new HostError(CODES.UNSUPPORTED, `cannot read geometry of “${name}”`);
          return { shape: s, box };
        });

        if (mode === "left") {
          const ref = Math.min(...found.map((f) => f.box.left));
          for (const f of found) f.shape.left = Math.max(0, ref);
        } else if (mode === "right") {
          const ref = Math.max(...found.map((f) => f.box.left + f.box.width));
          for (const f of found) f.shape.left = Math.max(0, ref - f.box.width);
        } else if (mode === "center") {
          const ref = found.reduce((a, f) => a + f.box.left + f.box.width / 2, 0) / found.length;
          for (const f of found) f.shape.left = Math.max(0, ref - f.box.width / 2);
        } else if (mode === "top") {
          const ref = Math.min(...found.map((f) => f.box.top));
          for (const f of found) f.shape.top = Math.max(0, ref);
        } else if (mode === "bottom") {
          const ref = Math.max(...found.map((f) => f.box.top + f.box.height));
          for (const f of found) f.shape.top = Math.max(0, ref - f.box.height);
        } else if (mode === "middle") {
          const ref = found.reduce((a, f) => a + f.box.top + f.box.height / 2, 0) / found.length;
          for (const f of found) f.shape.top = Math.max(0, ref - f.box.height / 2);
        } else if (mode === "distribute_h") {
          const sorted = [...found].sort((a, b) => a.box.left - b.box.left);
          const first = sorted[0].box.left;
          const lastRight = Math.max(...sorted.map((f) => f.box.left + f.box.width));
          const totalW = sorted.reduce((a, f) => a + f.box.width, 0);
          const gap = (lastRight - first - totalW) / (sorted.length - 1);
          let cursor = first;
          for (const f of sorted) {
            f.shape.left = Math.max(0, cursor);
            cursor += f.box.width + gap;
          }
        } else if (mode === "distribute_v") {
          const sorted = [...found].sort((a, b) => a.box.top - b.box.top);
          const first = sorted[0].box.top;
          const lastBottom = Math.max(...sorted.map((f) => f.box.top + f.box.height));
          const totalH = sorted.reduce((a, f) => a + f.box.height, 0);
          const gap = (lastBottom - first - totalH) / (sorted.length - 1);
          let cursor = first;
          for (const f of sorted) {
            f.shape.top = Math.max(0, cursor);
            cursor += f.box.height + gap;
          }
        }
        await ctx.sync();
        return { ok: true, slide: slideIdx, mode, aligned: names.length };
      });
    },

    async "ppt.deck_audit"(args = {}) {
      const PLACEHOLDER = /\b(TODO|TBD|TBA|FIXME|XXX)\b|click to add/i;
      return run(async (ctx) => {
        const slides = ctx.presentation.slides;
        slides.load("items/id");
        await ctx.sync();
        const span = deckSpan(slides.items.length, args, "a deck audit");
        const untitled = [];
        const denseSlides = [];
        const overlaps = [];
        const placeholders = [];
        const missingNotes = [];

        for (let i = span.from; i <= span.to; i += 1) {
          const slide = slides.items[i];
          const items = await shapesOn(ctx, slide);
          const texts = await textsOf(ctx, items);
          let words = 0;
          let hasTitle = false;
          const textBoxes = [];
          const emptyPlaceholders = [];

          for (let idx = 0; idx < items.length; idx += 1) {
            const shape = items[idx];
            const kind = kindOf(shape);
            let text = String(texts[idx] ?? "").trim();
            if (!text && kind === "table") {
              const rows = await tableValuesOf(ctx, shape);
              if (rows) text = rows.flat().map((c) => c.trim()).filter(Boolean).join(" ");
            } else if (!text && kind === "group") {
              const children = await groupTextsOf(ctx, shape);
              if (children?.length) text = children.map((c) => c.text).join(" ");
            }
            const box = rectOf(shape);
            if (!text) {
              if (box && isVisualMedia(kind)) {
                textBoxes.push({ name: shape.name, box });
              } else if (box && /content|body|placeholder/i.test(shape.name)) {
                emptyPlaceholders.push({ name: shape.name, box });
              }
              continue;
            }
            const wc = text.split(/\s+/).filter(Boolean).length;
            words += wc;
            if (/^title/i.test(shape.name) || (/^text\s*box/i.test(shape.name) && box && box.top < 120 && wc <= 15)) hasTitle = true;
            if (PLACEHOLDER.test(text)) placeholders.push({ slide: i, slide_number: i + 1, shape: shape.name, text: clip(text, 60) });
            if (box) textBoxes.push({ name: shape.name, box });
          }

          for (const ep of emptyPlaceholders) {
            if (textBoxes.some((tb) => coveredFraction(tb.box, ep.box) >= 0.25)) {
              placeholders.push({ slide: i, slide_number: i + 1, shape: ep.name, text: "(empty placeholder behind added shape)" });
            }
          }

          if (!hasTitle) untitled.push(i);
          if (words > 80) denseSlides.push({ slide: i, slide_number: i + 1, words });
          if (!notesMissing && slide.notesSlide) {
            try {
              slide.notesSlide.load("body/text");
              await ctx.sync();
              if (!String(slide.notesSlide.body?.text ?? "").trim()) missingNotes.push(i);
            } catch { /* host does not support notesSlide */ }
          }

          for (let a = 0; a < textBoxes.length; a += 1) {
            for (let b = a + 1; b < textBoxes.length; b += 1) {
              const frac = Math.max(coveredFraction(textBoxes[a].box, textBoxes[b].box), coveredFraction(textBoxes[b].box, textBoxes[a].box));
              if (frac >= 0.25) {
                overlaps.push({ slide: i, slide_number: i + 1, shapes: [textBoxes[a].name, textBoxes[b].name], overlap: Math.round(frac * 100) });
              }
            }
          }
        }

        return {
          slides_audited: span.to - span.from + 1,
          untitled_slides: untitled,
          dense_slides: denseSlides,
          overlaps: overlaps.slice(0, 20),
          placeholders: placeholders.slice(0, 20),
          ...(missingNotes.length ? { missing_notes: missingNotes } : {}),
        };
      });
    },

    async "ppt.hide_slide"() {
      // Office.js PowerPoint.Slide has no slide-visibility property in any shipped
      // requirement set; refuse explicitly rather than silently setting an inert proxy field.
      throw new HostError(CODES.UNSUPPORTED, NO_HIDE_SLIDE);
    },

    async "ppt.read_slide_geometry"(args = {}) {
      return run(async (ctx) => {
        const idx = targetIndex(args);
        const size = await slideSizeOf(ctx);
        const slide = await shapesOf(ctx, idx);
        const items = await shapesOn(ctx, slide);
        const texts = await textsOf(ctx, items);
        const shapes = [];
        let titleBottom = 100;
        for (let i = 0; i < items.length; i += 1) {
          const s = items[i];
          const box = rectOf(s);
          const text = String(texts[i] ?? "").trim();
          const fill = fillOf(s);
          if (box && /^title/i.test(s.name)) {
            titleBottom = Math.max(titleBottom, Math.round(box.top + box.height + 16));
          }
          shapes.push({
            name: s.name,
            kind: kindOf(s),
            z_order: i,
            ...(box ? { left: Math.round(box.left), top: Math.round(box.top), width: Math.round(box.width), height: Math.round(box.height) } : {}),
            ...(fill ? { fill } : {}),
            ...(text ? { text: clip(text, 100) } : {}),
          });
        }
        const contentTop = Math.min(size.height - 120, Math.max(90, titleBottom));
        return {
          slide: idx,
          canvas: { width: size.width, height: size.height },
          shapes,
          suggested_content_box: {
            left: 48,
            top: contentTop,
            width: size.width - 96,
            height: Math.max(80, size.height - contentTop - 36),
          },
        };
      });
    },

    async "ppt.add_card_grid"(args = {}) {
      const items = Array.isArray(args.items) ? args.items : [];
      if (items.length < 2 || items.length > 4) {
        throw new HostError(CODES.INVALID, "add_card_grid takes 2 to 4 items");
      }
      const size = await getSlideSize();
      const slideIdx = targetIndex(args);
      const top = Number(args.top ?? 130);
      const height = Number(args.height ?? 320);
      if (!Number.isFinite(top) || !Number.isFinite(height) || top < 0 || height < 100 || top + height > size.height) {
        throw new HostError(CODES.INVALID, `card grid must fit inside the ${size.width}×${size.height} slide with height >= 100`);
      }
      const fill = normaliseColour(args.fill, "fill") ?? "#F8FAFC";
      const defaultAccent = normaliseColour(args.accent, "accent") ?? (contrastRatio("#2563EB", fill) >= MIN_CONTRAST ? "#2563EB" : readableOn(fill));
      const bodyColor = readableOn(fill);
      const marginX = 48;
      const gap = 18;
      const cardW = Math.floor((size.width - marginX * 2 - gap * (items.length - 1)) / items.length);
      const created = [];
      const results = [];

      for (let i = 0; i < items.length; i += 1) {
        const it = items[i] ?? {};
        const accent = normaliseColour(it.accent, "accent") ?? defaultAccent;
        const headingColor = contrastRatio(accent, fill) >= MIN_CONTRAST ? accent : bodyColor;
        const left = marginX + i * (cardW + gap);
        const card = await impl["ppt.add_shape"]({
          slide: slideIdx,
          shape: "rounded_rectangle",
          left,
          top,
          width: cardW,
          height,
          fill,
          outline: "#CBD5E1",
        });
        const bar = await impl["ppt.add_shape"]({
          slide: slideIdx,
          shape: "rectangle",
          left: left + 24,
          top: top + 14,
          width: cardW - 48,
          height: 5,
          fill: accent,
          outline: "none",
        });
        const heading = await impl["ppt.add_text_box"]({
          slide: slideIdx,
          text: String(it.title ?? `Card ${i + 1}`),
          left: left + 12,
          top: top + 26,
          width: cardW - 24,
          height: 44,
          color: headingColor,
          font_size: 16,
          bold: true,
          align: "Left",
        });
        const body = await impl["ppt.add_text_box"]({
          slide: slideIdx,
          text: String(it.body ?? ""),
          left: left + 12,
          top: top + 74,
          width: cardW - 24,
          height: Math.max(40, height - 88),
          color: bodyColor,
          font_size: 13,
          align: "Left",
        });
        created.push(card.shape, bar.shape, heading.shape, body.shape);
        results.push(card, heading, body);
      }
      return { ok: true, slide: slideIdx, cards: items.length, shapes: created.filter(Boolean), ...collectWarnings(results) };
    },

    async "ppt.add_process_flow"(args = {}) {
      const steps = Array.isArray(args.steps) ? args.steps : [];
      if (steps.length < 2 || steps.length > 6) {
        throw new HostError(CODES.INVALID, "add_process_flow takes 2 to 6 steps");
      }
      const size = await getSlideSize();
      const slideIdx = targetIndex(args);
      const top = Number(args.top ?? 170);
      if (!Number.isFinite(top) || top < 40 || top > 360) {
        throw new HostError(CODES.INVALID, "top must be between 40 and 360 points");
      }
      const backdrop = await slideBackdropColor(slideIdx);
      const detailColor = backdrop && readableOn(backdrop) === "#FFFFFF" ? "#E2E8F0" : "#334155";
      const PALETTE = ["#2563EB", "#0891B2", "#059669", "#D97706", "#7C3AED", "#DB2777"];
      const colours = Array.isArray(args.colors) && args.colors.length
        ? args.colors.map((c) => normaliseColour(c, "colors") ?? "#2563EB")
        : PALETTE;
      const marginX = 48;
      const gap = 10;
      const stepW = Math.floor((size.width - marginX * 2 - gap * (steps.length - 1)) / steps.length);
      const stepH = 72;
      const capTop = top + stepH + 14;
      const capHeight = Math.min(110, Math.max(40, size.height - capTop - 12));
      const created = [];
      const results = [];

      for (let i = 0; i < steps.length; i += 1) {
        const st = steps[i] ?? {};
        const left = marginX + i * (stepW + gap);
        const fill = colours[i % colours.length];
        const chev = await impl["ppt.add_shape"]({
          slide: slideIdx,
          shape: i === 0 ? "pentagon_arrow" : "chevron",
          text: String(st.label ?? `Step ${i + 1}`),
          left,
          top,
          width: stepW,
          height: stepH,
          fill,
          outline: "none",
          bold: true,
        });
        created.push(chev.shape);
        results.push(chev);
        if (st.detail) {
          const cap = await impl["ppt.add_text_box"]({
            slide: slideIdx,
            text: String(st.detail),
            left,
            top: capTop,
            width: stepW,
            height: capHeight,
            color: detailColor,
            font_size: 12,
            align: "Center",
          });
          created.push(cap.shape);
          results.push(cap);
        }
      }
      return { ok: true, slide: slideIdx, steps: steps.length, shapes: created.filter(Boolean), ...collectWarnings(results) };
    },

    async "ppt.add_timeline"(args = {}) {
      const milestones = Array.isArray(args.milestones) ? args.milestones : [];
      if (milestones.length < 2 || milestones.length > 6) {
        throw new HostError(CODES.INVALID, "add_timeline takes 2 to 6 milestones");
      }
      const size = await getSlideSize();
      const slideIdx = targetIndex(args);
      const railY = Number(args.top ?? 250);
      if (!Number.isFinite(railY) || railY < 110 || railY > 380) {
        throw new HostError(CODES.INVALID, "top must be between 110 and 380 points");
      }
      const backdrop = await slideBackdropColor(slideIdx);
      const darkSlide = Boolean(backdrop && readableOn(backdrop) === "#FFFFFF");
      const accent = normaliseColour(args.accent, "accent") ?? "#2563EB";
      const dateColor = backdrop && contrastRatio(accent, backdrop) < MIN_CONTRAST ? readableOn(backdrop) : accent;
      const titleColor = darkSlide ? "#F8FAFC" : "#0F172A";
      const detailColor = darkSlide ? "#CBD5E1" : "#475569";
      const railColor = darkSlide ? "#475569" : "#CBD5E1";
      const marginX = 72;
      const usableW = size.width - marginX * 2;
      const created = [];
      const results = [];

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
      created.push(rail.shape);
      results.push(rail);

      const colW = Math.floor(usableW / milestones.length);
      for (let i = 0; i < milestones.length; i += 1) {
        const m = milestones[i] ?? {};
        const cx = marginX + Math.round(colW * (i + 0.5));
        const node = await impl["ppt.add_shape"]({
          slide: slideIdx,
          shape: "ellipse",
          left: cx - 12,
          top: railY - 10,
          width: 24,
          height: 24,
          fill: accent,
          outline: backdrop ?? "#FFFFFF",
        });
        const dateBox = await impl["ppt.add_text_box"]({
          slide: slideIdx,
          text: String(m.date ?? ""),
          left: cx - Math.floor(colW / 2) + 4,
          top: railY - 46,
          width: Math.max(60, colW - 8),
          height: 30,
          color: dateColor,
          font_size: 13,
          bold: true,
          align: "Center",
        });
        const titleBox = await impl["ppt.add_text_box"]({
          slide: slideIdx,
          text: String(m.title ?? ""),
          left: cx - Math.floor(colW / 2) + 4,
          top: railY + 22,
          width: Math.max(60, colW - 8),
          height: 36,
          color: titleColor,
          font_size: 13,
          bold: true,
          align: "Center",
        });
        created.push(node.shape, dateBox.shape, titleBox.shape);
        results.push(dateBox, titleBox);
        if (m.detail) {
          const detailBox = await impl["ppt.add_text_box"]({
            slide: slideIdx,
            text: String(m.detail),
            left: cx - Math.floor(colW / 2) + 4,
            top: railY + 58,
            width: Math.max(60, colW - 8),
            height: 80,
            color: detailColor,
            font_size: 11,
            align: "Center",
          });
          created.push(detailBox.shape);
          results.push(detailBox);
        }
      }
      return { ok: true, slide: slideIdx, milestones: milestones.length, shapes: created.filter(Boolean), ...collectWarnings(results) };
    },

    async "ppt.match_size"(args = {}) {
      const names = [...new Set((Array.isArray(args.shapes) ? args.shapes : []).map(String).filter(Boolean))];
      if (names.length < 2) throw new HostError(CODES.INVALID, "match_size needs at least 2 distinct shape names");
      const dim = args.dimension ?? "both";
      const ref = args.reference ?? "first";
      if (!["width", "height", "both"].includes(dim)) throw new HostError(CODES.INVALID, `dimension must be width, height, or both`);
      if (!["first", "max", "min", "average"].includes(ref)) throw new HostError(CODES.INVALID, `reference must be first, max, min, or average`);
      return run(async (ctx) => {
        const slideIdx = targetIndex(args);
        const slide = await shapesOf(ctx, slideIdx);
        const items = await shapesOn(ctx, slide);
        const found = names.map((name) => {
          const s = items.find((x) => x.name === name);
          if (!s) throw new HostError(CODES.INVALID, `shape “${name}” not found on slide ${slideIdx + 1}`);
          const box = rectOf(s);
          if (!box) throw new HostError(CODES.UNSUPPORTED, `cannot read geometry of “${name}”`);
          return { shape: s, box };
        });
        const pick = (vals) => {
          if (ref === "max") return Math.max(...vals);
          if (ref === "min") return Math.min(...vals);
          if (ref === "average") return Math.round((vals.reduce((a, b) => a + b, 0) / vals.length) * 10) / 10;
          return vals[0];
        };
        const targetW = pick(found.map((f) => f.box.width));
        const targetH = pick(found.map((f) => f.box.height));
        for (const f of found) {
          if (dim === "width" || dim === "both") f.shape.width = targetW;
          if (dim === "height" || dim === "both") f.shape.height = targetH;
        }
        await ctx.sync();
        return { ok: true, slide: slideIdx, matched: found.length, ...(dim !== "height" ? { width: targetW } : {}), ...(dim !== "width" ? { height: targetH } : {}) };
      });
    },

    async "ppt.normalize_typography"(args = {}) {
      const titleColor = args.title_color ? normaliseColour(args.title_color, "title_color") : null;
      const bodyColor = args.body_color ? normaliseColour(args.body_color, "body_color") : null;
      const titleSize = args.title_size !== undefined ? Number(args.title_size) : null;
      const bodySize = args.body_size !== undefined ? Number(args.body_size) : null;
      if ((titleSize !== null && !(titleSize > 0)) || (bodySize !== null && !(bodySize > 0))) {
        throw new HostError(CODES.INVALID, "font sizes must be positive numbers");
      }
      if (!titleColor && !bodyColor && titleSize === null && bodySize === null) {
        throw new HostError(CODES.INVALID, "specify at least one of title_size, body_size, title_color, or body_color");
      }
      return run(async (ctx) => {
        const slides = ctx.presentation.slides;
        slides.load("items/id");
        await ctx.sync();
        const span = deckSpan(slides.items.length, args, "typography normalisation");
        let updated = 0;
        for (let i = span.from; i <= span.to; i += 1) {
          const slide = slides.items[i];
          const items = await shapesOn(ctx, slide);
          const texts = await textsOf(ctx, items);
          for (let idx = 0; idx < items.length; idx += 1) {
            if (!String(texts[idx] ?? "").trim()) continue;
            const s = items[idx];
            const isTitle = /^title/i.test(s.name);
            const font = s.textFrame?.textRange?.font;
            if (!font) continue;
            if (isTitle) {
              if (titleSize !== null) font.size = titleSize;
              if (titleColor) font.color = titleColor;
              if (titleSize !== null || titleColor) updated += 1;
            } else {
              if (bodySize !== null) font.size = bodySize;
              if (bodyColor) font.color = bodyColor;
              if (bodySize !== null || bodyColor) updated += 1;
            }
          }
        }
        await ctx.sync();
        return { slides_updated: span.to - span.from + 1, shapes_updated: updated };
      });
    },

    async "ppt.export_rehearsal_script"(args = {}) {
      const wpm = Math.max(60, Math.min(250, Number(args.words_per_minute ?? 130) || 130));
      return run(async (ctx) => {
        const slides = ctx.presentation.slides;
        slides.load("items/id");
        await ctx.sync();
        const span = deckSpan(slides.items.length, args, "a rehearsal script");
        const script = [];
        let totalWords = 0;
        for (let i = span.from; i <= span.to; i += 1) {
          const slide = slides.items[i];
          const items = await namedShapes(ctx, slide);
          const texts = await textsOf(ctx, items);
          let titleIdx = items.findIndex((s, n) => /^title/i.test(s.name) && String(texts[n] ?? "").trim());
          if (titleIdx < 0) titleIdx = items.findIndex((s, n) => /^text\s*box/i.test(s.name) && String(texts[n] ?? "").trim());
          const title = titleIdx >= 0 ? String(texts[titleIdx]).trim() : `Slide ${i + 1}`;
          let notes = "";
          if (!notesMissing && slide.notesSlide) {
            try {
              slide.notesSlide.load("body/text");
              await ctx.sync();
              notes = String(slide.notesSlide.body?.text ?? "").trim();
            } catch { notes = ""; }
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
        }
        return {
          slides: script.length,
          words_per_minute: wpm,
          total_words: totalWords,
          est_minutes: Math.round((totalWords / wpm) * 10) / 10,
          ...(notesMissing ? { notes_supported: false, note: NO_NOTES } : {}),
          script,
        };
      });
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

  /** Read text of child shapes inside a PowerPoint Group shape (PowerPointApi 1.8), or null if unavailable. */
  async function groupTextsOf(ctx, shape) {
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
        const t = String(childTexts[i] ?? "").trim();
        if (t) parts.push({ name: childItems[i].name, text: t });
      }
      return parts;
    } catch {
      return null;
    }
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

  /** Locate an existing textless full-bleed solid backdrop shape on the slide, or null. */
  function fullBackdropOf(items, size, texts) {
    for (let i = items.length - 1; i >= 0; i -= 1) {
      if (String(texts[i] ?? "").trim()) continue;
      const s = items[i];
      const fill = fillOf(s);
      if (!fill) continue;
      const box = rectOf(s);
      if (!box) continue;
      if (box.left <= 1 && box.top <= 1 && box.width >= size.width - 2 && box.height >= size.height - 2) {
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
    }).catch(() => null);
  }

  /** Merge `covers` and `contrast` warnings from child builder shapes into a single return mixin. */
  function collectWarnings(results) {
    const covers = [];
    const seen = new Set();
    let contrast = null;
    for (const r of results) {
      if (Array.isArray(r?.covers)) {
        for (const c of r.covers) {
          if (!seen.has(c.name)) {
            seen.add(c.name);
            covers.push(c);
          }
        }
      }
      if (!contrast && r?.contrast) contrast = r.contrast;
    }
    return { ...(covers.length ? { covers } : {}), ...(contrast ? { contrast } : {}) };
  }

  /** A slide's shapes with name and type loaded. */
  async function namedShapes(ctx, slide) {
    slide.shapes.load("items/name,items/type");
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

  async function shapesOf(ctx, slideIndex) {
    const slides = ctx.presentation.slides;
    slides.load("items/id");
    await ctx.sync();
    const slide = slides.items[slideIndex];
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
      "items/name,items/type,items/left,items/top,items/width,items/height",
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
        for (const s of fillable) s.load?.("fill/type,fill/foregroundColor");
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

  /** A shape's solid fill as #RRGGBB, or null when it has none (or cannot be read). */
  const fillOf = (shape) => {
    try {
      const fill = shape.fill;
      if (!fill) return null;
      const type = fill.type;
      if (type !== undefined && type !== null && String(type) !== "Solid") return null;
      return fill.foregroundColor ?? null;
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
  async function coverReport(ctx, slide, shapeName, slideIndex = 0) {
    const size = await slideSizeOf(ctx);
    const items = await shapesOn(ctx, slide);
    const at = items.findIndex((s) => s.name === shapeName);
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
      const label = text || (kind && isVisualMedia(kind) ? `[${kind}]` : "");
      if (!label) return;
      if (coveredFraction(mine, box) < COVERED) return;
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
  async function backdropOf(ctx, slide, shapeName) {
    const items = await shapesOn(ctx, slide);
    const at = items.findIndex((s) => s.name === shapeName);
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
  async function lowContrast(ctx, slide, shapeName, color) {
    if (!color) return undefined;
    const backdrop = await backdropOf(ctx, slide, shapeName);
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
      return shape.textFrame.textRange.font.color ?? null;
    } catch {
      return null;
    }
  }

  async function shapeOn(ctx, slideIndex, shapeName) {
    const slides = ctx.presentation.slides;
    slides.load("items/id");
    await ctx.sync();
    const slide = slides.items[slideIndex];
    if (!slide) throw new HostError(CODES.BOUNDS, `there is no slide ${(slideIndex ?? 0) + 1}`);
    slide.shapes.load("items/name");
    await ctx.sync();
    const shape = slide.shapes.items.find((s) => s.name === shapeName);
    if (!shape) {
      const names = slide.shapes.items.map((s) => s.name).join(", ");
      throw new HostError(CODES.INVALID, `slide ${slideIndex + 1} has no shape “${shapeName}” (it has: ${names})`);
    }
    return shape;
  }

  async function execute({ verb, args = {} }) {
    const fn = impl[verb];
    if (!fn) throw new HostError(CODES.UNSUPPORTED, `${verb} is not implemented for PowerPoint in this build`);
    // An OOXML fragment or a linked part could point at a web address: refused before
    // anything is written (core/external.js).
    if (VERBS[verb]?.risk !== "read") refuseExternalWrite({ host: "powerpoint", verb, args });
    // asHostError: an argument that would not parse is a HostError with a code, not a bare Error.
    const result = await fn(args).catch((error) => {
      throw asHostError(error);
    });
    // The adapter owns its version counter: every mutating execute moves it, once.
    // Doing this at the call sites meant the auto-apply path forgot, and a document
    // that had just been written to looked unchanged to the drift detector.
    if (VERBS[verb] && VERBS[verb].risk !== "read") version += 1;
    return result;
  }

  /** One slide by index, or a refusal that says how many there are. */
  async function slideAt(ctx, index) {
    const slides = ctx.presentation.slides;
    slides.load("items/id");
    await ctx.sync();
    const slide = slides.items[index];
    if (!slide) throw new HostError(CODES.BOUNDS, `there is no slide ${Number(index ?? 0) + 1}; the deck has ${slides.items.length}`);
    return slide;
  }

  /** A layout by name (any case) or index; or a refusal listing the deck's layouts. */
  async function layoutNamed(ctx, wanted) {
    const master = ctx.presentation.slideMasters.getItemAt(0);
    master.load("id");
    master.layouts.load("items/id,items/name");
    await ctx.sync();
    const items = master.layouts.items;
    const layout =
      typeof wanted === "number"
        ? items[wanted]
        : items.find((l) => l.name === wanted) ?? items.find((l) => String(l.name).toLowerCase() === String(wanted ?? "").toLowerCase()) ?? (/^\d+$/.test(String(wanted ?? "")) ? items[Number(wanted)] : undefined);
    if (!layout) throw new HostError(CODES.INVALID, `there is no layout “${wanted}”; this deck has: ${items.map((l) => l.name).join(", ")}`);
    return { master, layout };
  }

  /** The master's theme colours as {accent1: "#RRGGBB", …}, or null where they cannot be read. */
  async function themeColours(ctx, master) {
    try {
      const scheme = master.themeColorScheme;
      if (!scheme || typeof scheme.getThemeColor !== "function") return null;
      const read = THEME_COLOURS.map((name) => [name, scheme.getThemeColor(name)]);
      await ctx.sync();
      return Object.fromEntries(read.map(([name, result]) => [name[0].toLowerCase() + name.slice(1), result.value]));
    } catch {
      return null; // older PowerPoint: the property is there, the host refuses it
    }
  }

  /** The undo of an added shape or result-dependent op, now that the result is known; undefined otherwise. */
  function completeInverse(change) {
    if (change.verb === "ppt.add_slide" || change.verb === "ppt.duplicate_slide") {
      const index = change.result?.index;
      return Number.isInteger(index) ? { verb: "ppt.delete_slide", args: { index } } : null;
    }
    if (change.verb === "ppt.move_slide") {
      const { from, to } = change.result ?? {};
      return Number.isInteger(from) && Number.isInteger(to) ? { verb: "ppt.move_slide", args: { from: to, to: from } } : null;
    }
    if (change.verb === "ppt.replace_text_everywhere") {
      const entries = change.result?.before;
      return Array.isArray(entries) && entries.length
        ? { verb: "ppt.replace_text_everywhere", args: { _restore: entries } }
        : null;
    }
    if (change.verb === "ppt.set_slide_background" && change.result?.replaced_color) {
      return { verb: "ppt.set_slide_background", args: { slide: change.result.slide ?? targetIndex(change.args), color: change.result.replaced_color } };
    }
    if (!ADDS_SHAPE.has(change.verb)) return undefined;
    const shape = change.result?.shape;
    return shape ? { verb: "ppt.delete_shape", args: { slide: change.result.slide ?? targetIndex(change.args), shape } } : null;
  }

  async function captureInverse(change) {
    const { verb, args } = change;
    if (verb === "ppt.set_shape_text" || verb === "ppt.set_shape_bullets") {
      return run(async (ctx) => {
        const slideIdx = targetIndex(args);
        const shape = await shapeOn(ctx, slideIdx, args.shape);
        shape.load("textFrame/textRange/text");
        await ctx.sync();
        return { verb: "ppt.set_shape_text", args: { slide: slideIdx, shape: args.shape, text: shape.textFrame.textRange.text ?? "" } };
      }).catch(() => null);
    }
    if (verb === "ppt.set_notes") {
      return run(async (ctx) => {
        const slideIdx = targetIndex(args);
        const slide = await slideAt(ctx, slideIdx);
        if (!slide.notesSlide) return null;
        slide.notesSlide.load("body/text");
        await ctx.sync();
        return { verb: "ppt.set_notes", args: { slide: slideIdx, text: slide.notesSlide.body?.text ?? "" } };
      }).catch(() => null);
    }
    if (verb === "ppt.apply_layout") {
      const slideIdx = targetIndex(args);
      const before = await run(async (ctx) => {
        const slide = await slideAt(ctx, slideIdx);
        slide.layout.load("name");
        await ctx.sync();
        return slide.layout.name;
      }).catch(() => null);
      return before ? { verb: "ppt.apply_layout", args: { slide: slideIdx, layout: before } } : null;
    }
    if (verb === "ppt.move_slide") {
      return { verb: "ppt.move_slide", args: { from: args.to ?? 0, to: args.from ?? 0 } };
    }
    if (verb === "ppt.arrange_shape") {
      // Where the shape sat in the stacking order, from 0 at the back. Undo re-sends it there
      // (`at`), because the reverse of "send to back" depends on what was in front of it.
      const slideIdx = targetIndex(args);
      const at = await run(async (ctx) => {
        const slide = await shapesOf(ctx, slideIdx);
        return (await shapesOn(ctx, slide)).findIndex((s) => s.name === args.shape);
      }).catch(() => -1);
      return at < 0 ? null : { verb: "ppt.arrange_shape", args: { slide: slideIdx, shape: args.shape, at } };
    }
    if (verb === "ppt.move_shape") {
      // Where the shape was: the whole box, captured before the move, so undo is the same
      // verb with the old geometry (left, top, width, height) rather than a guess at it.
      const slideIdx = targetIndex(args);
      return run(async (ctx) => {
        const slide = await shapesOf(ctx, slideIdx);
        const box = rectOf((await shapesOn(ctx, slide)).find((s) => s.name === args.shape));
        return box ? { verb: "ppt.move_shape", args: { slide: slideIdx, shape: args.shape, ...box } } : null;
      }).catch(() => null);
    }
    if (verb === "ppt.replace_text_everywhere") {
      // Exact before-text snapshots are captured during execution (result.before) and
      // completed in completeInverse so Undo never corrupts colliding text or drops deletions.
      return { verb: "ppt.replace_text_everywhere", args: { _restore: null } };
    }
    if (verb === "ppt.format_shape") {
      // The formatting as it is now — that is what undo has to put back.
      return run(async (ctx) => {
        const slideIdx = targetIndex(args);
        const shape = await shapeOn(ctx, slideIdx, args.shape);
        shape.load("textFrame/textRange/font/bold,textFrame/textRange/font/italic,textFrame/textRange/font/size,textFrame/textRange/font/color,textFrame/textRange/paragraphFormat/horizontalAlignment");
        await ctx.sync();
        const font = shape.textFrame.textRange.font;
        const align = shape.textFrame.textRange.paragraphFormat?.horizontalAlignment;
        const before = { slide: slideIdx, shape: args.shape };
        if (args.bold !== undefined) before.bold = Boolean(font.bold);
        if (args.italic !== undefined) before.italic = Boolean(font.italic);
        if (args.size !== undefined && font.size) before.size = font.size;
        if (args.color !== undefined && font.color) before.color = font.color;
        if (args.align !== undefined && align) before.align = align;
        return { verb: "ppt.format_shape", args: before };
      }).catch(() => null);
    }
    // The shape's name is PowerPoint's to give: finished from the result (completeInverse).
    if (ADDS_SHAPE.has(verb)) return { verb: "ppt.delete_shape", args: { slide: targetIndex(args), shape: null } };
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
        const indexes = selected.items.map((s) => slides.items.findIndex((x) => x.id === s.id)).filter((i) => i >= 0);
        if (!indexes.length) return null;
        const first = indexes[0];
        return { label: indexes.length === 1 ? `slide ${first + 1}` : `slides ${first + 1}–${indexes[indexes.length - 1] + 1}`, slide: first, slides: indexes, detail: `of ${slides.items.length}` };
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

  async function snapshot({ budgetTokens = 900 } = {}) {
    const snap = await outlineOf({}, { clamp: DECK.warn });
    const data = {
      title: documentUrl ? documentUrl.split("/").pop() : "presentation",
      outline: snap.outline,
      size: { unit: "slides", value: snap.count },
      large: snap.count > DECK.refuse
        ? `Very large deck: the whole-deck tools (ppt.snapshot, ppt.find_text, ppt.replace_text_everywhere) are refused here unless given from and to covering at most ${DECK.refuse} slides. Work through it in parts.`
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
      if (typeof ctx.presentation.setSelectedSlides === "function") ctx.presentation.setSelectedSlides([slide.id]);
      if (parsed.shape) {
        slide.shapes.load("items/id,items/name");
        await ctx.sync();
        const shape = slide.shapes.items.find((s) => s.name === parsed.shape);
        if (shape) {
          if (typeof slide.setSelectedShapes === "function" && shape.id) slide.setSelectedShapes([shape.id]);
          else shape.select?.();
        }
      }
      await ctx.sync();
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
