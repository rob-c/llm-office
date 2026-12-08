// Targeted regression tests for 10 complex-workflow PowerPoint bugs in
// src/hosts/powerpoint/index.js, verbs.js, and chart.js.

import assert from "node:assert/strict";
import test from "node:test";
import { CODES } from "../src/core/errors.js";
import { createPptAdapter } from "../src/hosts/powerpoint/index.js";
import { chartSpec, chartSvg, rasterize } from "../src/hosts/powerpoint/chart.js";

function makeShape(name = "Title 1", text = "Hello", extra = {}) {
  const shape = {
    name,
    id: `id-${name}`,
    type: "GeometricShape",
    left: 40,
    top: 40,
    width: 300,
    height: 80,
    load() {},
    delete() {
      shape._deleted = true;
      if (shape._slideShapes) {
        const at = shape._slideShapes.indexOf(shape);
        if (at >= 0) shape._slideShapes.splice(at, 1);
      }
    },
    setZOrder(order) {
      shape._zOrders.push(order);
      if (shape._slideShapes) {
        const idx = shape._slideShapes.indexOf(shape);
        if (idx >= 0) {
          shape._slideShapes.splice(idx, 1);
          if (order === "SendToBack") shape._slideShapes.unshift(shape);
          else if (order === "BringToFront") shape._slideShapes.push(shape);
          else if (order === "SendBackward") shape._slideShapes.splice(Math.max(0, idx - 1), 0, shape);
          else if (order === "BringForward") shape._slideShapes.splice(Math.min(shape._slideShapes.length, idx + 1), 0, shape);
        }
      }
    },
    _zOrders: [],
    textFrame: {
      load() {},
      wordWrap: true,
      autoSizeSetting: "AutoSizeNone",
      verticalAlignment: "Middle",
      textRange: {
        text,
        load() {},
        font: { bold: false, italic: false, size: 18, color: "#111111" },
        paragraphFormat: {
          horizontalAlignment: "Left",
          indentLevel: 0,
          bulletFormat: { visible: false },
        },
        getSubstring(start, len) {
          const sub = { start, len, paragraphFormat: { indentLevel: 0 } };
          shape._substrings.push(sub);
          return sub;
        },
      },
    },
    _substrings: [],
    fill: {
      type: "NoFill",
      foregroundColor: null,
      transparency: 0,
      load() {},
      setSolidColor(c) {
        this.type = "Solid";
        this.foregroundColor = c;
      },
      clear() {
        this.type = "NoFill";
        this.foregroundColor = null;
      },
    },
    lineFormat: {
      visible: true,
      color: "#000000",
      weight: 1,
      load() {},
    },
    ...extra,
  };
  return shape;
}

function makeTableShape(name = "Table 1", rows = [["Header", "Val"], ["Row", "10"]], opts = {}) {
  const grid = rows.map((r) =>
    r.map((v) => ({
      isNullObject: false,
      text: v,
      load() {},
      fill: { setSolidColor(c) { this.color = c; } },
      font: { color: "#000000", bold: false, size: 12 },
    })),
  );
  const table = {
    values: opts.values !== undefined ? opts.values : rows.map((r) => [...r]),
    rowCount: rows.length,
    columnCount: rows[0]?.length ?? 0,
    load() {},
    getCellOrNullObject: opts.noGetCell
      ? undefined
      : (r, c) => (opts.nullCell?.(r, c) ? { isNullObject: true, load() {} } : (grid[r]?.[c] ?? { isNullObject: true, load() {} })),
  };
  return {
    name,
    id: `id-${name}`,
    type: "Table",
    left: 40,
    top: 150,
    width: 400,
    height: 150,
    load(p) {
      if (opts.throwOnFillLoad && String(p).includes("fill")) throw new Error("Table has no fill");
    },
    delete() {},
    setZOrder() {},
    fill: { type: "NoFill", foregroundColor: null },
    getTable: opts.noGetTable ? undefined : () => table,
    _table: table,
    _grid: grid,
  };
}

function makeDeck(opts = {}) {
  const layoutDefs = opts.layoutDefs ?? [
    { name: "Title and Content", shapes: () => [makeShape("Title 1", ""), makeShape("Content Placeholder 2", "")] },
    { name: "Title Only", shapes: () => [makeShape("Title 1", ""), makeShape("Date Placeholder 2", ""), makeShape("Footer Placeholder 3", ""), makeShape("Slide Number Placeholder 4", "")] },
    { name: "Picture with Caption", shapes: () => [makeShape("Title 1", ""), makeShape("Picture Placeholder 2", ""), makeShape("Text Placeholder 3", "")] },
    { name: "MasterLogoBlank", shapes: () => [makeShape("Picture 1", "", { type: "Image", textFrame: null })] },
    { name: "ContentOnly", shapes: () => [makeShape("Content Placeholder 1", "")] },
    { name: "Blank", shapes: () => [] },
  ];
  const layouts = layoutDefs.map((d, i) => ({ id: `layout-${i}`, name: d.name, load() {} }));
  const master = {
    id: "master-0",
    name: "Office Theme",
    load() {},
    layouts: { items: layouts, load() {} },
    themeColorScheme: null,
  };
  let shapeCounter = 1;
  const makeSlide = (idx, cfg = {}) => {
    const shapes = cfg.shapes ?? [
      makeShape("Title 1", `Slide ${idx + 1}`, { left: 40, top: 30, width: 640, height: 60 }),
      makeShape("Content Placeholder 2", `Body ${idx + 1}`, { left: 40, top: 120, width: 640, height: 180 }),
    ];
    for (const s of shapes) s._slideShapes = shapes;
    const slide = {
      id: cfg.id ?? `slide-${idx}`,
      layout: { name: cfg.layoutName ?? "Title and Content", load() {} },
      load() {},
      delete() {
        const at = slides.indexOf(slide);
        if (at >= 0) slides.splice(at, 1);
      },
      moveTo(to) {
        const at = slides.indexOf(slide);
        if (at >= 0) {
          slides.splice(at, 1);
          slides.splice(to, 0, slide);
        }
      },
      exportAsBase64: () => (opts.rawExport ? `RAW-${slide.id}` : { value: `EXP-${slide.id}` }),
      shapes: {
        items: shapes,
        load(props) {
          if (cfg.onShapesLoad) cfg.onShapesLoad(props);
        },
        addTextBox(text, box = {}) {
          const s = makeShape(`TextBox ${shapeCounter++}`, text, {
            left: box.left ?? 40,
            top: box.top ?? 40,
            width: box.width ?? 400,
            height: box.height ?? 80,
          });
          s._slideShapes = shapes;
          if (opts.onNewShape) opts.onNewShape(s);
          shapes.push(s);
          return s;
        },
        addGeometricShape(type, box = {}) {
          const s = makeShape(`Shape ${shapeCounter++}`, "", {
            type: "GeometricShape",
            left: box.left ?? 40,
            top: box.top ?? 120,
            width: box.width ?? 160,
            height: box.height ?? 80,
          });
          s._geomType = type;
          s._slideShapes = shapes;
          if (opts.noSetZOrder) s.setZOrder = undefined;
          if (opts.onNewShape) opts.onNewShape(s);
          shapes.push(s);
          return s;
        },
        addLine(_type, box = {}) {
          const s = makeShape(`Line ${shapeCounter++}`, "", {
            type: "Line",
            left: box.left ?? 40,
            top: box.top ?? 120,
            width: box.width ?? 160,
            height: box.height ?? 0,
          });
          s._slideShapes = shapes;
          if (opts.noSetZOrder) s.setZOrder = undefined;
          shapes.push(s);
          return s;
        },
      },
    };
    return slide;
  };

  const count = opts.slideConfigs ? opts.slideConfigs.length : (opts.slides ?? 2);
  const slides = Array.from({ length: count }, (_, i) => makeSlide(i, opts.slideConfigs?.[i] ?? {}));
  let selectedSlideIds = slides[0] ? [slides[0].id] : [];

  const presentation = {
    ...(opts.pageSetup !== undefined ? { pageSetup: opts.pageSetup } : {}),
    slides: {
      items: slides,
      load() {},
      add({ layoutId } = {}) {
        const idx = layouts.findIndex((l) => l.id === layoutId);
        const def = layoutDefs[idx >= 0 ? idx : 0];
        slides.push(makeSlide(slides.length, { layoutName: def.name, shapes: def.shapes() }));
      },
    },
    slideMasters: { getItemAt: () => master },
    insertSlidesFromBase64(_b64, { targetSlideId } = {}) {
      const idx = slides.findIndex((s) => s.id === targetSlideId);
      const copyId = opts.reuseDuplicateId ? slides[idx]?.id : `copy-${slides.length}`;
      const copy = makeSlide(slides.length, { id: copyId });
      slides.splice(idx + 1, 0, copy);
    },
    setSelectedSlides: (ids) => {
      selectedSlideIds = ids;
    },
  };

  const PowerPoint = {
    run: async (fn) => {
      const ctx = {
        presentation,
        sync: async () => {
          if (opts.onSync) await opts.onSync(ctx);
        },
      };
      return fn(ctx);
    },
  };

  let savedImageCb = null;
  const office = {
    context: {
      document: {
        setSelectedDataAsync: (b64, options, cb) => {
          if (opts.imageHang) {
            savedImageCb = cb;
            return;
          }
          const active = slides.find((s) => s.id === selectedSlideIds[0]) ?? slides[0];
          if (!opts.noAddedImage) {
            const picName = opts.dupImageName ? active.shapes.items[0].name : `Picture ${shapeCounter++}`;
            const pic = makeShape(picName, "", {
              type: "Image",
              left: options.imageLeft ?? 40,
              top: options.imageTop ?? 40,
              width: options.imageWidth ?? 300,
              height: options.imageHeight ?? 200,
            });
            active.shapes.items.push(pic);
          }
          cb({ status: "succeeded" });
        },
      },
    },
  };

  const pt = createPptAdapter({
    PowerPoint,
    office,
    rasterize: opts.rasterize ?? (async () => "iVBORw0KGgo="),
    imageTimeoutMs: opts.imageTimeoutMs ?? 15000,
  });
  return { pt, slides, presentation, fireLateCallback: () => savedImageCb?.({ status: "succeeded" }) };
}

// ── Bug 1: set_slide_background repeat calls & bidirectional contrast warnings

test("Bug 1: ppt.set_slide_background updates existing backdrop in-place and warns for both dark and light low-contrast text", async () => {
  const title = makeShape("Title 1", "Executive Summary", { left: 40, top: 30, width: 600, height: 60 });
  const whiteBox = makeShape("WhiteNote", "Subtle note", { left: 40, top: 120, width: 300, height: 50 });
  whiteBox.textFrame.textRange.font.color = "#FFFFFF";
  const unknownColor = makeShape("NoColor", "Theme default", { left: 40, top: 200, width: 300, height: 50 });
  unknownColor.textFrame.textRange.font.color = null;
  const fullTextBox = makeShape("FullText", "Full slide watermark", { left: 0, top: 0, width: 960, height: 540 });
  fullTextBox.fill.setSolidColor("#EEEEEE");
  const noBoxSolid = makeShape("NoBoxSolid", "", { left: undefined });
  noBoxSolid.fill.setSolidColor("#123456");
  const nullFgSolid = makeShape("NullFgSolid", "", { fill: { type: "Solid", foregroundColor: undefined } });

  const { pt, slides } = makeDeck({
    slideConfigs: [{ shapes: [title, whiteBox, unknownColor, fullTextBox, noBoxSolid, nullFgSolid] }],
  });

  // First call adds dark backdrop (does NOT reuse FullText because it has text!), warns on dark Title 1 & unknown NoColor, NOT WhiteNote
  const first = await pt.execute({ verb: "ppt.set_slide_background", args: { slide: 0, color: "#0F172A" } });
  assert.equal(first.background, "#0F172A");
  assert.equal(first.replaced_color, undefined);
  assert.match(first.contrast_warning, /Dark background #0F172A.*Title 1/);
  assert.match(first.contrast_warning, /NoColor/);
  assert.ok(!first.contrast_warning.includes("WhiteNote"));
  // Place a textless decorative shape at z-order 0 so backdrop sits at low z-order index 1 (behind text)
  slides[0].shapes.items.unshift(makeShape("LowDecor", "", { left: 0, top: 0, width: 50, height: 50 }));
  const shapeCountAfterFirst = slides[0].shapes.items.length;
  assert.notEqual(slides[0].shapes.items[0].name, first.shape);

  // Second call switches to light #F8FAFC: updates existing low-z-order backdrop in-place (no hidden duplicate!), warns on WhiteNote
  const second = await pt.execute({ verb: "ppt.set_slide_background", args: { slide: 0, color: "#F8FAFC" } });
  assert.equal(slides[0].shapes.items.length, shapeCountAfterFirst, "no duplicate backdrop stacked");
  assert.equal(second.shape, first.shape);
  assert.equal(second.replaced_color, "#0F172A");
  assert.equal(slides[0].shapes.items[0].name, first.shape, "backdrop sent back to z-order 0");
  assert.equal(slides[0].shapes.items[0].fill.foregroundColor, "#F8FAFC");
  assert.match(second.contrast_warning, /Light background #F8FAFC.*WhiteNote/);
  assert.ok(!second.contrast_warning.includes("Title 1"));

  // completeInverse restores previous colour instead of deleting the backdrop (propagating slideId)
  assert.deepEqual(
    pt.completeInverse({ verb: "ppt.set_slide_background", args: { slide: 0, color: "#F8FAFC" }, result: second }),
    { verb: "ppt.set_slide_background", args: { slide: 0, slideId: second.slideId, color: "#0F172A" } },
  );
  assert.deepEqual(
    pt.completeInverse({ verb: "ppt.set_slide_background", args: { index: 0, color: "#F8FAFC" }, result: { replaced_color: "#0F172A" } }),
    { verb: "ppt.set_slide_background", args: { slide: 0, color: "#0F172A" } },
  );
});

// ── Bug 2: add_slide bullet paragraph breaks (\r) & safe placeholder selection

test("Bug 2: ppt.add_slide uses \\r paragraph breaks and never collides title/body or writes into chrome/media placeholders", async () => {
  const { pt, slides } = makeDeck({ slides: 0 });

  // Title and Content: bullets joined with \r, embedded newlines normalised
  await pt.execute({
    verb: "ppt.add_slide",
    args: { layout: "Title and Content", title: "Growth", bullets: ["• First\r\nline", "–12% YoY", "- Third"] },
  });
  assert.equal(slides[0].shapes.items[1].textFrame.textRange.text, "First line\r–12% YoY\rThird");

  // Title Only with Date/Footer/Slide Number placeholders: bullets must go to a new TextBox, NOT Date Placeholder 2
  const rTitleOnly = await pt.execute({
    verb: "ppt.add_slide",
    args: { layout: "Title Only", title: "Headline", bullets: ["Bullet A", "Bullet B"] },
  });
  assert.equal(slides[1].shapes.items[0].textFrame.textRange.text, "Headline");
  assert.equal(slides[1].shapes.items[1].textFrame.textRange.text, "", "Date placeholder untouched");
  assert.ok(rTitleOnly.placed_as.bullets);

  // Picture with Caption: picks Text Placeholder 3 (skipping Picture Placeholder 2)
  const rPic = await pt.execute({
    verb: "ppt.add_slide",
    args: { layout: "Picture with Caption", title: "Visual", bullets: ["Caption one", "Caption two"] },
  });
  assert.equal(rPic.placed_as, undefined);
  assert.equal(slides[2].shapes.items[1].textFrame.textRange.text, "", "Picture placeholder untouched");
  assert.equal(slides[2].shapes.items[2].textFrame.textRange.text, "Caption one\rCaption two");

  // MasterLogoBlank (only an Image shape): creates both title and bullet TextBoxes without crashing on Image.textFrame
  const rLogoBlank = await pt.execute({
    verb: "ppt.add_slide",
    args: { layout: "MasterLogoBlank", title: "Clean", bullets: ["Item 1"] },
  });
  assert.ok(rLogoBlank.placed_as.title);
  assert.ok(rLogoBlank.placed_as.bullets);

  // ContentOnly (single Content Placeholder, no Title): title takes it, bullets go to new TextBox instead of overwriting title
  const rContentOnly = await pt.execute({
    verb: "ppt.add_slide",
    args: { layout: "ContentOnly", title: "Keep Me", bullets: ["Body point"] },
  });
  assert.equal(slides[4].shapes.items[0].textFrame.textRange.text, "Keep Me");
  assert.ok(rContentOnly.placed_as.bullets);
});

// ── Bug 3: Dark-theme contrast & surfaced warnings in builders

test("Bug 3: add_card_grid, add_process_flow, and add_timeline adapt to dark fills/slides and surface warnings", async () => {
  const { pt, slides } = makeDeck({
    slideConfigs: [
      { shapes: [makeShape("Title 1", "Dark Executive Slide", { left: 40, top: 30, width: 600, height: 60 })] },
      { shapes: [makeShape("Title 1", "Overlap Slide", { left: 40, top: 150, width: 600, height: 60 })] },
    ],
  });

  // Set dark backdrop on slide 0
  await pt.execute({ verb: "ppt.set_slide_background", args: { slide: 0, color: "#0F172A" } });

  // Card grid on dark blue fill: default accent and low-contrast per-item accent auto-adapt to readable white
  const cg = await pt.execute({
    verb: "ppt.add_card_grid",
    args: {
      slide: 0,
      fill: "#2563EB",
      items: [
        { title: "Revenue", body: "$14M" },
        { title: "Margin", body: "72%", accent: "#1D4ED8" },
      ],
    },
  });
  assert.equal(cg.ok, true);
  assert.equal(cg.contrast, undefined);
  const headingShapes = slides[0].shapes.items.filter((s) => s.textFrame?.textRange?.text === "Revenue" || s.textFrame?.textRange?.text === "Margin");
  assert.equal(headingShapes.length, 2);
  for (const h of headingShapes) assert.equal(h.textFrame.textRange.font.color, "#FFFFFF");

  // Process flow on dark slide: detail captions use light #E2E8F0 instead of dark #334155
  const pf = await pt.execute({
    verb: "ppt.add_process_flow",
    args: { slide: 0, top: 150, steps: [{ label: "Plan", detail: "Scope KPIs" }, { label: "Ship", detail: "Launch GA" }] },
  });
  assert.equal(pf.ok, true);
  const pfDetail = slides[0].shapes.items.find((s) => s.textFrame?.textRange?.text === "Scope KPIs");
  assert.equal(pfDetail.textFrame.textRange.font.color, "#E2E8F0");

  // Timeline on dark slide with low-contrast accent #1E293B: titles white, details light slate, dates readable white
  const tl = await pt.execute({
    verb: "ppt.add_timeline",
    args: {
      slide: 0,
      top: 280,
      accent: "#1E293B",
      milestones: [
        { date: "Q1", title: "Alpha", detail: "Internal pilot" },
        { date: "Q2", title: "GA", detail: "Full rollout" },
      ],
    },
  });
  assert.equal(tl.ok, true);
  const tlDate = slides[0].shapes.items.find((s) => s.textFrame?.textRange?.text === "Q1");
  const tlTitle = slides[0].shapes.items.find((s) => s.textFrame?.textRange?.text === "Alpha");
  const tlDetail = slides[0].shapes.items.find((s) => s.textFrame?.textRange?.text === "Internal pilot");
  assert.equal(tlDate.textFrame.textRange.font.color, "#FFFFFF");
  assert.equal(tlTitle.textFrame.textRange.font.color, "#F8FAFC");
  assert.equal(tlDetail.textFrame.textRange.font.color, "#CBD5E1");

  // Builder overlapping an existing title surfaces deduplicated `covers` warning
  const cgCover = await pt.execute({
    verb: "ppt.add_card_grid",
    args: { slide: 1, top: 130, height: 200, items: [{ title: "A", body: "1" }, { title: "B", body: "2" }] },
  });
  assert.ok(Array.isArray(cgCover.covers));
  assert.equal(cgCover.covers.filter((c) => c.name === "Title 1").length, 1);

  // Builder on out-of-bounds slide triggers slideBackdropColor catch gracefully and throws BOUNDS
  await assert.rejects(
    () => pt.execute({ verb: "ppt.add_process_flow", args: { slide: 99, steps: [{ label: "A" }, { label: "B" }] } }),
    /there is no slide 100/,
  );
});

// ── Bug 4: shapesOn fill preservation + expanded textless() + Group shapes

test("Bug 4: shapesOn preserves fills beside tables/charts, textless covers all media kinds, and Group text is readable/searchable", async () => {
  const darkBg = makeShape("Backdrop", "", { left: 0, top: 0, width: 960, height: 540 });
  darkBg.fill.setSolidColor("#0F172A");
  const trickyShape = makeShape("Tricky", "Note", { left: 600, top: 400, width: 100, height: 40 });
  let trickyFillLoads = 0;
  trickyShape.load = (p) => {
    if (String(p).includes("fill")) {
      trickyFillLoads += 1;
      throw new Error("no fill on this shape");
    }
  };
  const tbl = makeTableShape("DataTable", [["Metric", "100"]], { throwOnFillLoad: true });
  const chartShape = makeShape("NativeChart", "", { type: "Chart", left: 40, top: 150, width: 350, height: 200, textFrame: null });
  const groupShape = {
    name: "CalloutGroup",
    id: "id-group",
    type: "Group",
    left: 500,
    top: 150,
    width: 300,
    height: 120,
    load() {},
    group: {
      shapes: {
        load() {},
        items: [makeShape("Child 1", "TODO verify Q4 margin"), makeShape("Child 2", "   "), makeShape("ChildImg", "", { type: "Image", textFrame: null })],
      },
    },
  };
  const emptyGroup = {
    name: "EmptyGroup",
    id: "id-empty-group",
    type: "Group",
    left: 500,
    top: 300,
    width: 100,
    height: 50,
    load() {},
    group: { shapes: { load() {}, items: undefined } },
  };
  const brokenGroup = {
    name: "BrokenGroup",
    id: "id-broken-group",
    type: "Group",
    left: 500,
    top: 360,
    width: 100,
    height: 50,
    load() {},
    group: {
      shapes: {
        load() {
          throw new Error("group API failed");
        },
      },
    },
  };
  const plainGroup = { name: "NoApiGroup", id: "id-noapi", type: "Group", left: 0, top: 0, width: 10, height: 10, load() {} };

  const { pt } = makeDeck({
    slideConfigs: [{ shapes: [darkBg, tbl, chartShape, groupShape, emptyGroup, brokenGroup, plainGroup, trickyShape] }],
  });

  // read_slide_geometry still sees Backdrop's #0F172A fill even with Table + Chart + Group + Tricky shape!
  const geo = await pt.execute({ verb: "ppt.read_slide_geometry", args: { slide: 0 } });
  assert.equal(geo.shapes.find((s) => s.name === "Backdrop").fill, "#0F172A");
  assert.ok(trickyFillLoads >= 2, "per-shape fill fallback ran cleanly");

  // read_slide extracts text from Group shapes
  const read = await pt.execute({ verb: "ppt.read_slide", args: { index: 0 } });
  const gRead = read.shapes.find((s) => s.name === "CalloutGroup");
  assert.equal(gRead.kind, "group");
  assert.match(gRead.text, /TODO verify Q4 margin/);
  assert.equal(read.shapes.find((s) => s.name === "EmptyGroup").text, "");

  // find_text finds matches inside Group shapes and respects max cap
  const found = await pt.execute({ verb: "ppt.find_text", args: { query: "Q4 margin" } });
  assert.equal(found.hits.length, 1);
  assert.equal(found.hits[0].shape, "CalloutGroup");
  assert.equal(found.hits[0].child, "Child 1");

  const foundCap = await pt.execute({ verb: "ppt.find_text", args: { query: "TODO", max: 1 } });
  assert.equal(foundCap.hits.length, 1);

  // coverReport detects covering a native Chart shape as [chart]
  const overChart = await pt.execute({
    verb: "ppt.add_shape",
    args: { slide: 0, shape: "rectangle", left: 40, top: 150, width: 350, height: 200, fill: "#FFFFFF" },
  });
  assert.ok(overChart.covers.some((c) => c.name === "NativeChart" && c.text === "[chart]"));

  // deck_audit inspects Group text for placeholders (TODO) and visual media (Chart) for overlaps
  const audit = await pt.execute({ verb: "ppt.deck_audit", args: {} });
  assert.ok(audit.placeholders.some((p) => p.shape === "CalloutGroup"));
  assert.ok(audit.overlaps.some((o) => o.shapes.includes("NativeChart")));
});

// ── Bug 5: Dynamic pageSetup dimensions & builder/chart geometry bounds

test("Bug 5: dynamic 4:3 pageSetup dimensions, responsive callout metric sizing, process flow height clamp, and chart bounds", async () => {
  const { pt, slides } = makeDeck({
    pageSetup: { slideWidth: 720, slideHeight: 540, load() {} },
    slideConfigs: [{ shapes: [makeShape("Title 1", "4:3 Deck", { left: 30, top: 20, width: 660, height: 50 })] }],
  });

  // read_slide_geometry reports actual 720×540 canvas
  const geo = await pt.execute({ verb: "ppt.read_slide_geometry", args: { slide: 0 } });
  assert.deepEqual(geo.canvas, { width: 720, height: 540 });
  assert.equal(geo.suggested_content_box.width, 624);

  // move_shape refuses x >= 720 on a 4:3 slide
  await assert.rejects(
    () => pt.execute({ verb: "ppt.move_shape", args: { slide: 0, shape: "Title 1", left: 720 } }),
    /720 by 540/,
  );

  // add_callout_card rejects overflowing 720px right edge, and scales long metric down on narrow card
  await assert.rejects(
    () => pt.execute({ verb: "ppt.add_callout_card", args: { slide: 0, metric: "$1M", label: "ARR", left: 600, top: 100, width: 200 } }),
    /720×540/,
  );
  const narrowCard = await pt.execute({
    verb: "ppt.add_callout_card",
    args: { slide: 0, metric: "$1,240,000", label: "Revenue", left: 40, top: 100, width: 140, height: 100 },
  });
  const metricShape = slides[0].shapes.items.find((s) => s.textFrame?.textRange?.text === "$1,240,000");
  assert.ok(metricShape.textFrame.textRange.font.size < 28, "metric font size scaled down to fit narrow card");
  assert.ok(narrowCard.ok);

  // add_process_flow at top=360 clamps detail box bottom inside 540pt slide & chevron uses wider inset
  await pt.execute({
    verb: "ppt.add_process_flow",
    args: { slide: 0, top: 360, steps: [{ label: "Discovery", detail: "Deep dive" }, { label: "Execution", detail: "Deliver" }] },
  });
  const detailBox = slides[0].shapes.items.find((s) => s.textFrame?.textRange?.text === "Deep dive");
  assert.ok(detailBox.top + detailBox.height <= 540, `detail box bottom ${detailBox.top + detailBox.height} fits in 540`);

  // add_chart clamps default left on 4:3 slide & rejects explicit out-of-bounds placement
  const ch = await pt.execute({
    verb: "ppt.add_chart",
    args: { slide: 0, chart_type: "column", categories: ["Q1", "Q2"], series: [{ values: [10, 20] }], width: 700, height: 300 },
  });
  assert.equal(ch.slide, 0);
  const pic = slides[0].shapes.items.find((s) => s.name === ch.shape);
  assert.ok(pic.left + pic.width <= 720);
  await assert.rejects(
    () => pt.execute({ verb: "ppt.add_chart", args: { slide: 0, chart_type: "column", categories: ["Q1"], series: [{ values: [1] }], left: 600, width: 200, height: 150 } }),
    /must fit inside/,
  );

  // Throwing pageSetup safely falls back to SLIDE (960×540)
  const badSetup = makeDeck({
    pageSetup: {
      load() {
        throw new Error("pageSetup unsupported");
      },
    },
  });
  const fallbackGeo = await badSetup.pt.execute({ verb: "ppt.read_slide_geometry", args: { slide: 0 } });
  assert.deepEqual(fallbackGeo.canvas, { width: 960, height: 540 });
});

// ── Bug 6: fitTextInside async sync isolation + bold:"false" + align normalization

test("Bug 6: fitTextInside absorbs async ctx.sync() errors, bold:'false' is false, and align normalises case/British spelling", async () => {
  let syncNum = 0;
  const { pt, slides } = makeDeck({
    onSync: () => {
      syncNum += 1;
      // Fail async syncs triggered by fitTextInside (syncs after shape creation)
      if (syncNum === 4 || syncNum === 5) throw new Error("AutoSize not supported asynchronously");
    },
  });

  // add_text_box still succeeds despite async fitTextInside sync rejections; bold:"false" -> false; align:"centre" -> "Center"
  const box = await pt.execute({
    verb: "ppt.add_text_box",
    args: { slide: 0, text: "Centered text", bold: "false", align: "centre", left: 40, top: 350, width: 300, height: 60 },
  });
  const boxShape = slides[0].shapes.items.find((s) => s.name === box.shape);
  assert.equal(boxShape.textFrame.textRange.font.bold, false);
  assert.equal(boxShape.textFrame.textRange.paragraphFormat.horizontalAlignment, "Center");

  // format_shape and add_shape normalise lowercase align and refuse invalid align
  const d2 = makeDeck();
  await d2.pt.execute({ verb: "ppt.format_shape", args: { slide: 0, shape: "Title 1", align: "right" } });
  assert.equal(d2.slides[0].shapes.items[0].textFrame.textRange.paragraphFormat.horizontalAlignment, "Right");
  await assert.rejects(
    () => d2.pt.execute({ verb: "ppt.add_shape", args: { slide: 0, shape: "rectangle", text: "Hi", align: "diagonal", left: 40, top: 40 } }),
    /align must be Left, Center, Right, or Justify/,
  );

  // format_table_cell parses stringified bold "false" / "true"
  const tbl = makeTableShape("T1", [["A"]]);
  const dTbl = makeDeck({ slideConfigs: [{ shapes: [tbl] }] });
  await dTbl.pt.execute({ verb: "ppt.format_table_cell", args: { slide: 0, shape: "T1", row: 0, col: 0, bold: "true" } });
  assert.equal(tbl._grid[0][0].font.bold, true);
  await dTbl.pt.execute({ verb: "ppt.format_table_cell", args: { slide: 0, shape: "T1", row: 0, col: 0, bold: "false" } });
  assert.equal(tbl._grid[0][0].font.bold, false);
});

// ── Bug 7: replace_text_everywhere 1.8 table fallback, match_case, and lossless Undo

test("Bug 7: ppt.replace_text_everywhere handles PowerPointApi 1.8 tables, case-insensitive match_case, and lossless collision/deletion Undo", async () => {
  const tbl18 = makeTableShape("LegacyTable", [["2025 vs 2026", "ACME $100"], ["keep", "acme"]], { noGetCell: true });
  const tbl19 = makeTableShape("ModernTable", [["2025", "NullCell"]], { nullCell: (r, c) => r === 0 && c === 1 });
  const tblNoApi = makeTableShape("NoApiTable", [["2025"]], { noGetTable: true });
  const tblNullVals = makeTableShape("EmptyLegacy", [], { noGetCell: true, values: null });
  const { pt, slides } = makeDeck({
    slideConfigs: [
      {
        shapes: [
          makeShape("Title 1", "2025 vs 2026 Roadmap"),
          makeShape("Sub", "ACME $100 (draft)"),
          tbl18,
          tbl19,
          tblNoApi,
          tblNullVals,
        ],
      },
    ],
  });

  // Collision replace: "2025" -> "2026" turns "2025 vs 2026" into "2026 vs 2026"
  const rep = await pt.execute({ verb: "ppt.replace_text_everywhere", args: { query: "2025", replace: "2026" } });
  assert.equal(rep.changed, 3);
  assert.equal(slides[0].shapes.items[0].textFrame.textRange.text, "2026 vs 2026 Roadmap");
  assert.equal(tbl18._table.values[0][0], "2026 vs 2026");

  // Lossless Undo restores exact original "2025 vs 2026" (NOT corrupted "2025 vs 2025"!)
  const undo = pt.completeInverse({ verb: "ppt.replace_text_everywhere", result: rep });
  await pt.execute(undo);
  assert.equal(slides[0].shapes.items[0].textFrame.textRange.text, "2025 vs 2026 Roadmap");
  assert.equal(tbl18._table.values[0][0], "2025 vs 2026");
  assert.equal(tbl19._grid[0][0].text, "2025");

  // Case-insensitive deletion with regex metacharacters and $& in replacement, then lossless Undo
  const ciDel = await pt.execute({
    verb: "ppt.replace_text_everywhere",
    args: { query: "acme $100", replace: "", match_case: false },
  });
  assert.equal(ciDel.changed, 2);
  assert.equal(slides[0].shapes.items[1].textFrame.textRange.text, " (draft)");
  const undoDel = pt.completeInverse({ verb: "ppt.replace_text_everywhere", result: ciDel });
  await pt.execute(undoDel);
  assert.equal(slides[0].shapes.items[1].textFrame.textRange.text, "ACME $100 (draft)");

  // _restore gracefully ignores vanished slides, shapes, non-table, empty legacy tables, and null cells
  const safeRestore = await pt.execute({
    verb: "ppt.replace_text_everywhere",
    args: {
      _restore: [
        { slide: 99, shape: "Title 1", text: "x" },
        { slide: 0, shape: "Missing", text: "x" },
        { slide: 0, shape: "NoApiTable", row: 0, col: 0, text: "x" },
        { slide: 0, shape: "ModernTable", row: 0, col: 1, text: "x" },
        { slide: 0, shape: "EmptyLegacy", row: 0, col: 0, text: "x" },
        { slide: 0, shape: "LegacyTable", row: 9, col: 0, text: "x" },
      ],
    },
  });
  assert.equal(safeRestore.changed, 0);
  assert.equal(safeRestore.restored, true);
});

// ── Bug 8: targetIndex across all verbs, NaN guard, move_slide clamped Undo, duplicate_slide

test("Bug 8: all verbs honour targetIndex (slide/index), guard NaN, clamp move_slide Undo, and handle duplicate_slide/line edge cases", async () => {
  const { pt, slides } = makeDeck({ slides: 3, rawExport: true });

  // Verbs that previously bypassed targetIndex now accept alternate key (`index` vs `slide`)
  const st = await pt.execute({ verb: "ppt.set_shape_text", args: { index: 0, shape: "Title 1", text: "Updated" } });
  assert.equal(st.slide, 0);
  assert.equal(st.anchor, "ppt:0/Title 1");
  await pt.execute({ verb: "ppt.set_shape_bullets", args: { index: 0, shape: "Content Placeholder 2", items: ["A"] } });
  await pt.execute({ verb: "ppt.format_shape", args: { index: 0, shape: "Title 1", bold: true } });
  const tb = await pt.execute({ verb: "ppt.add_text_box", args: { index: 0, text: "Via index", left: 40, top: 380 } });
  assert.equal(tb.slide, 0);
  const sh = await pt.execute({ verb: "ppt.add_shape", args: { index: 0, shape: "rectangle", left: 400, top: 380, width: 100, height: 50 } });
  assert.equal(sh.slide, 0);
  await pt.execute({ verb: "ppt.arrange_shape", args: { index: 0, shape: sh.shape, order: "back" } });
  const mv = await pt.execute({ verb: "ppt.move_shape", args: { index: 0, shape: sh.shape, left: 420 } });
  assert.equal(mv.anchor, `ppt:0/${sh.shape}`);
  await pt.execute({ verb: "ppt.delete_shape", args: { index: 0, shape: sh.shape } });
  const ch = await pt.execute({ verb: "ppt.add_chart", args: { index: 0, chart_type: "column", categories: ["A"], series: [{ values: [1] }] } });
  assert.equal(ch.slide, 0);

  // duplicate_slide accepts `slide`, handles raw string export, and tracks new slide ID
  const dup = await pt.execute({ verb: "ppt.duplicate_slide", args: { slide: 0 } });
  assert.equal(dup.from, 0);
  assert.equal(dup.index, 1);
  assert.equal(dup.slideId, "copy-3");

  // duplicate_slide falls back to from + 1 if inserted slide reuses an ID
  const dupReuse = makeDeck({ slides: 2, reuseDuplicateId: true });
  const dReuse = await dupReuse.pt.execute({ verb: "ppt.duplicate_slide", args: { slide: 0 } });
  assert.equal(dReuse.from, 0);
  assert.equal(dReuse.index, 1);

  // NaN / float / non-numeric slide index rejected with CODES.INVALID (never "there is no slide 1")
  await assert.rejects(() => pt.execute({ verb: "ppt.read_slide", args: { index: NaN } }), /non-negative integer slide index/);
  await assert.rejects(() => pt.execute({ verb: "ppt.read_slide", args: { slide: 1.5 } }), /non-negative integer slide index/);
  await assert.rejects(() => pt.execute({ verb: "ppt.move_slide", args: { from: NaN, to: 0 } }), /non-negative integer slide index/);

  // move_slide clamps out-of-range `to` and completeInverse uses the actual clamped index
  const moved = await pt.execute({ verb: "ppt.move_slide", args: { from: 0, to: 99 } });
  assert.deepEqual(moved, { from: 0, to: slides.length - 1 });
  assert.deepEqual(pt.completeInverse({ verb: "ppt.move_slide", result: moved }), {
    verb: "ppt.move_slide",
    args: { from: slides.length - 1, to: 0 },
  });
  assert.equal(pt.completeInverse({ verb: "ppt.move_slide", result: {} }), null);

  // add_shape line with send_to_back when setZOrder is unavailable deletes line and throws UNSUPPORTED
  const noZ = makeDeck({ noSetZOrder: true });
  await assert.rejects(
    () => noZ.pt.execute({ verb: "ppt.add_shape", args: { slide: 0, shape: "line", left: 40, top: 40, width: 100, send_to_back: true } }),
    /cannot send a shape behind others/,
  );
});

// ── Bug 9: set_shape_bullets native bullets, en-dash numbers, CRLF offsets, indent reset

test("Bug 9: ppt.set_shape_bullets preserves en-dash negative numbers, enables bulletFormat, normalises CRLF offsets, and resets level 0", async () => {
  const { pt, slides } = makeDeck();
  const shape = slides[0].shapes.items[1];

  // Non-array items rejected cleanly
  await assert.rejects(
    () => pt.execute({ verb: "ppt.set_shape_bullets", args: { slide: 0, shape: "Content Placeholder 2", items: "not-array" } }),
    /items must be an array/,
  );

  // En-dash negative metric preserved, en-dash/em-dash bullets stripped, CRLF normalised, bulletFormat enabled
  const res = await pt.execute({
    verb: "ppt.set_shape_bullets",
    args: {
      slide: 0,
      shape: "Content Placeholder 2",
      items: ["–12% YoY churn", "– Bullet with space\r\ncontinued", "— Em-dash bullet"],
      levels: [0, 1, 2],
    },
  });
  assert.equal(res.indented, 2);
  assert.equal(shape.textFrame.textRange.text, "–12% YoY churn\rBullet with space continued\rEm-dash bullet");
  assert.equal(shape.textFrame.textRange.paragraphFormat.bulletFormat.visible, true);
  // Verify exact substring offsets (not shifted by CRLF!)
  assert.deepEqual(
    shape._substrings.map((s) => [s.start, s.len, s.paragraphFormat.indentLevel]),
    [
      [0, 14, 0],
      [15, 27, 1],
      [43, 14, 2],
    ],
  );

  // Explicit levels: [0, 0] resets stale indents back to 0
  shape._substrings.length = 0;
  const flat = await pt.execute({
    verb: "ppt.set_shape_bullets",
    args: { slide: 0, shape: "Content Placeholder 2", items: ["One", "Two"], levels: [0, 0] },
  });
  assert.equal(flat.indented, 0);
  assert.deepEqual(
    shape._substrings.map((s) => s.paragraphFormat.indentLevel),
    [0, 0],
  );
});

// ── Bug 10: add_image/add_chart shape name & timeout + chart.js clipping & contrast

test("Bug 10: ppt.add_image/add_chart return shape name & time out cleanly; chart.js fixes bar clipping, negative column collision, pie & dark contrast", async (t) => {
  // add_image and add_chart return shape name (including duplicate-name fallback)
  const dOk = makeDeck();
  const img = await dOk.pt.execute({ verb: "ppt.add_image", args: { slide: 0, base64: "QUFB" } });
  assert.equal(img.shape, "Picture 1");
  const ch = await dOk.pt.execute({ verb: "ppt.add_chart", args: { slide: 0, chart_type: "column", categories: ["A"], series: [{ values: [1] }] } });
  assert.equal(ch.shape, "Picture 2");

  const dDupName = makeDeck({ dupImageName: true });
  const imgDup = await dDupName.pt.execute({ verb: "ppt.add_image", args: { slide: 0, base64: "QUFB" } });
  assert.equal(imgDup.shape, "Title 1");

  const dNoShape = makeDeck({ noAddedImage: true });
  const chNoShape = await dNoShape.pt.execute({ verb: "ppt.add_chart", args: { slide: 0, chart_type: "column", categories: ["A"], series: [{ values: [1] }] } });
  assert.equal(chNoShape.shape, undefined);

  // setSelectedDataAsync hang times out instead of deadlocking withLock, and ignores late callback
  const dHang = makeDeck({ imageHang: true, imageTimeoutMs: 15 });
  await assert.rejects(
    () => dHang.pt.execute({ verb: "ppt.add_image", args: { slide: 0, base64: "QUFB" } }),
    (err) => err.code === CODES.UNSUPPORTED && /timed out/.test(err.message),
  );
  dHang.fireLateCallback();

  // chart.js: light pie slice (#D6A82F / #FACC15) gets dark #1F2933 label, pure black #000000 gets #FFFFFF, non-hex defaults #FFFFFF
  const pieSvg = chartSvg(
    chartSpec({ chart_type: "pie", categories: ["Light", "Dark", "Raw"], series: [{ values: [40, 40, 20] }] }),
    { palette: ["#FACC15", "#000000", "not-a-hex"] },
  );
  assert.match(pieSvg, /fill="#1F2933">40%</);
  assert.match(pieSvg, /fill="#FFFFFF">40%</);
  assert.match(pieSvg, /fill="#FFFFFF">20%</);

  // chart.js: dark paper uses dark-mode gridlines (#334155 / #64748B), not glaring #E3E8EE
  const darkSvg = chartSvg(
    chartSpec({ chart_type: "column", categories: ["Q1", "Q2"], series: [{ values: [10, 25] }] }),
    { paper: "#0F172A", ink: "#F8FAFC" },
  );
  assert.ok(darkSvg.includes('stroke="#334155"'));
  assert.ok(!darkSvg.includes('stroke="#E3E8EE"'));

  // chart.js: horizontal bar reserves right padding so max data label fits inside width (both single & multi-series)
  const barSvg = chartSvg(
    chartSpec({ chart_type: "bar", categories: ["Q1", "Q2"], series: [{ values: [100, 1500000] }] }),
    { width: 400, height: 200 },
  );
  const labelMatch = barSvg.match(/<text x="([0-9.]+)"[^>]*>1\.5M<\/text>/);
  assert.ok(labelMatch && Number(labelMatch[1]) <= 370, `1.5M label at x=${labelMatch?.[1]} stays inside 400px canvas`);

  const multiBarSvg = chartSvg(
    chartSpec({ chart_type: "bar", categories: ["Q1", "Q2"], series: [{ name: "A", values: [10, 20] }, { name: "B", values: [15, 25] }] }),
    { width: 400, height: 200 },
  );
  assert.match(multiBarSvg, /<svg/);

  // chart.js: negative column chart places category labels below negative data labels (no collision)
  const negColSvg = chartSvg(
    chartSpec({ chart_type: "column", categories: ["Loss", "Gain"], series: [{ values: [-20, 40] }] }),
    { width: 400, height: 240 },
  );
  const dataY = Number(negColSvg.match(/y="([0-9.]+)"[^>]*>-20<\/text>/)[1]);
  const catY = Number(negColSvg.match(/y="([0-9.]+)"[^>]*>Loss<\/text>/)[1]);
  assert.ok(catY - dataY >= 12, `category label y=${catY} clears negative data label y=${dataY}`);

  // Canvas rasterize covers dark paper & light pie slice ink too
  const { installBrowser } = await import("../support/fake-dom.mjs");
  const { document } = installBrowser();
  globalThis.document = document;
  t.after(() => {
    delete globalThis.document;
  });
  assert.ok((await rasterize(chartSpec({ chart_type: "pie", categories: ["A", "B"], series: [{ values: [50, 50] }] }), { palette: ["#FACC15", "#2F6FDE"] })).length > 0);
  assert.ok((await rasterize(chartSpec({ chart_type: "column", categories: ["A", "B"], series: [{ values: [-10, 20] }] }), { paper: "#0F172A", ink: "#FFFFFF" })).length > 0);
});
