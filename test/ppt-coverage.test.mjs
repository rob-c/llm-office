// Full branch, line, and function coverage for src/hosts/powerpoint/index.js.

import assert from "node:assert/strict";
import test from "node:test";
import { CODES } from "../src/core/errors.js";
import { createPptAdapter, readableOn, DECK } from "../src/hosts/powerpoint/index.js";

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
    },
    select() {
      shape._selected = true;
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
        paragraphFormat: { horizontalAlignment: "Left", indentLevel: 0 },
        getSubstring(start, len) {
          const sub = { start, len, paragraphFormat: { indentLevel: 0 } };
          shape._substrings.push(sub);
          return sub;
        },
      },
    },
    _substrings: [],
    fill: {
      type: "Solid",
      foregroundColor: "#FFFFFF",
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
    Array.isArray(r)
      ? r.map((v) => ({
          isNullObject: false,
          text: v,
          load() {},
          fill: opts.noCellFill ? undefined : { setSolidColor(c) { this.color = c; } },
          font: opts.noCellFont ? undefined : { color: "#000000", bold: false, size: 12 },
        }))
      : [],
  );
  const table = {
    values: opts.values !== undefined ? opts.values : rows,
    rowCount: opts.rowCount !== undefined ? opts.rowCount : rows.length,
    columnCount: opts.columnCount !== undefined ? opts.columnCount : (Array.isArray(rows[0]) ? rows[0].length : 0),
    load(props) {
      if (opts.onTableLoad) opts.onTableLoad(props);
    },
    getCellOrNullObject: opts.noGetCell
      ? undefined
      : (r, c) => {
          if (opts.nullCell && opts.nullCell(r, c)) {
            return { isNullObject: true, load() {} };
          }
          return grid[r]?.[c] ?? { isNullObject: true, load() {} };
        },
  };
  const shape = {
    name,
    id: `id-${name}`,
    type: "Table",
    left: 40,
    top: 150,
    width: 400,
    height: 150,
    load() {},
    delete() {},
    setZOrder() {},
    fill: { type: "NoFill", foregroundColor: null },
    getTable: opts.noGetTable ? undefined : () => table,
    _table: table,
    _grid: grid,
  };
  return shape;
}

function makeDeck(opts = {}) {
  const layoutNames = opts.layouts ?? ["Title Slide", "Title and Content", "Blank"];
  const layouts = layoutNames.map((name, i) => ({ id: `layout-${i}`, name, load() {} }));
  const themeColors = opts.themeColors ?? {
    Dark1: "#000000",
    Light1: "#FFFFFF",
    Dark2: "#1F2937",
    Light2: "#F3F4F6",
    Accent1: "#2563EB",
    Accent2: "#059669",
    Accent3: "#D97706",
    Accent4: "#7C3AED",
    Accent5: "#DC2626",
    Accent6: "#0891B2",
    Hyperlink: "#1D4ED8",
    FollowedHyperlink: "#6D28D9",
  };
  const master = {
    id: "master-0",
    name: opts.masterName === undefined ? "Office Theme" : opts.masterName,
    load() {},
    layouts: { items: layouts, load() {} },
    themeColorScheme: opts.noThemeScheme
      ? null
      : {
          getThemeColor(name) {
            if (opts.throwThemeColor) throw new Error("not supported");
            return { value: themeColors[name] ?? null };
          },
        },
  };

  let shapeCounter = 1;
  const makeSlide = (idx, slideCfg = {}) => {
    const shapes = slideCfg.shapes ?? [
      makeShape("Title 1", `Slide ${idx + 1}`, { left: 40, top: 30, width: 880, height: 60, fill: { type: "NoFill", foregroundColor: null, setSolidColor(c) { this.type = "Solid"; this.foregroundColor = c; }, clear() { this.type = "NoFill"; } } }),
      makeShape("Content Placeholder 2", `Body ${idx + 1}`, { left: 40, top: 120, width: 880, height: 200, fill: { type: "NoFill", foregroundColor: null, setSolidColor(c) { this.type = "Solid"; this.foregroundColor = c; }, clear() { this.type = "NoFill"; } } }),
    ];
    for (const s of shapes) s._slideShapes = shapes;
    const slide = {
      id: slideCfg.id ?? `slide-${idx}`,
      layout: { name: slideCfg.layoutName ?? "Title and Content", load() {} },
      load() {},
      delete() {
        const at = slides.indexOf(slide);
        if (at >= 0) slides.splice(at, 1);
      },
      applyLayout: opts.noApplyLayout
        ? undefined
        : (layout) => {
            slide.layout = { name: layout.name, load() {} };
          },
      moveTo: opts.noMoveTo
        ? undefined
        : (to) => {
            const at = slides.indexOf(slide);
            if (at >= 0) {
              slides.splice(at, 1);
              slides.splice(to, 0, slide);
            }
          },
      exportAsBase64: opts.noExport
        ? undefined
        : () => ({ value: `EXPORT-${slide.id}` }),
      getImageAsBase64: opts.noCapture
        ? undefined
        : () => (opts.rawCapture ? "RAW_PNG_BASE64" : { value: "OBJ_PNG_BASE64" }),
      setSelectedShapes: opts.noSetSelectedShapes
        ? undefined
        : (ids) => {
            slide._selectedShapeIds = ids;
          },
      notesSlide:
        slideCfg.notesSlide !== undefined
          ? slideCfg.notesSlide
          : opts.withNotes
            ? {
                body: { text: slideCfg.notes ?? "" },
                load() {},
              }
            : undefined,
      shapes:
        slideCfg.shapesObj !== undefined
          ? slideCfg.shapesObj
          : {
              items: shapes,
              load(props) {
                if (slideCfg.onShapesLoad) slideCfg.onShapesLoad(props);
              },
              addTextBox(text, box = {}) {
                const s = makeShape(`TextBox ${shapeCounter++}`, text, {
                  left: box.left ?? 40,
                  top: box.top ?? 40,
                  width: box.width ?? 400,
                  height: box.height ?? 80,
                  fill: {
                    type: "NoFill",
                    foregroundColor: null,
                    setSolidColor(c) {
                      this.type = "Solid";
                      this.foregroundColor = c;
                    },
                    clear() {
                      this.type = "NoFill";
                      this.foregroundColor = null;
                    },
                  },
                });
                s._slideShapes = shapes;
                if (opts.onNewShape) opts.onNewShape(s);
                shapes.push(s);
                return s;
              },
              addGeometricShape: opts.noAddShape
                ? undefined
                : (type, box = {}) => {
                    const s = makeShape(`Shape ${shapeCounter++}`, "", {
                      type: "GeometricShape",
                      left: box.left ?? 40,
                      top: box.top ?? 120,
                      width: box.width ?? 160,
                      height: box.height ?? 80,
                      fill: {
                        type: "NoFill",
                        foregroundColor: null,
                        setSolidColor(c) {
                          this.type = "Solid";
                          this.foregroundColor = c;
                        },
                        clear() {
                          this.type = "NoFill";
                          this.foregroundColor = null;
                        },
                      },
                    });
                    s._slideShapes = shapes;
                    if (opts.noSetZOrder) s.setZOrder = undefined;
                    if (opts.onNewShape) opts.onNewShape(s);
                    shapes.push(s);
                    return s;
                  },
              addLine: opts.noAddLine
                ? undefined
                : (_type, box = {}) => {
                    const s = makeShape(`Line ${shapeCounter++}`, "", {
                      type: "Line",
                      left: box.left ?? 40,
                      top: box.top ?? 120,
                      width: box.width ?? 160,
                      height: box.height ?? 0,
                    });
                    s._slideShapes = shapes;
                    shapes.push(s);
                    return s;
                  },
              addTable: opts.noAddTable
                ? undefined
                : (rows, cols, tableOpts = {}) => {
                    const vals = tableOpts.values ?? Array.from({ length: rows }, () => Array.from({ length: cols }, () => ""));
                    const s = makeTableShape(`Table ${shapeCounter++}`, vals);
                    s.left = tableOpts.left ?? 40;
                    s.top = tableOpts.top ?? 120;
                    s.width = tableOpts.width ?? 400;
                    s.height = tableOpts.height ?? 120;
                    s._tableOptions = tableOpts;
                    s._slideShapes = shapes;
                    shapes.push(s);
                    return s;
                  },
            },
    };
    return slide;
  };

  const count = opts.slideConfigs ? opts.slideConfigs.length : (opts.slides ?? 2);
  const slides = Array.from({ length: count }, (_, i) => makeSlide(i, opts.slideConfigs?.[i] ?? {}));
  let selectedSlideIds = opts.selectedSlideIds ?? (slides[0] ? [slides[0].id] : []);
  let selectedShapes = opts.selectedShapes ?? [];

  const presentation = {
    slides: {
      items: slides,
      load() {},
      add({ layoutId } = {}) {
        const lay = layouts.find((l) => l.id === layoutId) ?? layouts[0];
        const newShapes =
          lay.name === "Blank"
            ? []
            : lay.name === "LogoFirst"
              ? [makeShape("Logo 1", ""), makeShape("Title 1", "")]
              : undefined;
        slides.push(makeSlide(slides.length, { layoutName: lay.name, shapes: newShapes }));
      },
    },
    slideMasters: {
      getItemAt(i) {
        if (opts.throwMaster) throw new Error("master unavailable");
        return i === 0 ? master : null;
      },
    },
    insertSlidesFromBase64(_b64, { targetSlideId } = {}) {
      const idx = slides.findIndex((s) => s.id === targetSlideId);
      const copy = makeSlide(slides.length, { id: `copy-${slides.length}` });
      slides.splice(idx + 1, 0, copy);
    },
    setSelectedSlides: opts.noSetSelectedSlides
      ? undefined
      : (ids) => {
          selectedSlideIds = ids;
        },
    getSelectedSlides: opts.noGetSelectedSlides
      ? undefined
      : () => ({
          items: selectedSlideIds.map((id) => ({ id })),
          load() {},
        }),
    getSelectedShapes: opts.noGetSelectedShapes
      ? undefined
      : () => {
          if (opts.throwSelectedShapes) throw new Error("no shape selection");
          return {
            items: selectedShapes,
            load() {},
          };
        },
  };

  const PowerPoint = {
    run: async (fn) => {
      if (opts.throwRun) throw new Error("host busy");
      const ctx = {
        presentation,
        sync: async () => {
          if (opts.onSync) await opts.onSync(ctx);
        },
      };
      return fn(ctx);
    },
    ...(opts.SlideClass ? { Slide: opts.SlideClass } : {}),
  };

  const office = opts.noOffice
    ? null
    : {
        context: {
          document: {
            setSelectedDataAsync: opts.noSetSelectedData
              ? undefined
              : (b64, options, cb) => {
                  const active = slides.find((s) => s.id === selectedSlideIds[0]) ?? slides[0];
                  if (opts.imageFail) {
                    cb(opts.imageFail === "bare" ? { status: "failed" } : { status: "failed", error: { message: "corrupt png" } });
                    return;
                  }
                  if (!opts.imageNoShape && active?.shapes?.items) {
                    const pic = makeShape(`Picture ${shapeCounter++}`, "", {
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
    documentUrl: opts.documentUrl ?? null,
    rasterize: opts.rasterize ?? null,
  });
  return { pt, PowerPoint, office, presentation, slides, master };
}

// ────────────────────────────────────────── constructor & pure helpers

test("createPptAdapter rejects missing PowerPoint and detects Slide.prototype.notesSlide", async () => {
  assert.throws(() => createPptAdapter(), /PowerPoint global is missing/);
  assert.throws(() => createPptAdapter({ PowerPoint: null }), /PowerPoint global is missing/);

  class SlideWithoutNotes {}
  class SlideWithNotes {
    get notesSlide() {
      return null;
    }
  }
  const { pt: noNotes } = makeDeck({ SlideClass: SlideWithoutNotes });
  const capsNo = await noNotes.capabilities();
  assert.ok(capsNo.unavailable["ppt.read_notes"]);
  assert.ok(capsNo.unavailable["ppt.set_notes"]);

  const { pt: withNotes } = makeDeck({ SlideClass: SlideWithNotes });
  const capsYes = await withNotes.capabilities();
  assert.equal(capsYes.unavailable["ppt.read_notes"], undefined);

  assert.equal(readableOn(null), null);
  assert.equal(readableOn(undefined), null);
  assert.equal(readableOn("not-hex"), null);
  assert.equal(readableOn("#000000"), "#FFFFFF");
  assert.equal(readableOn("#FFFFFF"), "#1F1F1F");
});

// ────────────────────────────────────────── outlineOf, snapshot, stats, capabilities

test("outlineOf handles missing shapes, unnamed shapes, throwing textFrame, and batch sync fallback", async () => {
  let syncCalls = 0;
  let perShapeLoadCount = 0;
  const throwingTextShape = makeShape("Title 1", "Ignored");
  Object.defineProperty(throwingTextShape, "textFrame", {
    get() {
      throw new Error("no text frame");
    },
  });
  const okFallbackShape = makeShape("Body Only", "Fallback Title");
  okFallbackShape.load = () => {
    perShapeLoadCount += 1;
  };
  const failFallbackShape = makeShape("Unnamed", "Bad", { name: undefined });
  failFallbackShape.load = (p) => {
    if (p === "textFrame/textRange/text" && syncCalls >= 3) throw new Error("cannot load");
  };
  const nullTextFrameShape = makeShape("Title 2", "", { textFrame: null });

  const { pt } = makeDeck({
    slideConfigs: [
      { shapesObj: { load() {}, items: undefined } },
      { shapes: [] },
      { shapes: [throwingTextShape] },
      { shapes: [okFallbackShape] },
      { shapes: [failFallbackShape] },
      { shapes: [nullTextFrameShape] },
    ],
    onSync: () => {
      syncCalls += 1;
      // Call 1: slides.load, Call 2: shapes.load, Call 3: batch title text load -> fail to trigger fallback!
      if (syncCalls === 3) throw new Error("batch textFrame failed");
    },
  });

  const snap = await pt.execute({ verb: "ppt.snapshot", args: {} });
  assert.equal(snap.count, 6);
  assert.equal(snap.outline[0].title, "(untitled)");
  assert.equal(snap.outline[0].shapes, 0);
  assert.equal(snap.outline[1].title, "(untitled)");
  assert.equal(snap.outline[2].title, "(untitled)");
  assert.equal(snap.outline[3].title, "Fallback Title");
  assert.equal(snap.outline[5].title, "(untitled)");
  assert.ok(perShapeLoadCount >= 1);
});

test("outlineOf skips textless shapes, survives batch shapes.load failure, falls back to name-only, and tolerates throwing shapes.items", async () => {
  // Slide 0: background Image at shapes[0] + real Title TextBox at shapes[1] -> Image skipped, Title read
  const bgImage = makeShape("Picture 1", "should not read", { type: "Image" });
  Object.defineProperty(bgImage, "textFrame", {
    get() {
      throw new Error("Image has no textFrame");
    },
  });
  const realTitle = makeShape("Subtitle Box", "Cover Headline");

  // Slide 1: only textless shapes -> skips textFrame batch cleanly
  const onlyLine = makeShape("Connector 1", "", { type: "Line" });

  // Slide 2: fails items/name,items/type on load, succeeds on items/name fallback
  const legacySlideShapes = {
    items: [makeShape("Title 1", "Legacy Slide")],
    load(props) {
      if (props.includes("items/type")) throw new Error("PowerPointApi 1.3 type failed");
    },
  };

  // Slide 3: shapes.load fails completely on both attempts -> gracefully 0 shapes, (untitled)
  const brokenSlideShapes = {
    load() {
      throw new Error("GeneralException on corrupt slide");
    },
    get items() {
      throw new Error("PropertyNotLoaded");
    },
  };

  // Slide 4: shapes.load succeeds, but reading shapes.items throws PropertyNotLoaded
  const throwingItemsShapes = {
    load() {},
    get items() {
      throw new Error("PropertyNotLoaded");
    },
  };

  const { pt } = makeDeck({
    slideConfigs: [
      { shapes: [bgImage, realTitle] },
      { shapes: [onlyLine] },
      { shapesObj: legacySlideShapes },
      { shapesObj: brokenSlideShapes },
      { shapesObj: throwingItemsShapes },
    ],
  });

  const snap = await pt.execute({ verb: "ppt.snapshot", args: {} });
  assert.equal(snap.count, 5);
  assert.equal(snap.outline[0].title, "Cover Headline");
  assert.equal(snap.outline[0].shapes, 2);
  assert.equal(snap.outline[1].title, "(untitled)");
  assert.equal(snap.outline[1].shapes, 1);
  assert.equal(snap.outline[2].title, "Legacy Slide");
  assert.equal(snap.outline[3].title, "(untitled)");
  assert.equal(snap.outline[3].shapes, 0);
  assert.equal(snap.outline[4].title, "(untitled)");
  assert.equal(snap.outline[4].shapes, 0);

  // Also test a deck where every slide in a chunk has only textless shapes (empty text batch)
  const { pt: imageOnly } = makeDeck({
    slideConfigs: [{ shapes: [makeShape("Picture 1", "", { type: "Image" })] }],
  });
  const imgSnap = await imageOnly.execute({ verb: "ppt.snapshot", args: {} });
  assert.equal(imgSnap.outline[0].title, "(untitled)");
  assert.equal(imgSnap.outline[0].shapes, 1);

  // Fresh-context fallback edge cases: unloaded shape.type/shape.name getters throwing PropertyNotLoaded,
  // slide disappearing between count and readOutlineSlide, and shape disappearing between shape list and text load.
  const unloadedPropsShape = makeShape("Title 1", "Recovered");
  Object.defineProperty(unloadedPropsShape, "type", {
    get() {
      throw new Error("PropertyNotLoaded: type");
    },
  });
  Object.defineProperty(unloadedPropsShape, "name", {
    get() {
      throw new Error("PropertyNotLoaded: name");
    },
  });
  let chunkFailed = false;
  let vanishShapeRead = 0;
  const vanishingShapeSlide = {
    load() {},
    get items() {
      vanishShapeRead += 1;
      // 1st read in readOutlineChunk fails via onSync; 2nd read in readOutlineSlide returns 1 shape;
      // 3rd read in readOutlineSlide text pass returns [] so !shape is hit.
      return vanishShapeRead === 2 ? [unloadedPropsShape] : [];
    },
  };
  let slideCountCall = 0;
  const liveSlides = [
    { id: "s0", shapes: { load() {}, items: [unloadedPropsShape] } },
    { id: "s1", shapes: vanishingShapeSlide },
  ];
  const dynamicPpt = {
    run: async (fn) => {
      slideCountCall += 1;
      const slidesArr = slideCountCall === 5 ? [liveSlides[0]] : liveSlides; // slide 1 vanished on call 5
      const ctx = {
        presentation: {
          slides: {
            load() {},
            items: slidesArr,
          },
        },
        sync: async () => {
          if (!chunkFailed && slideCountCall === 2) {
            chunkFailed = true;
            throw new Error("batch GeneralException");
          }
        },
      };
      return fn(ctx);
    },
  };
  const dynAdapter = createPptAdapter({ PowerPoint: dynamicPpt });
  const dynSnap = await dynAdapter.execute({ verb: "ppt.snapshot", args: {} });
  assert.equal(dynSnap.count, 2);
  assert.equal(dynSnap.outline[0].title, "Recovered");
  assert.equal(dynSnap.outline[1].title, "(untitled)");

  // Also cover !shape in readOutlineSlide when slide exists on shape-list pass and shape disappears on text pass
  let callNum = 0;
  let readIdx = 0;
  const vanishOnlyPpt = {
    run: async (fn) => {
      callNum += 1;
      const s0 = {
        id: "s0",
        shapes: {
          load() {},
          get items() {
            readIdx += 1;
            return readIdx === 1 ? [makeShape("Title 1", "Gone")] : [];
          },
        },
      };
      return fn({
        presentation: { slides: { load() {}, items: [s0] } },
        sync: async () => {
          if (callNum === 2) throw new Error("fail chunk");
        },
      });
    },
  };
  const vanishAdapter = createPptAdapter({ PowerPoint: vanishOnlyPpt });
  const vanishSnap = await vanishAdapter.execute({ verb: "ppt.snapshot", args: {} });
  assert.equal(vanishSnap.outline[0].title, "(untitled)");
});

test("capabilities, snapshot, and read_document_stats report warn and refuse thresholds for large decks", async () => {
  const warnDeck = makeDeck({ slides: DECK.warn + 5, documentUrl: "https://example.com/decks/q4.pptx" });
  const warnCaps = await warnDeck.pt.capabilities();
  assert.equal(warnCaps.large, "warn");
  const warnSnap = await warnDeck.pt.snapshot();
  assert.match(warnSnap.text, /q4\.pptx|Large deck/i);

  const hugeDeck = makeDeck({ slides: DECK.refuse + 5 });
  const hugeCaps = await hugeDeck.pt.capabilities();
  assert.equal(hugeCaps.large, "refuse");
  const hugeSnap = await hugeDeck.pt.snapshot();
  assert.match(hugeSnap.text, /Very large deck|slides/i);
  const stats = await hugeDeck.pt.execute({ verb: "ppt.read_document_stats", args: {} });
  assert.equal(stats.slides, DECK.refuse + 5);
  assert.match(stats.shapes_counted_on, /first 200 slides/);
});

// ────────────────────────────────────────── read_slide, tableValuesOf, namedShapes, textsOf

test("read_slide reads tables (values + fallback + failures), images, and notesSlide states", async () => {
  const tableValues = makeTableShape("Table Values", [["H1", null], "not-an-array"]);
  const tableFallback = makeTableShape("Table Fallback", [["A", undefined], ["C", "D"]], {
    onTableLoad(props) {
      if (props === "values") throw new Error("values unsupported");
    },
    nullCell: (r, c) => r === 1 && c === 0,
  });
  const tableZero = makeTableShape("Table Zero", [], {
    values: null,
    rowCount: 0,
    columnCount: 0,
  });
  const tableCrash = makeTableShape("Table Crash", [["X"]], {
    onTableLoad() {
      throw new Error("all loads fail");
    },
  });
  const tableNoApi = makeTableShape("Table NoApi", [["X"]], { noGetTable: true });
  const picture = makeShape("Picture 1", "", { type: "Image" });

  const { pt } = makeDeck({
    slideConfigs: [
      {
        shapes: [tableValues, tableFallback, tableZero, tableCrash, tableNoApi, picture],
        notesSlide: { body: { text: "Slide one notes" }, load() {} },
      },
      {
        shapesObj: { load() {}, items: undefined },
        notesSlide: { body: null, load() {} },
      },
      {
        shapes: [makeShape("Title 1", "S3")],
        notesSlide: {
          load() {
            throw new Error("notes unsupported");
          },
        },
      },
    ],
  });

  const r0 = await pt.execute({ verb: "ppt.read_slide", args: { index: 0, include_notes: true } });
  assert.equal(r0.notes, "Slide one notes");
  assert.equal(r0.shapes[0].kind, "table");
  assert.deepEqual(r0.shapes[0].rows, [["H1", ""], []]);
  assert.equal(r0.shapes[1].kind, "table");
  assert.deepEqual(r0.shapes[1].rows, [["A", ""], ["", "D"]]);
  assert.equal(r0.shapes[2].text, "");
  assert.equal(r0.shapes[3].text, "");
  assert.equal(r0.shapes[4].text, "");
  assert.equal(r0.shapes[5].kind, "image");

  const r1 = await pt.execute({ verb: "ppt.read_slide", args: { index: 1, include_notes: true } });
  assert.deepEqual(r1.shapes, []);
  assert.equal(r1.notes, "");

  const r2 = await pt.execute({ verb: "ppt.read_slide", args: { index: 2, include_notes: true } });
  assert.equal(r2.notes, null);
});

test("textsOf handles batch failure fallback, null textFrame, and throwing textFrame getter", async () => {
  let syncs = 0;
  const img = makeShape("Pic 1", "", { type: "Image" });
  const ok = makeShape("Box 1", "Readable");
  const nullTf = makeShape("Box 2", "", { textFrame: null });
  const getterThrow = makeShape("Box 3", "Nope");
  Object.defineProperty(getterThrow, "textFrame", {
    get() {
      throw new Error("boom");
    },
  });
  const loadThrow = makeShape("Box 4", "Nope");
  loadThrow.load = (p) => {
    if (p === "textFrame/textRange/text" && syncs >= 3) throw new Error("individual load fail");
  };

  const { pt } = makeDeck({
    slideConfigs: [{ shapes: [img, ok, nullTf, getterThrow, loadThrow] }],
    onSync: () => {
      syncs += 1;
      // 1: slides, 2: namedShapes, 3: textsOf batch sync -> fail once
      if (syncs === 3) throw new Error("batch fail");
    },
  });

  const res = await pt.execute({ verb: "ppt.read_slide", args: { index: 0 } });
  assert.equal(res.shapes[0].kind, "image");
  assert.equal(res.shapes[1].text, "Readable");
  assert.equal(res.shapes[2].text, "");
  assert.equal(res.shapes[3].text, "");
  assert.equal(res.shapes[4].text, "");
});

// ────────────────────────────────────────── read_notes, set_notes, read_theme, apply_layout

test("read_notes, set_notes, read_theme, and apply_layout cover all branches", async () => {
  const { pt } = makeDeck({
    withNotes: true,
    slideConfigs: [
      { notes: "Speaker text" },
      { notesSlide: { body: null, load() {} } },
    ],
  });

  assert.equal((await pt.execute({ verb: "ppt.read_notes", args: { index: 0 } })).notes, "Speaker text");
  await assert.rejects(() => pt.execute({ verb: "ppt.read_notes", args: { index: 1 } }), /no speaker-notes API/);

  assert.equal((await pt.execute({ verb: "ppt.set_notes", args: { slide: 0, text: "Updated" } })).notes, "Updated");
  assert.equal((await pt.execute({ verb: "ppt.set_notes", args: { slide: 0 } })).notes, "");

  const theme = await pt.execute({ verb: "ppt.read_theme", args: {} });
  assert.equal(theme.colours.accent1, "#2563EB");

  const themeThrow = makeDeck({ throwThemeColor: true, masterName: null });
  const t2 = await themeThrow.pt.execute({ verb: "ppt.read_theme", args: {} });
  assert.equal(t2.colours, null);
  assert.equal(t2.master, null);

  // apply_layout: number, exact, case-insensitive, numeric string, undefined, unknown
  assert.equal((await pt.execute({ verb: "ppt.apply_layout", args: { slide: 0, layout: 0 } })).layout, "Title Slide");
  assert.equal((await pt.execute({ verb: "ppt.apply_layout", args: { slide: 0, layout: "Blank" } })).layout, "Blank");
  assert.equal((await pt.execute({ verb: "ppt.apply_layout", args: { slide: 0, layout: "title and content" } })).layout, "Title and Content");
  assert.equal((await pt.execute({ verb: "ppt.apply_layout", args: { slide: 0, layout: "2" } })).layout, "Blank");
  await assert.rejects(() => pt.execute({ verb: "ppt.apply_layout", args: { slide: 0 } }), /there is no layout/);
  await assert.rejects(() => pt.execute({ verb: "ppt.apply_layout", args: { slide: 0, layout: "Missing" } }), /there is no layout/);
});

// ────────────────────────────────────────── add_chart

test("add_chart covers bounds validation, custom rasterize, theme/asked/default palettes, background/ink, and covers", async () => {
  const baseArgs = { slide: 0, type: "bar", categories: ["Q1", "Q2"], series: [{ name: "Rev", values: [10, 20] }] };

  const d1 = makeDeck({ rasterize: async () => "iVBORw0KGgo=" });
  await assert.rejects(() => d1.pt.execute({ verb: "ppt.add_chart", args: { ...baseArgs, width: 100 } }), /160–960 points wide/);
  await assert.rejects(() => d1.pt.execute({ verb: "ppt.add_chart", args: { ...baseArgs, height: 600 } }), /120–540 high/);

  // Theme colours + background (without text_color -> readableOn) + default left/top (covers Body shape!)
  const resTheme = await d1.pt.execute({ verb: "ppt.add_chart", args: { ...baseArgs, background: "#FFFFFF" } });
  assert.equal(resTheme.colours, "the deck's theme");
  assert.ok(resTheme.covers);
  assert.ok(resTheme.hint);

  // Explicit colours + background + text_color + non-overlapping position on slide 1
  const resAsked = await d1.pt.execute({
    verb: "ppt.add_chart",
    args: { ...baseArgs, slide: 1, colors: ["#FF0000", "#00FF00"], background: "#111111", text_color: "#FFFFFF", left: 500, top: 350, width: 200, height: 150 },
  });
  assert.equal(resAsked.colours, "as asked");
  assert.equal(resAsked.covers, undefined);

  // slideMasters.getItemAt throws -> .catch(() => null) -> default palette
  const dDefault = makeDeck({ throwMaster: true, rasterize: async () => "iVBORw0KGgo=" });
  const resDef = await dDefault.pt.execute({ verb: "ppt.add_chart", args: { ...baseArgs, left: 500, top: 350, width: 200, height: 150 } });
  assert.equal(resDef.colours, "default");

  // Rasterizer throws -> UNSUPPORTED
  const dFail = makeDeck({
    rasterize: async () => {
      throw new Error("no canvas");
    },
  });
  await assert.rejects(() => dFail.pt.execute({ verb: "ppt.add_chart", args: baseArgs }), /could not be drawn here/);
});

// ────────────────────────────────────────── find_text & capture_slide

test("find_text covers max caps across shapes, slides, and tables, plus textless shapes", async () => {
  const { pt } = makeDeck({
    slideConfigs: [
      {
        shapes: [
          makeShape("Title 1", "Match alpha"),
          makeShape("Pic 1", "", { type: "Image" }),
          makeTableShape("EmptyTable", [], { values: null, rowCount: 0, columnCount: 0 }),
          makeTableShape("DataTable", [["no", "Match beta"], ["Match gamma", "Match delta"]]),
          makeShape("Extra", "Match epsilon"),
        ],
      },
      {
        shapes: [makeShape("Title 1", "Match zeta")],
      },
    ],
  });

  // max = 1 breaks inside slide 0 shapes loop and breaks outer slide loop
  const one = await pt.execute({ verb: "ppt.find_text", args: { query: "Match", max: 1 } });
  assert.equal(one.hits.length, 1);

  // max = 2 hits shape + first table cell and stops inside table cell loop
  const two = await pt.execute({ verb: "ppt.find_text", args: { query: "Match", max: 2 } });
  assert.equal(two.hits.length, 2);
  assert.equal(two.hits[1].row, 0);
  assert.equal(two.hits[1].col, 1);

  // max = 4 breaks before slide 1
  const four = await pt.execute({ verb: "ppt.find_text", args: { query: "Match", max: 4 } });
  assert.equal(four.hits.length, 4);

  // Full match across both slides
  const all = await pt.execute({ verb: "ppt.find_text", args: { query: "Match", max: 10 } });
  assert.equal(all.hits.length, 6);
});

test("capture_slide supports both object {value} and raw string responses", async () => {
  const dObj = makeDeck();
  const r1 = await dObj.pt.execute({ verb: "ppt.capture_slide", args: { index: 0 } });
  assert.equal(r1.base64, "OBJ_PNG_BASE64");
  assert.equal(r1.label, "slide 1");

  const dRaw = makeDeck({ rawCapture: true });
  const r2 = await dRaw.pt.execute({ verb: "ppt.capture_slide", args: { index: 0, width: 1200 } });
  assert.equal(r2.base64, "RAW_PNG_BASE64");
});

// ────────────────────────────────────────── add_slide, duplicate_slide, move_slide

test("add_slide covers layout resolution, blank/placeholder fallback, bullet stripping, notes, and position", async () => {
  const { pt } = makeDeck({
    withNotes: true,
    layouts: ["Title Slide", "Title and Content", "Blank", "LogoFirst"],
  });

  // Numeric layout index + notes written + moveTo position 0
  const rNum = await pt.execute({
    verb: "ppt.add_slide",
    args: { layout: 1, title: "Intro", bullets: [null, "• • First", "- Second"], notes: "Say hello", position: 0 },
  });
  assert.equal(rNum.index, 0);
  assert.equal(rNum.notes, "written");

  // Blank layout (no placeholders) -> creates text boxes for title and bullets, reports placed_as
  const rBlank = await pt.execute({
    verb: "ppt.add_slide",
    args: { layout: "blank", title: "Blank Title", bullets: ["Point A"] },
  });
  assert.ok(rBlank.placed_as.title);
  assert.ok(rBlank.placed_as.bullets);

  // LogoFirst layout: shapes[0]=Logo 1, shapes[1]=Title 1 (titleShape === shapes[1], so bodyShape is undefined!)
  const rLogo = await pt.execute({
    verb: "ppt.add_slide",
    args: { layout: "3", title: "Logo Title", bullets: ["Point B"] },
  });
  assert.equal(rLogo.placed_as.title, undefined);
  assert.ok(rLogo.placed_as.bullets);

  // Unknown layout -> INVALID
  await assert.rejects(() => pt.execute({ verb: "ppt.add_slide", args: { layout: "Nonexistent" } }), /there is no layout/);
});

test("duplicate_slide and move_slide cover full happy paths and validation", async () => {
  const { pt } = makeDeck({ slides: 3 });

  const dupDefault = await pt.execute({ verb: "ppt.duplicate_slide", args: { index: 0 } });
  assert.equal(dupDefault.from, 0);
  assert.equal(dupDefault.index, 1);
  assert.equal(dupDefault.slideId, "copy-3");

  const dupMove = await pt.execute({ verb: "ppt.duplicate_slide", args: { index: 0, position: 3 } });
  assert.equal(dupMove.from, 0);
  assert.equal(dupMove.index, 3);

  // Without moveTo: position emits a helpful position_note instead of silently claiming moved
  const noMove = makeDeck({ slides: 2, noMoveTo: true });
  const dupNoMove = await noMove.pt.execute({ verb: "ppt.duplicate_slide", args: { index: 0, position: 0 } });
  assert.equal(dupNoMove.from, 0);
  assert.equal(dupNoMove.index, 1);
  assert.match(dupNoMove.position_note, /PowerPointApi 1\.8/);

  // move_slide: string from, explicit to, invalid/missing to rejected
  const moved = await pt.execute({ verb: "ppt.move_slide", args: { from: "2", to: 0 } });
  assert.deepEqual(moved, { from: 2, to: 0 });
  await assert.rejects(() => pt.execute({ verb: "ppt.move_slide", args: { from: 0 } }), /non-negative integer slide index/);
  await assert.rejects(() => pt.execute({ verb: "ppt.move_slide", args: { from: 0, to: "nope" } }), /non-negative integer slide index/);
});

// ────────────────────────────────────────── set_shape_text & set_shape_bullets

test("set_shape_text and set_shape_bullets cover empty defaults, indent levels, and PowerPointApi 1.10 catch", async () => {
  const { pt, slides } = makeDeck();
  const s = await pt.execute({ verb: "ppt.set_shape_text", args: { slide: 0, shape: "Title 1" } });
  assert.equal(s.shape, "Title 1");
  assert.equal(slides[0].shapes.items[0].textFrame.textRange.text, "");

  const bEmpty = await pt.execute({ verb: "ppt.set_shape_bullets", args: { slide: 0, shape: "Title 1" } });
  assert.equal(bEmpty.bullets, 0);

  const bIndent = await pt.execute({
    verb: "ppt.set_shape_bullets",
    args: { slide: 0, shape: "Title 1", items: ["• Top", "Sub", ""], levels: [0, 1, 2] },
  });
  assert.equal(bIndent.bullets, 3);
  assert.equal(bIndent.indented, 2);

  // Trigger catch when getSubstring throws, using scalar `level`
  slides[0].shapes.items[0].textFrame.textRange.getSubstring = () => {
    throw new Error("no 1.10");
  };
  const bNoSub = await pt.execute({
    verb: "ppt.set_shape_bullets",
    args: { slide: 0, shape: "Title 1", items: ["One"], level: 1 },
  });
  assert.match(String(bNoSub.indented), /not applied/);
});

// ────────────────────────────────────────── add_text_box, add_shape, coverReport, backdropOf, lowContrast

test("add_text_box and add_shape cover fitTextInside catches, fitFontSize nulls, coverReport, backdropOf, and contrast", async () => {
  // Throwing wordWrap & autoSizeSetting setters on new shapes
  const dFitCatch = makeDeck({
    onNewShape(s) {
      Object.defineProperty(s.textFrame, "wordWrap", {
        set() {
          throw new Error("no wrap");
        },
      });
      Object.defineProperty(s.textFrame, "autoSizeSetting", {
        set() {
          throw new Error("no autosize");
        },
      });
    },
  });
  await dFitCatch.pt.execute({ verb: "ppt.add_text_box", args: { slide: 0, text: "Wrap me" } });
  await dFitCatch.pt.execute({ verb: "ppt.add_text_box", args: { slide: 0 } }); // args.text undefined

  // add_shape: whitespace text (longest === 0) and tiny width (inner <= 0)
  const dShape = makeDeck();
  const ws = await dShape.pt.execute({ verb: "ppt.add_shape", args: { slide: 0, shape: "rectangle", text: "   ", left: 600, top: 400 } });
  assert.equal(ws.font_size, undefined);
  const tiny = await dShape.pt.execute({ verb: "ppt.add_shape", args: { slide: 0, shape: "rectangle", text: "Hello", width: 10, left: 600, top: 400 } });
  assert.equal(tiny.font_size, undefined);

  // addGeometricShape missing -> UNSUPPORTED
  const dNoGeom = makeDeck({ noAddShape: true });
  await assert.rejects(() => dNoGeom.pt.execute({ verb: "ppt.add_shape", args: { slide: 0, shape: "rectangle" } }), /PowerPointApi 1\.4/);

  // send_to_back when setZOrder missing -> deletes shape and throws UNSUPPORTED
  const dNoZ = makeDeck({ noSetZOrder: true });
  await assert.rejects(
    () => dNoZ.pt.execute({ verb: "ppt.add_shape", args: { slide: 0, shape: "rectangle", send_to_back: true } }),
    /cannot send a shape behind others/,
  );

  // coverReport: slideIndex = null via slide: "0", fits = false (tall shape over bottom text), zero-height behind shape, Image behind
  const zeroLine = makeShape("ZeroLine", "HasText", { left: 40, top: 400, width: 200, height: 0 });
  const picBehind = makeShape("PicBehind", "", { type: "Image", left: 40, top: 400, width: 200, height: 80 });
  const lowText = makeShape("LowText", "Bottom text", { left: 40, top: 440, width: 300, height: 60 });
  const dCover = makeDeck({ slideConfigs: [{ shapes: [zeroLine, picBehind, lowText] }] });
  const cov = await dCover.pt.execute({
    verb: "ppt.add_text_box",
    args: { slide: "0", text: "Big box", left: 40, top: 380, width: 300, height: 150 },
  });
  assert.ok(cov.covers);
  assert.equal(cov.fix.args.slide, 0);
  assert.match(cov.hint, /smaller height/);

  // coverReport: at === 0 (first shape on empty slide -> returns null)
  const dEmpty = makeDeck({ slideConfigs: [{ shapes: [] }] });
  const first = await dEmpty.pt.execute({ verb: "ppt.add_text_box", args: { slide: 0, text: "First" } });
  assert.equal(first.covers, undefined);

  // backdropOf + lowContrast:
  // behind[0]: solid #FFFFFF overlapping box -> low contrast with #FFFFEE text
  // behind[1]: solid #000000 NOT overlapping box -> skipped
  // behind[2]: fill getter throws -> fillOf catches -> skipped
  // behind[3]: no fill -> skipped
  const bgMatch = makeShape("BgMatch", "", { left: 0, top: 0, width: 960, height: 540, fill: { type: "Solid", foregroundColor: "#FFFFFF" } });
  const bgFar = makeShape("BgFar", "", { left: 700, top: 400, width: 100, height: 100, fill: { type: "Solid", foregroundColor: "#000000" } });
  const bgThrowFill = makeShape("BgThrow", "", { left: 0, top: 0, width: 960, height: 540 });
  Object.defineProperty(bgThrowFill, "fill", {
    get() {
      throw new Error("fill unreadable");
    },
  });
  const bgNoFill = makeShape("BgNone", "", { left: 0, top: 0, width: 960, height: 540, fill: null });
  const dBackdrop = makeDeck({ slideConfigs: [{ shapes: [bgMatch, bgFar, bgThrowFill, bgNoFill] }] });
  const lowC = await dBackdrop.pt.execute({
    verb: "ppt.add_text_box",
    args: { slide: 0, text: "Faint", color: "#FFFFEE", left: 40, top: 40, width: 200, height: 60 },
  });
  assert.ok(lowC.contrast);
  assert.equal(lowC.contrast.on, "BgMatch");

  // contrastRatio returns null when backdrop fill is not a 6-digit hex
  bgMatch.fill.foregroundColor = "invalid-hex";
  const nonHex = await dBackdrop.pt.execute({
    verb: "ppt.add_text_box",
    args: { slide: 0, text: "Check", color: "#FFFFEE", left: 40, top: 40, width: 200, height: 60 },
  });
  assert.equal(nonHex.contrast, undefined);

  // textColourOf: font.color undefined AND shape.load throwing
  const dNoTextColor = makeDeck({
    onNewShape(s) {
      s.textFrame.textRange.font.color = undefined;
    },
  });
  const tc1 = await dNoTextColor.pt.execute({ verb: "ppt.add_text_box", args: { slide: 0, text: "Hi" } });
  assert.equal(tc1.contrast, undefined);

  const dThrowTextColor = makeDeck({
    onNewShape(s) {
      s.load = (p) => {
        if (p === "textFrame/textRange/font/color") throw new Error("cannot read color");
      };
    },
  });
  const tc2 = await dThrowTextColor.pt.execute({ verb: "ppt.add_text_box", args: { slide: 0, text: "Hi" } });
  assert.equal(tc2.contrast, undefined);

  // backdropOf: shapesOn fails all 3 loads (at < 0) AND rectOf returns null (!box)
  const dAllFail = makeDeck({
    slideConfigs: [
      {
        shapes: [makeShape("Title 1", "Hi")],
        onShapesLoad(props) {
          if (props !== "items/name") throw new Error("shapes.load failed");
        },
      },
    ],
  });
  const af = await dAllFail.pt.execute({ verb: "ppt.format_shape", args: { slide: 0, shape: "Title 1", color: "#FFFFFF" } });
  assert.equal(af.contrast, undefined);

  const noBoxShape = makeShape("NoBox", "Hi", { left: undefined, fill: { type: "NoFill", foregroundColor: null } });
  const dNoBox = makeDeck({ slideConfigs: [{ shapes: [noBoxShape] }] });
  const nb = await dNoBox.pt.execute({ verb: "ppt.format_shape", args: { slide: 0, shape: "NoBox", color: "#FFFFFF" } });
  assert.equal(nb.contrast, undefined);
});

// ────────────────────────────────────────── arrange_shape & move_shape

test("arrange_shape and move_shape cover validation, unsupported, at-index restore, and geometry fallbacks", async () => {
  const s1 = makeShape("S1", "A");
  const s2 = makeShape("S2", "B");
  const s3 = makeShape("S3", "C");
  const { pt } = makeDeck({ slideConfigs: [{ shapes: [s1, s2, s3] }] });

  await assert.rejects(() => pt.execute({ verb: "ppt.arrange_shape", args: { slide: 0, shape: "S1", order: "sideways" } }), /not a stacking order/);

  // Move S1 forward to index 2, then backward to index 0 using `at`
  const fwd = await pt.execute({ verb: "ppt.arrange_shape", args: { slide: 0, shape: "S1", at: 2 } });
  assert.equal(fwd.order, "restored");
  assert.equal(fwd.before, 0);
  assert.equal(fwd.after, 2);

  const bwd = await pt.execute({ verb: "ppt.arrange_shape", args: { slide: 0, shape: "S1", at: 0 } });
  assert.equal(bwd.before, 2);
  assert.equal(bwd.after, 0);

  // Missing setZOrder -> UNSUPPORTED
  s2.setZOrder = undefined;
  await assert.rejects(() => pt.execute({ verb: "ppt.arrange_shape", args: { slide: 0, shape: "S2", order: "back" } }), /cannot reorder shapes/);

  // move_shape: invalid coordinate, off-slide, unreadable geometry, readback fallback
  await assert.rejects(() => pt.execute({ verb: "ppt.move_shape", args: { slide: 0, shape: "S1", left: -5 } }), /0 or more/);
  await assert.rejects(() => pt.execute({ verb: "ppt.move_shape", args: { slide: 0, shape: "S1", left: 960 } }), /off the slide/);
  await assert.rejects(() => pt.execute({ verb: "ppt.move_shape", args: { slide: 0, shape: "S1", top: 540 } }), /off the slide/);

  const throwRect = makeShape("ThrowRect", "X");
  Object.defineProperty(throwRect, "left", {
    get() {
      throw new Error("cannot read left");
    },
  });
  const dThrowRect = makeDeck({ slideConfigs: [{ shapes: [throwRect] }] });
  await assert.rejects(() => dThrowRect.pt.execute({ verb: "ppt.move_shape", args: { slide: 0, shape: "ThrowRect", left: 10 } }), /cannot read where/);

  // Second shapesOn readback fails -> now falls back to `after`
  let loadCalls = 0;
  const dFallback = makeDeck({
    slideConfigs: [
      {
        shapes: [makeShape("Box", "X")],
        onShapesLoad() {
          loadCalls += 1;
          if (loadCalls > 1) throw new Error("readback failed");
        },
      },
    ],
  });
  const mv = await dFallback.pt.execute({ verb: "ppt.move_shape", args: { slide: 0, shape: "Box", left: 120 } });
  assert.equal(mv.after.left, 120);
});

// ────────────────────────────────────────── add_image & add_table

test("add_image covers missing office/API, success with & without shape added, and failure callbacks", async () => {
  const noOffice = makeDeck({ noOffice: true });
  await assert.rejects(() => noOffice.pt.execute({ verb: "ppt.add_image", args: { slide: 0, base64: "AAAA" } }), /PowerPointApi 1\.5/);
  await assert.rejects(() => noOffice.pt.execute({ verb: "ppt.add_image", args: { base64: "AAAA" } }), /non-negative integer slide index/);

  const noSel = makeDeck({ noSetSelectedSlides: true });
  await assert.rejects(() => noSel.pt.execute({ verb: "ppt.add_image", args: { slide: 0, base64: "AAAA" } }), /PowerPointApi 1\.5/);

  // Happy path with options + overlapping existing text
  const ok = makeDeck();
  const r1 = await ok.pt.execute({
    verb: "ppt.add_image",
    args: { slide: 0, base64: "data:image/png;base64,QUFBQQ==", left: 40, top: 30, width: 400, height: 200 },
  });
  assert.equal(r1.bytes, 4);
  assert.ok(r1.covers);

  // Happy path with no new shape added (after.length === before -> name = null)
  const noAdd = makeDeck({ imageNoShape: true });
  const r2 = await noAdd.pt.execute({ verb: "ppt.add_image", args: { slide: 0, base64: "QUFB" } });
  assert.equal(r2.covers, undefined);

  // Failure callbacks (with error message and without error)
  const failMsg = makeDeck({ imageFail: true });
  await assert.rejects(() => failMsg.pt.execute({ verb: "ppt.add_image", args: { slide: 0, base64: "QUFB" } }), /corrupt png/);

  const failBare = makeDeck({ imageFail: "bare" });
  await assert.rejects(() => failBare.pt.execute({ verb: "ppt.add_image", args: { slide: 0, base64: "QUFB" } }), /unknown error/);
});

test("add_table covers unsupported API, jagged cells, and all tableCells styling branches", async () => {
  const noTbl = makeDeck({ noAddTable: true });
  await assert.rejects(() => noTbl.pt.execute({ verb: "ppt.add_table", args: { slide: 0, rows: 2, cols: 2 } }), /PowerPointApi 1\.8/);

  const { pt } = makeDeck();
  // Header fill + band fill + font_size + jagged cells + width/height + covers existing shape
  const t1 = await pt.execute({
    verb: "ppt.add_table",
    args: {
      slide: 0,
      rows: 3,
      cols: 2,
      cells: [["H1"], ["R1", "V1"]],
      header_fill: "#112233",
      band_fill: "#EEEEEE",
      font_size: 12,
      left: 40,
      top: 120,
      width: 500,
      height: 200,
    },
  });
  assert.equal(t1.rows, 3);
  assert.ok(t1.covers);

  // header_text_color only (row 1 has empty font object -> no cell.font!)
  const t2 = await pt.execute({
    verb: "ppt.add_table",
    args: { slide: 0, rows: 2, cols: 2, header_text_color: "#FFFFFF", left: 500, top: 380, width: 200, height: 100 },
  });
  assert.equal(t2.covers, undefined);

  // text_color only (non-head uses text_color)
  const t3 = await pt.execute({
    verb: "ppt.add_table",
    args: { slide: 0, rows: 2, cols: 2, text_color: "#222222", left: 500, top: 380, width: 200, height: 100 },
  });
  assert.equal(t3.cols, 2);
});

// ────────────────────────────────────────── replace_text_everywhere & get_selection

test("replace_text_everywhere covers tables, null cells, missing table values, and default replace", async () => {
  const tbl = makeTableShape("T1", [["old cell", "keep"], ["old null", "old ok"]], {
    nullCell: (r, c) => r === 1 && c === 0,
  });
  const tblEmpty = makeTableShape("T2", [], { values: null, rowCount: 0, columnCount: 0 });
  const tblNoApi = makeTableShape("T3", [["old"]], { noGetTable: true });
  const img = makeShape("Pic", "", { type: "Image" });
  const { pt } = makeDeck({
    slideConfigs: [{ shapes: [makeShape("Title 1", "old title"), makeShape("Keep", "nothing"), img, tbl, tblEmpty, tblNoApi] }],
  });

  const res = await pt.execute({ verb: "ppt.replace_text_everywhere", args: { query: "old" } });
  assert.equal(res.changed, 3); // Title 1 + T1(0,0) + T1(1,1)
  assert.equal(res.before.length, 3);
});

test("get_selection covers shapes succeeding, throwing, and missing", async () => {
  const d1 = makeDeck({ selectedShapes: [{ name: "Title 1", type: "GeometricShape" }] });
  const s1 = await d1.pt.execute({ verb: "ppt.get_selection", args: {} });
  assert.deepEqual(s1.slides, [0]);
  assert.equal(s1.shapes.length, 1);

  const d2 = makeDeck({ throwSelectedShapes: true });
  const s2 = await d2.pt.execute({ verb: "ppt.get_selection", args: {} });
  assert.deepEqual(s2.shapes, []);

  const d3 = makeDeck({ noGetSelectedShapes: true });
  const s3 = await d3.pt.execute({ verb: "ppt.get_selection", args: {} });
  assert.deepEqual(s3.shapes, []);
});

// ────────────────────────────────────────── set_shape_style, format_table_cell, add_callout_card

test("set_shape_style covers all validation and style branches", async () => {
  const { pt } = makeDeck();
  await assert.rejects(() => pt.execute({ verb: "ppt.set_shape_style", args: { slide: 0, shape: "Title 1", outline_weight: 0 } }), /positive number/);
  await assert.rejects(() => pt.execute({ verb: "ppt.set_shape_style", args: { slide: 0, shape: "Title 1", transparency: "bad" } }), /between 0 and 1/);
  await assert.rejects(() => pt.execute({ verb: "ppt.set_shape_style", args: { slide: 0, shape: "Missing", fill: "#112233" } }), /has no shape/);

  await pt.execute({ verb: "ppt.set_shape_style", args: { slide: 0, shape: "Title 1", fill: "none", outline: "none", transparency: 0.5 } });
  const ok = await pt.execute({
    verb: "ppt.set_shape_style",
    args: { slide: 0, shape: "Title 1", fill: "#112233", transparency: 0.4, outline: "#000000", outline_weight: 2 },
  });
  assert.equal(ok.ok, true);
});

test("format_table_cell covers bounds, unsupported fill/font, and full formatting", async () => {
  const tbl = makeTableShape("Tbl", [["A", "B"]], { nullCell: (r, c) => r === 0 && c === 1 });
  const tblNoFill = makeTableShape("TblNoFill", [["A"]], { noCellFill: true });
  const tblNoFont = makeTableShape("TblNoFont", [["A"]], { noCellFont: true });
  const { pt } = makeDeck({
    slideConfigs: [{ shapes: [makeShape("Title 1", "Hi"), tbl, tblNoFill, tblNoFont] }],
  });

  await assert.rejects(() => pt.execute({ verb: "ppt.format_table_cell", args: { slide: 0, shape: "Tbl", row: -1, col: 0 } }), /non-negative integers/);
  await assert.rejects(() => pt.execute({ verb: "ppt.format_table_cell", args: { slide: 0, shape: "Missing", row: 0, col: 0 } }), /has no shape/);
  await assert.rejects(() => pt.execute({ verb: "ppt.format_table_cell", args: { slide: 0, shape: "Title 1", row: 0, col: 0 } }), /is not a table/);
  await assert.rejects(() => pt.execute({ verb: "ppt.format_table_cell", args: { slide: 0, shape: "Tbl", row: 0, col: 1 } }), /merged cell/);
  await assert.rejects(() => pt.execute({ verb: "ppt.format_table_cell", args: { slide: 0, shape: "Tbl", row: 5, col: 5 } }), /no table cell/);
  await assert.rejects(
    () => pt.execute({ verb: "ppt.format_table_cell", args: { slide: 0, shape: "TblNoFill", row: 0, col: 0, fill: "#112233" } }),
    /PowerPointApi 1\.9/,
  );
  await assert.rejects(
    () => pt.execute({ verb: "ppt.format_table_cell", args: { slide: 0, shape: "TblNoFont", row: 0, col: 0, bold: true } }),
    /PowerPointApi 1\.9/,
  );

  const ok = await pt.execute({
    verb: "ppt.format_table_cell",
    args: { slide: 0, shape: "Tbl", row: 0, col: 0, text: "New", fill: "#112233", text_color: "#FFFFFF", bold: true, font_size: 14 },
  });
  assert.equal(ok.ok, true);
  assert.equal(tbl._grid[0][0].text, "New");

  // Minimal update (text only, no fill, no font options)
  const okMin = await pt.execute({ verb: "ppt.format_table_cell", args: { slide: 0, shape: "Tbl", row: 0, col: 0, text: "Min" } });
  assert.equal(okMin.ok, true);
});

test("add_callout_card covers missing label, covers warning, and stat/cap contrast warnings", async () => {
  const { pt } = makeDeck();
  await assert.rejects(() => pt.execute({ verb: "ppt.add_callout_card", args: { slide: 0, metric: "10%", label: "  ", left: 40, top: 40 } }), /label is required/);

  // Explicit low-contrast accent (#FFFFEE on #FFFFFF) is auto-corrected to readable contrast + covers Title 1
  const wStat = await pt.execute({
    verb: "ppt.add_callout_card",
    args: { slide: 0, metric: "99%", label: "Uptime", left: 40, top: 30, width: 300, fill: "#FFFFFF", accent: "#FFFFEE", text_color: "#000000" },
  });
  assert.ok(wStat.covers);
  assert.equal(wStat.contrast, undefined);

  // Cap contrast warning (accent readable, text_color #FFFFEE on fill #FFFFFF)
  const wCap = await pt.execute({
    verb: "ppt.add_callout_card",
    args: { slide: 0, metric: "99%", label: "Uptime", left: 500, top: 350, fill: "#FFFFFF", accent: "#000000", text_color: "#FFFFEE" },
  });
  assert.ok(wCap.contrast);

  // Dark card fill with omitted accent auto-picks high-contrast light ink instead of low-contrast #2563EB
  const darkCard = await pt.execute({
    verb: "ppt.add_callout_card",
    args: { slide: 0, metric: "+42%", label: "ARR Growth", left: 60, top: 260, width: 220, height: 120, fill: "#1B5E20" },
  });
  assert.equal(darkCard.ok, true);
  assert.equal(darkCard.contrast, undefined);
});

// ────────────────────────────────────────── align_shapes, deck_audit, read_slide_geometry

test("align_shapes covers all 8 modes, missing shape, unreadable geometry, and distribute minimum", async () => {
  const s1 = makeShape("A", "1", { left: 20, top: 20, width: 100, height: 40 });
  const s2 = makeShape("B", "2", { left: 200, top: 120, width: 120, height: 60 });
  const s3 = makeShape("C", "3", { left: 400, top: 260, width: 80, height: 50 });
  const bad = makeShape("Bad", "X", { left: undefined });
  const { pt } = makeDeck({ slideConfigs: [{ shapes: [s1, s2, s3, bad] }] });

  await assert.rejects(() => pt.execute({ verb: "ppt.align_shapes", args: { slide: 0, mode: "left", shapes: null } }), /at least 2/);
  await assert.rejects(() => pt.execute({ verb: "ppt.align_shapes", args: { slide: 0, mode: "distribute_h", shapes: ["A", "B"] } }), /at least 3/);
  await assert.rejects(() => pt.execute({ verb: "ppt.align_shapes", args: { slide: 0, mode: "distribute_v", shapes: ["A", "B"] } }), /at least 3/);
  await assert.rejects(() => pt.execute({ verb: "ppt.align_shapes", args: { slide: 0, mode: "left", shapes: ["A", "Missing"] } }), /not found/);
  await assert.rejects(() => pt.execute({ verb: "ppt.align_shapes", args: { slide: 0, mode: "left", shapes: ["A", "Bad"] } }), /cannot read geometry/);

  for (const mode of ["left", "right", "center", "top", "bottom", "middle", "distribute_h", "distribute_v"]) {
    const res = await pt.execute({ verb: "ppt.align_shapes", args: { slide: 0, mode, shapes: ["A", "B", "C"] } });
    assert.equal(res.ok, true);
    assert.equal(res.aligned, 3);
  }
});

test("deck_audit covers tables, placeholders, dense slides, overlaps, untitled, and notesSlide states", async () => {
  const denseText = Array.from({ length: 85 }, (_, i) => `word${i}`).join(" ");
  const tblWithTodo = makeTableShape("T1", [["TODO fix this", "value"]]);
  const tblNull = makeTableShape("T2", [], { values: null, rowCount: 0, columnCount: 0 });
  const noBoxText = makeShape("NoBox", "Floating text", { left: undefined });
  const emptyShape = makeShape("Empty", "   ");

  const { pt } = makeDeck({
    slideConfigs: [
      {
        shapes: [
          makeShape("Title 1", "Slide One", { left: 40, top: 40, width: 300, height: 80 }),
          makeShape("OverlapBox", denseText, { left: 40, top: 40, width: 300, height: 80 }),
          tblWithTodo,
          tblNull,
          noBoxText,
          emptyShape,
        ],
        notesSlide: { body: { text: "" }, load() {} },
      },
      {
        shapes: [makeShape("BodyOnly", "No title here")],
        notesSlide: { body: { text: "Has notes" }, load() {} },
      },
      {
        shapes: [makeShape("Title 1", "S3")],
        notesSlide: {
          load() {
            throw new Error("notes fail");
          },
        },
      },
      {
        shapes: [makeShape("Title 1", "S4")],
        notesSlide: { body: null, load() {} },
      },
    ],
  });

  const audit = await pt.execute({ verb: "ppt.deck_audit", args: {} });
  assert.equal(audit.slides_audited, 4);
  assert.deepEqual(audit.untitled_slides, [1]);
  assert.equal(audit.dense_slides.length, 1);
  assert.ok(audit.overlaps.length >= 1);
  assert.equal(audit.placeholders.length, 1);
  assert.deepEqual(audit.missing_notes, [0]);
});

test("read_slide_geometry covers image (null text), empty text, solid fill, and missing box", async () => {
  const { pt } = makeDeck({
    slideConfigs: [
      {
        shapes: [
          makeShape("Title 1", "Heading", { fill: { type: "Solid", foregroundColor: "#EEEEEE" } }),
          makeShape("Pic 1", "", { type: "Image", fill: null }),
          makeShape("NoBox", "", { left: undefined, fill: null }),
        ],
      },
      {
        shapesObj: { load() {}, items: undefined },
      },
    ],
  });
  const geo = await pt.execute({ verb: "ppt.read_slide_geometry", args: { slide: 0 } });
  assert.equal(geo.shapes[0].fill, "#EEEEEE");
  assert.equal(geo.shapes[1].text, undefined);
  assert.equal(geo.shapes[2].left, undefined);
  const geoEmpty = await pt.execute({ verb: "ppt.read_slide_geometry", args: { slide: 1 } });
  assert.deepEqual(geoEmpty.shapes, []);
});

// ────────────────────────────────────────── builders, match_size, normalize_typography, rehearsal

test("add_card_grid, add_process_flow, and add_timeline cover bounds, null entries, custom colours, and details", async () => {
  const { pt } = makeDeck();

  await assert.rejects(() => pt.execute({ verb: "ppt.add_card_grid", args: { slide: 0, items: [{ title: "A", body: "a" }, { title: "B", body: "b" }], top: 450, height: 120 } }), /fit inside/);
  await assert.rejects(() => pt.execute({ verb: "ppt.add_card_grid", args: { slide: 0, items: [null, { title: "B", body: "Text" }] } }), /must be an object/);
  const cg = await pt.execute({
    verb: "ppt.add_card_grid",
    args: { slide: 0, items: [{ title: "A", body: "First" }, { title: "B", body: "Text", accent: "#123456" }] },
  });
  assert.equal(cg.cards, 2);

  await assert.rejects(() => pt.execute({ verb: "ppt.add_process_flow", args: { slide: 0, steps: [{ label: "A" }, { label: "B" }], top: 10 } }), /between 40 and/);
  await assert.rejects(() => pt.execute({ verb: "ppt.add_process_flow", args: { slide: 0, steps: [null, { label: "Execute" }] } }), /non-empty string/);
  const pf = await pt.execute({
    verb: "ppt.add_process_flow",
    args: { slide: 0, steps: ["Plan", { label: "Execute", detail: "Run the plan" }], colors: ["#112233", "#445566"] },
  });
  assert.equal(pf.steps, 2);
  assert.equal(pf.shapes.length, 3);

  await assert.rejects(() => pt.execute({ verb: "ppt.add_timeline", args: { slide: 0, milestones: [{ date: "Q1", title: "A" }, { date: "Q2", title: "B" }], top: 50 } }), /between 110 and/);
  await assert.rejects(() => pt.execute({ verb: "ppt.add_timeline", args: { slide: 0, milestones: [null, { date: "Q2", title: "Ship" }] } }), /must be an object/);
  const tl = await pt.execute({
    verb: "ppt.add_timeline",
    args: { slide: 0, milestones: [{ date: "Q1", title: "Kickoff" }, { date: "Q2", title: "Ship", detail: "Release v2" }] },
  });
  assert.equal(tl.milestones, 2);
});

test("match_size, normalize_typography, and export_rehearsal_script cover all remaining branches", async () => {
  const noFontShape = makeShape("NoFont", "Some text");
  noFontShape.textFrame.textRange.font = null;
  const { pt } = makeDeck({
    slideConfigs: [
      {
        shapes: [
          makeShape("Title 1", "Title", { width: 100, height: 50 }),
          makeShape("Body 1", "Body", { width: 200, height: 100 }),
          makeShape("BadBox", "X", { left: undefined }),
          makeShape("Pic 1", "", { type: "Image" }),
          noFontShape,
        ],
        notesSlide: { body: { text: "Five words in this note" }, load() {} },
      },
      {
        shapes: [makeShape("Title 1", "", { type: "Image" })],
        notesSlide: { body: null, load() {} },
      },
      {
        shapes: [makeShape("BodyOnly", "Text")],
        notesSlide: {
          load() {
            throw new Error("notes fail");
          },
        },
      },
    ],
  });

  // match_size
  await assert.rejects(() => pt.execute({ verb: "ppt.match_size", args: { slide: 0, shapes: ["Title 1", "Body 1"], dimension: "depth" } }), /width, height, or both/);
  await assert.rejects(() => pt.execute({ verb: "ppt.match_size", args: { slide: 0, shapes: ["Title 1", "Missing"] } }), /not found/);
  await assert.rejects(() => pt.execute({ verb: "ppt.match_size", args: { slide: 0, shapes: ["Title 1", "BadBox"] } }), /cannot read geometry/);
  for (const [dimension, reference] of [["width", "max"], ["height", "min"], ["both", "average"], ["both", "first"]]) {
    const r = await pt.execute({ verb: "ppt.match_size", args: { slide: 0, shapes: ["Title 1", "Body 1"], dimension, reference } });
    assert.equal(r.ok, true);
  }

  // normalize_typography
  await assert.rejects(() => pt.execute({ verb: "ppt.normalize_typography", args: { title_size: 0 } }), /positive number/);
  await assert.rejects(() => pt.execute({ verb: "ppt.normalize_typography", args: { body_size: -2 } }), /positive number/);
  const ntBody = await pt.execute({ verb: "ppt.normalize_typography", args: { body_size: 16, body_color: "#222222" } });
  assert.ok(ntBody.shapes_updated >= 1);
  const ntTitle = await pt.execute({ verb: "ppt.normalize_typography", args: { title_size: 28, title_color: "#111111" } });
  assert.ok(ntTitle.shapes_updated >= 1);

  // export_rehearsal_script
  const script = await pt.execute({ verb: "ppt.export_rehearsal_script", args: { words_per_minute: 0 } });
  assert.equal(script.words_per_minute, 130);
  assert.equal(script.total_words, 5);
  assert.equal(script.script[1].title, "Slide 2");
  assert.equal(script.script[2].notes, "");

  // export_rehearsal_script on host without notesSlide reports notes_supported: false and picks TextBox title
  const noNotesDeck = makeDeck({
    withNotes: false,
    slideConfigs: [{ shapes: [makeShape("TextBox 1", "Appendix")] }],
  });
  noNotesDeck.PowerPoint.Slide = class {};
  const ptNoNotes = createPptAdapter({ PowerPoint: noNotesDeck.PowerPoint, office: noNotesDeck.office });
  const noNotesScript = await ptNoNotes.execute({ verb: "ppt.export_rehearsal_script", args: {} });
  assert.equal(noNotesScript.notes_supported, false);
  assert.match(noNotesScript.note, /notes/i);
  assert.equal(noNotesScript.script[0].title, "Appendix");
});

// ────────────────────────────────────────── completeInverse, captureInverse, selection, navigate, preview, withLock

test("completeInverse and captureInverse cover every verb and error/null fallback", async () => {
  const { pt, slides } = makeDeck({
    withNotes: true,
    slideConfigs: [
      {
        notes: "Existing note",
        shapes: [
          makeShape("Title 1", "Hello"),
          makeShape("NoBox", "X", { left: undefined }),
          makeShape("EmptyText", null),
        ],
      },
      {
        notesSlide: { body: null, load() {} },
      },
      {
        notesSlide: null,
      },
    ],
  });

  // completeInverse
  assert.deepEqual(pt.completeInverse({ verb: "ppt.add_slide", result: { index: 2 } }), { verb: "ppt.delete_slide", args: { index: 2 } });
  assert.equal(pt.completeInverse({ verb: "ppt.duplicate_slide", result: {} }), null);
  assert.deepEqual(pt.completeInverse({ verb: "ppt.add_shape", result: { shape: "Rect 1", slide: 0 } }), { verb: "ppt.delete_shape", args: { slide: 0, shape: "Rect 1" } });
  assert.deepEqual(pt.completeInverse({ verb: "ppt.add_text_box", args: { slide: 1 }, result: { shape: "Box 1" } }), { verb: "ppt.delete_shape", args: { slide: 1, shape: "Box 1" } });
  assert.equal(pt.completeInverse({ verb: "ppt.add_table", result: {} }), null);
  assert.equal(pt.completeInverse({ verb: "ppt.set_shape_text", result: {} }), undefined);

  // captureInverse: set_shape_text / set_shape_bullets
  const ciText = await pt.captureInverse({ verb: "ppt.set_shape_text", args: { slide: 0, shape: "EmptyText" } });
  assert.equal(ciText.args.text, "");
  assert.equal(await pt.captureInverse({ verb: "ppt.set_shape_bullets", args: { slide: 99, shape: "Missing" } }), null);

  // captureInverse: set_notes
  const ciNotes0 = await pt.captureInverse({ verb: "ppt.set_notes", args: { slide: 0, text: "New" } });
  assert.equal(ciNotes0.args.text, "Existing note");
  const ciNotes1 = await pt.captureInverse({ verb: "ppt.set_notes", args: { slide: 1, text: "New" } });
  assert.equal(ciNotes1.args.text, "");
  assert.equal(await pt.captureInverse({ verb: "ppt.set_notes", args: { slide: 2, text: "New" } }), null);
  assert.equal(await pt.captureInverse({ verb: "ppt.set_notes", args: { slide: 99, text: "New" } }), null);

  // captureInverse: apply_layout
  const ciLay = await pt.captureInverse({ verb: "ppt.apply_layout", args: { slide: 0, layout: "Blank" } });
  assert.equal(ciLay.args.layout, "Title and Content");
  assert.equal(await pt.captureInverse({ verb: "ppt.apply_layout", args: { slide: 99, layout: "Blank" } }), null);

  // captureInverse: move_slide (with and without from/to)
  assert.deepEqual(await pt.captureInverse({ verb: "ppt.move_slide", args: {} }), { verb: "ppt.move_slide", args: { from: 0, to: 0 } });
  assert.deepEqual(await pt.captureInverse({ verb: "ppt.move_slide", args: { from: 1, to: 2 } }), { verb: "ppt.move_slide", args: { from: 2, to: 1 } });

  // captureInverse: arrange_shape
  const ciArr = await pt.captureInverse({ verb: "ppt.arrange_shape", args: { slide: 0, shape: "Title 1", order: "back" } });
  assert.equal(ciArr.args.at, 0);
  assert.equal(await pt.captureInverse({ verb: "ppt.arrange_shape", args: { slide: 0, shape: "Missing" } }), null);
  assert.equal(await pt.captureInverse({ verb: "ppt.arrange_shape", args: { slide: 99, shape: "Title 1" } }), null);

  // captureInverse: move_shape
  const ciMove = await pt.captureInverse({ verb: "ppt.move_shape", args: { slide: 0, shape: "Title 1", left: 100 } });
  assert.equal(ciMove.args.left, 40);
  assert.equal(await pt.captureInverse({ verb: "ppt.move_shape", args: { slide: 0, shape: "NoBox", left: 100 } }), null);
  assert.equal(await pt.captureInverse({ verb: "ppt.move_shape", args: { slide: 99, shape: "Title 1", left: 100 } }), null);

  // captureInverse + completeInverse: replace_text_everywhere (lossless snapshot restore)
  assert.deepEqual(await pt.captureInverse({ verb: "ppt.replace_text_everywhere", args: { query: "a", replace: "" } }), {
    verb: "ppt.replace_text_everywhere",
    args: { _restore: null },
  });
  assert.deepEqual(
    pt.completeInverse({ verb: "ppt.replace_text_everywhere", result: { before: [{ slide: 0, shape: "Title 1", text: "old" }] } }),
    { verb: "ppt.replace_text_everywhere", args: { _restore: [{ slide: 0, shape: "Title 1", text: "old" }] } },
  );
  assert.deepEqual(pt.completeInverse({ verb: "ppt.replace_text_everywhere", result: { before: [] } }), {
    verb: "ppt.replace_text_everywhere",
    args: { _restore: [] },
  });
  assert.equal(pt.completeInverse({ verb: "ppt.replace_text_everywhere", result: {} }), null);

  // captureInverse: format_shape (all fields present + falsy size/color/align + catch)
  const ciFmt = await pt.captureInverse({
    verb: "ppt.format_shape",
    args: { slide: 0, shape: "Title 1", bold: true, italic: true, size: 24, color: "#FF0000", align: "Center" },
  });
  assert.equal(ciFmt.args.bold, false);
  assert.equal(ciFmt.args.italic, false);
  assert.equal(ciFmt.args.size, 18);
  assert.equal(ciFmt.args.color, "#111111");
  assert.equal(ciFmt.args.align, "Left");

  slides[0].shapes.items[0].textFrame.textRange.font = { bold: false, italic: false, size: 0, color: "" };
  slides[0].shapes.items[0].textFrame.textRange.paragraphFormat = null;
  const ciFmtEmpty = await pt.captureInverse({
    verb: "ppt.format_shape",
    args: { slide: 0, shape: "Title 1", size: 24, color: "#FF0000", align: "Center" },
  });
  assert.equal(ciFmtEmpty, null);
  const ciFmtPartial = await pt.captureInverse({
    verb: "ppt.format_shape",
    args: { slide: 0, shape: "Title 1", bold: true, size: 24, color: "#FF0000", align: "Center" },
  });
  assert.equal(ciFmtPartial.args.bold, false);
  assert.equal(ciFmtPartial.args.size, undefined);
  assert.equal(ciFmtPartial.args.color, undefined);
  assert.equal(ciFmtPartial.args.align, undefined);
  assert.equal(await pt.captureInverse({ verb: "ppt.format_shape", args: { slide: 99, shape: "Title 1", bold: true } }), null);
});

test("selection, navigate, preview, and withLock cover every branch", async () => {
  // selection: missing API, single slide, multiple slides, empty, throwing run
  const noSel = makeDeck({ noGetSelectedSlides: true });
  assert.equal(await noSel.pt.selection(), null);

  const oneSel = makeDeck({ slides: 3, selectedSlideIds: ["slide-0"] });
  assert.equal((await oneSel.pt.selection()).label, "slide 1");

  const multiSel = makeDeck({ slides: 3, selectedSlideIds: ["slide-0", "slide-2"] });
  assert.equal((await multiSel.pt.selection()).label, "slides 1, 3");
  const contigSel = makeDeck({ slides: 3, selectedSlideIds: ["slide-0", "slide-1", "slide-2"] });
  assert.equal((await contigSel.pt.selection()).label, "slides 1–3");

  const emptySel = makeDeck({ slides: 2, selectedSlideIds: ["unknown-id"] });
  assert.equal(await emptySel.pt.selection(), null);

  const throwSel = makeDeck({ throwRun: true });
  assert.equal(await throwSel.pt.selection(), null);

  // navigate: invalid anchor, out-of-bounds slide, slide-only, slide+shape (setSelectedShapes & select fallback), missing shape
  const nav = makeDeck({ slides: 2 });
  await nav.pt.navigate("word:0");
  await nav.pt.navigate(null);
  await nav.pt.navigate("ppt:99");
  await nav.pt.navigate("ppt:0");
  await nav.pt.navigate("ppt:0/Title 1");
  assert.deepEqual(nav.slides[0]._selectedShapeIds, ["id-Title 1"]);
  await nav.pt.navigate("ppt:0/Nonexistent");

  const navFallback = makeDeck({ slides: 2, noSetSelectedShapes: true, noSetSelectedSlides: true });
  await navFallback.pt.navigate("ppt:0/Title 1");
  assert.equal(navFallback.slides[0].shapes.items[0]._selected, true);

  // preview and withLock (both resolve and reject)
  assert.equal(nav.pt.preview({ preview: "Add slide" }), "Add slide");
  const v = await nav.pt.withLock(async () => 42);
  assert.equal(v, 42);
  await assert.rejects(() => nav.pt.withLock(async () => { throw new Error("fail lock"); }), /fail lock/);
  const afterReject = await nav.pt.withLock(async () => "recovered");
  assert.equal(afterReject, "recovered");
});

test("ppt.read_slides batch reader covers empty, default, explicit ranges, errors, and per-slide isolation", async () => {
  const { VERBS } = await import("../src/core/catalogue.js");
  assert.equal(VERBS["ppt.read_slides"].preview({}), "Read slides 1–10");
  assert.equal(VERBS["ppt.read_slides"].preview({ from: 5, to: 14 }), "Read slides 6–15");

  // Empty deck
  const empty = makeDeck({ slides: 0 });
  assert.deepEqual(await empty.pt.execute({ verb: "ppt.read_slides", args: {} }), { count: 0, from: 0, to: -1, slides: [] });

  // Multi-slide deck (25 slides): default 10-slide chunk returns next_from
  const big = makeDeck({ slides: 25 });
  const firstBatch = await big.pt.execute({ verb: "ppt.read_slides", args: {} });
  assert.equal(firstBatch.count, 25);
  assert.equal(firstBatch.from, 0);
  assert.equal(firstBatch.to, 9);
  assert.equal(firstBatch.slides.length, 10);
  assert.equal(firstBatch.next_from, 10);

  // Explicit final chunk omits next_from and clamps `to` to total - 1
  const tail = await big.pt.execute({ verb: "ppt.read_slides", args: { from: 20, to: 30, include_notes: true } });
  assert.equal(tail.from, 20);
  assert.equal(tail.to, 24);
  assert.equal(tail.slides.length, 5);
  assert.equal(tail.next_from, undefined);

  // Validation: invalid bounds and > 20 slides refused
  await assert.rejects(() => big.pt.execute({ verb: "ppt.read_slides", args: { from: -1, to: 2 } }), /valid slide indexes/);
  await assert.rejects(() => big.pt.execute({ verb: "ppt.read_slides", args: { from: 5, to: 2 } }), /valid slide indexes/);
  await assert.rejects(() => big.pt.execute({ verb: "ppt.read_slides", args: { from: 0, to: 24 } }), /at most 20 slides/);

  // Per-slide isolation: if one slide throws inside read_slide, sibling slides still succeed
  const flaky = makeDeck({ slides: 3 });
  const origSync = flaky.PowerPoint.run;
  let calls = 0;
  flaky.PowerPoint.run = async (fn) => {
    calls += 1;
    if (calls === 3) throw new Error("slide 1 sync boom"); // 1=total count, 2=slide 0, 3=slide 1
    if (calls === 4) throw "string boom"; // slide 2 non-Error throw
    return origSync(fn);
  };
  const partial = await flaky.pt.execute({ verb: "ppt.read_slides", args: { from: 0, to: 2 } });
  assert.equal(partial.slides.length, 3);
  assert.equal(partial.slides[0].error, undefined);
  assert.match(partial.slides[1].error, /slide 1 sync boom/);
  assert.match(partial.slides[2].error, /string boom/);
});

test("ppt.set_slide_background warns on dark background behind existing text and coverReport catches tables and images", async () => {
  // Dark background behind existing text (plus a textless picture) -> contrast_warning
  const darkWithText = makeDeck({
    slideConfigs: [
      {
        shapes: [
          makeShape("Title 1", "Executive Overview", { left: 40, top: 40, width: 600, height: 60, fill: { type: "NoFill", foregroundColor: null } }),
          makeShape("WhiteCard", "Readable on white card", { left: 40, top: 120, width: 300, height: 60, fill: { type: "Solid", foregroundColor: "#FFFFFF" } }),
          makeShape("Pic 1", "", { type: "Image", left: 40, top: 200, width: 100, height: 100, textFrame: null }),
        ],
      },
    ],
  });
  const bgWarn = await darkWithText.pt.execute({ verb: "ppt.set_slide_background", args: { slide: 0, color: "#0B2545" } });
  assert.equal(bgWarn.recommended_text_color, "#FFFFFF");
  assert.match(bgWarn.contrast_warning, /Dark background #0B2545.*Title 1/);

  // Dark background on blank slide (no text shapes) -> no contrast_warning
  const darkBlank = makeDeck({ slides: 1 });
  darkBlank.slides[0].shapes.items = [];
  const bgBlank = await darkBlank.pt.execute({ verb: "ppt.set_slide_background", args: { slide: 0, color: "#0B2545" } });
  assert.equal(bgBlank.contrast_warning, undefined);

  // Light background -> no contrast_warning
  const lightDeck = makeDeck({ slides: 1 });
  const bgLight = await lightDeck.pt.execute({ verb: "ppt.set_slide_background", args: { slide: 0, color: "#F8FAFC" } });
  assert.equal(bgLight.contrast_warning, undefined);

  // coverReport catches covering a table ([table]) and an image ([image]) while ignoring bare textless geometry & zero-box shapes
  const overlapDeck = makeDeck({
    slideConfigs: [
      {
        shapes: [
          makeShape("NoBox", "Hidden", { left: NaN, top: NaN, width: NaN, height: NaN }),
          makeShape("Table 1", "", { type: "Table", left: 40, top: 100, width: 400, height: 200, textFrame: null }),
          makeShape("Picture 1", "", { type: "Image", left: 500, top: 100, width: 300, height: 200, textFrame: null }),
          makeShape("Decor 1", "", { type: "GeometricShape", left: 40, top: 100, width: 800, height: 200 }),
        ],
      },
    ],
  });
  const cov = await overlapDeck.pt.execute({
    verb: "ppt.add_shape",
    args: { slide: 0, shape: "rectangle", left: 40, top: 100, width: 760, height: 200, fill: "#FFFFFF" },
  });
  assert.ok(cov.covers.some((c) => c.name === "Table 1" && c.text === "[table]"), JSON.stringify(cov.covers));
  assert.ok(cov.covers.some((c) => c.name === "Picture 1" && c.text === "[image]"), JSON.stringify(cov.covers));
  assert.ok(!cov.covers.some((c) => c.name === "Decor 1"));

  // deck_audit catches image-over-bullets overlap and empty body placeholders behind added shapes
  const auditDeck = makeDeck({
    slideConfigs: [
      {
        shapes: [
          makeShape("Title 1", "Q3 Results", { left: 40, top: 20, width: 800, height: 60 }),
          makeShape("Content Placeholder 2", "", { left: 40, top: 120, width: 600, height: 300 }),
          makeShape("Body Text", "Bullet one\nBullet two", { left: 40, top: 120, width: 500, height: 260 }),
          makeShape("Chart Picture", "", { type: "Image", left: 40, top: 120, width: 500, height: 260, textFrame: null }),
        ],
      },
      {
        // Blank slide with a top-band TextBox title -> NOT flagged as untitled!
        shapes: [
          makeShape("TextBox 1", "Q4 Performance Overview", { left: 40, top: 24, width: 700, height: 50 }),
        ],
      },
    ],
  });
  const audited = await auditDeck.pt.execute({ verb: "ppt.deck_audit", args: {} });
  assert.deepEqual(audited.untitled_slides, []);
  assert.ok(audited.overlaps.some((o) => o.shapes.includes("Chart Picture") && o.shapes.includes("Body Text")), JSON.stringify(audited.overlaps));
  assert.ok(audited.placeholders.some((p) => p.shape === "Content Placeholder 2"), JSON.stringify(audited.placeholders));
});
