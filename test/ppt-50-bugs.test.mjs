// Comprehensive regression tests for all 50 PowerPoint complex-workflow bug fixes.

import assert from "node:assert/strict";
import test from "node:test";
import { createPptAdapter, deckSpan, DECK } from "../src/hosts/powerpoint/index.js";
import { chartSpec, chartSvg, compact, niceTicks, rasterize, scaleValue } from "../src/hosts/powerpoint/chart.js";
import { VERBS } from "../src/core/catalogue.js";
import { CODES } from "../src/core/errors.js";
import { installBrowser } from "../support/fake-dom.mjs";

// ────────────────────────────────────────── reusable rich PowerPoint mock

function makeRichShape(name, text = "", opts = {}) {
  const id = "id" in opts ? opts.id : `id-${name}-${Math.random().toString(36).slice(2, 6)}`;
  const font = {
    bold: "bold" in opts ? opts.bold : false,
    italic: "italic" in opts ? opts.italic : false,
    size: opts.size ?? 18,
    color: "fontColor" in opts ? opts.fontColor : "#000000",
  };
  const bulletFormat = { visible: opts.bulletVisible ?? false };
  const paragraphFormat = {
    horizontalAlignment: opts.align ?? "Left",
    bulletFormat,
    indentLevel: opts.indentLevel ?? 0,
  };
  const subLevels = opts.subLevels ?? {};
  const textRange = {
    text,
    font,
    paragraphFormat,
    getSubstring(start, len) {
      if (opts.throwSubstring) throw new Error("no substring");
      const key = `${start}:${len}`;
      return {
        load() {},
        paragraphFormat: {
          get indentLevel() {
            return subLevels[key] ?? 0;
          },
          set indentLevel(v) {
            subLevels[key] = v;
          },
        },
      };
    },
  };
  const fillObj =
    opts.fill === null
      ? null
      : {
          type: opts.fillType ?? "NoFill",
          foregroundColor: opts.fillColor ?? null,
          transparency: opts.transparency ?? 0,
          setSolidColor(c) {
            this.type = "Solid";
            this.foregroundColor = c;
          },
          clear() {
            this.type = "NoFill";
            this.foregroundColor = null;
          },
          ...(opts.fill ?? {}),
        };
  const shape = {
    id,
    name,
    type: opts.type ?? "GeometricShape",
    left: "left" in opts ? opts.left : 40,
    top: "top" in opts ? opts.top : 40,
    width: "width" in opts ? opts.width : 300,
    height: "height" in opts ? opts.height : 60,
    fill: fillObj,
    lineFormat: { visible: false, color: "#000000", weight: 1, ...(opts.lineFormat ?? {}) },
    textFrame:
      opts.textFrame === null
        ? null
        : {
            wordWrap: false,
            autoSizeSetting: null,
            verticalAlignment: "Top",
            textRange,
          },
    _deleted: false,
    _selected: false,
    _subLevels: subLevels,
    load(props) {
      if (opts.onLoad) opts.onLoad(props, shape);
    },
    delete() {
      shape._deleted = true;
      if (opts.onDelete) opts.onDelete(shape);
    },
    select() {
      shape._selected = true;
    },
    setZOrder: opts.noZOrder
      ? undefined
      : (order) => {
          if (opts.onZOrder) opts.onZOrder(shape, order);
        },
  };
  if (opts.group) shape.group = opts.group;
  if (opts.getTable) shape.getTable = opts.getTable;
  return shape;
}

function makeRichTable(name, grid, opts = {}) {
  const cells = grid.map((row) =>
    row.map((txt) => ({
      text: txt,
      isNullObject: false,
      fill: opts.noCellFill
        ? null
        : {
            color: null,
            setSolidColor(c) {
              this.color = c;
            },
          },
      font: opts.noCellFont ? null : { color: null, bold: false, size: 12 },
      load() {},
    })),
  );
  const table = {
    rowCount: opts.rowCount ?? grid.length,
    columnCount: opts.columnCount ?? (grid[0]?.length ?? 0),
    get values() {
      if (opts.throwValues) throw new Error("values unsupported");
      return cells.map((r) => r.map((c) => c.text));
    },
    set values(v) {
      v.forEach((row, r) => row.forEach((txt, c) => {
        if (cells[r]?.[c]) cells[r][c].text = txt;
      }));
    },
    load(props) {
      if (opts.throwValues && props === "values") throw new Error("values unsupported");
      if (opts.throwRowCount && Array.isArray(props) && props.includes("rowCount")) throw new Error("no counts");
    },
    getCellOrNullObject: opts.noGetCell
      ? undefined
      : (r, c) => {
          if (opts.merged?.(r, c) || !cells[r]?.[c]) return { isNullObject: true, load() {} };
          return cells[r][c];
        },
  };
  return makeRichShape(name, "", {
    type: "Table",
    textFrame: null,
    left: opts.left ?? 40,
    top: opts.top ?? 120,
    width: opts.width ?? 400,
    height: opts.height ?? 160,
    ...opts,
    getTable: () => table,
  });
}

function makeRichDeck(opts = {}) {
  const masters = opts.masters ?? [
    {
      id: "m0",
      name: "Default Master",
      layouts: {
        items: [
          { id: "l-title", name: "Title Slide" },
          { id: "l-content", name: "Title and Content" },
          { id: "l-blank", name: "Blank" },
        ],
        load() {},
      },
      themeColorScheme: {
        getThemeColor(name) {
          const map = { Accent1: "#2563EB", Accent2: "#059669", Accent3: "#D97706", Dark1: "#111827", Light1: "#FFFFFF" };
          return { value: map[name] ?? "#64748B" };
        },
      },
      load() {},
    },
  ];
  let shapeSeq = 0;
  let slideSeq = 0;
  const makeSlide = (cfg = {}) => {
    const id = "id" in cfg ? cfg.id : `slide-${slideSeq++}`;
    const items = (cfg.shapes ?? [makeRichShape("Title 1", "Slide Title"), makeRichShape("Content Placeholder 2", "Body text", { top: 120 })]).slice();
    const wire = (sh) => {
      sh.delete = () => {
        sh._deleted = true;
        const idx = items.indexOf(sh);
        if (idx >= 0) items.splice(idx, 1);
      };
      if (sh.setZOrder) {
        sh.setZOrder = (order) => {
          const idx = items.indexOf(sh);
          if (idx < 0) return;
          items.splice(idx, 1);
          if (order === "SendToBack") items.unshift(sh);
          else if (order === "BringToFront") items.push(sh);
          else if (order === "SendBackward") items.splice(Math.max(0, idx - 1), 0, sh);
          else if (order === "BringForward") items.splice(Math.min(items.length, idx + 1), 0, sh);
        };
      }
      return sh;
    };
    items.forEach(wire);
    const slide = {
      id,
      layout: { id: cfg.layoutId ?? "l-content", name: cfg.layoutName ?? "Title and Content", load() {} },
      slideMaster: cfg.slideMaster === null ? undefined : { id: cfg.masterId ?? masters[0].id, load() { if (cfg.throwMasterLoad) throw new Error("master load failed"); } },
      notesSlide:
        "notesSlide" in cfg
          ? cfg.notesSlide
          : {
              body: { text: cfg.notes ?? "" },
              load() {},
            },
      shapes: {
        items,
        load(props) {
          if (cfg.onShapesLoad) cfg.onShapesLoad(props);
        },
        addTextBox: cfg.noAddTextBox
          ? undefined
          : (text, box) => {
              if (cfg.onAddShape) cfg.onAddShape("textBox", items.length);
              const sh = wire(makeRichShape(`TextBox ${++shapeSeq}`, text, { ...box, id: `sh-${shapeSeq}` }));
              items.push(sh);
              return sh;
            },
        addGeometricShape: (type, box) => {
          if (cfg.onAddShape) cfg.onAddShape(type, items.length);
          const sh = wire(makeRichShape(`${type} ${++shapeSeq}`, "", { ...box, id: `sh-${shapeSeq}` }));
          items.push(sh);
          return sh;
        },
        addLine: (_kind, box) => {
          const sh = wire(makeRichShape(`Line ${++shapeSeq}`, "", { ...box, type: "Line", textFrame: null, id: `sh-${shapeSeq}` }));
          items.push(sh);
          return sh;
        },
        addTable: (rows, cols, options) => {
          const grid = options?.values ?? Array.from({ length: rows }, () => Array.from({ length: cols }, () => ""));
          const sh = wire(makeRichTable(`Table ${++shapeSeq}`, grid, { ...options, id: `sh-${shapeSeq}` }));
          sh._options = options;
          items.push(sh);
          return sh;
        },
      },
      applyLayout(lay) {
        slide.layout = { id: lay.id, name: lay.name, load() {} };
      },
      exportAsBase64() {
        return { value: "BASE64SLIDE" };
      },
      getImageAsBase64({ width }) {
        return { value: `PNG_${width}` };
      },
      delete() {
        const idx = slides.indexOf(slide);
        if (idx >= 0) slides.splice(idx, 1);
      },
      moveTo: opts.noMoveTo
        ? undefined
        : (to) => {
            const idx = slides.indexOf(slide);
            if (idx < 0) return;
            slides.splice(idx, 1);
            slides.splice(to, 0, slide);
          },
      setSelectedShapes: cfg.noSetSelectedShapes
        ? undefined
        : (ids) => {
            if (cfg.throwSetSelectedShapes) throw new Error("cannot select shape");
            slide._selectedShapeIds = ids;
          },
    };
    return slide;
  };

  const slides = (opts.slideConfigs ?? [{}]).map(makeSlide);
  let selectedSlideIds = opts.selectedSlideIds ?? [slides[0]?.id].filter(Boolean);
  let selectedShapes = opts.selectedShapes ?? [];
  const addedArgs = [];

  const presentation = {
    pageSetup: opts.pageSetup ?? { slideWidth: 960, slideHeight: 540, load() {} },
    slides: {
      items: slides,
      load() {},
      add(addOpts = {}) {
        addedArgs.push(addOpts);
        const allLays = masters.flatMap((m) => m.layouts.items);
        const lay = allLays.find((l) => l.id === addOpts.layoutId) ?? allLays[0];
        const cfg = opts.onSlideAdd ? opts.onSlideAdd(lay, addOpts) : {};
        slides.push(makeSlide({ layoutId: lay.id, layoutName: lay.name, masterId: addOpts.slideMasterId, ...cfg }));
      },
    },
    slideMasters: {
      items: masters,
      load: opts.noMasterLoad ? undefined : () => {},
      getItemAt: (i) => masters[i],
    },
    insertSlidesFromBase64(_b64, { targetSlideId } = {}) {
      const idx = slides.findIndex((s) => s.id === targetSlideId);
      const copy = makeSlide({ id: `dup-${slideSeq++}` });
      slides.splice(idx + 1, 0, copy);
    },
    setSelectedSlides(ids) {
      selectedSlideIds = ids;
    },
    getSelectedSlides() {
      return { items: selectedSlideIds.map((id) => ({ id })), load() {} };
    },
    getSelectedShapes() {
      return { items: selectedShapes, load() {} };
    },
  };

  const office = {
    context: {
      document: {
        setSelectedDataAsync(_b64, _opts, cb) {
          const targetSlide = slides.find((s) => s.id === selectedSlideIds[0]) ?? slides[0];
          const nextNum = ++shapeSeq;
          const pic = makeRichShape(opts.dupImageName ? "Picture 1" : `Picture ${nextNum}`, "", {
            type: "Image",
            textFrame: null,
            left: _opts.imageLeft ?? 100,
            top: _opts.imageTop ?? 100,
            width: _opts.imageWidth ?? 200,
            height: _opts.imageHeight ?? 150,
            id: `img-${nextNum}`,
          });
          pic.delete = () => {
            const idx = targetSlide.shapes.items.indexOf(pic);
            if (idx >= 0) targetSlide.shapes.items.splice(idx, 1);
          };
          targetSlide.shapes.items.push(pic);
          cb({ status: "succeeded" });
        },
      },
    },
  };

  const PowerPoint = {
    async run(fn) {
      return fn({
        presentation,
        async sync() {
          if (opts.onSync) opts.onSync();
        },
      });
    },
  };

  const pt = createPptAdapter({
    PowerPoint,
    office,
    documentUrl: opts.documentUrl ?? null,
    rasterize: opts.rasterize ?? (async () => "QUFBQQ=="),
  });
  return { pt, slides, presentation, addedArgs, setSelectedShapes: (s) => { selectedShapes = s; } };
}

// ────────────────────────────────────────── Bugs 1–5: deckSpan, font size, tableCells, fitFontSize, targetIndex

test("Bugs 1–5: deckSpan validation, normaliseFontSize, tableCells header banding, fitFontSize height/newlines, and requireSlideIndex", async () => {
  // Bug 1: deckSpan rejects floats, negatives, and empty strings before clamping
  assert.throws(() => deckSpan(10, { from: -1 }), (e) => e.code === CODES.INVALID);
  assert.throws(() => deckSpan(10, { from: 1.5 }), (e) => e.code === CODES.INVALID);
  assert.throws(() => deckSpan(10, { from: "" }), (e) => e.code === CODES.INVALID);
  assert.throws(() => deckSpan(10, { to: -1 }), (e) => e.code === CODES.INVALID);
  assert.throws(() => deckSpan(10, { to: 2.5 }), (e) => e.code === CODES.INVALID);
  assert.throws(() => deckSpan(10, { to: "" }), (e) => e.code === CODES.INVALID);
  assert.deepEqual(deckSpan(10, { from: "1", to: "3" }), { from: 1, to: 3, whole: false });

  const { pt, slides } = makeRichDeck();

  // Bug 2: normaliseFontSize rejects out-of-range/NaN/boolean, treats null/"" as omitted
  for (const bad of [0, -5, 4001, NaN, true, "huge"]) {
    await assert.rejects(() => pt.execute({ verb: "ppt.format_shape", args: { slide: 0, shape: "Title 1", size: bad } }), (e) => e.code === CODES.INVALID);
    await assert.rejects(() => pt.execute({ verb: "ppt.add_text_box", args: { slide: 0, text: "Hi", font_size: bad } }), (e) => e.code === CODES.INVALID);
    await assert.rejects(() => pt.execute({ verb: "ppt.add_shape", args: { slide: 0, shape: "rectangle", text: "Hi", left: 40, top: 40, font_size: bad } }), (e) => e.code === CODES.INVALID);
    await assert.rejects(() => pt.execute({ verb: "ppt.add_table", args: { slide: 0, rows: 2, cols: 2, font_size: bad } }), (e) => e.code === CODES.INVALID);
  }
  const okNull = await pt.execute({ verb: "ppt.add_text_box", args: { slide: 0, text: "Null size", font_size: null, left: 40, top: 300 } });
  assert.ok(okNull.shape);
  const okEmpty = await pt.execute({ verb: "ppt.format_shape", args: { slide: 0, shape: "Title 1", size: "" } });
  assert.equal(okEmpty.shape, "Title 1");

  // Bug 3: tableCells band_fill never paints header row 0 when header_fill is omitted
  const tblRes = await pt.execute({ verb: "ppt.add_table", args: { slide: 0, rows: 4, cols: 2, band_fill: "#EEF2FF" } });
  const tbl = slides[0].shapes.items.find((s) => s.name === tblRes.shape);
  assert.equal(tbl._options.specificCellProperties[0][0].fill, undefined, "header row 0 not banded");
  assert.equal(tbl._options.specificCellProperties[1][0].fill, undefined, "row 1 unbanded");
  assert.equal(tbl._options.specificCellProperties[2][0].fill.color, "#EEF2FF", "row 2 banded");

  // Bug 4: fitFontSize accounts for \n line breaks and height
  const multiLine = await pt.execute({
    verb: "ppt.add_shape",
    args: { slide: 0, shape: "rectangle", text: "A\nB\nC\nD\nE", left: 500, top: 200, width: 200, height: 60 },
  });
  assert.ok(multiLine.font_size < 18, `expected height-shrunk font size, got ${multiLine.font_size}`);

  // Bug 5: requireSlideIndex throws CODES.INVALID for missing/negative/float, and add_chart validates BEFORE rendering
  let rasterCalled = false;
  const dChart = makeRichDeck({ rasterize: async () => { rasterCalled = true; return "QUFBQQ=="; } });
  for (const badSlide of [undefined, null, -1, 1.5, "", "abc"]) {
    await assert.rejects(
      () => dChart.pt.execute({ verb: "ppt.add_chart", args: { slide: badSlide, chart_type: "column", categories: ["A"], series: [{ values: [1] }] } }),
      (e) => e.code === CODES.INVALID,
    );
  }
  assert.equal(rasterCalled, false, "add_chart never renders when slide index is invalid");
});

// ────────────────────────────────────────── Bugs 6–12: outline, read_slide truncation, booleans, multi-master, notes guards, find_text max, capture_slide width

test("Bugs 6–12: outline chrome filter/3 candidates, read_slide truncation, boolean parsing, multi-master layouts, notesSlide guards, find_text max, capture_slide width", async () => {
  // Bug 6: titleCandidates skips CHROME_OR_MEDIA and readOutlineChunk tries up to 3 candidates
  const d6 = makeRichDeck({
    slideConfigs: [
      {
        shapes: [
          makeRichShape("Footer Placeholder 1", "Confidential Footer"),
          makeRichShape("Date Placeholder 2", "2026-12-07"),
          makeRichShape("Title 1", ""),
          makeRichShape("Subtitle 2", "Actual Deck Heading"),
        ],
      },
    ],
  });
  const snap = await d6.pt.execute({ verb: "ppt.snapshot", args: {} });
  assert.equal(snap.outline[0].title, "Actual Deck Heading");

  // Bug 7: read_slide reports total_shapes and truncated: true when > 40 shapes
  const manyShapes = Array.from({ length: 45 }, (_, i) => makeRichShape(`S${i}`, `Text ${i}`));
  const d7 = makeRichDeck({ slideConfigs: [{ shapes: manyShapes }] });
  const rs = await d7.pt.execute({ verb: "ppt.read_slide", args: { index: 0 } });
  assert.equal(rs.shapes.length, 40);
  assert.equal(rs.total_shapes, 45);
  assert.equal(rs.truncated, true);

  // Bug 8: include_notes and send_to_back parsed via asBoolean ("false" is false, invalid throws)
  const d8 = makeRichDeck({ slideConfigs: [{ notes: "Secret note" }] });
  const rNoNotes = await d8.pt.execute({ verb: "ppt.read_slide", args: { index: 0, include_notes: "false" } });
  assert.equal(rNoNotes.notes, null);
  const rsNoNotes = await d8.pt.execute({ verb: "ppt.read_slides", args: { from: 0, to: 0, include_notes: "false" } });
  assert.equal(rsNoNotes.slides[0].notes, null);
  const shFront = await d8.pt.execute({ verb: "ppt.add_shape", args: { slide: 0, shape: "rectangle", left: 500, top: 300, width: 100, height: 60, send_to_back: "false" } });
  assert.equal(shFront.order, undefined);
  await assert.rejects(() => d8.pt.execute({ verb: "ppt.add_shape", args: { slide: 0, shape: "rectangle", left: 500, top: 300, send_to_back: "maybe" } }), (e) => e.code === CODES.INVALID);

  // Bug 9: Multi-master layouts in list_layouts, read_theme, add_slide, apply_layout, and apply_layout Undo
  const masters = [
    {
      id: "m1",
      name: "Corporate",
      layouts: { items: [{ id: "m1-title", name: "Title Slide" }, { id: "m1-shared", name: "Section" }], load() {} },
      themeColorScheme: { getThemeColor: () => ({ value: "#112233" }) },
      load() {},
    },
    {
      id: "m2",
      name: "Dark Appendix",
      layouts: { items: [{ id: "m2-shared", name: "Section" }, { id: "m2-dark", name: "Dark Cover" }], load() {} },
      load() {},
    },
  ];
  const d9 = makeRichDeck({
    masters,
    slideConfigs: [{ masterId: "m2", layoutId: "m2-dark", layoutName: "Dark Cover" }],
  });
  const listed = await d9.pt.execute({ verb: "ppt.list_layouts", args: {} });
  assert.equal(listed.layouts.length, 4);
  assert.equal(listed.layouts[3].master, "Dark Appendix");
  const theme = await d9.pt.execute({ verb: "ppt.read_theme", args: {} });
  assert.equal(theme.masters.length, 2);
  assert.ok(theme.layouts.includes("Dark Cover"));
  await d9.pt.execute({ verb: "ppt.add_slide", args: { layout: "Dark Cover", title: "Cover" } });
  assert.deepEqual(d9.addedArgs[0], { layoutId: "m2-dark", slideMasterId: "m2" });
  // apply_layout prefers slide's own master m2 for shared name "Section", and Undo preserves m2/m2-dark
  const invLay = await d9.pt.captureInverse({ verb: "ppt.apply_layout", args: { slide: 0, layout: "Section" } });
  assert.equal(invLay.args.layout_id, "m2-dark");
  assert.equal(invLay.args.master_id, "m2");
  await d9.pt.execute({ verb: "ppt.apply_layout", args: { slide: 0, layout: "Section" } });
  assert.equal(d9.slides[0].layout.id, "m2-shared");
  await d9.pt.execute(invLay);
  assert.equal(d9.slides[0].layout.id, "m2-dark");
  // Also cover slideMaster.load throwing in apply_layout and captureInverse
  const d9Err = makeRichDeck({ masters, slideConfigs: [{ masterId: "m2", layoutId: "m2-dark", layoutName: "Dark Cover", throwMasterLoad: true }] });
  assert.ok(await d9Err.pt.captureInverse({ verb: "ppt.apply_layout", args: { slide: 0, layout: "Section" } }));
  assert.equal((await d9Err.pt.execute({ verb: "ppt.apply_layout", args: { slide: 0, layout: "Title Slide" } })).layout, "Title Slide");

  // Bug 10: runtime notesSlide failure guarded in read_notes, set_notes, and add_slide (still moves to position!)
  const d10 = makeRichDeck({
    slideConfigs: [
      { notesSlide: { body: { text: "ok" }, load() { throw new Error("runtime notes fail"); } } },
      { notesSlide: { body: { set text(_) { throw new Error("write fail"); } }, load() {} } },
    ],
    onSlideAdd: () => ({ notesSlide: { body: { set text(_) { throw new Error("notes boom"); } }, load() {} } }),
  });
  await assert.rejects(() => d10.pt.execute({ verb: "ppt.read_notes", args: { index: 0 } }), (e) => e.code === CODES.UNSUPPORTED);
  await assert.rejects(() => d10.pt.execute({ verb: "ppt.set_notes", args: { slide: 1, text: "hello" } }), (e) => e.code === CODES.UNSUPPORTED);
  const added = await d10.pt.execute({ verb: "ppt.add_slide", args: { layout: "Title and Content", title: "Moved", notes: "Will fail", position: 0 } });
  assert.equal(added.index, 0, "slide was still positioned even though notes write failed");
  assert.match(added.notes, /not written/);

  // Bug 11: find_text max validation
  for (const badMax of [0, -1, 1.5, NaN, "abc", ""]) {
    await assert.rejects(() => d8.pt.execute({ verb: "ppt.find_text", args: { query: "Title", max: badMax } }), (e) => e.code === CODES.INVALID);
  }
  const okMax = await d8.pt.execute({ verb: "ppt.find_text", args: { query: "Title", max: "5" } });
  assert.equal(okMax.hits.length, 1);

  // Bug 12: capture_slide width validation
  for (const badW of [0, 32, -100, NaN, "", true]) {
    await assert.rejects(() => d8.pt.execute({ verb: "ppt.capture_slide", args: { index: 0, width: badW } }), (e) => e.code === CODES.INVALID);
  }
  const cap = await d8.pt.execute({ verb: "ppt.capture_slide", args: { index: 0, width: 3000.4 } });
  assert.equal(cap.width, 2048);
});

// ────────────────────────────────────────── Bugs 13–20: add_slide bullets/placeholders/position, delete_slide, move_slide, text:0, geometry bounds, arrange_shape

test("Bugs 13–20: add_slide bullets/placeholders/position, delete_slide index, move_slide to, text:0, geometry bounds, arrange_shape", async () => {
  // Bug 13: non-array bullets rejected BEFORE slides.add(); bulletFormat.visible enabled on bodyShape
  const d13 = makeRichDeck({
    onSlideAdd: () => ({
      shapes: [makeRichShape("Title 1", ""), makeRichShape("Content Placeholder 1", "")],
    }),
  });
  await assert.rejects(() => d13.pt.execute({ verb: "ppt.add_slide", args: { layout: "Title and Content", bullets: "not-array" } }), (e) => e.code === CODES.INVALID);
  assert.equal(d13.slides.length, 1, "no orphan slide created on invalid bullets");
  const added13 = await d13.pt.execute({ verb: "ppt.add_slide", args: { layout: "Title and Content", title: 0, bullets: ["One", "Two"] } });
  assert.equal(added13.title, "0", "Bug 18: title: 0 preserved");
  const body13 = d13.slides[1].shapes.items[1];
  assert.equal(body13.textFrame.textRange.paragraphFormat.bulletFormat.visible, true);

  // Bug 14: bullet-only add_slide without Title placeholder does NOT steal Content Placeholder 1
  const d14 = makeRichDeck({
    onSlideAdd: () => ({
      shapes: [makeRichShape("Content Placeholder 1", "")],
    }),
  });
  const added14 = await d14.pt.execute({ verb: "ppt.add_slide", args: { layout: "Title and Content", bullets: ["Alpha", "Beta"] } });
  assert.equal(added14.placed_as, undefined, "used Content Placeholder 1 directly instead of stealing it as title");
  assert.equal(d14.slides[1].shapes.items[0].textFrame.textRange.text, "Alpha\rBeta");

  // Bug 15: strict position validation + position_note when moveTo unavailable
  const d15 = makeRichDeck({ noMoveTo: true });
  for (const badPos of [-1, 1.5, "", "abc"]) {
    await assert.rejects(() => d15.pt.execute({ verb: "ppt.add_slide", args: { layout: "Blank", position: badPos } }), (e) => e.code === CODES.INVALID);
    await assert.rejects(() => d15.pt.execute({ verb: "ppt.duplicate_slide", args: { index: 0, position: badPos } }), (e) => e.code === CODES.INVALID);
  }
  const addNoMove = await d15.pt.execute({ verb: "ppt.add_slide", args: { layout: "Blank", position: "0" } });
  assert.match(addNoMove.position_note, /PowerPointApi 1\.8/);

  // Bug 16: delete_slide returns 0-based index alongside deleted: index + 1
  const del = await d15.pt.execute({ verb: "ppt.delete_slide", args: { index: 1 } });
  assert.deepEqual(del, { index: 1, deleted: 2 });

  // Bug 17: move_slide rejects null/""/negatives/floats for `to`
  for (const badTo of [undefined, null, "", -1, 1.5, "bad"]) {
    await assert.rejects(() => d13.pt.execute({ verb: "ppt.move_slide", args: { from: 0, to: badTo } }), (e) => e.code === CODES.INVALID);
  }

  // Bug 18: text: 0 preserved in set_shape_text, add_text_box, add_shape, set_notes; color/text_color aliases; addTextBox check
  await d13.pt.execute({ verb: "ppt.set_shape_text", args: { slide: 0, shape: "Title 1", text: 0 } });
  assert.equal(d13.slides[0].shapes.items[0].textFrame.textRange.text, "0");
  await d13.pt.execute({ verb: "ppt.set_notes", args: { slide: 0, text: 0 } });
  assert.equal(d13.slides[0].notesSlide.body.text, "0");
  const tbZero = await d13.pt.execute({ verb: "ppt.add_text_box", args: { slide: 0, text: 0, text_color: "#112233", left: 40, top: 300, width: 100, height: 40 } });
  assert.equal(tbZero.text, "0");
  const shZero = await d13.pt.execute({ verb: "ppt.add_shape", args: { slide: 0, shape: "rectangle", text: 0, color: "#112233", left: 200, top: 300, width: 100, height: 40 } });
  assert.equal(d13.slides[0].shapes.items.find((s) => s.name === shZero.shape).textFrame.textRange.text, "0");
  const dNoTb = makeRichDeck({ slideConfigs: [{ noAddTextBox: true }] });
  await assert.rejects(() => dNoTb.pt.execute({ verb: "ppt.add_text_box", args: { slide: 0, text: "Hi" } }), (e) => e.code === CODES.UNSUPPORTED);

  // Bug 19: shape geometry bounds in add_text_box, add_shape, move_shape
  await assert.rejects(() => d13.pt.execute({ verb: "ppt.add_text_box", args: { slide: 0, text: "x", left: "", top: 40 } }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => d13.pt.execute({ verb: "ppt.add_text_box", args: { slide: 0, text: "x", width: 0, height: 40 } }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => d13.pt.execute({ verb: "ppt.add_text_box", args: { slide: 0, text: "x", left: 800, top: 40, width: 300, height: 40 } }), (e) => e.code === CODES.BOUNDS);
  await assert.rejects(() => d13.pt.execute({ verb: "ppt.add_shape", args: { slide: 0, shape: "rectangle", left: 40, top: 40, width: 0, height: 50 } }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => d13.pt.execute({ verb: "ppt.add_shape", args: { slide: 0, shape: "line", left: 40, top: 40, width: 0, height: 0 } }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => d13.pt.execute({ verb: "ppt.add_shape", args: { slide: 0, shape: "rectangle", left: 900, top: 40, width: 160, height: 80 } }), (e) => e.code === CODES.BOUNDS);
  await assert.rejects(() => d13.pt.execute({ verb: "ppt.move_shape", args: { slide: 0, shape: "Title 1", width: 0 } }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => d13.pt.execute({ verb: "ppt.move_shape", args: { slide: 0, shape: "Title 1", left: "" } }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => d13.pt.execute({ verb: "ppt.move_shape", args: { slide: 0, shape: "Title 1", left: 700 } }), (e) => e.code === CODES.BOUNDS);

  // Bug 20: arrange_shape requires valid case-insensitive order or non-neg int at
  await assert.rejects(() => d13.pt.execute({ verb: "ppt.arrange_shape", args: { slide: 0, shape: "Title 1" } }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => d13.pt.execute({ verb: "ppt.arrange_shape", args: { slide: 0, shape: "Title 1", at: -1 } }), (e) => e.code === CODES.INVALID);
  const arr = await d13.pt.execute({ verb: "ppt.arrange_shape", args: { slide: 0, shape: "Title 1", order: "FRONT" } });
  assert.equal(arr.order, "front");
});

// ────────────────────────────────────────── Bugs 21–26: duplicate IDs, add_image, add_table, replace_text_everywhere groups/no-ops/batch-flush, set_slide_background effective contrast

test("Bugs 21–26: duplicate shape IDs, add_image validation/bytes, add_table validation, replace_text_everywhere groups/no-op/sync-flush, set_slide_background effective contrast", async () => {
  // Bug 21: duplicate shape names disambiguated by unique shape IDs
  const sA = makeRichShape("Card", "First", { id: "card-1", left: 40, top: 40, width: 200, height: 80 });
  const sB = makeRichShape("Card", "Second", { id: "card-2", left: 300, top: 40, width: 200, height: 80 });
  const d21 = makeRichDeck({ slideConfigs: [{ shapes: [sA, sB] }], dupImageName: true, selectedShapes: [sB] });
  const ls = await d21.pt.execute({ verb: "ppt.list_shapes", args: { index: 0 } });
  assert.deepEqual(ls.shapes.map((s) => s.id), ["card-1", "card-2"]);
  const sel = await d21.pt.execute({ verb: "ppt.get_selection", args: {} });
  assert.equal(sel.shapes[0].id, "card-2");
  await d21.pt.execute({ verb: "ppt.set_shape_text", args: { slide: 0, shape: "card-2", text: "Updated Second" } });
  assert.equal(sA.textFrame.textRange.text, "First");
  assert.equal(sB.textFrame.textRange.text, "Updated Second");

  // Bug 22: add_image whitespace strip, base64 regex, geometry validation, decoded bytes, unique ID matching
  await assert.rejects(() => d21.pt.execute({ verb: "ppt.add_image", args: { slide: 0, base64: "not valid!@#" } }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => d21.pt.execute({ verb: "ppt.add_image", args: { slide: 0, base64: "QUFB", width: 0 } }), (e) => e.code === CODES.INVALID);
  const img1 = await d21.pt.execute({ verb: "ppt.add_image", args: { slide: 0, base64: "QUFB\nQQ==" } });
  assert.equal(img1.bytes, 4);
  assert.ok(img1.id);
  const img2 = await d21.pt.execute({ verb: "ppt.add_image", args: { slide: 0, base64: "QUFBQQA=" } });
  assert.equal(img2.bytes, 5);
  assert.notEqual(img2.id, img1.id);

  // Bug 23: add_table validates rows/cols >= 1, geometry, and cells bounds
  for (const bad of [{ rows: 0, cols: 2 }, { rows: 2, cols: -1 }, { rows: 1.5, cols: 2 }, { rows: 2, cols: 2, width: 0 }, { rows: 2, cols: 2, cells: "nope" }, { rows: 1, cols: 1, cells: [["a", "b"]] }, { rows: 1, cols: 2, cells: [["a"], ["b"]] }]) {
    await assert.rejects(() => d21.pt.execute({ verb: "ppt.add_table", args: { slide: 0, ...bad } }), (e) => e.code === CODES.INVALID);
  }
  await assert.rejects(() => d21.pt.execute({ verb: "ppt.add_table", args: { slide: 0, rows: 2, cols: 2, left: 900, top: 100, width: 200 } }), (e) => e.code === CODES.BOUNDS);

  // Bugs 24 & 25: replace_text_everywhere nested groups + no-op skip + sync flush before table fallback + _restore
  const innerLeaf = makeRichShape("InnerLeaf", "OldCo metric", { id: "leaf-1" });
  const nestedGroup = makeRichShape("SubGroup", "", {
    type: "Group",
    textFrame: null,
    id: "grp-sub",
    group: { shapes: { items: [innerLeaf], load() {} } },
  });
  const outerGroup = makeRichShape("OuterGroup", "", {
    type: "Group",
    textFrame: null,
    id: "grp-out",
    group: { shapes: { items: [nestedGroup, makeRichShape("PicInGrp", "", { type: "Image", textFrame: null })], load() {} } },
  });
  const fallibleTable = makeRichTable("FallibleTbl", [["OldCo cell", "same"]], { id: "tbl-1", throwValues: true });
  const plain = makeRichShape("Title 1", "OldCo title", { id: "t-1" });
  const d24 = makeRichDeck({ slideConfigs: [{ shapes: [plain, outerGroup, fallibleTable] }] });

  // No-op replace (query === replace) skips writes
  const noop = await d24.pt.execute({ verb: "ppt.replace_text_everywhere", args: { query: "OldCo", replace: "OldCo" } });
  assert.equal(noop.changed, 0);
  assert.deepEqual(noop.before, []);

  // Forward replacement updates plain shape, nested group leaf, AND fallible table
  const rep = await d24.pt.execute({ verb: "ppt.replace_text_everywhere", args: { query: "OldCo", replace: "NewCo" } });
  assert.equal(rep.changed, 3);
  assert.equal(plain.textFrame.textRange.text, "NewCo title");
  assert.equal(innerLeaf.textFrame.textRange.text, "NewCo metric");
  assert.equal(fallibleTable.getTable().getCellOrNullObject(0, 0).text, "NewCo cell");

  // Lossless _restore puts plain shape, nested group leaf, AND table cell back!
  const rest = await d24.pt.execute({ verb: "ppt.replace_text_everywhere", args: { _restore: rep.before } });
  assert.equal(rest.changed, 3);
  assert.equal(plain.textFrame.textRange.text, "OldCo title");
  assert.equal(innerLeaf.textFrame.textRange.text, "OldCo metric");
  assert.equal(fallibleTable.getTable().getCellOrNullObject(0, 0).text, "OldCo cell");
  // Empty _restore is a clean 0-hit Undo no-op
  assert.deepEqual(await d24.pt.execute({ verb: "ppt.replace_text_everywhere", args: { _restore: [] } }), { changed: 0, restored: true });

  // Bug 26: set_slide_background checks effective card background before flagging low contrast
  const cardBg = makeRichShape("WhiteCard", "", { left: 40, top: 150, width: 300, height: 120, fillType: "Solid", fillColor: "#FFFFFF" });
  const cardText = makeRichShape("CardLabel", "Readable on card", { left: 50, top: 170, width: 280, height: 60, fontColor: "#111111" });
  const bareText = makeRichShape("BareTitle", "Dark on dark", { left: 40, top: 30, width: 400, height: 50, fontColor: "#111111" });
  const d26 = makeRichDeck({ slideConfigs: [{ shapes: [bareText, cardBg, cardText] }] });
  const bgRes = await d26.pt.execute({ verb: "ppt.set_slide_background", args: { slide: 0, color: "#0F172A" } });
  assert.match(bgRes.contrast_warning, /BareTitle/);
  assert.ok(!bgRes.contrast_warning.includes("CardLabel"), "dark text on white card must NOT be falsely flagged");
});

// ────────────────────────────────────────── Bugs 27–32: chart.js + add_chart + verbs.js previews

test("Bugs 27–32: chart.js ticks/scale/spec/legend/overlap/XML/pie/compact, add_chart 4:3/colors/fix, and verbs.js previews", async (t) => {
  // Bug 27: niceTicks proportional flat padding, no >=1e10 toPrecision collapse, scaleValue zero-span guard
  const bigFlat = niceTicks(1e6, 1e6);
  assert.ok(bigFlat.length >= 2 && bigFlat.at(-1) > 1e6 && bigFlat.at(-1) <= 1.2e6);
  const tinyFlat = niceTicks(0.005, 0.005);
  assert.ok(tinyFlat.length >= 2 && tinyFlat.at(-1) > 0.005 && tinyFlat.at(-1) <= 0.006);
  const hugeDistinct = niceTicks(1e11, 1e11 + 10);
  assert.ok(new Set(hugeDistinct).size === hugeDistinct.length, "no toPrecision(10) tick collapse on >= 1e10");
  assert.equal(scaleValue(5, 5, 5), 0);

  // Bug 28: chartSpec rejects non-arrays and null/""/boolean values
  assert.throws(() => chartSpec({ categories: "nope", series: [{ values: [1] }] }), /needs categories/);
  assert.throws(() => chartSpec({ categories: ["A"], series: "nope" }), /needs at least one series/);
  assert.throws(() => chartSpec({ categories: ["A"], series: [{ name: "S", values: "123" }] }), /values array/);
  for (const badVal of [null, undefined, "", "   ", true, false, [], {}]) {
    assert.throws(() => chartSpec({ categories: ["A"], series: [{ name: "S", values: [badVal] }] }), /not a number/);
  }

  // Bug 29 & 30 & 31: multi-row legend wrapping, neg horizontal bar padding, X-axis thinning, short chart clearance, XML control chars, escaped colours, width-sized title, 100% pie centered, r < 32 suppressed
  const manyCats = Array.from({ length: 18 }, (_, i) => `Category Number ${i + 1}`);
  const pieMany = chartSpec({ chart_type: "pie", categories: manyCats, series: [{ values: manyCats.map(() => 10) }], title: "Long\x00Title\x0BWithControlChars " + "X".repeat(60) });
  const pieSvg = chartSvg(pieMany, { width: 320, height: 180, ink: '#111" onclick="x', paper: "#FFF" });
  assert.ok(!/[\x00-\x08\x0B\x0C\x0E-\x1F]/.test(pieSvg), "illegal XML 1.0 control chars stripped");
  assert.ok(pieSvg.includes("&quot;"), "colour attribute escaped");
  assert.ok(!pieSvg.includes("%</text>"), "r < 32 suppresses pie percentage labels");

  // 100% pie label centered at (cx, cy)
  const fullPie = chartSvg(chartSpec({ chart_type: "pie", categories: ["Only"], series: [{ values: [100] }] }), { width: 640, height: 360 });
  assert.match(fullPie, /x="320"[^>]*>100%<\/text>/);

  // Negative horizontal bar left padding & narrow labelLimit + crowded X-axis thinning + short chart clearance
  const negBarSpec = chartSpec({ chart_type: "bar", categories: ["Very Long Category Label Here", "Short"], series: [{ name: "Net", values: [-1200, 3400] }] });
  const negBarSvg = chartSvg(negBarSpec, { width: 260, height: 160 });
  assert.match(negBarSvg, />-1200<\/text>/);

  const crowdedCol = chartSpec({ chart_type: "column", categories: manyCats, series: [{ name: "S1", values: manyCats.map((_, i) => i + 1) }, { name: "S2", values: manyCats.map((_, i) => i + 2) }], title: "Short" });
  const shortSvg = chartSvg(crowdedCol, { width: 280, height: 130 });
  assert.match(shortSvg, /<svg /);

  // Canvas rasterize covers multi-row legend, thinned X-axis, r < 32, and 100% pie
  const { document } = installBrowser();
  globalThis.document = document;
  t.after(() => { delete globalThis.document; });
  assert.ok((await rasterize(pieMany, { width: 320, height: 180 })).length > 0);
  assert.ok((await rasterize(crowdedCol, { width: 280, height: 130 })).length > 0);
  assert.ok((await rasterize(negBarSpec, { width: 260, height: 160 })).length > 0);

  // Bug 32: compact() handles T and 999.95 promotion
  assert.equal(compact(1.5e12), "1.5T");
  assert.equal(compact(999.95e9), "1T");
  assert.equal(compact(999.95e6), "1B");
  assert.equal(compact(999.95e3), "1M");
  assert.equal(compact(999.94e3), "999.9k");

  // Bug 32: add_chart rejects empty colors entry, centers on 4:3, forwards fix/hint
  const d43 = makeRichDeck({
    pageSetup: { slideWidth: 720, slideHeight: 540, load() {} },
    slideConfigs: [{ shapes: [makeRichShape("Title 1", "4:3 Chart", { left: 40, top: 120, width: 400, height: 120 })] }],
  });
  await assert.rejects(
    () => d43.pt.execute({ verb: "ppt.add_chart", args: { slide: 0, chart_type: "column", categories: ["A"], series: [{ values: [1] }], colors: ["#2563EB", ""] } }),
    (e) => e.code === CODES.INVALID,
  );
  const ch43 = await d43.pt.execute({ verb: "ppt.add_chart", args: { slide: 0, chart_type: "column", categories: ["A"], series: [{ values: [1] }] } });
  const pic43 = d43.slides[0].shapes.items.find((s) => s.id === ch43.id);
  assert.equal(pic43.left, 40, "centered on 4:3 slide ((720-640)/2 = 40)");
  assert.ok(ch43.covers && ch43.fix && ch43.hint, "add_chart forwards covers, fix, and hint");

  // Bug 32: verbs.js previews coerce string slide numbers and read_document_stats matches return fields
  assert.equal(VERBS["ppt.read_slide"].preview({ index: "2" }), "Read slide 3");
  assert.equal(VERBS["ppt.move_slide"].preview({ from: "1", to: "4" }), "Move slide 2 → position 5");
  assert.equal(VERBS["ppt.snapshot"].preview({ from: "0", to: "9" }), "Read the deck outline on slides 1–10");
  assert.ok(!/notes/i.test(VERBS["ppt.read_document_stats"].description));
  assert.ok(VERBS["ppt.read_slide_geometry"].description.includes("z_order"));
});

// ────────────────────────────────────────── Bugs 33–40: normalize_typography, deck_audit, read_slide_geometry

test("Bugs 33–40: normalize_typography (chrome/KPI/contrast/chunking/Undo), deck_audit (chunk/latch/symmetric/cover/backdrop/truncation), read_slide_geometry", async () => {
  // Bugs 33–35: normalize_typography skips chrome, treats top TextBox as title, preserves KPI >= 22pt, skips low-contrast dark card, chunks across >8 slides, and supports Undo
  const bgSlide = makeRichShape("Backdrop", "", { left: 0, top: 0, width: 960, height: 540, fillType: "Solid", fillColor: "#0F172A" });
  const footer = makeRichShape("Footer Placeholder 1", "Footer", { top: 500, size: 10 });
  const topHeader = makeRichShape("TextBox 1", "Slide Heading", { top: 30, size: 24, fontColor: "#FFFFFF" });
  const kpi = makeRichShape("MetricBox", "94.2%", { top: 160, size: 28, fontColor: "#60A5FA" });
  const bodyOnDark = makeRichShape("Body 1", "Body copy on dark slide", { top: 240, size: 14, fontColor: "#E2E8F0" });
  const whiteCard = makeRichShape("LightCard", "Readable body on white", { top: 320, size: 14, fillType: "Solid", fillColor: "#FFFFFF", fontColor: "#111111" });
  const extraSlides = Array.from({ length: 9 }, (_, i) => ({
    shapes: [makeRichShape("Title 1", `Slide ${i + 2}`, { size: 26, fontColor: "#111111" })],
  }));
  const dNorm = makeRichDeck({
    slideConfigs: [{ shapes: [bgSlide, footer, topHeader, kpi, bodyOnDark, whiteCard] }, ...extraSlides],
  });
  const norm = await dNorm.pt.execute({
    verb: "ppt.normalize_typography",
    args: { title_size: 30, body_size: 15, title_color: null, body_color: "#111111" },
  });
  assert.equal(footer.textFrame.textRange.font.size, 10, "chrome footer untouched");
  assert.equal(topHeader.textFrame.textRange.font.size, 30, "top TextBox classified as title");
  assert.equal(kpi.textFrame.textRange.font.size, 28, "large KPI callout metric preserved");
  assert.equal(bodyOnDark.textFrame.textRange.font.color, "#E2E8F0", "dark #111111 skipped on dark #0F172A backdrop");
  assert.ok(norm.skipped_low_contrast >= 1);
  assert.equal(whiteCard.textFrame.textRange.font.size, 15);
  assert.equal(norm.slides_updated, 10);

  // Undo normalize_typography via completeInverse + _restore
  const normInv = dNorm.pt.completeInverse({ verb: "ppt.normalize_typography", result: norm });
  assert.equal(normInv.verb, "ppt.normalize_typography");
  const normUndo = await dNorm.pt.execute(normInv);
  assert.equal(normUndo.restored, true);
  assert.equal(topHeader.textFrame.textRange.font.size, 24);
  assert.equal(whiteCard.textFrame.textRange.font.size, 14);
  // Empty _restore no-op + null completeInverse fallback + chunk error isolation
  assert.deepEqual(await dNorm.pt.execute({ verb: "ppt.normalize_typography", args: { _restore: [] } }), { slides_updated: 0, shapes_updated: 0, restored: true });
  assert.equal(dNorm.pt.completeInverse({ verb: "ppt.normalize_typography", result: {} }), null);

  let failOnce = true;
  const dNormFallback = makeRichDeck({
    slideConfigs: [
      { shapes: [makeRichShape("Title 1", "Good", { onLoad(p) { if (p.includes("font/size") && failOnce) { failOnce = false; throw new Error("font load boom"); } } })] },
      { shapes: [makeRichShape("Title 1", "BadSlide")], onShapesLoad() { throw new Error("slide boom"); } },
    ],
  });
  // First chunk throws inside shapesOn? No, shapesOn catches; trigger throw via presentation.slides on second slide by custom deck
  const normF = await dNormFallback.pt.execute({ verb: "ppt.normalize_typography", args: { title_size: 28 } });
  assert.equal(normF.slides_updated, 1);

  // Bugs 36–39: deck_audit chunking, notesBroken latch, symmetric placeholder + filled card + title/subtitle empty placeholder, cover/header title, full-bleed backdrop media exclusion, truncation metadata
  const fullBleedPhoto = makeRichShape("HeroPhoto", "", { type: "Image", textFrame: null, left: 0, top: 0, width: 960, height: 540 });
  const coverTitle = makeRichShape("CoverBox", "Annual Strategy", { left: 120, top: 120, width: 500, height: 60, size: 36 });
  const emptyTitlePh = makeRichShape("Title 1", "", { left: 40, top: 20, width: 600, height: 60 });
  const filledCardOverPh = makeRichShape("BannerCard", "", { left: 40, top: 20, width: 300, height: 60, fillType: "Solid", fillColor: "#2563EB" });
  const headerSlide = makeRichShape("Section Header", "Roadmap", { left: 40, top: 30, width: 400, height: 50 });
  // Create 25 overlapping boxes on slide 2 to trigger overlaps_total & truncated: true
  const manyOverlaps = Array.from({ length: 8 }, (_, i) => makeRichShape(`Box${i}`, `TODO Box ${i}`, { left: 40, top: 120, width: 200, height: 80 }));
  const dAudit = makeRichDeck({
    slideConfigs: [
      { shapes: [fullBleedPhoto, coverTitle], notesSlide: { body: { text: "Cover notes" }, load() {} } },
      { shapes: [headerSlide, emptyTitlePh, filledCardOverPh], notesSlide: { load() { throw new Error("notes fail"); } } },
      { shapes: [makeRichShape("Title 1", "Crowded"), ...manyOverlaps], notesSlide: { body: { text: "" }, load() {} } },
      ...Array.from({ length: 7 }, () => ({ shapes: [makeRichShape("Title 1", "Clean")] })),
    ],
  });
  const audit = await dAudit.pt.execute({ verb: "ppt.deck_audit", args: {} });
  assert.equal(audit.slides_audited, 10);
  assert.deepEqual(audit.untitled_slides, [], "cover 36pt title and Section Header both recognized");
  assert.ok(!audit.overlaps.some((o) => o.shapes.includes("HeroPhoto")), "full-bleed backdrop photo excluded from overlaps");
  assert.ok(audit.placeholders.some((p) => p.shape === "Title 1" && p.text.includes("empty placeholder")));
  assert.equal(audit.missing_notes, undefined, "notesBroken latched after slide 1 runtime failure");
  assert.equal(audit.overlaps.length, 20);
  assert.ok(audit.overlaps_total > 20);
  assert.equal(audit.truncated, true);

  // Bug 40: read_slide_geometry includes id, table/group snippets, accounts for top non-Title headers, footers, and existing body shapes
  const geoTbl = makeRichTable("DataTbl", [["Q1", "100"]], { id: "gt-1", left: 48, top: 140, width: 320, height: 140 });
  const geoGrp = makeRichShape("NoteGrp", "", {
    type: "Group",
    textFrame: null,
    id: "gg-1",
    left: 48,
    top: 300,
    width: 320,
    height: 80,
    group: { shapes: { items: [makeRichShape("Child1", "Group summary")], load() {} } },
  });
  const dGeo = makeRichDeck({
    slideConfigs: [
      {
        shapes: [
          makeRichShape("TextBox 1", "Custom Top Header", { id: "hdr-1", left: 48, top: 20, width: 700, height: 80 }),
          geoTbl,
          geoGrp,
          makeRichShape("Footer Placeholder 3", "Page 1", { id: "ftr-1", left: 48, top: 490, width: 300, height: 30 }),
        ],
      },
    ],
  });
  const geo = await dGeo.pt.execute({ verb: "ppt.read_slide_geometry", args: { index: 0 } });
  assert.equal(geo.shapes[0].id, "hdr-1");
  assert.match(geo.shapes[1].text, /Q1 \| 100/);
  assert.match(geo.shapes[2].text, /Group summary/);
  assert.ok(geo.suggested_content_box.left >= 384, `expected unobstructed right-hand region, got ${JSON.stringify(geo.suggested_content_box)}`);
  assert.ok(geo.suggested_content_box.top + geo.suggested_content_box.height <= 478, "clears footer");

  // Also test below-body unobstructed box candidate
  const dGeoBelow = makeRichDeck({
    slideConfigs: [
      {
        shapes: [
          makeRichShape("Title 1", "Title", { left: 48, top: 20, width: 860, height: 50 }),
          makeRichShape("WideStrip", "Summary banner", { left: 48, top: 110, width: 860, height: 80 }),
        ],
      },
    ],
  });
  const geoBelow = await dGeoBelow.pt.execute({ verb: "ppt.read_slide_geometry", args: { index: 0 } });
  assert.ok(geoBelow.suggested_content_box.top >= 206, "placed cleanly below wide body strip");
});

// ────────────────────────────────────────── Bugs 41–48: builders, collectWarnings, align/match_size, set_shape_style, format_table_cell, fillOf/fullBackdropOf/coverReport/groupTextsOf

test("Bugs 41–48: callout/card_grid/process_flow/timeline, collectWarnings, align/match_size, style/table_cell, fill/backdrop/group helpers", async () => {
  // Bug 41: add_callout_card dark card outline, explicit low-contrast accent auto-corrected, metric scaled down to 11pt with bold factor, gap before cap
  const d41 = makeRichDeck({ slideConfigs: [{ shapes: [] }] });
  const darkCallout = await d41.pt.execute({
    verb: "ppt.add_callout_card",
    args: { slide: 0, metric: "$999,999,999,999", label: "Total Addressable Market", left: 40, top: 40, width: 120, height: 90, fill: "#0F172A", accent: "#111827" },
  });
  assert.equal(darkCallout.ok, true);
  const [card41, , stat41, cap41] = d41.slides[0].shapes.items;
  assert.equal(card41.lineFormat.color, "#334155", "dark card gets dark-adapted outline");
  assert.equal(stat41.textFrame.textRange.font.color, "#FFFFFF", "low-contrast explicit accent auto-corrected");
  assert.equal(stat41.textFrame.textRange.font.size, 11, "long metric scales down to 11pt");
  assert.ok(cap41.top >= stat41.top + stat41.height + 6, "vertical gap preserved before cap");

  // Bug 42: add_card_grid small height (100pt) body stays inside card bottom; heading scales to narrow 4:3 cardW
  const d42 = makeRichDeck({
    pageSetup: { slideWidth: 720, slideHeight: 540, load() {} },
    slideConfigs: [{ shapes: [] }],
  });
  const grid = await d42.pt.execute({
    verb: "ppt.add_card_grid",
    args: {
      slide: 0,
      top: 400,
      height: 100,
      fill: "#0F172A",
      items: [
        { title: "Infrastructure", body: "Cloud" },
        { title: "Observability", body: "Traces" },
        { title: "Reliability", body: "SLOs" },
        { title: "Acceleration", body: "Speed" },
      ],
    },
  });
  assert.equal(grid.cards, 4);
  for (const s of d42.slides[0].shapes.items) {
    assert.ok(s.top + s.height <= 500, `${s.name} stays inside card bottom (top=${s.top}, h=${s.height})`);
  }

  // Bug 43: composite builders validate ALL items up-front & clean up partial shapes on mid-way failure
  await assert.rejects(() => d42.pt.execute({ verb: "ppt.add_card_grid", args: { slide: 0, items: [{ title: "A", body: "x" }, { title: "", body: "y" }] } }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => d42.pt.execute({ verb: "ppt.add_process_flow", args: { slide: 0, steps: ["Valid", "   "] } }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => d42.pt.execute({ verb: "ppt.add_process_flow", args: { slide: 0, steps: [{ label: "A" }, { label: "" }] } }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => d42.pt.execute({ verb: "ppt.add_process_flow", args: { slide: 0, steps: ["A", "B"], colors: ["#2563EB", ""] } }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => d42.pt.execute({ verb: "ppt.add_timeline", args: { slide: 0, milestones: [{ date: "Q1", title: "A" }, { date: "", title: "B" }] } }), (e) => e.code === CODES.INVALID);

  let addCount = 0;
  const dFailMid = makeRichDeck({
    slideConfigs: [{ shapes: [], onAddShape() { addCount += 1; if (addCount === 3) throw new Error("mid-builder boom"); } }],
  });
  await assert.rejects(() => dFailMid.pt.execute({ verb: "ppt.add_callout_card", args: { slide: 0, metric: "10%", label: "L", left: 40, top: 40 } }), /mid-builder boom/);
  assert.equal(dFailMid.slides[0].shapes.items.length, 0, "partial callout card shapes cleaned up on error");
  addCount = 0;
  await assert.rejects(() => dFailMid.pt.execute({ verb: "ppt.add_card_grid", args: { slide: 0, items: [{ title: "A", body: "a" }, { title: "B", body: "b" }] } }), /mid-builder boom/);
  assert.equal(dFailMid.slides[0].shapes.items.length, 0, "partial card grid shapes cleaned up on error");
  addCount = 0;
  await assert.rejects(() => dFailMid.pt.execute({ verb: "ppt.add_process_flow", args: { slide: 0, steps: ["A", "B", "C"] } }), /mid-builder boom/);
  assert.equal(dFailMid.slides[0].shapes.items.length, 0, "partial process flow shapes cleaned up on error");
  addCount = 0;
  await assert.rejects(() => dFailMid.pt.execute({ verb: "ppt.add_timeline", args: { slide: 0, milestones: [{ date: "Q1", title: "A" }, { date: "Q2", title: "B" }] } }), /mid-builder boom/);
  assert.equal(dFailMid.slides[0].shapes.items.length, 0, "partial timeline shapes cleaned up on error");

  // Bug 44 & 45: process_flow/timeline dynamic height + timeline gap & white-slide dateColor contrast + collectWarnings multi-contrast/fix/hint
  const dShort = makeRichDeck({
    pageSetup: { slideWidth: 960, slideHeight: 360, load() {} },
    slideConfigs: [{ shapes: [] }],
  });
  await assert.rejects(() => dShort.pt.execute({ verb: "ppt.add_process_flow", args: { slide: 0, steps: [{ label: "A", detail: "d" }, { label: "B" }], top: 300 } }), /between 40 and 222/);
  await assert.rejects(() => dShort.pt.execute({ verb: "ppt.add_timeline", args: { slide: 0, milestones: [{ date: "Q1", title: "A", detail: "d" }, { date: "Q2", title: "B" }], top: 300 } }), /between 110 and 244/);
  const tl = await dShort.pt.execute({
    verb: "ppt.add_timeline",
    args: { slide: 0, top: 180, accent: "#FFFFAA", milestones: [{ date: "Q1", title: "Launch", detail: "Ship v1" }, { date: "Q2", title: "Grow" }] },
  });
  const dateBox = dShort.slides[0].shapes.items.find((s) => s.textFrame?.textRange?.text === "Q1");
  const titleBox = dShort.slides[0].shapes.items.find((s) => s.textFrame?.textRange?.text === "Launch");
  const detailBox = dShort.slides[0].shapes.items.find((s) => s.textFrame?.textRange?.text === "Ship v1");
  assert.equal(dateBox.textFrame.textRange.font.color, "#1F1F1F", "pale yellow accent auto-adapted on default white slide");
  assert.ok(detailBox.top >= titleBox.top + titleBox.height + 6, "gap between timeline titleBox and detailBox");
  assert.equal(tl.ok, true);

  // Bug 46: align_shapes clamps to slide bounds & warns on negative overlapping gaps; match_size rejects <= 0 & skips 0-axis lines & clamps slide bounds
  const a1 = makeRichShape("A", "a", { left: 100, top: 100, width: 200, height: 100 });
  const a2 = makeRichShape("B", "b", { left: 120, top: 110, width: 200, height: 100 });
  const a3 = makeRichShape("C", "c", { left: 140, top: 120, width: 200, height: 100 });
  const edge = makeRichShape("Edge", "e", { left: 850, top: 450, width: 100, height: 80 });
  const hLine = makeRichShape("HLine", "", { type: "Line", textFrame: null, left: 40, top: 200, width: 200, height: 0 });
  const zeroBox = makeRichShape("Zero", "z", { left: 40, top: 40, width: 0, height: 0 });
  const d46 = makeRichDeck({ slideConfigs: [{ shapes: [a1, a2, a3, edge, hLine, zeroBox] }] });
  const distH = await d46.pt.execute({ verb: "ppt.align_shapes", args: { slide: 0, mode: "distribute_h", shapes: ["A", "B", "C"] } });
  assert.match(distH.warning, /gap clamped to 0/);
  const distV = await d46.pt.execute({ verb: "ppt.align_shapes", args: { slide: 0, mode: "distribute_v", shapes: ["A", "B", "C"] } });
  assert.match(distV.warning, /gap clamped to 0/);
  const msLine = await d46.pt.execute({ verb: "ppt.match_size", args: { slide: 0, shapes: ["A", "Edge", "HLine"], dimension: "both", reference: "max" } });
  assert.equal(hLine.height, 0, "horizontal line height kept at 0");
  assert.ok(edge.left + edge.width <= 960 && edge.top + edge.height <= 540, "edge shape clamped inside slide");
  assert.match(msLine.warning, /repositioned/);
  await assert.rejects(() => d46.pt.execute({ verb: "ppt.match_size", args: { slide: 0, shapes: ["Zero", "A"], dimension: "width", reference: "first" } }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => d46.pt.execute({ verb: "ppt.match_size", args: { slide: 0, shapes: ["Zero", "A"], dimension: "height", reference: "first" } }), (e) => e.code === CODES.INVALID);

  // Bug 47: set_shape_style rejects out-of-range transparency, non-fillable fill, no-op; enables lineFormat.visible on outline_weight; format_table_cell guards missing getCellOrNullObject, ignores text:null, merged vs BOUNDS, dark fill contrast_warning
  const tblNoGetCell = makeRichTable("OldTbl", [["A"]], { noGetCell: true });
  const tblMerged = makeRichTable("MergedTbl", [["A", "B"]], { merged: (r, c) => r === 0 && c === 1 });
  const tblThrowCnt = makeRichTable("ThrowCntTbl", [["A"]], { merged: () => true, throwRowCount: true });
  const d47 = makeRichDeck({ slideConfigs: [{ shapes: [makeRichShape("Box", "hi"), makeRichShape("Line1", "", { type: "Line", textFrame: null }), tblNoGetCell, tblMerged, tblThrowCnt] }] });
  await assert.rejects(() => d47.pt.execute({ verb: "ppt.set_shape_style", args: { slide: 0, shape: "Box" } }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => d47.pt.execute({ verb: "ppt.set_shape_style", args: { slide: 0, shape: "Box", transparency: 1.5 } }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => d47.pt.execute({ verb: "ppt.set_shape_style", args: { slide: 0, shape: "Box", transparency: -0.1 } }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => d47.pt.execute({ verb: "ppt.set_shape_style", args: { slide: 0, shape: "Box", transparency: "" } }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => d47.pt.execute({ verb: "ppt.set_shape_style", args: { slide: 0, shape: "Line1", fill: "#FF0000" } }), (e) => e.code === CODES.INVALID);
  await d47.pt.execute({ verb: "ppt.set_shape_style", args: { slide: 0, shape: "Box", outline_weight: 2.5, transparency: null } });
  assert.equal(d47.slides[0].shapes.items[0].lineFormat.visible, true);
  assert.equal(d47.slides[0].shapes.items[0].lineFormat.weight, 2.5);
  await assert.rejects(() => d47.pt.execute({ verb: "ppt.format_table_cell", args: { slide: 0, shape: "OldTbl", row: 0, col: 0, text: "x" } }), (e) => e.code === CODES.UNSUPPORTED);
  await assert.rejects(() => d47.pt.execute({ verb: "ppt.format_table_cell", args: { slide: 0, shape: "MergedTbl", row: 0, col: 1, text: "x" } }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => d47.pt.execute({ verb: "ppt.format_table_cell", args: { slide: 0, shape: "ThrowCntTbl", row: 0, col: 0, text: "x" } }), (e) => e.code === CODES.BOUNDS);
  const darkCell = await d47.pt.execute({ verb: "ppt.format_table_cell", args: { slide: 0, shape: "MergedTbl", row: 0, col: 0, text: null, fill: "#0F172A" } });
  assert.equal(tblMerged.getTable().getCellOrNullObject(0, 0).text, "A", "text: null ignored");
  assert.match(darkCell.contrast_warning, /Dark cell fill #0F172A/);

  // Bug 48: fillOf lowercase "solid", transparency >= 0.85, #AARRGGBB; fullBackdropOf right/bottom + low-z; coverReport symmetric + group; groupTextsOf nested group + grouped table + depth cap
  const transparentFill = makeRichShape("Trans", "", { left: 0, top: 0, width: 960, height: 540, fillType: "solid", fillColor: "#0F172A", transparency: 0.9 });
  const alphaZero = makeRichShape("Alpha0", "", { left: 0, top: 0, width: 960, height: 540, fillType: "solid", fillColor: "#000F172A" });
  const alphaOpaque = makeRichShape("AlphaFF", "", { left: 0, top: 0, width: 960, height: 540, fillType: "solid", fillColor: "#FF0F172A" });
  const topOverlay = makeRichShape("Overlay", "", { left: 0, top: 0, width: 960, height: 540, fillType: "solid", fillColor: "#111111" });
  const grpTbl = makeRichTable("InnerTbl", [["Cell1", "Cell2"]]);
  const makeDeepGroup = (depth) =>
    depth === 0
      ? makeRichShape("DeepLeaf", "TooDeep")
      : makeRichShape(`G${depth}`, "", { type: "Group", textFrame: null, group: { shapes: { items: [makeDeepGroup(depth - 1)], load() {} } } });
  const grpWithTbl = makeRichShape("RichGroup", "", {
    type: "Group",
    textFrame: null,
    left: 100,
    top: 100,
    width: 400,
    height: 200,
    group: { shapes: { items: [grpTbl, makeDeepGroup(6)], load() {} } },
  });
  const d48 = makeRichDeck({
    slideConfigs: [
      { shapes: [transparentFill, alphaZero, alphaOpaque, makeRichShape("Title 1", "Hi", { top: 20 }), grpWithTbl, topOverlay] },
    ],
  });
  const geo48 = await d48.pt.execute({ verb: "ppt.read_slide_geometry", args: { index: 0 } });
  assert.equal(geo48.shapes[0].fill, undefined, "transparency >= 0.85 ignored");
  assert.equal(geo48.shapes[1].fill, undefined, "#00RRGGBB ignored");
  assert.equal(geo48.shapes[2].fill, "#0F172A", "#FF0F172A normalized to #0F172A");
  assert.match(geo48.shapes[4].text, /Cell1 \| Cell2/, "grouped table text read");
  // Small shape placed inside big group triggers symmetric coverReport + group inclusion
  const badge = await d48.pt.execute({ verb: "ppt.add_shape", args: { slide: 0, shape: "rectangle", left: 150, top: 150, width: 60, height: 40 } });
  assert.ok(badge.covers.some((c) => c.name === "RichGroup" && c.text === "[group]"));
  // High-z-order topOverlay sitting above text is NOT mistaken for slide backdrop
  const dOverlay = makeRichDeck({ slideConfigs: [{ shapes: [makeRichShape("Title 1", "Hi"), topOverlay] }] });
  const tlLight = await dOverlay.pt.execute({ verb: "ppt.add_timeline", args: { slide: 0, milestones: [{ date: "Q1", title: "A" }, { date: "Q2", title: "B" }] } });
  assert.equal(tlLight.ok, true);
});

// ────────────────────────────────────────── Bugs 49 & 50: Undo upgrades, selection, navigate, snapshot, execute version in finally, export_rehearsal_script

test("Bugs 49–50: full Undo upgrades, selection sorting/formatting, navigate catch, snapshot clamp/URL decode, execute version bump in finally, chunked rehearsal script", async () => {
  // Bug 49: format_shape Undo isolates horizontalAlignment, guards mixed bold=null & Distributed alignment
  const mixedShape = makeRichShape("Mixed", "Text", { id: "m-1", bold: null, italic: null, align: "Distributed" });
  const throwAlignShape = makeRichShape("OldAlign", "Text", {
    id: "oa-1",
    onLoad(props) {
      if (props.includes("horizontalAlignment")) throw new Error("no align");
    },
  });
  const bulletShape = makeRichShape("Bullets", "One\rTwo", {
    id: "b-1",
    bulletVisible: true,
    subLevels: { "0:3": 0, "4:3": 2 },
  });
  const s1 = makeRichShape("S1", "1", { id: "s-1", left: 40, top: 40, width: 100, height: 60 });
  const s2 = makeRichShape("S2", "2", { id: "s-2", left: 240, top: 140, width: 160, height: 80 });
  const d49 = makeRichDeck({ slideConfigs: [{ shapes: [mixedShape, throwAlignShape, bulletShape, s1, s2] }] });

  const ciMixed = await d49.pt.captureInverse({ verb: "ppt.format_shape", args: { slide: 0, shape: "Mixed", bold: true, italic: true, align: "Center" } });
  assert.equal(ciMixed, null, "no-op format_shape capture with mixed bold/italic and unsupported align returns null");

  const ciOldAlign = await d49.pt.captureInverse({ verb: "ppt.format_shape", args: { slide: 0, shape: "OldAlign", bold: true, align: "Center" } });
  assert.equal(ciOldAlign.args.bold, false, "isolated horizontalAlignment error did not abort format_shape Undo");

  // set_shape_bullets Undo restores text, bulletVisible, AND indentLevels
  const ciBullets = await d49.pt.captureInverse({ verb: "ppt.set_shape_bullets", args: { slide: 0, shape: "Bullets", items: ["New"] } });
  assert.equal(ciBullets.verb, "ppt.set_shape_bullets");
  assert.equal(ciBullets.args._restore.bulletVisible, true);
  assert.deepEqual(ciBullets.args._restore.levels, [0, 2]);
  await d49.pt.execute({ verb: "ppt.set_shape_bullets", args: { slide: 0, shape: "Bullets", items: ["Replaced"], level: 0 } });
  await d49.pt.execute(ciBullets);
  assert.equal(bulletShape.textFrame.textRange.text, "One\rTwo");
  assert.equal(bulletShape._subLevels["4:3"], 2);

  // align_shapes & match_size geometry Undo via move_shape._restore
  const ciAlign = await d49.pt.captureInverse({ verb: "ppt.align_shapes", args: { slide: 0, shapes: ["S1", "S2"], mode: "left" } });
  await d49.pt.execute({ verb: "ppt.align_shapes", args: { slide: 0, shapes: ["S1", "S2"], mode: "left" } });
  assert.equal(s2.left, 40);
  await d49.pt.execute(ciAlign);
  assert.equal(s2.left, 240, "align_shapes undone losslessly");

  // Multi-shape builder Undo via delete_shape._shapes
  const cardRes = await d49.pt.execute({ verb: "ppt.add_callout_card", args: { slide: 0, metric: "99%", label: "SLA", left: 400, top: 300 } });
  const cardInv = d49.pt.completeInverse({ verb: "ppt.add_callout_card", args: { slide: 0 }, result: cardRes });
  assert.equal(cardInv.verb, "ppt.delete_shape");
  assert.equal(cardInv.args._shapes.length, 4);
  const countBeforeUndo = d49.slides[0].shapes.items.length;
  await d49.pt.execute(cardInv);
  assert.equal(d49.slides[0].shapes.items.length, countBeforeUndo - 4);

  // add_slide Undo resolves by slideId even after another slide is inserted before it
  const added = await d49.pt.execute({ verb: "ppt.add_slide", args: { layout: "Blank", title: "Temp" } });
  const addInv = d49.pt.completeInverse({ verb: "ppt.add_slide", result: added });
  assert.equal(addInv.args.slideId, added.slideId);
  await d49.pt.execute({ verb: "ppt.add_slide", args: { layout: "Blank", position: 0, title: "Shifted" } });
  await d49.pt.execute(addInv);
  assert.ok(!d49.slides.some((s) => s.id === added.slideId), "deleted exact slide by slideId");

  // Bug 50: selection sorts & formats non-contiguous slides ("slides 1, 5, 10"), navigate catches setSelectedShapes error
  const d50 = makeRichDeck({
    documentUrl: "https://contoso.sharepoint.com/sites/Finance/Q3%20Board%20Deck.pptx?web=1#slide=2",
    slideConfigs: Array.from({ length: 10 }, (_, i) => ({
      id: `s-${i}`,
      shapes: [makeRichShape("Title 1", `Title ${i + 1}`, { id: `t-${i}` })],
      throwSetSelectedShapes: i === 0,
    })),
    selectedSlideIds: ["s-9", "s-0", "s-4"],
  });
  const sel50 = await d50.pt.selection();
  assert.equal(sel50.label, "slides 1, 5, 10");
  assert.deepEqual(sel50.slides, [0, 4, 9]);
  const getSel50 = await d50.pt.execute({ verb: "ppt.get_selection", args: {} });
  assert.deepEqual(getSel50.slides, [0, 4, 9]);

  // navigate falls back to shape.select() when setSelectedShapes throws
  await d50.pt.navigate("ppt:0/Title 1");
  assert.equal(d50.slides[0].shapes.items[0]._selected, true);

  // snapshot clamps outline to DECK.outline (40), decodes SharePoint basename, and lists all deckSpan verbs in large
  const bigSlides = Array.from({ length: 205 }, (_, i) => ({ id: `b-${i}`, shapes: [makeRichShape("Title 1", `S${i + 1}`)] }));
  const dBig = makeRichDeck({
    documentUrl: "https://contoso.sharepoint.com/sites/Team/Q4%20Review%202026.pptx?csf=1",
    slideConfigs: bigSlides,
  });
  const snapBig = await dBig.pt.snapshot({ budgetTokens: 5000 });
  assert.equal(snapBig.data.title, "Q4 Review 2026.pptx");
  assert.equal(snapBig.data.outline.length, DECK.outline);
  for (const v of ["ppt.snapshot", "ppt.find_text", "ppt.replace_text_everywhere", "ppt.deck_audit", "ppt.normalize_typography", "ppt.export_rehearsal_script"]) {
    assert.ok(snapBig.data.large.includes(v), `snapshot.large mentions ${v}`);
  }

  // execute bumps version in finally even when a mutating verb throws mid-execution
  const vBefore = d50.pt.version();
  await assert.rejects(() => d50.pt.execute({ verb: "ppt.delete_slide", args: { index: 999 } }), (e) => e.code === CODES.BOUNDS);
  assert.equal(d50.pt.version(), vBefore + 1);

  // export_rehearsal_script chunks across >8 slides, skips chrome in title fallback, and latches notes_supported: false on runtime failure
  const dReh = makeRichDeck({
    slideConfigs: [
      {
        shapes: [makeRichShape("Footer 1", "Confidential"), makeRichShape("TextBox 1", "Opening Remarks")],
        notesSlide: { load() { throw new Error("runtime notes unavailable"); } },
      },
      ...Array.from({ length: 9 }, (_, i) => ({
        shapes: [makeRichShape("Title 1", `Section ${i + 2}`)],
        notesSlide: { body: { text: "Ignored after latch" }, load() {} },
      })),
    ],
  });
  const script = await dReh.pt.execute({ verb: "ppt.export_rehearsal_script", args: {} });
  assert.equal(script.slides, 10);
  assert.equal(script.script[0].title, "Opening Remarks");
  assert.equal(script.notes_supported, false);
});

// ────────────────────────────────────────── Exhaustive branch & fallback edge cases

test("Exhaustive edge cases: null/missing IDs, rollback catches, deep groups, malformed URLs, and Undo fallbacks", async () => {
  // 1. Multi-master with null name & undefined layouts.items + notesSlide.body.text undefined + null slide/shape IDs
  const mNull = { id: "m-noname", name: null, layouts: { items: undefined, load() {} }, load() {} };
  const mTwo = { id: "m-two", name: null, layouts: { items: [{ id: "l-2", name: "Two" }], load() {} }, load() {} };
  const shNoId = makeRichShape("NoId", "Hello", { id: null });
  const dEdge = makeRichDeck({
    masters: [mNull, mTwo],
    slideConfigs: [
      {
        id: null,
        shapes: [shNoId, makeRichShape("NoBox", "Text", { left: undefined }), makeRichShape("FarSolid", "", { left: 700, top: 400, width: 100, height: 60, fillType: "Solid", fillColor: "#222222" })],
        notesSlide: { body: { text: undefined }, load() {} },
      },
    ],
  });
  const listL = await dEdge.pt.execute({ verb: "ppt.list_layouts", args: {} });
  assert.equal(listL.layouts[0].master, "m-two");
  const th = await dEdge.pt.execute({ verb: "ppt.read_theme", args: {} });
  assert.deepEqual(th.masters[0].layouts, []);
  assert.equal((await dEdge.pt.execute({ verb: "ppt.read_notes", args: { index: 0 } })).notes, "");

  // findShapeIndex with null target & null id
  await assert.rejects(() => dEdge.pt.execute({ verb: "ppt.delete_shape", args: { slide: 0 } }), (e) => e.code === CODES.INVALID);

  // captureInverse on slide/shape with null id + missing shape + unreadable box
  const ciNoId = await dEdge.pt.captureInverse({ verb: "ppt.set_shape_text", args: { slide: 0, shape: "NoId", text: "X" } });
  assert.equal(ciNoId.args.slideId, undefined);
  assert.equal(ciNoId.args.shapeId, undefined);
  assert.equal(await dEdge.pt.captureInverse({ verb: "ppt.move_shape", args: { slide: 0, shape: "Missing", left: 10 } }), null);
  assert.equal(await dEdge.pt.captureInverse({ verb: "ppt.align_shapes", args: { slide: 0, shapes: ["NoId", "Missing"], mode: "left" } }), null);
  assert.equal(await dEdge.pt.captureInverse({ verb: "ppt.align_shapes", args: { slide: 0, shapes: ["NoId", "NoBox"], mode: "left" } }), null);
  assert.equal(await dEdge.pt.captureInverse({ verb: "ppt.match_size", args: { slide: 0, shapes: ["OnlyOne"] } }), null);
  assert.equal(await dEdge.pt.captureInverse({ verb: "ppt.apply_layout", args: { slide: 0, layout: "Two" } }) !== null, true);

  // completeInverse ADDS_SHAPES shapes fallback & empty null
  assert.deepEqual(dEdge.pt.completeInverse({ verb: "ppt.add_callout_card", args: { slide: 0 }, result: { shapes: ["A", "B"] } }), {
    verb: "ppt.delete_shape",
    args: { slide: 0, _shapes: ["A", "B"] },
  });
  assert.equal(dEdge.pt.completeInverse({ verb: "ppt.add_callout_card", args: { slide: 0 }, result: {} }), null);

  // delete_shape _shapes with plain string refs & missing ref; move_shape _restore with missing ref
  const delStr = await dEdge.pt.execute({ verb: "ppt.delete_shape", args: { slide: 0, _shapes: ["Missing", "NoId"] } });
  assert.deepEqual(delStr.deleted, ["NoId"]);
  const mvRest = await dEdge.pt.execute({ verb: "ppt.move_shape", args: { slide: 0, _restore: [{ shape: "Missing", left: 0, top: 0, width: 10, height: 10 }] } });
  assert.equal(mvRest.restored, 0);

  // 2. set_shape_bullets captureInverse & _restore catches (null text, empty paragraph, throwing bulletFormat/getSubstring)
  const badBullets = makeRichShape("BadBullets", "", {
    onLoad(p) {
      if (p.includes("bulletFormat")) throw new Error("no bulletFormat");
    },
    throwSubstring: true,
  });
  badBullets.textFrame.textRange.text = null;
  const emptyParaBullets = makeRichShape("EmptyPara", "\rItem");
  emptyParaBullets.textFrame.textRange.paragraphFormat.bulletFormat = {
    get visible() { return true; },
    set visible(_) { throw new Error("read-only bulletFormat"); },
  };
  const origGetSub = emptyParaBullets.textFrame.textRange.getSubstring;
  emptyParaBullets.textFrame.textRange.getSubstring = (s, l) => {
    const r = origGetSub(s, l);
    r.paragraphFormat = { indentLevel: "not-int" };
    return r;
  };
  const badSubOnly = makeRichShape("BadSubOnly", "HasText", { throwSubstring: true });
  const dBul = makeRichDeck({ slideConfigs: [{ shapes: [badBullets, emptyParaBullets, badSubOnly] }] });
  const ciBadSub = await dBul.pt.captureInverse({ verb: "ppt.set_shape_bullets", args: { slide: 0, shape: "BadSubOnly", items: ["A"] } });
  assert.equal(ciBadSub.args._restore.levels, undefined);
  const ciBadBul = await dBul.pt.captureInverse({ verb: "ppt.set_shape_bullets", args: { slide: 0, shape: "BadBullets", items: ["A"] } });
  assert.equal(ciBadBul.args._restore.text, "");
  assert.equal(ciBadBul.args._restore.bulletVisible, undefined);
  assert.equal(ciBadBul.args._restore.levels, undefined);
  const ciEmptyPara = await dBul.pt.captureInverse({ verb: "ppt.set_shape_bullets", args: { slide: 0, shape: "EmptyPara", items: ["A"] } });
  assert.equal(ciEmptyPara.args._restore.levels, undefined);
  // Restore with undefined text, throwing bulletFormat.visible, and throwing getSubstring
  await dBul.pt.execute({
    verb: "ppt.set_shape_bullets",
    args: { slide: 0, shape: "EmptyPara", _restore: { text: undefined, bulletVisible: false, levels: [0] } },
  });
  await dBul.pt.execute({
    verb: "ppt.set_shape_bullets",
    args: { slide: 0, shape: "BadBullets", _restore: { text: "Line1", bulletVisible: true, levels: [1] } },
  });

  // 3. Validation error paths: add_image bounds, add_table non-array row, set_slide_background empty color, add_callout_card empty metric, align_shapes bad mode, builders null arrays, match_size 0-axis lines
  const dVal = makeRichDeck({
    pageSetup: { slideWidth: 200, slideHeight: 540, load() {} },
    slideConfigs: [
      {
        shapes: [
          makeRichShape("VLine1", "", { type: "Line", textFrame: null, left: 20, top: 20, width: 0, height: 100 }),
          makeRichShape("VLine2", "", { type: "Line", textFrame: null, left: 40, top: 20, width: 0, height: 120 }),
          makeRichShape("HLine1", "", { type: "Line", textFrame: null, left: 20, top: 20, width: 100, height: 0 }),
          makeRichShape("HLine2", "", { type: "Line", textFrame: null, left: 20, top: 40, width: 120, height: 0 }),
        ],
      },
    ],
  });
  await assert.rejects(() => dVal.pt.execute({ verb: "ppt.add_image", args: { slide: 99, base64: "QUFB" } }), (e) => e.code === CODES.BOUNDS);
  await assert.rejects(() => dVal.pt.execute({ verb: "ppt.add_table", args: { slide: 0, rows: 1, cols: 1, cells: ["not-array"] } }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => dVal.pt.execute({ verb: "ppt.set_slide_background", args: { slide: 0, color: "" } }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => dVal.pt.execute({ verb: "ppt.add_callout_card", args: { slide: 0, metric: "", label: "L", left: 10, top: 10 } }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => dVal.pt.execute({ verb: "ppt.align_shapes", args: { slide: 0, shapes: ["VLine1", "VLine2"], mode: "bogus" } }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => dVal.pt.execute({ verb: "ppt.add_card_grid", args: { slide: 0, items: null } }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => dVal.pt.execute({ verb: "ppt.add_process_flow", args: { slide: 0, steps: null } }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => dVal.pt.execute({ verb: "ppt.add_timeline", args: { slide: 0, milestones: null } }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => dVal.pt.execute({ verb: "ppt.add_process_flow", args: { slide: 0, steps: [{}, { label: "B" }] } }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => dVal.pt.execute({ verb: "ppt.add_timeline", args: { slide: 0, milestones: [{ date: "Q1" }, { date: "Q2", title: "B" }] } }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => dVal.pt.execute({ verb: "ppt.add_timeline", args: { slide: 0, milestones: [{ date: null, title: "A" }, { date: "Q2", title: "B" }] } }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => dVal.pt.execute({ verb: "ppt.match_size", args: { slide: 0, shapes: null } }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => dVal.pt.execute({ verb: "ppt.match_size", args: { slide: 0, shapes: ["VLine1", "VLine2"], dimension: "width" } }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => dVal.pt.execute({ verb: "ppt.match_size", args: { slide: 0, shapes: ["HLine1", "HLine2"], dimension: "height" } }), (e) => e.code === CODES.INVALID);
  // Narrow 200pt slide with 4 cards (cardW=12, cardW-24 < 0 -> fitFontSize returns null -> ?? 16 fallback) & body omitted
  // Wait: cardW-24 must be > 0 for add_text_box; test with width=260, 4 cards: cardW=27, cardW-24=3 -> inner=3-14.4 < 0 -> fitFontSize returns null!
  const dTiny = makeRichDeck({ pageSetup: { slideWidth: 260, slideHeight: 540, load() {} }, slideConfigs: [{ shapes: [] }] });
  const cgTiny = await dTiny.pt.execute({
    verb: "ppt.add_card_grid",
    args: { slide: 0, items: [{ title: "A" }, { title: "B" }, { title: "C" }, { title: "D" }] },
  });
  assert.equal(cgTiny.cards, 4);
  const pfTitleAlias = await dTiny.pt.execute({
    verb: "ppt.add_process_flow",
    args: { slide: 0, steps: [{ title: "Start" }, { title: "Finish" }] },
  });
  assert.equal(pfTitleAlias.steps, 2);

  // 4. replace_text_everywhere group edge cases: empty group, deep group (>5), broken group load, missing group.shapes, non-matching leaf, null-id leaf path restore
  const makeDeep = (n) =>
    n === 0
      ? makeRichShape("TooDeep", "Old")
      : makeRichShape(`DG${n}`, "", { type: "Group", textFrame: null, group: { shapes: { items: [makeDeep(n - 1)], load() {} } } });
  const grpEmpty = makeRichShape("EmptyGrp", "", { type: "Group", textFrame: null, group: { shapes: { items: undefined, load() {} } } });
  const grpNoLoad = makeRichShape("NoLoadGrp", "", { type: "Group", textFrame: null, group: { shapes: {} } });
  const grpThrow = makeRichShape("ThrowGrp", "", { type: "Group", textFrame: null, group: { shapes: { load() { throw new Error("grp fail"); } } } });
  const leafNoId = makeRichShape("LeafNoId", "OldLeaf", { id: null });
  const leafMiss = makeRichShape("LeafMiss", "Unrelated", { id: "lm-1" });
  const grpMix = makeRichShape("MixGrp", "", { type: "Group", textFrame: null, group: { shapes: { items: [leafNoId, leafMiss], load() {} } } });
  const dGrp = makeRichDeck({ slideConfigs: [{ shapes: [grpEmpty, grpNoLoad, grpThrow, makeDeep(7), grpMix] }] });
  const repGrp = await dGrp.pt.execute({ verb: "ppt.replace_text_everywhere", args: { query: "Old", replace: "New" } });
  assert.equal(repGrp.changed, 1);
  assert.equal(leafNoId.textFrame.textRange.text, "NewLeaf");
  await dGrp.pt.execute({ verb: "ppt.replace_text_everywhere", args: { _restore: repGrp.before } });
  assert.equal(leafNoId.textFrame.textRange.text, "OldLeaf");

  // 5. deck_audit font-load catch + > 20 placeholders (placeholders_total + truncated: true)
  const manyPh = Array.from({ length: 22 }, (_, i) =>
    makeRichShape(`PH${i}`, `TODO item ${i}`, {
      left: 40 + (i % 4) * 200,
      top: 120 + Math.floor(i / 4) * 60,
      width: 150,
      height: 40,
      onLoad(p) {
        if (i === 0 && p.includes("font/size")) throw new Error("font size err");
      },
    }),
  );
  const dPh = makeRichDeck({
    slideConfigs: [
      { shapes: [makeRichShape("Title 1", "Lots"), ...manyPh], notesSlide: { body: null, load() {} } },
    ],
  });
  const auditPh = await dPh.pt.execute({ verb: "ppt.deck_audit", args: {} });
  assert.equal(auditPh.placeholders.length, 20);
  assert.equal(auditPh.placeholders_total, 22);
  assert.equal(auditPh.truncated, true);

  // 6. normalize_typography _restore missing slide/shape/font + chunk error fallback + export_rehearsal_script null notesSlide
  const noFont = makeRichShape("NoFont", "Txt");
  noFont.textFrame.textRange.font = null;
  const dNormEdge = makeRichDeck({
    slideConfigs: [
      { shapes: [noFont, makeRichShape("Title 1", "Ok")], notesSlide: null },
    ],
  });
  const normRest = await dNormEdge.pt.execute({
    verb: "ppt.normalize_typography",
    args: {
      _restore: [
        { slide: 99, shape: "Title 1", size: 20 },
        { slide: 0, shape: "Missing", size: 20 },
        { slide: 0, shape: "NoFont", size: 20 },
      ],
    },
  });
  assert.equal(normRest.shapes_updated, 0);
  const rehNull = await dNormEdge.pt.execute({ verb: "ppt.export_rehearsal_script", args: {} });
  assert.equal(rehNull.notes_supported, false);

  // Chunk failure inside normalize_typography falls back to per-slide isolation
  let syncCalls = 0;
  const dChunkFail = makeRichDeck({
    slideConfigs: [
      { shapes: [makeRichShape("Title 1", "S1")] },
      { shapes: [makeRichShape("Title 1", "S2")] },
    ],
    onSync() {
      syncCalls += 1;
      // Fail the first batch chunk run (after initial total+size run) AND fail the second isolated slide
      if (syncCalls === 3 || syncCalls === 10) throw new Error("transient batch boom");
    },
  });
  const normFallback = await dChunkFail.pt.execute({ verb: "ppt.normalize_typography", args: { title_size: 26 } });
  assert.equal(normFallback.slides_updated, 1);

  // 7. cleanupShapes catch when rollback delete throws + fullBackdropOf skips no-fill & no-box shapes + effectiveBgOf no-box & non-overlapping
  let addN = 0;
  const dCleanCatch = makeRichDeck({
    slideConfigs: [
      {
        shapes: [
          makeRichShape("NoFillBg", "", { left: 0, top: 0, width: 960, height: 540, fillType: "NoFill", fillColor: null }),
          makeRichShape("NoBoxSolid", "", { left: undefined, fillType: "Solid", fillColor: "#111111" }),
          makeRichShape("SideCard", "", { left: 600, top: 400, width: 100, height: 60, fillType: "Solid", fillColor: "#FFFFFF" }),
          makeRichShape("NoBoxText", "Floating", { left: undefined }),
          makeRichShape("LeftText", "On dark", { left: 40, top: 40, width: 200, height: 50 }),
        ],
        onAddShape() {
          addN += 1;
          if (addN === 2) throw new Error("second shape failed");
        },
      },
    ],
  });
  // Exercise fullBackdropOf low-z-order skipping NoFillBg & NoBoxSolid BEFORE set_slide_background adds a backdrop at index 0
  await dCleanCatch.pt.execute({ verb: "ppt.add_timeline", args: { slide: 0, milestones: [{ date: "Q1", title: "A" }, { date: "Q2", title: "B" }] } }).catch(() => {});
  addN = 0;
  // Exercise effectiveBgOf no-box & non-overlapping
  await dCleanCatch.pt.execute({ verb: "ppt.set_slide_background", args: { slide: 0, color: "#0F172A" } });
  // Make cleanup delete throw on rollback
  const dCleanBoom = makeRichDeck({
    slideConfigs: [
      {
        shapes: [],
        onAddShape() {
          addN += 1;
          if (addN === 4) {
            dCleanBoom.presentation.slides.load = () => { throw new Error("cleanup boom"); };
            throw new Error("builder fail");
          }
        },
      },
    ],
  });
  addN = 2;
  await assert.rejects(
    () => dCleanBoom.pt.execute({ verb: "ppt.add_callout_card", args: { slide: 0, metric: "1%", label: "L", left: 40, top: 40 } }),
    /builder fail/,
  );

  // 8. titleFromUrl edge cases: trailing slash / empty segment & malformed percent encoding
  const dUrl1 = makeRichDeck({ documentUrl: "/" });
  assert.equal((await dUrl1.pt.snapshot()).data.title, "presentation");
  const dUrl2 = makeRichDeck({ documentUrl: "https://sharepoint.example/sites/a/%E0%A4%A.pptx?web=1" });
  assert.equal((await dUrl2.pt.snapshot()).data.title, "%E0%A4%A.pptx");
});
