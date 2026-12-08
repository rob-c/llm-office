import assert from "node:assert/strict";
import test from "node:test";
import { createPptAdapter, DECK } from "../src/hosts/powerpoint/index.js";
import { chartSpec, chartSvg, compact, rasterize } from "../src/hosts/powerpoint/chart.js";
import { VERBS } from "../src/core/verbs.js";
import { CODES } from "../src/core/errors.js";
import { acceptCapture } from "../src/core/vision.js";
import "../src/hosts/powerpoint/verbs.js";

/** Build a minimal valid PNG header (24+ bytes) with given IHDR width and height as base64. */
function fakePngBase64(width, height) {
  const buf = Buffer.alloc(32);
  buf[0] = 0x89;
  buf[1] = 0x50;
  buf[2] = 0x4e;
  buf[3] = 0x47;
  buf[4] = 0x0d;
  buf[5] = 0x0a;
  buf[6] = 0x1a;
  buf[7] = 0x0a;
  buf.writeUInt32BE(13, 8);
  buf.write("IHDR", 12, "ascii");
  buf.writeUInt32BE(width, 16);
  buf.writeUInt32BE(height, 20);
  return buf.toString("base64");
}

function makeShape(name, text = "", opts = {}) {
  const id = "id" in opts ? opts.id : `id-${name}-${Math.random().toString(36).slice(2, 6)}`;
  const fontObj = opts.font ?? {
    bold: opts.bold ?? false,
    italic: opts.italic ?? false,
    size: opts.size ?? 18,
    color: "fontColor" in opts ? opts.fontColor : "#111111",
  };
  const bulletFormat = { visible: opts.bulletVisible ?? false };
  const subLevels = { ...(opts.subLevels ?? {}) };
  const paraFmt =
    opts.paragraphFormat !== undefined
      ? opts.paragraphFormat
      : {
          horizontalAlignment: opts.align ?? "Left",
          bulletFormat,
        };
  const textRange = {
    text,
    font: fontObj,
    paragraphFormat: paraFmt,
    getSubstring(start, len) {
      if (opts.throwSub) throw new Error("getSubstring unsupported");
      const key = `${start}:${len}`;
      return {
        load() {},
        paragraphFormat: {
          get indentLevel() {
            return subLevels[key];
          },
          set indentLevel(v) {
            if (opts.throwIndent) throw new Error("indent unsupported");
            subLevels[key] = v;
          },
        },
      };
    },
  };
  const fillObj =
    opts.fill !== undefined
      ? opts.fill
      : {
          type: opts.fillType ?? "NoFill",
          foregroundColor: opts.fillColor ?? null,
          transparency: opts.transparency,
          setSolidColor(c) {
            this.type = "Solid";
            this.foregroundColor = c;
          },
          clear() {
            this.type = "NoFill";
            this.foregroundColor = null;
          },
        };
  const lineFormat =
    opts.lineFormat !== undefined
      ? opts.lineFormat
      : { visible: true, color: "#000000", weight: 1 };

  const shape = {
    id,
    name,
    type: opts.type ?? "GeometricShape",
    left: "left" in opts ? opts.left : 40,
    top: "top" in opts ? opts.top : 40,
    width: "width" in opts ? opts.width : 200,
    height: "height" in opts ? opts.height : 60,
    fill: fillObj,
    lineFormat,
    textFrame:
      opts.textFrame !== undefined
        ? opts.textFrame
        : {
            textRange,
            wordWrap: true,
            autoSizeSetting: "None",
            verticalAlignment: "Top",
          },
    group: opts.group,
    getTable: opts.getTable,
    _subLevels: subLevels,
    load(props) {
      opts.onLoad?.(props, shape);
    },
    delete() {
      shape._deleted = true;
      opts.onDelete?.(shape);
    },
    setZOrder(dir) {
      opts.onZOrder?.(dir, shape);
    },
  };
  return shape;
}

function makeTable(name, grid, opts = {}) {
  let values = grid.map((r) => [...r]);
  const cellObjs = new Map();
  const table = {
    rowCount: grid.length,
    columnCount: grid[0]?.length ?? 0,
    get values() {
      if (opts.throwValues) throw new Error("values unsupported");
      return values;
    },
    set values(v) {
      values = v.map((r) => [...r]);
    },
    load() {},
    ...(opts.noCellApi
      ? {}
      : {
          getCellOrNullObject(r, c) {
            const key = `${r},${c}`;
            if (!cellObjs.has(key)) {
              const inBounds = r >= 0 && r < values.length && c >= 0 && c < (values[r]?.length ?? 0);
              const isNull = !inBounds || Boolean(opts.nullCells?.includes(key));
              cellObjs.set(key, {
                isNullObject: isNull,
                get text() {
                  return values[r]?.[c] ?? "";
                },
                set text(v) {
                  if (values[r]) values[r][c] = v;
                },
                load() {},
              });
            }
            return cellObjs.get(key);
          },
        }),
  };
  return makeShape(name, "", {
    type: "Table",
    textFrame: null,
    fill: null,
    ...opts,
    getTable: () => table,
  });
}

function makeDeck(opts = {}) {
  let shapeSeq = 1;
  const defaultMasters = opts.masters ?? [
    {
      id: "m1",
      name: "Office Theme",
      layouts: [
        { id: "l-title", name: "Title Slide" },
        { id: "l-tc", name: "Title and Content" },
        { id: "l-blank", name: "Blank" },
      ],
      colours: opts.themeColours ?? null,
    },
  ];
  const masters = defaultMasters.map((m) => ({
    id: m.id,
    name: m.name,
    layouts: {
      items: m.layouts.map((l) => ({ ...l })),
      load() {},
    },
    themeColorScheme: m.colours
      ? {
          getThemeColor(name) {
            const key = name[0].toLowerCase() + name.slice(1);
            return { value: m.colours[key] ?? m.colours[name] ?? "#000000" };
          },
        }
      : undefined,
    load() {},
  }));

  const attachMutators = (slide) => {
    const items = slide.shapes.items;
    const wire = (s) => {
      const origDelete = s.delete;
      s.delete = () => {
        const idx = items.indexOf(s);
        if (idx >= 0) items.splice(idx, 1);
        origDelete?.();
      };
      s.setZOrder = (dir) => {
        const idx = items.indexOf(s);
        if (idx < 0) return;
        items.splice(idx, 1);
        if (dir === "SendToBack") items.unshift(s);
        else if (dir === "BringToFront") items.push(s);
        else if (dir === "SendBackward") items.splice(Math.max(0, idx - 1), 0, s);
        else if (dir === "BringForward") items.splice(Math.min(items.length, idx + 1), 0, s);
      };
    };
    for (const s of items) wire(s);

    slide.shapes.addTextBox = (text, box) => {
      const sh = makeShape(`TextBox ${shapeSeq++}`, text, {
        type: "TextBox",
        left: box.left,
        top: box.top,
        width: box.width,
        height: box.height,
        ...(opts.newShapeOpts ?? {}),
      });
      wire(sh);
      items.push(sh);
      return sh;
    };
    slide.shapes.addGeometricShape = (geom, box) => {
      const sh = makeShape(`${geom} ${shapeSeq++}`, "", {
        type: "GeometricShape",
        left: box.left,
        top: box.top,
        width: box.width,
        height: box.height,
        ...(opts.newShapeOpts ?? {}),
      });
      wire(sh);
      items.push(sh);
      return sh;
    };
    slide.shapes.addLine = (_type, box) => {
      const sh = makeShape(`Line ${shapeSeq++}`, "", {
        type: "Line",
        textFrame: null,
        fill: null,
        left: box.left,
        top: box.top,
        width: box.width,
        height: box.height,
      });
      wire(sh);
      items.push(sh);
      return sh;
    };
    slide.shapes.addTable = (rows, cols, tableOpts) => {
      if (opts.onAddTable) opts.onAddTable(rows, cols, tableOpts);
      const sh = makeTable(
        `Table ${shapeSeq++}`,
        tableOpts.values ?? Array.from({ length: rows }, () => Array.from({ length: cols }, () => "")),
        { left: tableOpts.left, top: tableOpts.top, width: tableOpts.width ?? 400, height: tableOpts.height ?? 160 },
      );
      sh._options = tableOpts;
      wire(sh);
      items.push(sh);
      return sh;
    };
  };

  const slides = (opts.slides ?? [{ shapes: [makeShape("Title 1", "Intro")] }]).map((cfg, idx) => {
    const masterId = cfg.masterId ?? masters[0].id;
    let layoutLoaded = false;
    const layoutObj = {
      id: cfg.layoutId ?? "l-tc",
      _name: cfg.layoutName ?? "Title and Content",
      get name() {
        if (cfg.strictLayoutLoad && !layoutLoaded) throw new Error("PropertyNotLoaded: layout.name");
        return this._name;
      },
      load() {
        layoutLoaded = true;
      },
    };
    const slide = {
      id: "id" in cfg ? cfg.id : `slide-${idx + 1}`,
      layout: layoutObj,
      slideMaster:
        cfg.slideMaster !== undefined
          ? cfg.slideMaster
          : {
              id: masterId,
              load() {
                if (cfg.throwMasterLoad) {
                  // Simulate Office.js failing batch clearing pending loads if layout wasn't synced first
                  if (cfg.strictLayoutLoad) throw new Error("slideMaster not available");
                  throw new Error("slideMaster load error");
                }
              },
            },
      notesSlide:
        "notesSlide" in cfg
          ? cfg.notesSlide
          : cfg.notes !== undefined
            ? { body: { text: cfg.notes }, load() {} }
            : undefined,
      shapes: {
        items: [...(cfg.shapes ?? [])],
        load(props) {
          cfg.onShapesLoad?.(props, slide);
        },
      },
      applyLayout(l) {
        layoutObj.id = l.id;
        layoutObj._name = l.name;
      },
      getImageAsBase64(o) {
        const val = typeof opts.captureImage === "function" ? opts.captureImage(o, slide) : (opts.captureImage ?? fakePngBase64(800, 450));
        return { value: val };
      },
      delete() {
        const at = slides.indexOf(slide);
        if (at >= 0) slides.splice(at, 1);
      },
      moveTo(pos) {
        const at = slides.indexOf(slide);
        if (at < 0) return;
        const [s] = slides.splice(at, 1);
        slides.splice(pos, 0, s);
      },
    };
    attachMutators(slide);
    return slide;
  });

  const selectedSlides = opts.selectedSlides ?? [];
  const presentation = {
    pageSetup: opts.pageSetup ?? { slideWidth: 960, slideHeight: 540, load() {} },
    slideMasters: {
      items: masters,
      load() {},
      getItemAt(i) {
        return masters[i];
      },
    },
    slides: {
      get items() {
        return slides;
      },
      load() {},
      add(addOpts) {
        const cfg = opts.onSlideAdd?.(addOpts) ?? { shapes: [makeShape("Title 1", ""), makeShape("Content Placeholder 2", "")] };
        const s = {
          id: `slide-${slides.length + 1}`,
          layout: { id: addOpts?.layoutId ?? "l-tc", name: "Title and Content", load() {} },
          slideMaster: { id: addOpts?.slideMasterId ?? masters[0].id, load() {} },
          shapes: { items: [...(cfg.shapes ?? [])], load() {} },
          delete() {
            const at = slides.indexOf(s);
            if (at >= 0) slides.splice(at, 1);
          },
          moveTo(pos) {
            const at = slides.indexOf(s);
            if (at < 0) return;
            const [item] = slides.splice(at, 1);
            slides.splice(pos, 0, item);
          },
        };
        attachMutators(s);
        slides.push(s);
      },
    },
    setSelectedSlides(ids) {
      presentation._selectedSlideIds = ids;
    },
    ...(opts.noSelection
      ? {}
      : {
          getSelectedSlides() {
            if (opts.throwSelection) throw new Error("selection failed");
            return {
              items: selectedSlides.map((i) => slides[i]).filter(Boolean),
              load() {},
            };
          },
        }),
  };

  let syncCount = 0;
  const PowerPoint = {
    async run(fn) {
      const ctx = {
        presentation,
        async sync() {
          syncCount += 1;
          opts.onSync?.(syncCount);
        },
      };
      return fn(ctx);
    },
  };

  const office = {
    context: {
      document: {
        setSelectedDataAsync(base64, imgOpts, cb) {
          if (opts.onSetSelectedData) return opts.onSetSelectedData(base64, imgOpts, cb, slides);
          const targetId = presentation._selectedSlideIds?.[0];
          const targetSlide = slides.find((s) => s.id === targetId) ?? slides[0];
          const pic = makeShape(`Picture ${shapeSeq++}`, "", {
            type: "Image",
            textFrame: null,
            fill: null,
            left: imgOpts.imageLeft ?? 40,
            top: imgOpts.imageTop ?? 40,
            width: imgOpts.imageWidth ?? 200,
            height: imgOpts.imageHeight ?? 120,
          });
          targetSlide.shapes.items.push(pic);
          cb({ status: "succeeded" });
        },
      },
    },
  };

  const pt = createPptAdapter({
    PowerPoint,
    office,
    documentUrl: opts.documentUrl ?? "https://contoso.example/Q4.pptx",
    rasterize: opts.rasterize ?? (async () => fakePngBase64(320, 180)),
    imageTimeoutMs: opts.imageTimeoutMs ?? 50,
  });

  return { pt, slides, presentation, masters };
}

// ── PR2-01 & PR2-02: normalize_typography null-text guard, safe font reads, chunk dedup, mutated slide count

test("PR2-01 & PR2-02: normalize_typography guards null text/throwing font reads and deduplicates chunk fallback", async () => {
  // PR2-01: textless shape produces texts[idx] === null (must NOT coerce to "null"), and font.size/color throw after fallback
  const img = makeShape("HeroImg", "", { type: "Image", textFrame: null });
  const throwingFont = makeShape("Title 1", "Quarterly Review", {
    font: {
      get size() {
        throw new Error("PropertyNotLoaded: size");
      },
      set size(v) {
        this._setSize = v;
      },
      get color() {
        throw new Error("PropertyNotLoaded: color");
      },
      set color(v) {
        this._setColor = v;
      },
    },
    onLoad(props) {
      if (props.includes("font/size")) throw new Error("font load failed");
    },
  });
  const emptyTitle = makeShape("Title 2", "   ");
  const d1 = makeDeck({ slides: [{ shapes: [img, throwingFont, emptyTitle] }, { shapes: [img] }] });
  const r1 = await d1.pt.execute({ verb: "ppt.normalize_typography", args: { title_size: 28, title_color: "#111111" } });
  assert.equal(r1.slides_updated, 1, "only slide 0 had a mutated shape");
  assert.equal(r1.shapes_updated, 1);
  assert.equal(throwingFont.textFrame.textRange.font._setSize, 28);
  assert.equal(throwingFont.textFrame.textRange.font._setColor, "#111111");
  assert.equal(r1.before[0].size, undefined, "unreadable font.size omitted from Undo snap");
  assert.equal(r1.before[0].color, undefined, "unreadable font.color omitted from Undo snap");

  // PR2-02: chunk fails on slide 1 AFTER slide 0 already synced -> fallback skips slide 0 (no double count or duplicate before!)
  const s0Title = makeShape("Title 1", "Slide Zero", { size: 20 });
  const s1Title = makeShape("Title 1", "Slide One", { size: 20 });
  const s2Title = makeShape("Title 1", "Slide Two", { size: 20 });
  let s1FailOnce = true;
  const d2 = makeDeck({
    slides: [
      { shapes: [s0Title] },
      {
        shapes: [s1Title],
        onShapesLoad() {
          if (s1FailOnce) {
            s1FailOnce = false;
            throw new Error("transient chunk failure on slide 1");
          }
        },
      },
      { shapes: [s2Title] },
    ],
    onSync(n) {
      // Throw inside slide 1's chunk processing after slide 0 synced
      if (n === 10) throw new Error("chunk sync boom on slide 1");
    },
  });
  const r2 = await d2.pt.execute({ verb: "ppt.normalize_typography", args: { title_size: 30 } });
  assert.equal(r2.slides_updated, 3);
  assert.equal(r2.shapes_updated, 3, "slide 0 was NOT double-counted on chunk fallback");
  assert.equal(r2.before.filter((b) => b.slide === 0).length, 1, "exact 1 Undo entry for slide 0");
  assert.equal(r2.before[0].size, 20, "original pre-edit size preserved, not overwritten with 30");
  assert.equal(r2.before[0].slideId, "slide-1");
});

// ── PR2-03 & PR2-26: deck_audit & export_rehearsal_script

test("PR2-03 & PR2-26: deck_audit guards font.size, excludes chrome, tightens KPI/top title, reports notes_supported & skipped_slides", async () => {
  const manyFooterWords = Array.from({ length: 90 }, (_, i) => `f${i}`).join(" ");
  const footer = makeShape("Footer Placeholder 1", manyFooterWords, { left: 40, top: 40, width: 300, height: 60 });
  const title1 = makeShape("Title 1", "Overview", { left: 40, top: 40, width: 300, height: 60 });
  // Throwing font.size on loaded shape (inner catch)
  const throwingSize = makeShape("Banner", "Subheading", {
    left: 40,
    top: 200,
    width: 300,
    height: 50,
    font: {
      get size() {
        throw new Error("font.size unreadable");
      },
    },
  });
  // Slide 1: numeric-only KPI token at top + 28pt shape below 30% height -> MUST be reported as untitled!
  const topKpi = makeShape("MetricBox", "94.2%", { left: 40, top: 40, width: 150, height: 50, size: 32 });
  const lowBig = makeShape("MidCallout", "Big Note", { left: 40, top: 200, width: 300, height: 60, size: 28 });

  const d = makeDeck({
    slides: [
      { shapes: [title1, footer, throwingSize], notesSlide: undefined },
      { shapes: [topKpi, lowBig] },
    ],
  });
  const audit = await d.pt.execute({ verb: "ppt.deck_audit", args: {} });
  assert.deepEqual(audit.dense_slides, [], "chrome Footer words excluded from dense-slide count");
  assert.deepEqual(audit.overlaps, [], "chrome Footer excluded from overlap checks");
  assert.deepEqual(audit.untitled_slides, [1], "KPI token and mid-slide 28pt box are not mistaken for slide title");
  assert.equal(audit.notes_supported, false, "emits notes_supported: false when notesSlide missing/broken");

  // Chunk failure & per-slide fallback with skipped_slides in deck_audit AND export_rehearsal_script
  const badAuditShape = makeShape("BadShape", "Text");
  Object.defineProperty(badAuditShape, "name", {
    get() {
      throw new Error("corrupt slide 1 shape");
    },
  });
  const dSkip = makeDeck({
    slides: [
      { shapes: [makeShape("Title 1", "Good Slide")] },
      { shapes: [badAuditShape] },
    ],
  });
  const auditSkip = await dSkip.pt.execute({ verb: "ppt.deck_audit", args: {} });
  assert.equal(auditSkip.slides_audited, 1);
  assert.deepEqual(auditSkip.skipped_slides, [1]);

  const dRehSkip = makeDeck({
    slides: [
      { shapes: [makeShape("Title 1", "Good Slide")], notes: "Hello world" },
      { shapes: [makeShape("Title 1", "Broken Slide")], notes: "Boom" },
      { shapes: [makeShape("Title 1", "Recovered Slide")], notes: "After failure" },
    ],
  });
  Object.defineProperty(dRehSkip.slides[1], "shapes", {
    get() {
      throw new Error("rehearsal slide boom");
    },
  });
  const reh = await dRehSkip.pt.execute({ verb: "ppt.export_rehearsal_script", args: {} });
  assert.equal(reh.slides, 2);
  assert.deepEqual(reh.skipped_slides, [1]);
});

// ── PR2-04 & PR2-16: fillOf transparency isolation & #AARRGGBB / #RGB normalization

test("PR2-04 & PR2-16: fillOf survives throwing transparency getter and luminance/textColourOf normalize #RGB and #AARRGGBB", async () => {
  const throwingTransFill = {
    type: "Solid",
    foregroundColor: "#0F172A",
    get transparency() {
      throw new Error("PropertyNotLoaded: transparency");
    },
    setSolidColor(c) {
      this.foregroundColor = c;
    },
  };
  const bg = makeShape("Backdrop", "", { left: 0, top: 0, width: 960, height: 540, fill: throwingTransFill });
  const shortHexText = makeShape("Note3", "Dark on dark", { left: 40, top: 100, width: 300, height: 50, fontColor: "#111" });
  const argbText = makeShape("Note8", "ARGB dark", { left: 40, top: 200, width: 300, height: 50, fontColor: "#FF111111" });
  const oddColorText = makeShape("NoteOdd", "Named", { left: 40, top: 300, width: 300, height: 50, fontColor: "not-hex" });
  const d = makeDeck({ slides: [{ shapes: [bg, shortHexText, argbText, oddColorText] }] });

  const geo = await d.pt.execute({ verb: "ppt.read_slide_geometry", args: { index: 0 } });
  assert.equal(geo.shapes[0].fill, "#0F172A", "fillOf still reads foregroundColor when transparency throws");

  // Check set_slide_background BEFORE format_shape so Note3 still holds raw 3-digit "#111" for normaliseHex6/textColourOf!
  const bg2 = await d.pt.execute({ verb: "ppt.set_slide_background", args: { slide: 0, color: "#0F172A" } });
  assert.match(bg2.contrast_warning, /Note3/);
  assert.match(bg2.contrast_warning, /Note8/);
  const f1 = await d.pt.execute({ verb: "ppt.format_shape", args: { slide: 0, shape: "Note3", color: "#111" } });
  assert.ok(f1.contrast, "3-digit #111 on #0F172A flagged as low contrast");
});

// ── PR2-05: resolveSlide & findShapeIndex strict ID matching (no positional/name fallback when IDs exist)

test("PR2-05: stale slideId or shapeId never falls back to positional index or shape name", async () => {
  const sA = makeShape("Box", "A", { id: "sh-1" });
  const d = makeDeck({ slides: [{ id: "sl-1", shapes: [sA] }, { id: "sl-2", shapes: [makeShape("Box", "B", { id: "sh-2" })] }] });

  // Stale slideId on delete_slide MUST reject with BOUNDS instead of deleting slide 0 (with and without index)!
  await assert.rejects(
    () => d.pt.execute({ verb: "ppt.delete_slide", args: { index: 0, slideId: "deleted-slide-id" } }),
    (e) => e.code === CODES.BOUNDS,
  );
  await assert.rejects(
    () => d.pt.execute({ verb: "ppt.delete_slide", args: { slideId: "deleted-slide-id" } }),
    (e) => e.code === CODES.BOUNDS,
  );
  assert.equal(d.slides.length, 2, "unrelated slide 0 was NOT deleted");

  // Stale shapeId on delete_shape MUST reject with INVALID instead of deleting shape "Box"!
  await assert.rejects(
    () => d.pt.execute({ verb: "ppt.delete_shape", args: { slide: 0, shape: "Box", shapeId: "deleted-shape-id" } }),
    (e) => e.code === CODES.INVALID,
  );
  assert.equal(d.slides[0].shapes.items.length, 1, "unrelated shape Box was NOT deleted");

  // Fallback still works when items carry NO IDs at all
  const dNoIds = makeDeck({ slides: [{ id: null, shapes: [makeShape("Box", "A", { id: null })] }] });
  const delNoId = await dNoIds.pt.execute({ verb: "ppt.delete_shape", args: { slide: 0, shape: "Box", shapeId: "any-id" } });
  assert.equal(delNoId.deleted, "Box");
});

// ── PR2-06 & PR2-07: apply_layout sync order, layoutNamed trim/id lookup, and sameMasterOnly guard

test("PR2-06 & PR2-07: apply_layout syncs layout before slideMaster, trims/matches layout ID, and rejects cross-master layouts", async () => {
  const masters = [
    { id: "m1", name: "Light Master", layouts: [{ id: "m1-title", name: "Title Slide" }, { id: "m1-sec", name: "Section" }] },
    { id: "m2", name: "Dark Master", layouts: [{ id: "m2-dark", name: "Dark Cover" }, { id: "m2-sec", name: "Section" }] },
  ];

  // PR2-06: strictLayoutLoad verifies slide.layout.load("id,name") was synced before slideMaster throws
  const dStrict = makeDeck({
    masters,
    slides: [{ masterId: "m2", layoutId: "m2-dark", layoutName: "Dark Cover", strictLayoutLoad: true, throwMasterLoad: true }],
  });
  const invStrict = await dStrict.pt.captureInverse({ verb: "ppt.apply_layout", args: { slide: 0, layout: "Section" } });
  assert.equal(invStrict.args.layout, "Dark Cover");
  const appStrict = await dStrict.pt.execute({ verb: "ppt.apply_layout", args: { slide: 0, layout: "  m2-sec  " } });
  assert.equal(appStrict.layout, "Section");
  assert.equal(appStrict.before, "Dark Cover");

  // PR2-07: sameMasterOnly rejects cross-master layout by name, id, and numeric index
  const dMulti = makeDeck({
    masters,
    slides: [{ masterId: "m2", layoutId: "m2-dark", layoutName: "Dark Cover" }],
  });
  await assert.rejects(
    () => dMulti.pt.execute({ verb: "ppt.apply_layout", args: { slide: 0, layout: "Title Slide" } }),
    (e) => e.code === CODES.INVALID && /slide master/.test(e.message) && /Dark Cover/.test(e.message),
  );
  await assert.rejects(
    () => dMulti.pt.execute({ verb: "ppt.apply_layout", args: { slide: 0, layout: "m1-title" } }),
    (e) => e.code === CODES.INVALID && /slide master/.test(e.message),
  );
  await assert.rejects(
    () => dMulti.pt.execute({ verb: "ppt.apply_layout", args: { slide: 0, layout: 0 } }),
    (e) => e.code === CODES.INVALID && /slide master/.test(e.message),
  );
  // Same-master layout matched by trimmed ID succeeds
  const okId = await dMulti.pt.execute({ verb: "ppt.apply_layout", args: { slide: 0, layout: "  m2-sec  " } });
  assert.equal(okId.layout, "Section");
  assert.equal(dMulti.slides[0].layout.id, "m2-sec");
});

// ── PR2-08: add_text_box & add_shape isolate verticalAlignment and horizontalAlignment post-sync

test("PR2-08: add_text_box and add_shape commit shape creation before applying alignment in isolated try/catch", async () => {
  const throwAlignOpts = {
    paragraphFormat: {
      set horizontalAlignment(_) {
        throw new Error("horizontalAlignment requires 1.10");
      },
    },
  };
  const d = makeDeck({ slides: [{ shapes: [] }], newShapeOpts: throwAlignOpts });
  const tb = await d.pt.execute({ verb: "ppt.add_text_box", args: { slide: 0, text: "Hello", align: "Center" } });
  assert.ok(tb.shape);
  assert.equal(tb.slideId, "slide-1");

  // Also test verticalAlignment throwing on add_shape
  const d2 = makeDeck({
    slides: [{ shapes: [] }],
    newShapeOpts: {
      textFrame: {
        textRange: { text: "", font: {}, paragraphFormat: { set horizontalAlignment(_) { throw new Error("no hAlign"); } } },
        set verticalAlignment(_) {
          throw new Error("no vAlign");
        },
        wordWrap: true,
        autoSizeSetting: "None",
      },
    },
  });
  const sh = await d2.pt.execute({ verb: "ppt.add_shape", args: { slide: 0, shape: "rectangle", text: "Box", left: 40, top: 40, align: "Right" } });
  assert.ok(sh.shape);
  assert.equal(sh.slideId, "slide-1");
});

// ── PR2-09: add_table validation bounds, 1D cells rejection, 1.8 fallback without specificCellProperties

test("PR2-09: add_table enforces row/col bounds, rejects 1D cells, and retries without specificCellProperties on 1.8 hosts", async () => {
  const d = makeDeck({ slides: [{ shapes: [] }] });
  await assert.rejects(() => d.pt.execute({ verb: "ppt.add_table", args: { slide: 0, rows: 51, cols: 2 } }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => d.pt.execute({ verb: "ppt.add_table", args: { slide: 0, rows: 2, cols: 21 } }), (e) => e.code === CODES.INVALID);
  await assert.rejects(
    () => d.pt.execute({ verb: "ppt.add_table", args: { slide: 0, rows: 2, cols: 2, cells: ["a", "b"] } }),
    (e) => e.code === CODES.INVALID,
  );

  // 1.8 host rejects specificCellProperties -> retries unstyled and returns style_note
  const d18 = makeDeck({
    slides: [{ shapes: [] }],
    onAddTable(_r, _c, opts) {
      if (opts.specificCellProperties) throw new Error("specificCellProperties unsupported on 1.8");
    },
  });
  const res = await d18.pt.execute({
    verb: "ppt.add_table",
    args: { slide: 0, rows: 2, cols: 2, cells: [["H1", "H2"], ["1", "2"]], header_fill: "#1D4ED8" },
  });
  assert.ok(res.shape);
  assert.match(res.style_note, /PowerPointApi 1\.9/);
  assert.equal(res.slideId, "slide-1");

  // Unstyled addTable failure still rethrows
  const dFail = makeDeck({
    slides: [{ shapes: [] }],
    onAddTable() {
      throw new Error("addTable hard failure");
    },
  });
  await assert.rejects(() => dFail.pt.execute({ verb: "ppt.add_table", args: { slide: 0, rows: 2, cols: 2 } }), /addTable hard failure/);
});

// ── PR2-10: set_shape_bullets CRLF offsets, indent reset when omitted, visible=false on empty items

test("PR2-10: set_shape_bullets handles CRLF offsets in captureInverse/_restore, resets indentLevel=0, and hides bullets on empty items", async () => {
  // CRLF (\r\n = length 2): "AA" at 0:2, "BBB" at 4:3, "C" at 8:1
  const sh = makeShape("ListBox", "AA\r\nBBB\rC", {
    bulletVisible: true,
    subLevels: { "0:2": 0, "4:3": 2, "8:1": 1 },
  });
  const d = makeDeck({ slides: [{ shapes: [sh] }] });
  const inv = await d.pt.captureInverse({ verb: "ppt.set_shape_bullets", args: { slide: 0, shape: "ListBox", items: ["X"] } });
  assert.deepEqual(inv.args._restore.levels, [0, 2, 1], "CRLF offset advanced by 2, \\r by 1");

  // Omitting levels/level resets indentLevel = 0 best-effort without adding `indented` field
  const flat = await d.pt.execute({ verb: "ppt.set_shape_bullets", args: { slide: 0, shape: "ListBox", items: ["First", "Second"] } });
  assert.equal(flat.indented, undefined);
  assert.equal(sh._subLevels["0:5"], 0);
  assert.equal(sh._subLevels["6:6"], 0);

  // Restore CRLF text + levels
  await d.pt.execute(inv);
  assert.equal(sh._subLevels["4:3"], 2);
  assert.equal(sh._subLevels["8:1"], 1);

  // Empty items hides bullets (bulletFormat.visible = false)
  const cleared = await d.pt.execute({ verb: "ppt.set_shape_bullets", args: { slide: 0, shape: "ListBox", items: [] } });
  assert.equal(cleared.bullets, 0);
  assert.equal(sh.textFrame.textRange.paragraphFormat.bulletFormat.visible, false);

  // Omitting levels on 1.9 host where indentLevel throws is absorbed silently
  const sh19 = makeShape("List19", "Old", { throwIndent: true });
  const d19 = makeDeck({ slides: [{ shapes: [sh19] }] });
  const r19 = await d19.pt.execute({ verb: "ppt.set_shape_bullets", args: { slide: 0, shape: "List19", items: ["One"] } });
  assert.equal(r19.indented, undefined);
});

// ── PR2-11: titleCandidates & add_slide pattern, TextBox priority, widened slice

test("PR2-11: titleCandidates matches Headline/Header, prioritizes TextBox over GeometricShape, and widens candidate slice", async () => {
  const decors = Array.from({ length: 5 }, (_, i) => makeShape(`Decor${i}`, "", { type: "GeometricShape" }));
  const headerBox = makeShape("Section Header", "Roadmap 2026", { type: "GeometricShape" });
  const tb = makeShape("TextBox 9", "Priority Heading", { type: "TextBox" });
  const d = makeDeck({
    slides: [
      { shapes: [...decors, headerBox] },
      { shapes: [...decors, tb] },
    ],
    onSlideAdd: () => ({ shapes: [makeShape("Main Headline", ""), makeShape("Content Placeholder 1", "")] }),
  });
  const snap = await d.pt.execute({ verb: "ppt.snapshot", args: {} });
  assert.equal(snap.outline[0].title, "Roadmap 2026");
  assert.equal(snap.outline[1].title, "Priority Heading");

  const added = await d.pt.execute({ verb: "ppt.add_slide", args: { layout: "Title and Content", title: "New Headline", bullets: ["Item 1"] } });
  assert.equal(added.placed_as, undefined, "Main Headline placeholder matched");
  assert.equal(d.slides[2].shapes.items[0].textFrame.textRange.text, "New Headline");
});

// ── PR2-12 & PR2-13: chunked find_text & replace_text_everywhere + grouped tables

test("PR2-12 & PR2-13: find_text and replace_text_everywhere chunk with error isolation and handle grouped tables", async () => {
  // Grouped table (both cell API and 1.8 values API) + nested group
  const grpTbl19 = makeTable("InnerTbl19", [["OldCo Q1", "100"]], { id: "gt-19" });
  const grpTbl18 = makeTable("InnerTbl18", [["OldCo Q2", "200"]], { id: "gt-18", noCellApi: true });
  const grpText = makeShape("InnerTxt", "OldCo note", { id: "gtxt-1" });
  const groupShape = makeShape("ComboGroup", "", {
    id: "grp-1",
    type: "Group",
    textFrame: null,
    group: {
      shapes: {
        items: [grpText, grpTbl19, grpTbl18],
        load() {},
      },
    },
  });
  const dGrp = makeDeck({ slides: [{ id: "sl-g", shapes: [groupShape] }] });
  const rep = await dGrp.pt.execute({ verb: "ppt.replace_text_everywhere", args: { query: "OldCo", replace: "NewCo" } });
  assert.equal(rep.changed, 3);
  assert.equal(grpText.textFrame.textRange.text, "NewCo note");
  assert.equal(grpTbl19.getTable().values[0][0], "NewCo Q1");
  assert.equal(grpTbl18.getTable().values[0][0], "NewCo Q2");
  assert.ok(rep.before.every((b) => b.slideId === "sl-g"));

  // Undo restores all 3 (grouped text + both grouped tables) even after inserting a slide before sl-g!
  dGrp.slides.unshift({ id: "sl-front", shapes: { items: [], load() {} } });
  const undo = await dGrp.pt.execute({ verb: "ppt.replace_text_everywhere", args: { _restore: rep.before } });
  assert.equal(undo.changed, 3);
  assert.equal(grpText.textFrame.textRange.text, "OldCo note");
  assert.equal(grpTbl19.getTable().values[0][0], "OldCo Q1");
  assert.equal(grpTbl18.getTable().values[0][0], "OldCo Q2");

  // Also test _restore missing group child leaf (skipped cleanly)
  const missUndo = await dGrp.pt.execute({
    verb: "ppt.replace_text_everywhere",
    args: { _restore: [{ slide: 0, slideId: "sl-g", shape: "ComboGroup", shapeId: "grp-1", childPath: "Ghost", text: "x" }] },
  });
  assert.equal(missUndo.changed, 0);

  // PR2-12: chunk fallback & per-slide error isolation in find_text and replace_text_everywhere
  let syncF = 0;
  const dFindErr = makeDeck({
    slides: [
      { shapes: [makeShape("T0", "needle here")] },
      { shapes: [makeShape("T1", "needle fail")] },
      { shapes: [makeShape("T2", "needle ok")] },
    ],
    onSync() {
      syncF += 1;
      // Fail chunk on slide 1 and isolated slide 1
      if (syncF === 5 || syncF === 7) throw new Error("slide 1 search boom");
    },
  });
  const fRes = await dFindErr.pt.execute({ verb: "ppt.find_text", args: { query: "needle" } });
  assert.equal(fRes.hits.length, 2);
  assert.equal(fRes.errors.length, 1);
  assert.equal(fRes.errors[0].slide, 1);

  let syncR = 0;
  const dRepErr = makeDeck({
    slides: [
      { shapes: [makeShape("T0", "Old zero")] },
      { shapes: [makeShape("T1", "Old one")] },
      { shapes: [makeShape("T2", "Old two")] },
    ],
    onSync() {
      syncR += 1;
      // Fail chunk on slide 1 and isolated slide 1
      if (syncR === 6 || syncR === 8) throw new Error("slide 1 replace boom");
    },
  });
  const rRes = await dRepErr.pt.execute({ verb: "ppt.replace_text_everywhere", args: { query: "Old", replace: "New" } });
  assert.equal(rRes.changed, 2);
  assert.equal(rRes.before.length, 2);
  assert.equal(rRes.errors.length, 1);
  assert.equal(rRes.errors[0].slide, 1);
});

// ── PR2-14: slideId propagation in ADDS_SHAPE / ADDS_SHAPES / completeInverse / normalize_typography _restore

test("PR2-14: slideId propagates through ADDS_SHAPE, ADDS_SHAPES, completeInverse, and Undo survives slide shifts", async () => {
  const d = makeDeck({
    slides: [
      { id: "sl-A", shapes: [makeShape("Title 1", "A", { size: 20 })] },
      { id: "sl-B", shapes: [] },
    ],
  });
  const callout = await d.pt.execute({ verb: "ppt.add_callout_card", args: { slide: 1, metric: "99%", label: "Uptime", left: 40, top: 40 } });
  assert.equal(callout.slideId, "sl-B");
  const invCallout = d.pt.completeInverse({ verb: "ppt.add_callout_card", args: { slide: 1 }, result: callout });
  assert.equal(invCallout.args.slideId, "sl-B");

  const grid = await d.pt.execute({ verb: "ppt.add_card_grid", args: { slide: 1, items: [{ title: "A", body: "a" }, { title: "B", body: "b" }] } });
  assert.equal(grid.slideId, "sl-B");
  const flow = await d.pt.execute({ verb: "ppt.add_process_flow", args: { slide: 1, steps: ["S1", "S2"] } });
  assert.equal(flow.slideId, "sl-B");
  const tl = await d.pt.execute({ verb: "ppt.add_timeline", args: { slide: 1, milestones: [{ date: "Q1", title: "Go" }, { date: "Q2", title: "Ship" }] } });
  assert.equal(tl.slideId, "sl-B");
  const ch = await d.pt.execute({ verb: "ppt.add_chart", args: { slide: 1, chart_type: "column", categories: ["A"], series: [{ values: [1] }] } });
  assert.equal(ch.slideId, "sl-B");
  const invCh = d.pt.completeInverse({ verb: "ppt.add_chart", args: { slide: 1 }, result: ch });
  assert.equal(invCh.args.slideId, "sl-B");

  // normalize_typography Undo resolves by slideId after slide 0 shifts to index 1
  const norm = await d.pt.execute({ verb: "ppt.normalize_typography", args: { title_size: 32, from: 0, to: 0 } });
  d.slides.unshift({ id: "sl-NEW", shapes: { items: [], load() {} } });
  const restored = await d.pt.execute({ verb: "ppt.normalize_typography", args: { _restore: norm.before } });
  assert.equal(restored.slides_updated, 1);
  assert.equal(d.slides[1].shapes.items[0].textFrame.textRange.font.size, 20);
});

// ── PR2-15: set_slide_background only reuses low-z-order opaque backdrops & resets transparency

test("PR2-15: set_slide_background ignores high-z-order overlays and semi-transparent shapes, and resets transparency=0", async () => {
  const semiTrans = makeShape("SemiBg", "", { left: 0, top: 0, width: 960, height: 540, fillType: "Solid", fillColor: "#111111", transparency: 0.4 });
  const title = makeShape("Title 1", "Hello", { left: 40, top: 40, width: 300, height: 60 });
  const topOverlay = makeShape("TopOverlay", "", { left: 0, top: 0, width: 960, height: 540, fillType: "Solid", fillColor: "#000000" });
  const d = makeDeck({ slides: [{ shapes: [semiTrans, title, topOverlay] }] });

  const bg = await d.pt.execute({ verb: "ppt.set_slide_background", args: { slide: 0, color: "#0F172A" } });
  assert.equal(bg.replaced_color, undefined, "neither semi-transparent nor high-z-order overlay was hijacked");
  assert.equal(d.slides[0].shapes.items.length, 4);

  // Read-only transparency getter/setter when updating an existing opaque low-z-order backdrop is safely caught
  const roFill = {
    type: "Solid",
    foregroundColor: "#0F172A",
    get transparency() {
      return 0;
    },
    set transparency(_) {
      throw new Error("read-only transparency");
    },
    setSolidColor(c) {
      this.foregroundColor = c;
    },
  };
  const roBg = makeShape("RoBg", "", { left: 0, top: 0, width: 960, height: 540, fill: roFill });
  const dRo = makeDeck({ slides: [{ shapes: [roBg] }] });
  const upd = await dRo.pt.execute({ verb: "ppt.set_slide_background", args: { slide: 0, color: "#1E293B" } });
  assert.equal(upd.replaced_color, "#0F172A");
  assert.equal(roFill.foregroundColor, "#1E293B");
});

// ── PR2-17 & PR2-18: coverReport skips full-bleed background image; collectWarnings omits child fix

test("PR2-17 & PR2-18: coverReport skips full-bleed hero image and collectWarnings emits builder-level hint without child fix", async () => {
  const hero = makeShape("HeroImg", "", { type: "Image", textFrame: null, fill: null, left: 0, top: 0, width: 960, height: 540 });
  const existing = makeShape("Title 1", "Overlap Me", { left: 48, top: 130, width: 400, height: 60 });
  const d = makeDeck({ slides: [{ shapes: [hero, existing] }] });

  const overHeroOnly = await d.pt.execute({ verb: "ppt.add_text_box", args: { slide: 0, text: "Caption", left: 48, top: 400, width: 300, height: 50 } });
  assert.equal(overHeroOnly.covers, undefined, "full-bleed background image at z-order 0 is NOT reported as covered");

  const grid = await d.pt.execute({
    verb: "ppt.add_card_grid",
    args: { slide: 0, top: 130, height: 200, items: [{ title: "A", body: "1" }, { title: "B", body: "2" }] },
  });
  assert.ok(grid.covers?.some((c) => c.name === "Title 1"));
  assert.equal(grid.fix, undefined, "single-child move_shape fix omitted for composite builder");
  assert.match(grid.hint, /composite group/i);
});

// ── PR2-19: add_image bounds check & sync throw catch

test("PR2-19: add_image checks slide bounds before inserting and catches synchronous setSelectedDataAsync throws", async () => {
  const d = makeDeck({ slides: [{ shapes: [] }] });
  await assert.rejects(
    () => d.pt.execute({ verb: "ppt.add_image", args: { slide: 0, base64: "QUFB", left: 900, top: 40, width: 100, height: 60 } }),
    (e) => e.code === CODES.BOUNDS,
  );
  await assert.rejects(
    () => d.pt.execute({ verb: "ppt.add_image", args: { slide: 0, base64: "QUFB", left: 40, top: 540 } }),
    (e) => e.code === CODES.BOUNDS,
  );
  await assert.rejects(
    () => d.pt.execute({ verb: "ppt.add_image", args: { slide: 0, base64: "QUFB", top: 480, height: 100 } }),
    (e) => e.code === CODES.BOUNDS,
  );

  const dSyncThrow = makeDeck({
    slides: [{ shapes: [] }],
    onSetSelectedData() {
      throw new Error("sync setSelectedDataAsync explosion");
    },
  });
  await assert.rejects(
    () => dSyncThrow.pt.execute({ verb: "ppt.add_image", args: { slide: 0, base64: "QUFB", left: 40, top: 40, width: 100, height: 100 } }),
    /sync setSelectedDataAsync explosion/,
  );
});

// ── PR2-20, PR2-21, PR2-22: textless guards + canonical shape.name, lineFormat guard + lowContrast, format_shape null Undo

test("PR2-20, PR2-21, PR2-22: textless rejection with table hint, lineFormat guard + style lowContrast, and empty format_shape Undo", async () => {
  const tbl = makeTable("DataTbl", [["A"]], { id: "t-1" });
  const pic = makeShape("LogoPic", "", { id: "p-1", type: "Image", textFrame: null, fill: null, lineFormat: null });
  const box = makeShape("Card1", "Dark text", { id: "c-1", fontColor: "#111111" });
  const emptyBox = makeShape("Empty1", "", { id: "e-1", fontColor: "#111111" });
  const d = makeDeck({ slides: [{ shapes: [tbl, pic, box, emptyBox] }] });

  // PR2-20: textless shapes rejected with table hint; ID-addressed shape returns canonical shape.name
  await assert.rejects(
    () => d.pt.execute({ verb: "ppt.set_shape_text", args: { slide: 0, shape: "DataTbl", text: "x" } }),
    (e) => e.code === CODES.INVALID && /format_table_cell/.test(e.message),
  );
  await assert.rejects(
    () => d.pt.execute({ verb: "ppt.set_shape_bullets", args: { slide: 0, shape: "LogoPic", items: ["x"] } }),
    (e) => e.code === CODES.INVALID,
  );
  await assert.rejects(
    () => d.pt.execute({ verb: "ppt.format_shape", args: { slide: 0, shape: "LogoPic", bold: true } }),
    (e) => e.code === CODES.INVALID,
  );
  const byId = await d.pt.execute({ verb: "ppt.set_shape_text", args: { slide: 0, shape: "c-1", text: "Dark text updated" } });
  assert.equal(byId.shape, "Card1", "returns canonical shape.name instead of ID");

  // PR2-21: missing lineFormat rejected with CODES.INVALID; dark fill on text shape emits lowContrast, empty shape does not
  await assert.rejects(
    () => d.pt.execute({ verb: "ppt.set_shape_style", args: { slide: 0, shape: "LogoPic", outline: "#FF0000" } }),
    (e) => e.code === CODES.INVALID && /outline/.test(e.message),
  );
  const styledDark = await d.pt.execute({ verb: "ppt.set_shape_style", args: { slide: 0, shape: "Card1", fill: "#0F172A" } });
  assert.ok(styledDark.contrast, "dark fill behind dark text emits contrast warning");
  const styledEmpty = await d.pt.execute({ verb: "ppt.set_shape_style", args: { slide: 0, shape: "Empty1", fill: "#0F172A" } });
  assert.equal(styledEmpty.contrast, undefined, "empty decorative shape emits no contrast warning");

  // PR2-22: captureInverse returns null when nothing requested could be captured
  assert.equal(await d.pt.captureInverse({ verb: "ppt.format_shape", args: { slide: 0, shape: "Card1" } }), null);
});

// ── PR2-23 & PR2-24: align_shapes negative gap shift/overflow & match_size clamped return + axis-scoped Undo

test("PR2-23 & PR2-24: align_shapes shifts/warns on negative gap, match_size returns clamped dimensions, and Undo captures only modified axes", async () => {
  // Fits on slide when shifted left/up
  const s1 = makeShape("S1", "1", { id: "s1", left: 600, top: 300, width: 200, height: 150 });
  const s2 = makeShape("S2", "2", { id: "s2", left: 620, top: 320, width: 200, height: 150 });
  const s3 = makeShape("S3", "3", { id: "s3", left: 640, top: 340, width: 200, height: 150 });
  const d = makeDeck({ slides: [{ shapes: [s1, s2, s3] }] });

  const ciAlignH = await d.pt.captureInverse({ verb: "ppt.align_shapes", args: { slide: 0, shapes: ["S1", "S2", "S3"], mode: "distribute_h" } });
  assert.deepEqual(Object.keys(ciAlignH.args._restore[0]).sort(), ["left", "shape", "shapeId"]);
  const dh = await d.pt.execute({ verb: "ppt.align_shapes", args: { slide: 0, shapes: ["S1", "S2", "S3"], mode: "distribute_h" } });
  assert.match(dh.warning, /shifted to fit/);
  assert.equal(s1.left, 360);
  assert.equal(s2.left, 560);
  assert.equal(s3.left, 760);

  // Restore only left without touching top
  s1.top = 99;
  await d.pt.execute(ciAlignH);
  assert.equal(s1.left, 600);
  assert.equal(s1.top, 99, "move_shape._restore did not overwrite untouched top");

  const ciAlignV = await d.pt.captureInverse({ verb: "ppt.align_shapes", args: { slide: 0, shapes: ["S1", "S2", "S3"], mode: "distribute_v" } });
  assert.deepEqual(Object.keys(ciAlignV.args._restore[0]).sort(), ["shape", "shapeId", "top"]);
  const dv = await d.pt.execute({ verb: "ppt.align_shapes", args: { slide: 0, shapes: ["S1", "S2", "S3"], mode: "distribute_v" } });
  assert.match(dv.warning, /shifted to fit/);

  // Combined width/height exceeds slide dimension
  const w1 = makeShape("W1", "1", { left: 100, top: 50, width: 400, height: 220 });
  const w2 = makeShape("W2", "2", { left: 120, top: 60, width: 400, height: 220 });
  const w3 = makeShape("W3", "3", { left: 140, top: 70, width: 400, height: 220 });
  const dOver = makeDeck({ slides: [{ shapes: [w1, w2, w3] }] });
  const overH = await dOver.pt.execute({ verb: "ppt.align_shapes", args: { slide: 0, shapes: ["W1", "W2", "W3"], mode: "distribute_h" } });
  assert.match(overH.warning, /exceeds the slide width/);
  const overV = await dOver.pt.execute({ verb: "ppt.align_shapes", args: { slide: 0, shapes: ["W1", "W2", "W3"], mode: "distribute_v" } });
  assert.match(overV.warning, /exceeds the slide height/);

  // Invalid mode/dimension in captureInverse returns null
  assert.equal(await d.pt.captureInverse({ verb: "ppt.align_shapes", args: { slide: 0, shapes: ["S1", "S2"], mode: "bogus" } }), null);
  assert.equal(await d.pt.captureInverse({ verb: "ppt.match_size", args: { slide: 0, shapes: ["S1", "S2"], dimension: "bogus" } }), null);

  // match_size returns clamped appliedW/appliedH and captures only modified axes
  const wide = makeShape("Wide", "w", { id: "mw1", left: 0, top: 0, width: 1200, height: 700 });
  const small = makeShape("Small", "s", { id: "mw2", left: 40, top: 40, width: 100, height: 80 });
  const dMs = makeDeck({ slides: [{ shapes: [wide, small] }] });
  const ciMsW = await dMs.pt.captureInverse({ verb: "ppt.match_size", args: { slide: 0, shapes: ["Wide", "Small"], dimension: "width" } });
  assert.deepEqual(Object.keys(ciMsW.args._restore[0]).sort(), ["left", "shape", "shapeId", "width"]);
  const ciMsH = await dMs.pt.captureInverse({ verb: "ppt.match_size", args: { slide: 0, shapes: ["Wide", "Small"], dimension: "height" } });
  assert.deepEqual(Object.keys(ciMsH.args._restore[0]).sort(), ["height", "shape", "shapeId", "top"]);
  const msBoth = await dMs.pt.execute({ verb: "ppt.match_size", args: { slide: 0, shapes: ["Wide", "Small"], dimension: "both", reference: "first" } });
  assert.equal(msBoth.width, 960, "returned width is clamped to slide width");
  assert.equal(msBoth.height, 540, "returned height is clamped to slide height");
  assert.ok(msBoth.warning);
});

// ── PR2-25: read_slide_geometry left-column candidate, overlap verification, obstructed fallback

test("PR2-25: read_slide_geometry suggests left column, filters overlapping candidates, and emits obstructed: true on fallback", async () => {
  // Content on the right -> left-column candidate suggested
  const rightContent = makeShape("RightPanel", "Content", { left: 500, top: 120, width: 400, height: 360 });
  const dLeft = makeDeck({ slides: [{ shapes: [rightContent] }] });
  const gLeft = await dLeft.pt.execute({ verb: "ppt.read_slide_geometry", args: { index: 0 } });
  assert.equal(gLeft.suggested_content_box.left, 48);
  assert.equal(gLeft.suggested_content_box.width, 436);
  assert.equal(gLeft.suggested_content_box.obstructed, undefined);

  // Content fills entire body area -> falls back to defaultBox with obstructed: true
  const fullBody = makeShape("FullContent", "Everywhere", { left: 48, top: 110, width: 864, height: 390 });
  const dObs = makeDeck({ slides: [{ shapes: [fullBody] }] });
  const gObs = await dObs.pt.execute({ verb: "ppt.read_slide_geometry", args: { index: 0 } });
  assert.equal(gObs.suggested_content_box.obstructed, true);
});

// ── PR2-27: add_card_grid per-item accent contrast & empty body skip; add_process_flow detail trim

test("PR2-27: add_card_grid contrast-guards per-item accent bar and skips empty body; add_process_flow trims whitespace detail", async () => {
  const d = makeDeck({ slides: [{ shapes: [] }] });
  const grid = await d.pt.execute({
    verb: "ppt.add_card_grid",
    args: {
      slide: 0,
      fill: "#0F172A",
      items: [
        { title: "Card A", body: "   ", accent: "#111111" }, // low-contrast dark accent on dark fill + whitespace body
        { title: "Card B", body: "Details", accent: "#38BDF8" },
      ],
    },
  });
  // Card A has 3 shapes (card, bar, heading — no body!), Card B has 4 shapes -> total 7
  assert.equal(grid.shapes.length, 7);
  const barA = d.slides[0].shapes.items[1];
  assert.equal(barA.fill.foregroundColor, "#FFFFFF", "low-contrast per-item accent bar auto-adapted to white");

  const dFlow = makeDeck({ slides: [{ shapes: [] }] });
  const flow = await dFlow.pt.execute({
    verb: "ppt.add_process_flow",
    args: { slide: 0, steps: [{ label: "One", detail: "   " }, { label: "Two", detail: "  Real detail  " }] },
  });
  // 2 chevrons + 1 detail box (whitespace detail skipped!)
  assert.equal(flow.shapes.length, 3);
});

// ── PR2-28: themeColours ARGB normalization, add_chart target slideMaster, read_theme per-master colours

test("PR2-28: themeColours normalizes #AARRGGBB, add_chart uses target slide master, read_theme includes per-master colours", async () => {
  const masters = [
    {
      id: "m1",
      name: "Default",
      layouts: [{ id: "l1", name: "Title Slide" }],
      colours: { accent1: "#FF112233", accent2: "#FF445566", accent3: "#FF778899", accent4: "non-hex" },
    },
    {
      id: "m2",
      name: "Brand",
      layouts: [{ id: "l2", name: "Brand Content" }],
      colours: { accent1: "#FFAA1122", accent2: "#FFBB2233", accent3: "#FFCC3344" },
    },
  ];
  let capturedSvg = "";
  const d = makeDeck({
    masters,
    slides: [{ masterId: "m1", shapes: [] }, { masterId: "m2", shapes: [] }],
    rasterize: async (svg) => {
      capturedSvg = svg;
      return fakePngBase64(320, 180);
    },
  });
  const theme = await d.pt.execute({ verb: "ppt.read_theme", args: {} });
  assert.equal(theme.colours.accent1, "#112233", "8-digit ARGB normalized to #RRGGBB");
  assert.equal(theme.masters[0].colours.accent1, "#112233");
  assert.equal(theme.masters[1].colours.accent1, "#AA1122");

  // Chart on slide 1 uses m2's Brand accents, not m1's
  const ch = await d.pt.execute({
    verb: "ppt.add_chart",
    args: { slide: 1, chart_type: "column", categories: ["A", "B"], series: [{ name: "S", values: [1, 2] }] },
  });
  assert.equal(ch.colours, "the deck's theme");
  assert.ok(capturedSvg.includes("#AA1122"), "used slide 1 master accent colour");

  // Fallback to masters[0] when slideMaster load throws
  const dFallback = makeDeck({
    masters,
    slides: [{ masterId: "m2", throwMasterLoad: true, shapes: [] }],
    rasterize: async (svg) => {
      capturedSvg = svg;
      return fakePngBase64(320, 180);
    },
  });
  await dFallback.pt.execute({
    verb: "ppt.add_chart",
    args: { slide: 0, chart_type: "column", categories: ["A"], series: [{ values: [1] }] },
  });
  assert.ok(capturedSvg.includes("#112233"), "fell back to masters[0] when slideMaster.load threw");
});

// ── PR2-29 & PR2-30: chart.js bounded legend, dynamic tick precision, horizontal bar clamp & tickStep

test("PR2-29 & PR2-30: chart.js bounds legend with +N more, increases tick precision on collisions, clamps bar width, and thins X ticks", async () => {
  // PR2-29: 24-slice pie on short canvas triggers tighter cols + overflow "+N more" and never overlaps title
  const bigPie = chartSpec({
    chart_type: "pie",
    title: "Many Slices",
    categories: Array.from({ length: 24 }, (_, i) => `Category ${i + 1}`),
    series: [{ values: Array.from({ length: 24 }, () => 10) }],
  });
  const pieSvg = chartSvg(bigPie, { width: 360, height: 140 });
  assert.match(pieSvg, /\+\d+ more/, "overflow legend entries summarized with +N more");
  // Every legend rectY >= top + 20 (48 + 20 = 68)
  const rectYs = [...pieSvg.matchAll(/<rect x="[^"]+" y="([^"]+)" width="10" height="10"/g)].map((m) => Number(m[1]));
  assert.ok(rectYs.length > 0 && rectYs.every((y) => y >= 68), `expected rectY >= 68, got ${rectYs}`);
  assert.ok(!pieSvg.includes("xmlns"), "invariant: no xmlns in SVG");

  // PR2-30: colliding ticks ($1.01M..$1.04M) dynamically increase compact() precision
  const narrowLine = chartSpec({
    chart_type: "line",
    categories: ["Q1", "Q2", "Q3", "Q4"],
    series: [{ name: "ARR", values: [1_010_000, 1_020_000, 1_030_000, 1_040_000] }],
  });
  const lineSvg = chartSvg(narrowLine, { width: 480, height: 240 });
  assert.ok(lineSvg.includes("1.01M") && lineSvg.includes("1.04M"), "dynamic precision disambiguates colliding million ticks");

  // Deep collision (precision 1..4 all collide) hits fallback return in formatTicks
  const ultraNarrow = chartSpec({
    chart_type: "line",
    categories: ["A", "B"],
    series: [{ name: "TinyDiff", values: [1_000_000.1, 1_000_000.2] }],
  });
  assert.ok(chartSvg(ultraNarrow).includes("1M"));

  // Narrow horizontal bar chart clamps plot.x + plot.w + rightPad <= width and thins X-axis ticks (both SVG and Canvas)
  const narrowBar = chartSpec({
    chart_type: "bar",
    categories: ["Very Long Category Label A", "Very Long Category Label B"],
    series: [{ name: "Rev", values: [1_250_000, 2_500_000] }],
  });
  const barSvg = chartSvg(narrowBar, { width: 160, height: 140 });
  const barRects = [...barSvg.matchAll(/<rect x="([^"]+)" y="[^"]+" width="([^"]+)" height="[^"]+" rx="2"/g)];
  for (const m of barRects) {
    assert.ok(Number(m[1]) + Number(m[2]) <= 160, `bar right edge ${Number(m[1]) + Number(m[2])} <= 160`);
  }

  // Also cover Canvas rasterize path for narrow bar + pie overflow + tickStep thinning
  const prevDoc = globalThis.document;
  try {
    const drawnTexts = [];
    globalThis.document = {
      createElement() {
        return {
          width: 0,
          height: 0,
          getContext() {
            return {
              scale() {},
              fillRect() {},
              fillText(t) {
                drawnTexts.push(String(t));
              },
              beginPath() {},
              moveTo() {},
              lineTo() {},
              arc() {},
              closePath() {},
              fill() {},
              stroke() {},
            };
          },
          toDataURL() {
            return `data:image/png;base64,${fakePngBase64(160, 140)}`;
          },
        };
      },
    };
    await rasterize(bigPie, { width: 360, height: 140 });
    assert.ok(drawnTexts.some((t) => /\+\d+ more/.test(t)));
    await rasterize(narrowBar, { width: 160, height: 140 });
  } finally {
    globalThis.document = prevDoc;
  }

  // Compact precision > 1 on small fraction & whole numbers
  assert.equal(compact(10_000_000, 2), "10M");
  assert.equal(compact(1_010_000, 2), "1.01M");
  assert.equal(compact(0.001234, 2), "0.001234");
});

// ── PR2-31: verbs.js slideNum & 100% preview coverage

test("PR2-31: every PowerPoint verb preview uses slideNum (handling slide and index) and covers all branches", () => {
  // Verify { slide: 3 } never previews as "slide 1" on verbs whose schema uses `index`
  for (const verb of ["ppt.read_slide", "ppt.list_shapes", "ppt.read_notes", "ppt.capture_slide", "ppt.duplicate_slide", "ppt.delete_slide", "ppt.read_slide_geometry"]) {
    assert.match(VERBS[verb].preview({ slide: 3 }), /slide 4/, `${verb} with { slide: 3 }`);
    assert.match(VERBS[verb].preview({ index: 2 }), /slide 3/, `${verb} with { index: 2 }`);
  }
  // Verify { index: 4 } works on verbs whose schema uses `slide`
  for (const verb of [
    "ppt.set_shape_text",
    "ppt.set_shape_bullets",
    "ppt.add_text_box",
    "ppt.add_chart",
    "ppt.apply_layout",
    "ppt.add_shape",
    "ppt.add_image",
    "ppt.add_table",
    "ppt.format_shape",
    "ppt.delete_shape",
    "ppt.arrange_shape",
    "ppt.move_shape",
    "ppt.set_notes",
    "ppt.set_slide_background",
    "ppt.set_shape_style",
    "ppt.format_table_cell",
    "ppt.add_callout_card",
    "ppt.align_shapes",
    "ppt.hide_slide",
    "ppt.add_card_grid",
    "ppt.add_process_flow",
    "ppt.add_timeline",
    "ppt.match_size",
  ]) {
    assert.match(VERBS[verb].preview({ index: 4, shape: "Box", text: "Hi", items: ["a"], steps: ["a"], milestones: [{}], shapes: ["a"], rows: 2, cols: 2, row: 0, col: 0, color: "#000", layout: "Blank", metric: "1", label: "L", mode: "left", order: "front" }), /slide 5/, `${verb} with { index: 4 }`);
  }

  // Exercise remaining preview functions & branches in verbs.js for 100% coverage
  assert.match(VERBS["ppt.snapshot"].preview({}), /Read the deck outline$/);
  assert.match(VERBS["ppt.snapshot"].preview({ from: 2 }), /slides 3–end/);
  assert.match(VERBS["ppt.snapshot"].preview({ to: 5 }), /slides 1–6/);
  assert.match(VERBS["ppt.read_slides"].preview({}), /1–10/);
  assert.match(VERBS["ppt.read_slides"].preview({ from: 1, to: 4 }), /2–5/);
  assert.equal(VERBS["ppt.list_layouts"].preview({}), "List slide layouts");
  assert.equal(VERBS["ppt.read_theme"].preview({}), "Read the deck's theme");
  assert.match(VERBS["ppt.find_text"].preview({ query: "hello" }), /hello/);
  assert.equal(VERBS["ppt.read_document_stats"].preview({}), "Read deck statistics");
  assert.match(VERBS["ppt.add_slide"].preview({ layout: "Blank" }), /Add slide using layout Blank/);
  assert.match(VERBS["ppt.add_slide"].preview({ layout: "Title", title: "Hello" }), /“Hello”/);
  assert.match(VERBS["ppt.move_slide"].preview({ from: 0, to: 2 }), /1 → position 3/);
  assert.match(VERBS["ppt.set_shape_bullets"].preview({ slide: 0, shape: "B" }), /0 bullets/);
  assert.match(VERBS["ppt.add_chart"].preview({ slide: 0 }), /column chart/);
  assert.match(VERBS["ppt.add_chart"].preview({ slide: 0, chart_type: "pie", title: "Share", categories: ["A"] }), /pie chart “Share”/);
  assert.match(VERBS["ppt.add_shape"].preview({ slide: 0, shape: "ellipse", text: "Go" }), /an ellipse “Go”/);
  assert.match(VERBS["ppt.add_shape"].preview({ slide: 0 }), /a shape/);
  assert.match(VERBS["ppt.add_image"].preview({ slide: 0, attachment: 2 }), /attached picture 2/);
  assert.match(VERBS["ppt.add_image"].preview({ slide: 0 }), /a picture/);
  assert.match(VERBS["ppt.replace_text_everywhere"].preview({ query: "a", replace: "b" }), /on every slide/);
  assert.match(VERBS["ppt.replace_text_everywhere"].preview({ query: "a", replace: "b", from: 0, to: 1 }), /on slides 1–2/);
  assert.match(VERBS["ppt.arrange_shape"].preview({ slide: 0, shape: "B", order: "unknown" }), /in the stacking order/);
  assert.match(VERBS["ppt.move_shape"].preview({ slide: 0, shape: "B" }), /Move “B” on slide 1$/);
  assert.match(VERBS["ppt.move_shape"].preview({ slide: 0, shape: "B", left: 10, top: 20 }), /to left 10, top 20/);
  assert.equal(VERBS["ppt.get_selection"].preview({}), "Read selected slides & shapes");
  assert.match(VERBS["ppt.align_shapes"].preview({ slide: 0, mode: "left" }), /0 shapes/);
  assert.match(VERBS["ppt.deck_audit"].preview({}), /Audit presentation design/);
  assert.match(VERBS["ppt.hide_slide"].preview({ slide: 0, hidden: false }), /Unhide slide 1/);
  assert.match(VERBS["ppt.hide_slide"].preview({ slide: 0 }), /Hide slide 1/);
  assert.match(VERBS["ppt.add_card_grid"].preview({ slide: 0 }), /0-card grid/);
  assert.match(VERBS["ppt.add_process_flow"].preview({ slide: 0 }), /0-step process flow/);
  assert.match(VERBS["ppt.add_timeline"].preview({ slide: 0 }), /0-milestone timeline/);
  assert.match(VERBS["ppt.match_size"].preview({ slide: 0 }), /Match both of 0 shapes/);
  assert.match(VERBS["ppt.match_size"].preview({ slide: 0, dimension: "width", shapes: ["A", "B"] }), /Match width of 2 shapes/);
  assert.match(VERBS["ppt.normalize_typography"].preview({}), /Normalise deck typography/);
  assert.match(VERBS["ppt.export_rehearsal_script"].preview({}), /Compile rehearsal script/);
});

// ── PR2-34(a) & PR2-32(b) + remaining adapter coverage (mentionables, facts, bumpVersion, deckSpan)

test("PR2-34(a) & PR2-32(b): snapshot populates current slide, capture_slide respects PNG IHDR width, and adapter helpers hit 100%", async () => {
  // PR2-34(a): snapshot includes current slide from selection() (and null when unavailable)
  const dSel = makeDeck({ slides: [{ shapes: [makeShape("Title 1", "One")] }, { shapes: [makeShape("Title 1", "Two")] }], selectedSlides: [1] });
  const snapWithSel = await dSel.pt.snapshot();
  assert.equal(snapWithSel.data.current, 1);
  assert.match(snapWithSel.text, /Current slide: 2/);

  const dNoSel = makeDeck({ slides: [{ shapes: [makeShape("Title 1", "One")] }], throwSelection: true });
  const snapNoSel = await dNoSel.pt.snapshot();
  assert.equal(snapNoSel.data.current, null);

  // PR2-32(b): capture_slide returns real PNG IHDR dimensions instead of forcing requested width
  const realPng = fakePngBase64(800, 450);
  const dCap = makeDeck({ captureImage: realPng });
  const cap = await dCap.pt.execute({ verb: "ppt.capture_slide", args: { index: 0, width: 2048 } });
  assert.equal(cap.width, 800, "IHDR width 800 wins over requested 2048");
  assert.equal(cap.height, 450);
  const accepted = acceptCapture(cap);
  assert.equal(accepted.width, 800);
  assert.equal(accepted.height, 450);

  // Oversized PNG IHDR is NOT hidden by a smaller requested width
  const hugePng = fakePngBase64(1920, 1080);
  const dHuge = makeDeck({ captureImage: hugePng });
  const hugeCap = await dHuge.pt.execute({ verb: "ppt.capture_slide", args: { index: 0, width: 960 } });
  assert.equal(hugeCap.width, 1920);
  assert.throws(() => acceptCapture(hugeCap), /over the 1024 px limit/);

  // mentionables, facts, bumpVersion, deckSpan edge cases
  const m = await dSel.pt.mentionables();
  assert.equal(m.slides.length, 2);
  const f = await dSel.pt.facts();
  assert.equal(f.slides, 2);
  const v0 = dSel.pt.version();
  assert.equal(dSel.pt.bumpVersion(), v0 + 1);

  await assert.rejects(() => dSel.pt.execute({ verb: "ppt.snapshot", args: { from: 1, to: 0 } }), (e) => e.code === CODES.INVALID);
  const bigSlides = Array.from({ length: DECK.refuse + 5 }, (_, i) => ({ shapes: [makeShape("Title 1", `S${i}`)] }));
  const dBig = makeDeck({ slides: bigSlides });
  await assert.rejects(() => dBig.pt.execute({ verb: "ppt.snapshot", args: {} }), (e) => e.code === CODES.TOO_LARGE);
  await assert.rejects(() => dBig.pt.execute({ verb: "ppt.snapshot", args: { from: 0, to: DECK.refuse } }), (e) => e.code === CODES.TOO_LARGE);

  // Additional branch-coverage checks for every edge path in src/hosts/powerpoint/index.js
  await assert.rejects(() => dSel.pt.execute({ verb: "ppt.read_slide", args: { index: 99 } }), (e) => e.code === CODES.BOUNDS);
  await assert.rejects(() => dSel.pt.execute({ verb: "ppt.list_shapes", args: { index: 99 } }), (e) => e.code === CODES.BOUNDS);
  await assert.rejects(() => dSel.pt.execute({ verb: "ppt.capture_slide", args: { index: 99 } }), (e) => e.code === CODES.BOUNDS);
  await assert.rejects(() => dSel.pt.execute({ verb: "ppt.duplicate_slide", args: { index: 99 } }), (e) => e.code === CODES.BOUNDS);
  await assert.rejects(() => dSel.pt.execute({ verb: "ppt.move_slide", args: { from: 99, to: 0 } }), (e) => e.code === CODES.BOUNDS);
  await assert.rejects(() => dSel.pt.execute({ verb: "ppt.add_chart", args: { slide: 0, chart_type: "invalid" } }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => dSel.pt.execute({ verb: "ppt.find_text", args: {} }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => dSel.pt.execute({ verb: "ppt.arrange_shape", args: { slide: 0, shape: "Missing", order: "front" } }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => dSel.pt.execute({ verb: "ppt.move_shape", args: { slide: 0, shape: "Title 1" } }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => dSel.pt.execute({ verb: "ppt.move_shape", args: { slide: 0, shape: "Missing", left: 10 } }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => dSel.pt.execute({ verb: "ppt.add_image", args: { slide: 0 } }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => dSel.pt.execute({ verb: "ppt.add_table", args: { slide: 99, rows: 1, cols: 1 } }), (e) => e.code === CODES.BOUNDS);
  await assert.rejects(() => dSel.pt.execute({ verb: "ppt.replace_text_everywhere", args: { query: "" } }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => dSel.pt.execute({ verb: "ppt.set_shape_text", args: { slide: 99, shape: "Title 1", text: "x" } }), (e) => e.code === CODES.BOUNDS);

  // format_shape italic, add_text_box with fill, add_shape with color alias, set_slide_background on id-less slide
  await dSel.pt.execute({ verb: "ppt.format_shape", args: { slide: 0, shape: "Title 1", italic: true } });
  await dSel.pt.execute({ verb: "ppt.add_text_box", args: { slide: 0, text: "Filled", fill: "#F8FAFC" } });
  await dSel.pt.execute({ verb: "ppt.add_shape", args: { slide: 0, shape: "rectangle", text: "Col", left: 40, top: 300, color: "#111111" } });
  await dSel.pt.execute({ verb: "ppt.add_shape", args: { slide: 0, shape: "rectangle", text: "Col2", left: 260, top: 300, text_color: "#222222" } });
  await assert.rejects(() => dSel.pt.execute({ verb: "ppt.add_image", args: { slide: 0, base64: "QUFB", width: 1000 } }), (e) => e.code === CODES.BOUNDS);
  await assert.rejects(() => dSel.pt.execute({ verb: "ppt.add_image", args: { slide: 0, base64: "QUFB", height: 600 } }), (e) => e.code === CODES.BOUNDS);
  const dNoSlideId = makeDeck({ slides: [{ id: null, shapes: [makeShape("Title 1", "Hi")] }] });
  await dNoSlideId.pt.execute({ verb: "ppt.set_slide_background", args: { slide: 0, color: "#F8FAFC" } });
  // normalize_typography with non-numeric font.size and empty font.color
  const dNullFontNorm = makeDeck({ slides: [{ shapes: [makeShape("Title 1", "Heading", { font: { size: null, color: "" } })] }] });
  const rNullFontNorm = await dNullFontNorm.pt.execute({ verb: "ppt.normalize_typography", args: { title_size: 28, title_color: "#111111" } });
  assert.equal(rNullFontNorm.shapes_updated, 1);
  // fillOf with null foregroundColor + export_rehearsal_script with null-text TextBox
  const nullTextBox = makeShape("TextBox 1", "", { type: "Image", textFrame: null, fill: { type: "Solid", foregroundColor: null } });
  const dGeoNull = makeDeck({ slides: [{ shapes: [nullTextBox] }] });
  const gNull = await dGeoNull.pt.execute({ verb: "ppt.read_slide_geometry", args: { index: 0 } });
  assert.equal(gNull.shapes[0].fill, undefined);
  const rehNullTb = await dGeoNull.pt.execute({ verb: "ppt.export_rehearsal_script", args: {} });
  assert.equal(rehNullTb.script[0].title, "Slide 1");

  // find_text with explicit span (from/to) and non-Error string throw; replace_text_everywhere with non-Error string throw
  const spanSearch = await dSel.pt.execute({ verb: "ppt.find_text", args: { query: "Two", from: 1, to: 1 } });
  assert.equal(spanSearch.from, 1);
  const dStrErr = makeDeck({ slides: [{ shapes: [makeShape("T", "a")] }] });
  Object.defineProperty(dStrErr.slides[0], "shapes", {
    get() {
      throw "plain string error";
    },
  });
  const fStr = await dStrErr.pt.execute({ verb: "ppt.find_text", args: { query: "a" } });
  assert.equal(fStr.errors[0].error, "plain string error");
  const rStr = await dStrErr.pt.execute({ verb: "ppt.replace_text_everywhere", args: { query: "a", replace: "b" } });
  assert.equal(rStr.errors[0].error, "plain string error");

  // align_shapes distribute_h and distribute_v with positive (non-overlapping) gaps + full _restore with all 4 keys
  const p1 = makeShape("P1", "1", { id: "p1", left: 20, top: 20, width: 60, height: 40 });
  const p2 = makeShape("P2", "2", { id: "p2", left: 200, top: 150, width: 60, height: 40 });
  const p3 = makeShape("P3", "3", { id: "p3", left: 400, top: 320, width: 60, height: 40 });
  const dDist = makeDeck({ slides: [{ shapes: [p1, p2, p3] }] });
  const dhPos = await dDist.pt.execute({ verb: "ppt.align_shapes", args: { slide: 0, shapes: ["P1", "P2", "P3"], mode: "distribute_h" } });
  assert.equal(dhPos.warning, undefined);
  const dvPos = await dDist.pt.execute({ verb: "ppt.align_shapes", args: { slide: 0, shapes: ["P1", "P2", "P3"], mode: "distribute_v" } });
  assert.equal(dvPos.warning, undefined);
  const ciBoth = await dDist.pt.captureInverse({ verb: "ppt.match_size", args: { slide: 0, shapes: ["P1", "P2"], dimension: "both" } });
  await dDist.pt.execute(ciBoth);

  // captureInverse for normalize_typography, ADDS_SHAPE, ADDS_SHAPES, add_slide, unknown verb
  assert.deepEqual(await dSel.pt.captureInverse({ verb: "ppt.normalize_typography", args: {} }), { verb: "ppt.normalize_typography", args: { _restore: null } });
  assert.deepEqual(await dSel.pt.captureInverse({ verb: "ppt.add_text_box", args: { slide: 0 } }), { verb: "ppt.delete_shape", args: { slide: 0, shape: null } });
  assert.deepEqual(await dSel.pt.captureInverse({ verb: "ppt.add_card_grid", args: { slide: 0 } }), { verb: "ppt.delete_shape", args: { slide: 0, _shapes: null } });
  assert.deepEqual(await dSel.pt.captureInverse({ verb: "ppt.add_slide", args: {} }), { verb: "ppt.delete_slide", args: { index: null } });
  assert.equal(await dSel.pt.captureInverse({ verb: "ppt.delete_slide", args: { index: 0 } }), null);

  // export_rehearsal_script with TextBox fallback title (no Title-named shape)
  const dTbTitle = makeDeck({ slides: [{ shapes: [makeShape("TextBox 1", "TB Heading", { type: "TextBox" })], notes: "Say hi" }] });
  const rehTb = await dTbTitle.pt.execute({ verb: "ppt.export_rehearsal_script", args: {} });
  assert.equal(rehTb.script[0].title, "TB Heading");
  assert.equal(rehTb.notes_supported, undefined);

  // deck_audit with null font.size (returns 0 via ??)
  const dNullFont = makeDeck({ slides: [{ shapes: [makeShape("Box", "Hello", { font: { size: null } })], notes: "note" }] });
  const audNull = await dNullFont.pt.execute({ verb: "ppt.deck_audit", args: {} });
  assert.deepEqual(audNull.untitled_slides, [0]);
});
