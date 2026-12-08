// Comprehensive coverage of the Word host adapter: OOXML helpers, formatting, tables,
// lists, fields, comments, tracked changes, sections, content controls, inverses, and navigation.

import assert from "node:assert/strict";
import test from "node:test";
import { CODES, HostError } from "../src/core/errors.js";
import { wordAnchor } from "../src/core/citations.js";
import {
  createWordAdapter,
  ooxmlPackage,
  explicitParagraphStyles,
  asOoxmlPackage,
} from "../src/hosts/word/index.js";

/**
 * Local configurable Word fake for exercising every WordApi build capability, edge case,
 * optional property, and error fallback in src/hosts/word/index.js.
 */
function makeWord(opts = {}) {
  const state = {
    paragraphs: opts.paragraphs ?? [
      { text: "Heading One", style: "Heading 1", alignment: "Left" },
      { text: "Body paragraph.", style: "Normal", alignment: "Left" },
    ],
    tables: opts.tables ?? [
      {
        rowCount: 2,
        values: [["H1", "H2"], ["A1", "A2"]],
        cells: [
          [
            { value: "H1", shadingColor: "#112233", body: { font: { color: "#FFFFFF", bold: true, load() {} } } },
            { value: "H2", shadingColor: "#112233", body: { font: { color: "#FFFFFF", bold: true, load() {} } } },
          ],
          [
            { value: "A1", shadingColor: "auto", body: { font: { color: "#000000", bold: false, load() {} } } },
            { value: "A2", shadingColor: "#EEEEEE", body: { font: { color: "#000000", bold: false, load() {} } } },
          ],
        ],
      },
    ],
    comments: opts.comments ?? [
      { id: "c1", content: "Check this", authorName: "Alice", resolved: false, creationDate: "2026-01-01", paraText: "Body paragraph." },
    ],
    styles: opts.styles ?? [
      { nameLocal: "Heading 1", type: "Paragraph", font: { color: "#003366", size: 16, bold: true, italic: false, name: "Calibri" } },
      { nameLocal: "Normal", type: "Paragraph", font: {} },
    ],
    sections: opts.sections ?? [
      {
        header: { text: "Doc Header", ooxml: "<hdr/>" },
        footer: { text: "Doc Footer", ooxml: "<ftr/>" },
        pageSetup: { orientation: "Portrait", paperSize: "Letter", topMargin: 72, bottomMargin: 72, leftMargin: 72, rightMargin: 72 },
      },
    ],
    fields: opts.fields ?? [{ code: "PAGE", result: { text: "1" } }],
    footnotes: opts.footnotes ?? [{ body: { text: "Footnote 1" } }],
    bookmarks: opts.bookmarks ?? ["bm1"],
    trackedChanges: opts.trackedChanges ?? [
      { id: "tc1", type: "Added", text: "new text", author: "Bob", date: "2026-01-02T00:00:00Z" },
    ],
    contentControls: opts.contentControls ?? [
      { id: 1, tag: "client", title: "Client Name", text: "Acme", appearance: "BoundingBox" },
    ],
    selection: opts.selection ?? { text: "Body paragraph.", style: "Normal", paraText: "Body paragraph." },
    properties: "properties" in opts ? opts.properties : { title: "T", author: "A", subject: "S", keywords: "K", category: "C", comments: "M" },
    changeTrackingMode: opts.changeTrackingMode ?? "Off",
    ooxml: opts.ooxml ?? "<pkg:package/>",
    syncCount: 0,
    runCount: 0,
    log: [],
  };

  function wrapParagraph(p) {
    const obj = {
      get text() { return p.text; },
      set text(v) { p.text = v; },
      get style() { return p.style; },
      set style(v) { if (!p.ignoreStyleSet) p.style = v; },
      get alignment() { return p.alignment; },
      set alignment(v) {
        if (!p.ignoreAlignmentSet) p.alignment = v;
      },
      get isListItem() { return Boolean(p.isListItem); },
      load() {},
      font: p.font ?? {},
      select() { state.log.push({ op: "select", text: p.text }); },
      delete() {
        if (p.throwOnDelete) throw p.throwOnDelete;
        const idx = state.paragraphs.indexOf(p);
        if (idx >= 0) state.paragraphs.splice(idx, 1);
      },
      insertText(text, loc) {
        if (p.onReplaceText) p.onReplaceText(p, text, loc);
        else p.text = text;
        const range = {
          get style() { return p.style; },
          set style(v) { if (!p.ignoreStyleSet) p.style = v; },
          set hyperlink(v) { p.hyperlink = v; },
          load() {},
        };
        return range;
      },
      insertParagraph(text, loc) {
        const np = { text, style: "Normal", alignment: "Left", isListItem: Boolean(opts.newParaIsListItem) };
        state.paragraphs.push(np);
        return wrapParagraph(np);
      },
      insertTable(rows, cols, loc, values) {
        const range = { style: null };
        const tbl = { rows, cols, loc, values: values ?? [], style: null, range, getRange: () => range };
        state.tables.push(tbl);
        return tbl;
      },
      insertOoxml(xml, loc) {
        state.log.push({ op: "para.insertOoxml", xml, loc });
        if (opts.onInsertOoxml) opts.onInsertOoxml(xml, loc);
      },
      startNewList() {
        if (opts.throwOnStartNewList) throw opts.throwOnStartNewList;
        return {
          id: "list-1",
          load() {},
          setLevelNumbering() {},
          setLevelBullet() {},
        };
      },
      detachFromList() {
        if (!p.ignoreListChange) p.list = null;
      },
      attachToList(id, level) {
        if (!p.ignoreListChange) p.list = { id, level };
      },
      getRange(loc) {
        const range = { load() {} };
        if (!opts.noInsertField) range.insertField = (...a) => state.log.push({ op: "insertField", a });
        if (!opts.noInsertFootnote) range.insertFootnote = (t) => state.log.push({ op: "insertFootnote", t });
        if (!opts.noInsertBookmark) range.insertBookmark = (n) => state.log.push({ op: "insertBookmark", n });
        if (!opts.noInsertEndnote) range.insertEndnote = (t) => state.log.push({ op: "insertEndnote", t });
        range.insertComment = (t) => {
          const c = { id: `c_${state.comments.length + 1}`, content: t, load() {} };
          state.comments.push(c);
          return c;
        };
        range.insertContentControl = () => {
          const cc = {
            id: state.contentControls.length + 1,
            tag: "",
            title: undefined,
            text: "",
            load() {},
            insertText(t) { cc.text = t; },
          };
          state.contentControls.push(cc);
          return cc;
        };
        return range;
      },
      search(needle) {
        const text = String(p.text ?? "");
        const count = needle ? text.split(needle).length - 1 : 0;
        const items = Array.from({ length: count }, () => ({
          insertText(rep) { p.text = p.text.replace(needle, rep); },
        }));
        return { items, load() {} };
      },
    };
    if (opts.throwStyleBuiltIn) {
      Object.defineProperty(obj, "styleBuiltIn", {
        set() { throw new Error("styleBuiltIn unsupported"); },
        configurable: true,
      });
    } else {
      obj.styleBuiltIn = "";
    }
    if (!opts.noListApi) {
      Object.defineProperty(obj, "listItemOrNullObject", {
        get() {
          if (p.listItemNull) return { isNullObject: true, load() {} };
          if (!p.list) return { isNullObject: true, load() {} };
          return {
            isNullObject: false,
            get level() { return p.list.level; },
            set level(v) { if (!p.ignoreListChange) p.list.level = v; },
            load() {},
          };
        },
      });
      Object.defineProperty(obj, "listOrNullObject", {
        get() {
          if (p.listNull) return { isNullObject: true, load() {} };
          if (!p.list) return { isNullObject: true, load() {} };
          return { isNullObject: false, id: p.list.id, load() {} };
        },
      });
    } else {
      Object.defineProperty(obj, "listItemOrNullObject", {
        get() { throw new Error("no list API"); },
      });
    }
    return obj;
  }

  function wrapTable(t) {
    const tbl = {
      get rowCount() { return t.rowCount; },
      get values() { return t.values; },
      style: t.style ?? "Table Grid",
      load() {},
      getCell(r, c) {
        const cell = t.cells[r][c];
        return {
          get value() { return cell.value; },
          set value(v) { cell.value = v; },
          get shadingColor() { return cell.shadingColor; },
          set shadingColor(v) { cell.shadingColor = v; },
          body: cell.body,
          load() {},
        };
      },
      rows: {
        get items() {
          return (t.cells ?? []).map((rowCells) => ({
            insertRows(pos, n, vals) { state.log.push({ op: "insertRows", pos, n, vals }); },
            cells: {
              items: rowCells.map((c) => ({
                get shadingColor() { return c.shadingColor; },
                set shadingColor(v) { c.shadingColor = v; },
                body: c.body,
                load() {},
              })),
              load() {},
            },
          }));
        },
        load() {},
      },
      addRows(pos, n, vals) { state.log.push({ op: "addRows", pos, n, vals }); },
      deleteRows(idx, n) { state.log.push({ op: "deleteRows", idx, n }); },
    };
    if (!opts.noAddColumns) tbl.addColumns = (pos, n, vals) => state.log.push({ op: "addColumns", pos, n, vals });
    if (!opts.noMergeCells) tbl.mergeCells = (tr, lc, br, rc) => state.log.push({ op: "mergeCells", tr, lc, br, rc });
    return tbl;
  }

  function makeSelection() {
    const sel = state.selection;
    const pCol = opts.noGetFirstOrNullObject
      ? {
          getFirst: () => ({ text: sel.paraText, load() {} }),
          get items() { return sel.paragraphsItems; },
          load() {},
        }
      : {
          getFirstOrNullObject: () =>
            sel.paraNull ? { isNullObject: true, load() {} } : { isNullObject: false, text: sel.paraText, load() {} },
          get items() { return sel.paragraphsItems; },
          load() {},
        };
    const obj = {
      get text() { return sel.text; },
      set text(v) { sel.text = v; },
      get style() { return sel.style; },
      set style(v) { sel.style = v; },
      font: sel.font ?? {},
      paragraphs: pCol,
      load() {},
      delete() { sel.text = ""; },
      insertText(t, loc) {
        sel.text = t;
        return { style: "Normal", load() {} };
      },
      insertParagraph(t) {
        const np = { text: t, style: "Normal", alignment: "Left" };
        state.paragraphs.push(np);
        return wrapParagraph(np);
      },
      insertComment(t) { return { id: "c-new", load() {} }; },
      insertInlinePictureFromBase64(b64, loc) {
        const pic = { b64, loc };
        state.log.push({ op: "sel.picture", pic });
        return pic;
      },
      insertContentControl() {
        const cc = {
          id: state.contentControls.length + 1,
          tag: "",
          title: undefined,
          text: "",
          load() {},
          insertText(t) { cc.text = t; },
        };
        state.contentControls.push(cc);
        return cc;
      },
    };
    if (!opts.noInsertOoxml) obj.insertOoxml = (xml, loc) => state.log.push({ op: "sel.insertOoxml", xml, loc });
    if (!opts.noGetOoxml) obj.getOoxml = () => (opts.ooxmlAsString ? state.ooxml : { value: state.ooxml });
    if (!opts.noInsertField) obj.insertField = (...a) => state.log.push({ op: "sel.insertField", a });
    if (!opts.noInsertFootnote) obj.insertFootnote = (t) => state.log.push({ op: "sel.insertFootnote", t });
    if (!opts.noInsertBookmark) obj.insertBookmark = (n) => state.log.push({ op: "sel.insertBookmark", n });
    if (!opts.noInsertEndnote) obj.insertEndnote = (t) => state.log.push({ op: "sel.insertEndnote", t });
    return obj;
  }

  function makeComments() {
    if (opts.throwOnGetComments) throw new Error("no comments");
    if (opts.commentsItemsUndefined) return { items: undefined, load() {} };
    return {
      items: state.comments.map((c) => ({
        id: c.id,
        content: c.content,
        authorName: c.authorName,
        get resolved() { return c.resolved; },
        set resolved(v) { c.resolved = v; },
        creationDate: c.creationDate,
        reply(t) { state.log.push({ op: "reply", id: c.id, t }); },
        delete() { state.log.push({ op: "deleteComment", id: c.id }); },
        getRange() {
          if (c.throwOnRange) throw new Error("bad range");
          const makePara = () => {
            if (c.throwOnParaText) {
              return {
                isNullObject: false,
                load() {},
                get text() { throw new Error("not loaded"); },
              };
            }
            return { isNullObject: Boolean(c.paraNull), text: c.paraText, load() {} };
          };
          return {
            paragraphs: c.noGetFirstOrNullObject
              ? { getFirst: makePara }
              : { getFirstOrNullObject: makePara },
          };
        },
      })),
      load() {},
    };
  }

  function makeTrackedChanges() {
    if (opts.throwOnGetTrackedChanges) throw new Error("no tracked changes");
    if (opts.trackedItemsUndefined) return { items: undefined, load() {} };
    return {
      items: state.trackedChanges.map((tc) => ({
        ...tc,
        accept() { state.log.push({ op: "accept", id: tc.id }); },
        reject() { state.log.push({ op: "reject", id: tc.id }); },
      })),
      acceptAll() { state.log.push({ op: "acceptAll" }); },
      rejectAll() { state.log.push({ op: "rejectAll" }); },
      load() {},
    };
  }

  const Word = {
    async run(fn) {
      state.runCount += 1;
      if (opts.onRun) opts.onRun(state.runCount);
      const body = {
        paragraphs: {
          get items() { return state.paragraphs.map(wrapParagraph); },
          load() {},
        },
        tables: {
          get items() { return state.tables.map(wrapTable); },
          load() {},
        },
        insertParagraph(text, loc) {
          const np = { text, style: "Normal", alignment: "Left", isListItem: Boolean(opts.newParaIsListItem) };
          if (loc === "Start") state.paragraphs.unshift(np);
          else state.paragraphs.push(np);
          return wrapParagraph(np);
        },
        insertTable(rows, cols, loc, values) {
          const t = { rowCount: rows, values, style: "" };
          state.tables.push(t);
          return t;
        },
        insertInlinePictureFromBase64(b64, loc) {
          const pic = { b64, loc };
          state.log.push({ op: "body.picture", pic });
          return pic;
        },
        getRange(loc) {
          const r = { load() {} };
          if (!opts.noInsertField) r.insertField = (...a) => state.log.push({ op: "body.insertField", loc, a });
          if (!opts.noGetBookmarks) r.getBookmarks = () => ({ value: opts.bookmarksUndefined ? undefined : state.bookmarks });
          return r;
        },
        search(q) {
          const hits = state.paragraphs
            .filter((p) => String(p.text ?? "").toLowerCase().includes(String(q ?? "").toLowerCase()))
            .map((p) => ({ insertText(rep) { p.text = rep; } }));
          return { items: hits, load() {} };
        },
      };
      if (!opts.noInsertOoxml) body.insertOoxml = (xml, loc) => state.log.push({ op: "body.insertOoxml", xml, loc });
      if (!opts.noInsertBreak) body.insertBreak = (kind, loc) => state.log.push({ op: "insertBreak", kind, loc });
      if (!opts.noGetOoxml) body.getOoxml = () => (opts.ooxmlAsString ? state.ooxml : { value: state.ooxml });
      if (!opts.noFields) body.fields = { items: state.fields, load() {} };
      if (!opts.noFootnotes) body.footnotes = { items: state.footnotes, load() {} };
      if (!opts.noBodyGetComments) body.getComments = makeComments;
      if (!opts.noTrackedChanges) body.getTrackedChanges = makeTrackedChanges;

      const doc = {
        body,
        getSelection() {
          if (opts.throwOnGetSelection) throw new Error("no selection");
          return makeSelection();
        },
        getStyles() {
          if (opts.stylesItemsUndefined) return { items: undefined, load() {} };
          return {
            items: state.styles.map((s) => ({
              nameLocal: s.nameLocal,
              type: s.type,
              font: { ...s.font, load() {} },
            })),
            load() {},
          };
        },
        sections: {
          items: state.sections.map((sec) => ({
            getHeader: () => ({
              get text() { return sec.header.text; },
              load() {},
              insertText(t) { sec.header.text = t; },
              insertOoxml(x) { sec.header.ooxml = x; },
              getOoxml: () => ({ value: sec.header.ooxml }),
              getRange: () => ({ insertField: (...a) => state.log.push({ op: "hdr.insertField", a }) }),
            }),
            getFooter: () => ({
              get text() { return sec.footer.text; },
              load() {},
              insertText(t) { sec.footer.text = t; },
              insertOoxml(x) { sec.footer.ooxml = x; },
              getOoxml: () => ({ value: sec.footer.ooxml }),
              getRange: () => ({ insertField: (...a) => state.log.push({ op: "ftr.insertField", a }) }),
            }),
            pageSetup: { ...sec.pageSetup, load() {} },
          })),
          load() {},
        },
        contentControls: {
          items: state.contentControls.map((c) => ({
            ...c,
            insertText(t) { c.text = t; },
          })),
          load() {},
        },
        properties: state.properties ? Object.assign(state.properties, { load() {} }) : null,
        get changeTrackingMode() { return state.changeTrackingMode; },
        set changeTrackingMode(v) { state.changeTrackingMode = v; },
        load() {},
      };
      if (opts.docGetComments) doc.getComments = makeComments;

      const ctx = {
        document: doc,
        async sync() {
          state.syncCount += 1;
          if (opts.onSync) await opts.onSync(state.syncCount);
        },
      };
      return fn(ctx);
    },
  };

  const word = createWordAdapter({ Word, documentUrl: opts.documentUrl ?? null });
  return { word, state, Word };
}

const exec = (word, verb, args = {}) => word.execute({ verb, args });

// ─────────────────────────────────────────────────────── OOXML helpers

test("ooxmlPackage passes a whole <w:document> through untouched and wraps fragments", () => {
  const whole = "<w:document><w:body><w:p/></w:body></w:document>";
  const pkg = ooxmlPackage(whole);
  assert.ok(pkg.includes(`<pkg:xmlData>${whole}</pkg:xmlData>`));
});

test("asOoxmlPackage rejects null/empty input and mismatched/stray closing tags", () => {
  assert.throws(() => asOoxmlPackage(undefined), (e) => e instanceof HostError && e.code === CODES.INVALID);
  assert.throws(() => asOoxmlPackage("<w:p/></w:p>"), /closes nothing/);
  assert.throws(() => asOoxmlPackage("<w:p><w:r></w:p></w:r>"), /closes <w:r>, which is still open/);
});

test("explicitParagraphStyles handles stray closing </w:p> and nested <w:numPr>", () => {
  const stray = explicitParagraphStyles("</w:p>");
  assert.equal(stray.styled, 0);

  const inPPr = explicitParagraphStyles("<w:p><w:pPr><w:numPr/></w:pPr></w:p>");
  assert.ok(inPPr.xml.includes('w:val="ListParagraph"'));

  const bareNum = explicitParagraphStyles("<w:p><w:numPr/></w:p>");
  assert.ok(bareNum.xml.includes('w:val="ListParagraph"'));

  const deepNum = explicitParagraphStyles("<w:p><w:r><w:numPr/></w:r></w:p>");
  assert.ok(deepNum.xml.includes('w:val="Normal"'));
});

// ─────────────────────────────────────────────────────── adapter construction & shape restoration

test("createWordAdapter throws if Word global is missing", () => {
  assert.throws(() => createWordAdapter({ Word: null }), /Word global is missing/);
});

test("replace_paragraph restores style, alignment, and list membership (detach, level, attach, and refusal notes)", async () => {
  // 1. Style, alignment, and list attach restored successfully; also missing args.text
  {
    const { word } = makeWord({
      paragraphs: [
        {
          text: "Item",
          style: "Heading 2",
          alignment: "Centered",
          list: { id: "L1", level: 1 },
          onReplaceText(p, t) {
            p.text = t;
            p.style = "Normal";
            p.alignment = "Left";
            p.list = null; // detached by Word -> must call attachToList
          },
        },
      ],
    });
    const res = await exec(word, "word.replace_paragraph", { index: 0, text: "" });
    assert.equal(res.note, undefined);
  }

  // 2. Same list id, level changed -> restores level; and detachFromList when want.list is null
  {
    const { word } = makeWord({
      paragraphs: [
        {
          text: "Item",
          style: "Normal",
          alignment: "UnknownAlign", // unsettable alignment
          list: { id: "L1", level: 2 },
          onReplaceText(p, t) {
            p.text = t;
            p.list = { id: "L1", level: 0 };
          },
        },
        {
          text: "Plain",
          style: "Normal",
          alignment: "Right",
          list: null,
          onReplaceText(p, t) {
            p.text = t;
            p.list = { id: "L9", level: 0 }; // Word accidentally put it in a list -> detachFromList
          },
        },
      ],
    });
    const r0 = await exec(word, "word.replace_paragraph", { index: 0, text: "Updated" });
    assert.equal(r0.note, undefined);
    const r1 = await exec(word, "word.replace_paragraph", { index: 1, text: "Updated 2" });
    assert.equal(r1.note, undefined);
  }

  // 3. Word refuses to restore style, alignment, and list numbering; sync throws during restore
  {
    let syncs = 0;
    const { word } = makeWord({
      paragraphs: [
        {
          text: "Stubborn",
          style: "Heading 1",
          alignment: "Centered",
          list: { id: "L1", level: 1 },
          ignoreStyleSet: true,
          ignoreAlignmentSet: true,
          ignoreListChange: true,
          onReplaceText(p, t) {
            p.text = t;
            p.style = "Normal";
            p.alignment = "Left";
            p.list = { id: "L2", level: 0 };
          },
        },
      ],
      onSync(n) {
        syncs = n;
        // Fail on the restore sync (after replace, inside restoreShape)
        if (n === 9) throw new Error("cannot rejoin list");
      },
    });
    const res = await exec(word, "word.replace_paragraph", { index: 0, text: "New" });
    assert.ok(res.note.includes("style"));
    assert.ok(res.note.includes("alignment"));
    assert.ok(res.note.includes("list numbering"));
    assert.ok(res.note.includes("them"));
    assert.ok(syncs >= 6);
  }

  // 4. Only list level differs and refuses -> single lost item ("it") + listOrNullObject null branch
  {
    const { word } = makeWord({
      paragraphs: [
        {
          text: "ListNull",
          style: "Normal",
          alignment: "Left",
          list: { id: "L1", level: 1 },
          listNull: true, // item non-null, list null -> shape.list === null
        },
        {
          text: "OnlyStyleLost",
          style: "Heading 1",
          alignment: "Left",
          ignoreStyleSet: true,
          onReplaceText(p, t) {
            p.text = t;
            p.style = "Normal";
          },
        },
      ],
    });
    const r0 = await exec(word, "word.replace_paragraph", { index: 0, text: "A" });
    assert.equal(r0.note, undefined);
    const r1 = await exec(word, "word.replace_paragraph", { index: 1, text: "B" });
    assert.ok(r1.note.includes("it back"));
  }
});

// ─────────────────────────────────────────────────────── reading, selection, comments, OOXML

test("snapshot, read_paragraphs, find_text, read_document_stats handle undefined text/style and empty paragraphs", async () => {
  const { word } = makeWord({
    paragraphs: [
      { text: undefined, style: undefined },
      { text: "   ", style: "Normal" },
      { text: "Hello world", style: "Heading 1" },
    ],
  });
  const snap = await exec(word, "word.snapshot");
  assert.equal(snap.paragraphs, 3);
  const found = await exec(word, "word.find_text", { query: "hello" });
  assert.equal(found.hits.length, 1);
  const stats = await exec(word, "word.read_document_stats");
  assert.equal(stats.words, 2);
});

test("read_selection handles missing getFirstOrNullObject, undefined text/style, and truncation", async () => {
  const { word: w1 } = makeWord({
    noGetFirstOrNullObject: true,
    selection: { text: undefined, style: undefined, paraText: "Heading One" },
  });
  const r1 = await exec(w1, "word.read_selection");
  assert.equal(r1.text, "");
  assert.equal(r1.style, "Normal");
  assert.equal(r1.truncated, false);

  const { word: w2 } = makeWord({
    selection: { text: "x".repeat(9000), style: "Normal", paraNull: true },
  });
  const r2 = await exec(w2, "word.read_selection");
  assert.equal(r2.truncated, true);
  assert.equal(r2.paragraph, null);
  assert.equal(r2.anchor, null);
});

test("list_comments handles document.getComments fallback, missing comments API, getFirst fallback, sync error, and text getter error", async () => {
  const { word: noApi } = makeWord({ noBodyGetComments: true });
  await assert.rejects(() => exec(noApi, "word.list_comments"), (e) => e.code === CODES.UNSUPPORTED);

  const { word } = makeWord({
    noBodyGetComments: true,
    docGetComments: true,
    comments: [
      { id: "c1", content: "One", authorName: "A", resolved: false, noGetFirstOrNullObject: true, paraText: undefined },
      { id: "c2", content: "Two", authorName: "B", resolved: false, throwOnParaText: true },
      { id: "c3", content: "Three", authorName: "C", resolved: false, throwOnRange: true },
    ],
    onSync(n) {
      if (n === 2) throw new Error("sync warning");
    },
  });
  const res = await exec(word, "word.list_comments");
  assert.equal(res.comments.length, 3);
  assert.equal(res.comments[0].on, null);
  assert.equal(res.comments[1].on, null);
  assert.equal(res.comments[2].on, null);
});

test("insert_ooxml covers end, replace, empty selection, single/multiple styled paragraphs, whole package, styleBuiltIn fallback, and unsupported", async () => {
  // Unsupported build
  const { word: unsupported } = makeWord({ noInsertOoxml: true });
  await assert.rejects(
    () => exec(unsupported, "word.insert_ooxml", { ooxml: "<w:p><w:r><w:t>Hi</w:t></w:r></w:p>" }),
    (e) => e.code === CODES.UNSUPPORTED,
  );

  // Bare single-paragraph fragment at end with styleBuiltIn throwing
  const { word: w1 } = makeWord({ throwStyleBuiltIn: true });
  const r1 = await exec(w1, "word.insert_ooxml", { ooxml: "<w:p><w:r><w:t>One</w:t></w:r></w:p>" });
  assert.equal(r1.wrapped, true);
  assert.equal(r1.styled, 1);
  assert.ok(r1.note.includes("paragraph was"));

  // Multi-paragraph bare fragment at end (default styleBuiltIn succeeds)
  const { word: w2 } = makeWord();
  const r2 = await exec(w2, "word.insert_ooxml", {
    ooxml: "<w:p><w:r><w:t>A</w:t></w:r></w:p><w:p><w:r><w:t>B</w:t></w:r></w:p>",
    location: "end",
  });
  assert.equal(r2.styled, 2);
  assert.ok(r2.note.includes("2 paragraphs were"));

  // Whole <pkg:package> replacing an active selection -> no notes
  const { word: w3 } = makeWord({ selection: { text: "Body paragraph.", paraText: "Body paragraph." } });
  const r3 = await exec(w3, "word.insert_ooxml", {
    ooxml: '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage"/>',
    location: "replace",
  });
  assert.equal(r3.wrapped, false);
  assert.equal(r3.note, undefined);

  // Replace with empty selection -> adds cursor note; also already-styled fragment (styled === 0)
  const { word: w4 } = makeWord({
    noGetFirstOrNullObject: true,
    selection: { text: undefined, paraText: "Heading One" },
  });
  const r4 = await exec(w4, "word.insert_ooxml", {
    ooxml: '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr></w:p>',
    location: "replace",
  });
  assert.equal(r4.styled, 0);
  assert.ok(r4.note.includes("Nothing was selected"));
});

test("insert_page_break fallback, read_tables missing values/rowCount, insert_toc unsupported, read_fields variants, get_ooxml errors", async () => {
  // insert_page_break without insertBreak
  const { word: wBreak, state: sBreak } = makeWord({ noInsertBreak: true });
  await exec(wBreak, "word.insert_page_break");
  assert.equal(sBreak.paragraphs.at(-1).text, "\f");

  // read_tables with undefined values & rowCount
  const { word: wTbl } = makeWord({ tables: [{ rowCount: undefined, values: undefined }] });
  const tblRes = await exec(wTbl, "word.read_tables");
  assert.deepEqual(tblRes.tables[0], { index: 0, rows: 0, cols: 0, values: [] });

  // insert_toc unsupported
  const { word: wToc } = makeWord({ noInsertField: true });
  await assert.rejects(() => exec(wToc, "word.insert_toc"), (e) => e.code === CODES.UNSUPPORTED);

  // read_fields unsupported & string/object/undefined result
  const { word: wNoFields } = makeWord({ noFields: true });
  await assert.rejects(() => exec(wNoFields, "word.read_fields"), (e) => e.code === CODES.UNSUPPORTED);

  const { word: wFields } = makeWord({
    fields: [
      { code: "DATE", result: "2026-01-01" },
      { code: "PAGE", result: { text: "3" } },
      { code: "TITLE", result: undefined },
    ],
  });
  const fRes = await exec(wFields, "word.read_fields");
  assert.deepEqual(fRes.fields.map((f) => f.result), ["2026-01-01", "3", ""]);

  // get_ooxml unsupported, selection sync error, body sync error
  const { word: wNoOoxml } = makeWord({ noGetOoxml: true });
  await assert.rejects(() => exec(wNoOoxml, "word.get_ooxml"), (e) => e.code === CODES.UNSUPPORTED);

  const { word: wOoxmlErr } = makeWord({
    onSync() { throw new Error("empty selection"); },
  });
  await assert.rejects(
    () => exec(wOoxmlErr, "word.get_ooxml", { target: "selection" }),
    (e) => e.code === CODES.INVALID && /nothing is selected/.test(e.message),
  );
  await assert.rejects(
    () => exec(wOoxmlErr, "word.get_ooxml", { target: "body" }),
    /empty selection/,
  );
});

// ─────────────────────────────────────────────────────── styles, comments, headers/footers, tables

test("set_style_format validates inputs and updates all or subsets of style font properties", async () => {
  const { word } = makeWord();
  await assert.rejects(() => exec(word, "word.set_style_format", { style: "Normal", size: 0 }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.set_style_format", { style: "Normal", font: "   " }), (e) => e.code === CODES.INVALID);

  // All five properties on Normal (whose initial font props are undefined)
  const rAll = await exec(word, "word.set_style_format", {
    style: "normal", // case-insensitive match in styleNamed
    color: "#112233",
    size: 11,
    bold: true,
    italic: false,
    font: "Georgia",
  });
  assert.deepEqual(rAll.changed, ["colour", "size", "bold", "italic", "font"]);
  assert.deepEqual(rAll.before, { color: null, size: null, bold: null, italic: null, font: null });

  // Only color (false branches for size/bold/italic/font)
  const rColor = await exec(word, "word.set_style_format", { style: "Heading 1", color: "004488" });
  assert.deepEqual(rColor.changed, ["colour"]);

  // Only size (false branch for colour)
  const rSize = await exec(word, "word.set_style_format", { style: "Heading 1", size: 18 });
  assert.deepEqual(rSize.changed, ["size"]);

  // Missing styles.items
  const { word: wNoStyles } = makeWord({ stylesItemsUndefined: true });
  await assert.rejects(() => exec(wNoStyles, "word.set_style_format", { style: "Missing", bold: true }), (e) => e.code === CODES.INVALID);
});

test("reply_comment without text, read_headers_footers undefined texts, update_headers_footers per_section", async () => {
  const { word } = makeWord({
    sections: [
      {
        header: { text: undefined, ooxml: "<h0/>" },
        footer: { text: undefined, ooxml: "<f0/>" },
        pageSetup: { orientation: "Portrait", paperSize: "A4", topMargin: 72, bottomMargin: 72, leftMargin: 72, rightMargin: 72 },
      },
      {
        header: { text: "H1", ooxml: "<h1/>" },
        footer: { text: "F1", ooxml: "<f1/>" },
        pageSetup: { orientation: "Portrait", paperSize: "A4", topMargin: 72, bottomMargin: 72, leftMargin: 72, rightMargin: 72 },
      },
    ],
  });
  await assert.rejects(() => exec(word, "word.reply_comment", { comment_id: "c1" }), (e) => e.code === CODES.INVALID);
  const rep = await exec(word, "word.reply_comment", { comment_id: "c1", text: "Noted" });
  assert.equal(rep.replied, true);

  const edges = await exec(word, "word.read_headers_footers");
  assert.equal(edges.sections[0].header, "");
  assert.equal(edges.sections[0].footer, "");

  const upd = await exec(word, "word.update_headers_footers", {
    per_section: [{ section: 0, header_ooxml: "<h-new/>", footer_ooxml: "<f-new/>" }],
  });
  assert.equal(upd.header, null);
  assert.equal(upd.footer, null);
  assert.deepEqual(upd.sections, [0, 1]);
});

test("set_table_cell clearFill, bounds, undefined text; add_table_row null values; delete_table_row single row", async () => {
  const { word } = makeWord();
  // Clear fill and omit text -> preserves existing cell text
  const rClear = await exec(word, "word.set_table_cell", { table: 0, row: 0, col: 0, fill: "" });
  assert.equal(rClear.fill, "");
  assert.equal(rClear.text, "H1");

  // Out of bounds row and col
  await assert.rejects(() => exec(word, "word.set_table_cell", { table: 0, row: 9, col: 0, text: "x" }), (e) => e.code === CODES.BOUNDS);
  await assert.rejects(() => exec(word, "word.set_table_cell", { table: 0, row: 0, col: 9, text: "x" }), (e) => e.code === CODES.BOUNDS);

  // add_table_row with null cell value and omitted values
  const rAdd = await exec(word, "word.add_table_row", { table: 0, values: [null, "ok"] });
  assert.deepEqual(rAdd.values, ["", "ok"]);

  // delete_table_row on single-row table
  const { word: wOne } = makeWord({ tables: [{ rowCount: 1, values: [["only"]] }] });
  await assert.rejects(() => exec(wOne, "word.delete_table_row", { table: 0, index: 0 }), (e) => e.code === CODES.INVALID);

  // tableAt with undefined values and rowCount
  const { word: wEmptyTbl } = makeWord({ tables: [{ rowCount: undefined, values: undefined }] });
  await assert.rejects(() => exec(wEmptyTbl, "word.delete_table_row", { table: 0, index: 0 }), (e) => e.code === CODES.BOUNDS);
});

// ─────────────────────────────────────────────────────── lists, fields, images, page setup, delete_range

test("insert_list covers null items, rollback on error (with failing cleanup sync), and after_selection/other location", async () => {
  // Null items filtered out + after_selection
  const { word } = makeWord({ newParaIsListItem: true });
  const r1 = await exec(word, "word.insert_list", { items: [null, "Item 1"], location: "after_selection" });
  assert.equal(r1.items, 1);

  // Invalid location is refused; default end location hits resolved === -1 fallback
  await assert.rejects(() => exec(word, "word.insert_list", { items: ["Item 2"], location: "custom" }), (e) => e.code === CODES.INVALID);
  const rEnd = await exec(word, "word.insert_list", { items: ["Item 3"] });
  assert.equal(typeof rEnd.paragraph, "number");

  // Rollback when startNewList throws and cleanup sync also rejects
  const { word: wFail } = makeWord({
    throwOnStartNewList: new Error("list failed"),
    onSync(n) {
      if (n >= 4) throw new Error("cleanup sync failed");
    },
  });
  await assert.rejects(() => exec(wFail, "word.insert_list", { items: ["A", "B"] }), /list failed/);
});

test("insert_field with explicit section; insert_image with minimal/width/height/alt_text options", async () => {
  const { word } = makeWord();
  await exec(word, "word.insert_field", { field: "page", location: "header", section: 0 });
  await exec(word, "word.insert_field", { field: "num_pages", location: "footer" });

  const i1 = await exec(word, "word.insert_image", { base64: "AA==" });
  assert.equal(i1.location, "end");
  assert.equal(i1.width, null);
  assert.equal(i1.height, null);

  const i2 = await exec(word, "word.insert_image", { base64: "AA==", location: "start", width: 120 });
  assert.equal(i2.width, 120);
  assert.equal(i2.height, null);

  const i3 = await exec(word, "word.insert_image", { base64: "AA==", location: "after_selection", height: 80, alt_text: "chart" });
  assert.equal(i3.height, 80);
});

test("set_page_setup validation errors and per_section restore (matching, skipping, Custom paperSize)", async () => {
  const { word } = makeWord({
    sections: [
      { header: { text: "" }, footer: { text: "" }, pageSetup: { orientation: "Portrait", paperSize: "Letter", topMargin: 72, bottomMargin: 72, leftMargin: 72, rightMargin: 72 } },
      { header: { text: "" }, footer: { text: "" }, pageSetup: { orientation: "Portrait", paperSize: "Letter", topMargin: 72, bottomMargin: 72, leftMargin: 72, rightMargin: 72 } },
    ],
  });
  await assert.rejects(() => exec(word, "word.set_page_setup", { orientation: "diagonal" }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.set_page_setup", { paper_size: "tabloid" }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.set_page_setup", { margins: { bogus: 10 } }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.set_page_setup", { margins: { top: 999 } }), (e) => e.code === CODES.INVALID);

  const r1 = await exec(word, "word.set_page_setup", {
    per_section: [{ section: 0, orientation: "Landscape", paper_size: "Custom", margins: { top: 36 } }],
  });
  assert.equal(r1.orientation, null);
  assert.equal(r1.paper_size, null);
  assert.equal(r1.margins, null);

  const r2 = await exec(word, "word.set_page_setup", {
    per_section: [{ section: 0, orientation: null, paper_size: "A4", margins: {} }],
  });
  assert.deepEqual(r2.sections, [0, 1]);

  const r3 = await exec(word, "word.set_page_setup", {
    orientation: "landscape",
    paper_size: "a4",
    margins: { top: 36 },
  });
  assert.equal(r3.orientation, "landscape");
  assert.equal(r3.paper_size, "a4");
  assert.deepEqual(r3.margins, { top: 36 });
});

test("delete_range handles GeneralException (clears unremovable or rejects if clear also fails) and rethrows other errors", async () => {
  const { word: wGenClear, state: sGenClear } = makeWord({
    paragraphs: [
      { text: "Table cell para", style: "Normal", throwOnDelete: { code: "GeneralException" } },
      { text: "Keep", style: "Normal" },
    ],
  });
  const cleared = await exec(wGenClear, "word.delete_range", { target: "paragraph", index: 0 });
  assert.equal(sGenClear.paragraphs[0].text, "");
  assert.match(cleared.note, /unremovable paragraph was cleared/);

  const { word: wGenObj } = makeWord({
    paragraphs: [
      { text: "TOC entry", style: "Normal", throwOnDelete: { code: "GeneralException" }, onReplaceText() { throw { code: "GeneralException" }; } },
      { text: "Keep", style: "Normal" },
    ],
  });
  await assert.rejects(
    () => exec(wGenObj, "word.delete_range", { target: "paragraph", index: 0 }),
    (e) => e.code === CODES.INVALID && /table of contents/.test(e.message),
  );

  const { word: wGenStr } = makeWord({
    paragraphs: [
      { text: "TOC entry", style: "Normal", throwOnDelete: "GeneralException", onReplaceText() { throw "GeneralException"; } },
      { text: "Keep", style: "Normal" },
    ],
  });
  await assert.rejects(
    () => exec(wGenStr, "word.delete_range", { target: "paragraph", index: 0 }),
    (e) => e.code === CODES.INVALID,
  );

  const { word: wOther } = makeWord({
    paragraphs: [
      { text: "Other", style: "Normal", throwOnDelete: new Error("DiskFull") },
      { text: "Keep", style: "Normal" },
    ],
  });
  await assert.rejects(
    () => exec(wOther, "word.delete_range", { target: "paragraph", index: 0 }),
    /DiskFull/,
  );
});

// ─────────────────────────────────────────────────────── tracked changes, power-user verbs

test("list_tracked_changes and set_track_changes handle undefined items/fields and unknown mode", async () => {
  const { word: wUndef } = makeWord({ trackedItemsUndefined: true });
  const rUndef = await exec(wUndef, "word.list_tracked_changes");
  assert.equal(rUndef.count, 0);

  const { word: wSparse } = makeWord({ trackedChanges: [{}] });
  const rSparse = await exec(wSparse, "word.list_tracked_changes");
  assert.deepEqual(rSparse.changes[0], { index: 0, type: "", text: "", author: null, date: null });

  await assert.rejects(() => exec(wSparse, "word.set_track_changes", { mode: "weird" }), (e) => e.code === CODES.INVALID);
  const rMode = await exec(wSparse, "word.set_track_changes", { mode: "TrackAll" });
  assert.equal(rMode.mode, "TrackAll");
  await assert.rejects(() => exec(wSparse, "word.set_track_changes", {}), (e) => e.code === CODES.INVALID);
  const rOffMode = await exec(wSparse, "word.set_track_changes", { mode: "off" });
  assert.equal(rOffMode.mode, "Off");
});

test("format_paragraph covers invalid align, highlight none, underline false, and undefined selection paragraphs", async () => {
  const { word } = makeWord({
    selection: { text: "sel", style: "Normal", paragraphsItems: undefined },
  });
  await assert.rejects(() => exec(word, "word.format_paragraph", { align: "skewed" }), (e) => e.code === CODES.INVALID);
  const r1 = await exec(word, "word.format_paragraph", {
    target: "selection",
    underline: false,
    highlight: "none",
    align: "left",
  });
  assert.equal(r1.target, "selection");
});

test("insert_heading styleBuiltIn fallback, insert_section_break invalid kind, footnotes/bookmarks/endnotes unsupported and validation", async () => {
  const { word: wHead } = makeWord({ throwStyleBuiltIn: true });
  const rh = await exec(wHead, "word.insert_heading", { text: "Title", level: 2 });
  assert.equal(rh.heading, "Heading 2");

  await assert.rejects(() => exec(wHead, "word.insert_section_break", { kind: "odd_page" }), (e) => e.code === CODES.INVALID);

  const { word: wNoFn } = makeWord({ noFootnotes: true });
  await assert.rejects(() => exec(wNoFn, "word.list_footnotes"), (e) => e.code === CODES.UNSUPPORTED);

  const { word: wFnSparse } = makeWord({ footnotes: [{ body: {} }] });
  const rfn = await exec(wFnSparse, "word.list_footnotes");
  assert.equal(rfn.footnotes[0].text, "");

  // add_bookmark validation & unsupported
  await assert.rejects(() => exec(wHead, "word.add_bookmark", { name: "a".repeat(41) }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(wHead, "word.add_bookmark", { name: "ok", index: -1 }), (e) => e.code === CODES.INVALID);

  const { word: wNoBm } = makeWord({ noInsertBookmark: true, noGetBookmarks: true });
  await assert.rejects(() => exec(wNoBm, "word.add_bookmark", { name: "ok" }), (e) => e.code === CODES.UNSUPPORTED);
  await assert.rejects(() => exec(wNoBm, "word.list_bookmarks"), (e) => e.code === CODES.UNSUPPORTED);

  const { word: wBmUndef } = makeWord({ bookmarksUndefined: true });
  const rbm = await exec(wBmUndef, "word.list_bookmarks");
  assert.deepEqual(rbm.bookmarks, []);

  // add_endnote validation & unsupported
  await assert.rejects(() => exec(wHead, "word.add_endnote", { text: "e", index: -1 }), (e) => e.code === CODES.INVALID);
  const { word: wNoEnd } = makeWord({ noInsertEndnote: true });
  await assert.rejects(() => exec(wNoEnd, "word.add_endnote", { text: "e" }), (e) => e.code === CODES.UNSUPPORTED);
});

test("style_table header_bold false and plain call", async () => {
  const { word } = makeWord();
  const r1 = await exec(word, "word.style_table", { table: 0, header_bold: false });
  assert.equal(r1.ok, true);
  await assert.rejects(() => exec(word, "word.style_table", { table: 0 }), (e) => e.code === CODES.INVALID);
});

test("document_audit detects empty paragraphs, heading skips, placeholders, >15 long sentences, fallback comments, and API errors", async () => {
  const longSentence = `${Array(50).fill("word").join(" ")}.`;
  const manyLong = Array(17).fill(longSentence).join(" ");
  const { word } = makeWord({
    paragraphs: [
      { text: undefined, style: undefined },
      { text: "Intro", style: "Heading 1" },
      { text: "Skipped level", style: "Heading 3" },
      { text: "Needs TODO before release.", style: "Normal" },
      { text: manyLong, style: "Normal" },
    ],
    noBodyGetComments: true,
    docGetComments: true,
    commentsItemsUndefined: true,
    trackedItemsUndefined: true,
  });
  const audit = await exec(word, "word.document_audit");
  assert.equal(audit.empty_paragraphs, 1);
  assert.equal(audit.heading_skips.length, 1);
  assert.equal(audit.placeholders.length, 1);
  assert.equal(audit.long_sentences.length, 15);
  assert.equal(audit.open_comments, 0);
  assert.equal(audit.pending_tracked_changes, 0);

  // When both getComments and getTrackedChanges throw
  const { word: wErr } = makeWord({
    throwOnGetComments: true,
    throwOnGetTrackedChanges: true,
  });
  const auditErr = await exec(wErr, "word.document_audit");
  assert.equal("open_comments" in auditErr, false);
  assert.equal("pending_tracked_changes" in auditErr, false);
});

test("apply_redline_diff covers no-op unchanged paragraph, undefined text/missing new_text, and fallback when hunk find is empty", async () => {
  const { word } = makeWord({
    paragraphs: [{ text: undefined, style: "Normal" }],
  });
  await assert.rejects(() => exec(word, "word.apply_redline_diff", { index: 0 }), (e) => e.code === CODES.INVALID);
  const noop = await exec(word, "word.apply_redline_diff", { index: 0, new_text: "" });
  assert.equal(noop.changed, false);
  assert.equal(noop.edits, 0);

  // Empty paragraph -> non-empty produces hunk with empty find -> fallback path
  const fb = await exec(word, "word.apply_redline_diff", { index: 0, new_text: "Brand new text" });
  assert.equal(fb.changed, true);
  assert.equal(fb.surgical, false);
});

test("content controls cover sparse fields, validation, title-matching, missing keys, and null values", async () => {
  const { word } = makeWord({
    contentControls: [
      { id: 1 },
      { id: 2, tag: "", title: "ByTitle", text: "old" },
    ],
  });
  const listed = await exec(word, "word.list_content_controls");
  assert.deepEqual(listed.controls[0], { id: 1, tag: "", title: "", text: "", appearance: null });

  await assert.rejects(() => exec(word, "word.insert_content_control", { tag: "t", index: -1 }), (e) => e.code === CODES.INVALID);
  const ins = await exec(word, "word.insert_content_control", { tag: "onlytag" });
  assert.equal(ins.title, "");

  const filled = await exec(word, "word.fill_content_controls", {
    values: { ByTitle: null, NonExistent: "x" },
  });
  assert.equal(filled.updated_count, 1);
  assert.equal(filled.updated[0].tag, "ByTitle");
  assert.equal(filled.updated[0].value, "");
  assert.deepEqual(filled.missing, ["NonExistent"]);
});

test("read_section covers undefined style/text, non-heading fallback, missing heading, and char budget break", async () => {
  const { word } = makeWord({
    paragraphs: [
      { text: undefined, style: undefined },
      { text: undefined, style: "Heading 1" },
      { text: "Plain match line", style: "Normal" },
      { text: "a".repeat(7000), style: "Normal" },
      { text: "b".repeat(7000), style: "Normal" },
    ],
  });
  await assert.rejects(() => exec(word, "word.read_section", {}), (e) => e.code === CODES.INVALID);

  const sec = await exec(word, "word.read_section", { heading: "plain match" });
  assert.equal(sec.level, null);
  assert.equal(sec.paragraphs.length, 2); // breaks before 3rd paragraph exceeds 12,000 chars

  // Starting on paragraph with undefined text via index
  const sec0 = await exec(word, "word.read_section", { index: 0 });
  assert.equal(sec0.heading, "");
});

test("add_table_column unsupported, merge_table_cells validation/bounds/unsupported/default table, properties unsupported/sparse, review_matrix edge cases", async () => {
  const { word: wNoCol } = makeWord({ noAddColumns: true, noMergeCells: true });
  await assert.rejects(() => exec(wNoCol, "word.add_table_column", { table: 0 }), (e) => e.code === CODES.UNSUPPORTED);
  await assert.rejects(
    () => exec(wNoCol, "word.merge_table_cells", { table: 0, top_row: 1, left_col: 0, bottom_row: 0, right_col: 0 }),
    (e) => e.code === CODES.INVALID,
  );
  await assert.rejects(
    () => exec(wNoCol, "word.merge_table_cells", { table: 0, top_row: 0, left_col: 0, bottom_row: 5, right_col: 0 }),
    (e) => e.code === CODES.BOUNDS,
  );
  await assert.rejects(
    () => exec(wNoCol, "word.merge_table_cells", { table: 0, top_row: 0, left_col: 0, bottom_row: 1, right_col: 1 }),
    (e) => e.code === CODES.UNSUPPORTED,
  );

  // Merge succeeds with explicit table arg
  const { word: wOk } = makeWord();
  const merged = await exec(wOk, "word.merge_table_cells", { table: 0, top_row: 0, left_col: 0, bottom_row: 1, right_col: 1 });
  assert.equal(merged.table, 0);

  // Properties missing & sparse
  const { word: wNoProps } = makeWord({ properties: null });
  await assert.rejects(() => exec(wNoProps, "word.read_properties"), (e) => e.code === CODES.UNSUPPORTED);
  await assert.rejects(() => exec(wNoProps, "word.set_properties", { title: "X" }), (e) => e.code === CODES.UNSUPPORTED);

  const { word: wSparseProps } = makeWord({ properties: {} });
  const props = await exec(wSparseProps, "word.read_properties");
  assert.deepEqual(props, { title: "", author: "", subject: "", keywords: "", category: "", comments: "" });

  // review_matrix with undefined items, sparse entries, and throwing APIs
  const { word: wRevUndef } = makeWord({ commentsItemsUndefined: true, trackedItemsUndefined: true });
  const rev0 = await exec(wRevUndef, "word.review_matrix");
  assert.equal(rev0.tracked_changes, 0);

  const { word: wRevSparse } = makeWord({
    comments: [{ id: "c1" }],
    trackedChanges: [{ id: "r1" }],
  });
  const rev1 = await exec(wRevSparse, "word.review_matrix");
  assert.equal(rev1.comments[0].author, "");
  assert.equal(rev1.revisions[0].type, "");

  const { word: wRevErr } = makeWord({ throwOnGetComments: true, throwOnGetTrackedChanges: true });
  const rev2 = await exec(wRevErr, "word.review_matrix");
  assert.equal(rev2.open_comments, 0);
  assert.equal(rev2.tracked_changes, 0);
});

// ─────────────────────────────────────────────────────── tracking, captureInverse, selection, snapshot, navigate, preview, withLock

test("withTracking swallows restore errors in finally, and captureInverse returns null when tracking is enabled", async () => {
  const { word } = makeWord({
    onRun(n) {
      if (n === 3) throw new Error("restore tracking failed");
    },
  });
  word.setTrackEdits(true);
  assert.equal(await word.captureInverse({ verb: "word.replace_paragraph", args: { index: 0, text: "x" } }), null);
  const res = await exec(word, "word.insert_page_break");
  assert.equal(res.tracked, true);
});

test("captureInverse covers all verbs and edge cases", async () => {
  const { word } = makeWord();

  // replace_paragraph valid & out of bounds -> inverse or null
  const invReplace = await word.captureInverse({ verb: "word.replace_paragraph", args: { index: 0, text: "x" } });
  assert.deepEqual(invReplace, { verb: "word.replace_paragraph", args: { index: 0, text: "Heading One", keep_style: true } });
  assert.equal(await word.captureInverse({ verb: "word.replace_paragraph", args: { index: 99, text: "x" } }), null);

  // set_style_format: full restore, empty font props -> null, undefined style -> null
  const invStyle = await word.captureInverse({
    verb: "word.set_style_format",
    args: { style: "Heading 1", color: "#000000", size: 14, bold: false, italic: true, font: "Arial" },
  });
  assert.deepEqual(invStyle.args, { style: "Heading 1", color: "#003366", size: 16, bold: true, italic: false, font: "Calibri" });
  assert.deepEqual(
    await word.captureInverse({ verb: "word.set_style_format", args: { style: "Normal", color: "#112233", size: 12, bold: true, italic: true, font: "Arial" } }),
    { verb: "word.set_style_format", args: { style: "Normal", color: "Auto" } },
  );
  assert.equal(
    await word.captureInverse({ verb: "word.set_style_format", args: { style: "Normal", size: 12, bold: true, italic: true, font: "Arial" } }),
    null,
  );
  assert.equal(
    await word.captureInverse({ verb: "word.set_style_format", args: { style: undefined, color: "#112233" } }),
    null,
  );

  // apply_style: paragraph target (valid & out-of-bounds/missing index) and selection with undefined/mixed style
  const invParaStyle = await word.captureInverse({ verb: "word.apply_style", args: { target: "paragraph", index: 0, style: "Normal" } });
  assert.equal(invParaStyle.args.style, "Heading 1");
  const invParaOob = await word.captureInverse({ verb: "word.apply_style", args: { target: "paragraph", index: 99, style: "Normal" } });
  assert.equal(invParaOob, null);
  const invParaNoIdx = await word.captureInverse({ verb: "word.apply_style", args: { target: "paragraph", style: "Normal" } });
  assert.equal(invParaNoIdx, null);

  const { word: wNoSelStyle } = makeWord({ selection: { text: "a", style: undefined } });
  const invSelStyle = await wNoSelStyle.captureInverse({ verb: "word.apply_style", args: { style: "Heading 1" } });
  assert.equal(invSelStyle, null);

  // update_headers_footers: header only, footer only, per_section
  const invHdr = await word.captureInverse({ verb: "word.update_headers_footers", args: { header: "New" } });
  assert.equal(invHdr.args.per_section[0].header_ooxml, "<hdr/>");
  assert.equal("footer_ooxml" in invHdr.args.per_section[0], false);
  const invFtr = await word.captureInverse({ verb: "word.update_headers_footers", args: { footer: "New" } });
  assert.equal(invFtr.args.per_section[0].footer_ooxml, "<ftr/>");
  const invBoth = await word.captureInverse({ verb: "word.update_headers_footers", args: { per_section: [{ section: 0 }] } });
  assert.equal(invBoth.args.per_section[0].header_ooxml, "<hdr/>");
  assert.equal(invBoth.args.per_section[0].footer_ooxml, "<ftr/>");

  // set_table_cell: invalid/oob coords, valid hex shading + font, non-hex shading + no font, undefined cell value
  for (const bad of [
    { table: 0, row: 1.5, col: 0 },
    { table: 0, row: 0, col: 1.5 },
    { table: 0, row: -1, col: 0 },
    { table: 0, row: 0, col: -1 },
    { table: 0, row: 9, col: 0 },
    { table: 0, row: 0, col: 9 },
  ]) {
    assert.equal(await word.captureInverse({ verb: "word.set_table_cell", args: bad }), null);
  }
  const invCell1 = await word.captureInverse({ verb: "word.set_table_cell", args: { table: 0, row: 0, col: 0, text: "X", fill: "#FFFFFF", text_color: "#000000", bold: false } });
  assert.deepEqual(invCell1.args, { table: 0, row: 0, col: 0, text: "H1", fill: "#112233", text_color: "#FFFFFF", bold: true });

  const invCell2 = await word.captureInverse({ verb: "word.set_table_cell", args: { table: 0, row: 1, col: 0, text: "Y", fill: "#FFFFFF" } });
  assert.deepEqual(invCell2.args, { table: 0, row: 1, col: 0, text: "A1", fill: "" });

  const { word: wNoFontCell } = makeWord({
    tables: [{
      rowCount: 1,
      values: [["v"]],
      cells: [[{ value: "v", shadingColor: "auto", body: { font: { load() {} } } }]],
    }],
  });
  const invCell3 = await wNoFontCell.captureInverse({ verb: "word.set_table_cell", args: { table: 0, row: 0, col: 0, text_color: "#111111", bold: true } });
  assert.equal("bold" in invCell3.args, false);
  assert.equal("text_color" in invCell3.args, false);

  const { word: wUndefCell } = makeWord({
    tables: [{ rowCount: 1, values: [[""]], cells: [[{ value: undefined, shadingColor: "", body: { font: { load() {} } } }]] }],
  });
  assert.equal(await wUndefCell.captureInverse({ verb: "word.set_table_cell", args: { table: 0, row: 0, col: 0, text: "z" } }), null);

  // add_table_row & delete_table_row
  const invAdd = await word.captureInverse({ verb: "word.add_table_row", args: { table: 0, index: 1 } });
  assert.deepEqual(invAdd, { verb: "word.delete_table_row", args: { table: 0, index: 1 } });
  const invAddEnd = await word.captureInverse({ verb: "word.add_table_row", args: { table: 0 } });
  assert.deepEqual(invAddEnd, { verb: "word.delete_table_row", args: { table: 0, index: 2 } });

  const invDel = await word.captureInverse({ verb: "word.delete_table_row", args: { table: 0, index: 0 } });
  assert.deepEqual(invDel, { verb: "word.add_table_row", args: { table: 0, index: 0, values: ["H1", "H2"] } });
  assert.equal(await word.captureInverse({ verb: "word.delete_table_row", args: { table: 0, index: 99 } }), null);

  // apply_redline_diff: tracked (default) -> null; track: false -> valid, undefined text, oob & run throws
  assert.equal(await word.captureInverse({ verb: "word.apply_redline_diff", args: { index: 0, new_text: "x" } }), null);
  const invRedline = await word.captureInverse({ verb: "word.apply_redline_diff", args: { index: 0, new_text: "x", track: false } });
  assert.deepEqual(invRedline, { verb: "word.replace_paragraph", args: { index: 0, text: "Heading One" } });
  const { word: wUndefPara } = makeWord({ paragraphs: [{ text: undefined, style: "Normal" }] });
  assert.equal(await wUndefPara.captureInverse({ verb: "word.apply_redline_diff", args: { index: 0, new_text: "x", track: false } }), null);
  assert.equal(await word.captureInverse({ verb: "word.apply_redline_diff", args: { index: 99, new_text: "x", track: false } }), null);
  const { word: wThrow } = makeWord({ onRun() { throw new Error("boom"); } });
  assert.equal(await wThrow.captureInverse({ verb: "word.apply_redline_diff", args: { index: 0, new_text: "x", track: false } }), null);

  // fill_content_controls: empty, title match with undefined text, no match, run throws
  assert.equal(await word.captureInverse({ verb: "word.fill_content_controls", args: {} }), null);
  const { word: wCc } = makeWord({ contentControls: [{ id: 1, tag: "", title: "MyTitle", text: undefined }] });
  const invCc = await wCc.captureInverse({ verb: "word.fill_content_controls", args: { values: { MyTitle: "new" } } });
  assert.deepEqual(invCc, { verb: "word.fill_content_controls", args: { values: { MyTitle: "" } } });
  assert.equal(await wCc.captureInverse({ verb: "word.fill_content_controls", args: { values: { Nope: "x" } } }), null);
  assert.equal(await wThrow.captureInverse({ verb: "word.fill_content_controls", args: { values: { a: "b" } } }), null);

  // set_properties: read_properties fails -> null, empty args -> null
  const { word: wNoProps } = makeWord({ properties: null });
  assert.equal(await wNoProps.captureInverse({ verb: "word.set_properties", args: { title: "X" } }), null);
  assert.equal(await word.captureInverse({ verb: "word.set_properties", args: {} }), null);

  // set_page_setup & insert_comment
  const invSetup = await word.captureInverse({ verb: "word.set_page_setup", args: { orientation: "landscape" } });
  assert.equal(invSetup.args.per_section[0].orientation, "Portrait");
  const invComment = await word.captureInverse({ verb: "word.insert_comment", args: {} });
  assert.deepEqual(invComment, { verb: "word.delete_comment", args: { text: "" } });
});

test("selection error path, snapshot with documentUrl & selection error, navigate re-anchoring, preview, and withLock rejection", async () => {
  // selection() error -> null
  const { word: wSelErr } = makeWord({
    throwOnGetSelection: true,
    documentUrl: "https://contoso.example/docs/report.docx",
  });
  assert.equal(await wSelErr.selection(), null);

  // snapshot() with documentUrl and throwing selection
  const snap = await wSelErr.snapshot();
  assert.ok(snap.text.includes("report.docx"));

  // navigate(): invalid, non-word, non-number index, no-hash, exact hash, moved hash, unmatched hash, oob
  const { word, state } = makeWord({
    paragraphs: [
      { text: "Alpha", style: "Normal" },
      { text: "Beta", style: "Normal" },
      { text: "Gamma", style: "Normal" },
    ],
  });
  await word.navigate("not-an-anchor");
  await word.navigate("excel:Sheet1!A1");
  await word.navigate("word:bogus");
  assert.equal(state.log.length, 0);

  await word.navigate("word:¶1"); // no hash
  assert.equal(state.log.at(-1).text, "Beta");

  await word.navigate(wordAnchor(1, "Beta")); // exact hash match
  assert.equal(state.log.at(-1).text, "Beta");

  await word.navigate(wordAnchor(0, "Gamma")); // moved paragraph -> re-anchors to Gamma
  assert.equal(state.log.at(-1).text, "Gamma");

  await word.navigate(wordAnchor(0, "NonExistentText")); // hash not found in window -> selects index 0
  assert.equal(state.log.at(-1).text, "Alpha");

  const beforeOob = state.log.length;
  await word.navigate(wordAnchor(99, "Missing")); // out of bounds -> no select
  assert.equal(state.log.length, beforeOob);

  // preview()
  assert.equal(word.preview({ preview: "Replace paragraph 1" }), "Replace paragraph 1");

  // withLock() recovers from rejected task
  await assert.rejects(() => word.withLock(async () => { throw new Error("task failed"); }), /task failed/);
  const afterLock = await word.withLock(async () => "recovered");
  assert.equal(afterLock, "recovered");
});

test("Word append/insert verbs provide 1-click Undo inverses and multi-paragraph delete_range", async () => {
  const { VERBS } = await import("../src/core/catalogue.js");
  assert.equal(VERBS["word.delete_range"].preview({ target: "paragraph", index: 1, count: 3 }), "Delete 3 paragraphs from ¶1");
  assert.equal(VERBS["word.delete_range"].preview({ target: "paragraph", count: 2 }), "Delete 2 paragraphs from ¶0");
  assert.equal(VERBS["word.delete_range"].preview({ target: "paragraph", index: 0 }), "Delete ¶0");

  const { word, state } = makeWord({ paragraphs: [{ text: "Intro" }], selection: { text: "Intro", style: "Normal", paraText: "Intro" } });

  // word.append_paragraphs -> inverse deletes the appended count
  assert.equal(await word.captureInverse({ verb: "word.append_paragraphs", args: { paragraphs: [] } }), null);
  assert.equal(await word.captureInverse({ verb: "word.append_paragraphs", args: {} }), null);
  const invAppend = await word.captureInverse({ verb: "word.append_paragraphs", args: { paragraphs: ["One", "Two"] } });
  assert.deepEqual(invAppend, { verb: "word.delete_range", args: { target: "paragraph", index: 1, count: 2 } });
  await word.execute({ verb: "word.append_paragraphs", args: { paragraphs: ["One", "Two"] } });
  assert.equal(state.paragraphs.length, 3);
  const undoneAppend = await word.execute(invAppend);
  assert.equal(undoneAppend.count, 2);
  assert.equal(state.paragraphs.length, 1);

  // word.insert_text (start, end, after_selection)
  assert.deepEqual(await word.captureInverse({ verb: "word.insert_text", args: { text: "Top", location: "start" } }), {
    verb: "word.delete_range",
    args: { target: "paragraph", index: 0 },
  });
  assert.deepEqual(await word.captureInverse({ verb: "word.insert_text", args: { text: "Tail" } }), {
    verb: "word.delete_range",
    args: { target: "paragraph", index: 1 },
  });
  assert.equal(await word.captureInverse({ verb: "word.insert_text", args: { text: "Mid", location: "after_selection" } }), null);

  // word.insert_heading (start, end, before_paragraph, after_paragraph, after_selection)
  assert.deepEqual(await word.captureInverse({ verb: "word.insert_heading", args: { text: "H", location: "start" } }), {
    verb: "word.delete_range",
    args: { target: "paragraph", index: 0 },
  });
  assert.deepEqual(await word.captureInverse({ verb: "word.insert_heading", args: { text: "H", location: "before_paragraph", index: 0 } }), {
    verb: "word.delete_range",
    args: { target: "paragraph", index: 0 },
  });
  assert.equal(await word.captureInverse({ verb: "word.insert_heading", args: { text: "H", location: "before_paragraph" } }), null);
  assert.deepEqual(await word.captureInverse({ verb: "word.insert_heading", args: { text: "H", location: "after_paragraph", index: 0 } }), {
    verb: "word.delete_range",
    args: { target: "paragraph", index: 1 },
  });
  assert.equal(await word.captureInverse({ verb: "word.insert_heading", args: { text: "H", location: "after_paragraph" } }), null);
  assert.deepEqual(await word.captureInverse({ verb: "word.insert_heading", args: { text: "H" } }), {
    verb: "word.delete_range",
    args: { target: "paragraph", index: 1 },
  });
  assert.deepEqual(await word.captureInverse({ verb: "word.insert_heading", args: { text: "H", location: "after_selection" } }), {
    verb: "word.delete_range",
    args: { target: "paragraph", index: 1 },
  });

  // word.insert_list (start, end, after_selection, empty)
  assert.deepEqual(await word.captureInverse({ verb: "word.insert_list", args: { items: ["A", "B"], location: "start" } }), {
    verb: "word.delete_range",
    args: { target: "paragraph", index: 0, count: 2 },
  });
  assert.deepEqual(await word.captureInverse({ verb: "word.insert_list", args: { items: ["A", null, "B"] } }), {
    verb: "word.delete_range",
    args: { target: "paragraph", index: 1, count: 2 },
  });
  assert.deepEqual(await word.captureInverse({ verb: "word.insert_list", args: { items: ["A"], location: "after_selection" } }), {
    verb: "word.delete_range",
    args: { target: "paragraph", index: 1, count: 1 },
  });
  assert.equal(await word.captureInverse({ verb: "word.insert_list", args: {} }), null);

  // word.apply_redline_diff enables Track Changes by default and respects track: false
  const red = makeWord({ paragraphs: [{ text: "Old alpha text." }] });
  const rTracked = await red.word.execute({ verb: "word.apply_redline_diff", args: { index: 0, new_text: "New beta text." } });
  assert.equal(rTracked.tracked, true);
  assert.equal(red.state.changeTrackingMode, "Off");
  const rUntracked = await red.word.execute({ verb: "word.apply_redline_diff", args: { index: 0, new_text: "Final gamma text.", track: false } });
  assert.equal(rUntracked.tracked, false);
});

test("Word paragraph-anchored insert_text/insert_table/insert_comment, literal newline cleanup, and tracking mode reporting", async () => {
  const { word, state } = makeWord({ paragraphs: [{ text: "Alpha" }, { text: "Beta" }] });
  state.changeTrackingMode = "TrackAll";

  // snapshot & read_paragraphs report active track_changes
  const snap = await word.execute({ verb: "word.snapshot", args: {} });
  assert.equal(snap.track_changes, "TrackAll");
  const read = await word.execute({ verb: "word.read_paragraphs", args: { start: 0, count: 5 } });
  assert.equal(read.track_changes, "TrackAll");

  // replace_paragraph reports Track Changes note & normalises literal \n while keeping Windows paths
  const rep = await word.execute({ verb: "word.replace_paragraph", args: { index: 0, text: "Line1\\nLine2 C:\\new\\file" } });
  assert.match(rep.note, /Track Changes is active/);
  assert.equal(state.paragraphs[0].text, "Line1");
  assert.equal(state.paragraphs.at(-1).text, "Line2 C:\\new\\file");
  assert.equal(rep.anchor, wordAnchor(0, "Line1"));

  // insert_text before_paragraph & after_paragraph (plus bounds error & captureInverse)
  await assert.rejects(() => word.execute({ verb: "word.insert_text", args: { text: "X", location: "before_paragraph", index: 99 } }), /no paragraph 99/);
  const insBefore = await word.execute({ verb: "word.insert_text", args: { text: "Before\\nZero", location: "before_paragraph", index: 0, style: "Normal" } });
  assert.equal(insBefore.paragraph, 0);
  const insAfter = await word.execute({ verb: "word.insert_text", args: { text: "AfterZero", location: "after_paragraph", index: 0 } });
  assert.equal(insAfter.paragraph, 1);
  assert.deepEqual(await word.captureInverse({ verb: "word.insert_text", args: { text: "X", location: "before_paragraph", index: 2 } }), { verb: "word.delete_range", args: { target: "paragraph", index: 2 } });
  assert.equal(await word.captureInverse({ verb: "word.insert_text", args: { text: "X", location: "before_paragraph" } }), null);
  assert.deepEqual(await word.captureInverse({ verb: "word.insert_text", args: { text: "X", location: "after_paragraph", index: 1 } }), { verb: "word.delete_range", args: { target: "paragraph", index: 2 } });
  assert.equal(await word.captureInverse({ verb: "word.insert_text", args: { text: "X", location: "after_paragraph" } }), null);
  assert.equal(await word.captureInverse({ verb: "word.insert_text", args: { text: "X", location: "before_selection" } }), null);

  // insert_table start, before_paragraph, after_paragraph, bounds error
  await assert.rejects(() => word.execute({ verb: "word.insert_table", args: { rows: 1, cols: 1, location: "before_paragraph", index: 99 } }), /no paragraph 99/);
  const tblStart = await word.execute({ verb: "word.insert_table", args: { rows: 1, cols: 2, location: "start" } });
  assert.equal(tblStart.paragraph, 0);
  const tblBefore = await word.execute({ verb: "word.insert_table", args: { rows: 1, cols: 2, location: "before_paragraph", index: 0 } });
  assert.equal(tblBefore.paragraph, 0);
  const tblAfter = await word.execute({ verb: "word.insert_table", args: { rows: 1, cols: 2, location: "after_paragraph", index: 0 } });
  assert.equal(tblAfter.paragraph, 1);

  // insert_comment with paragraph index (and bounds error) + selection fallback
  await assert.rejects(() => word.execute({ verb: "word.insert_comment", args: { index: 99, text: "OOB" } }), /no paragraph 99/);
  const cIdx = await word.execute({ verb: "word.insert_comment", args: { index: 0, text: "Check ¶0" } });
  assert.equal(cIdx.paragraph, 0);
  assert.ok(cIdx.anchor);
  await assert.rejects(() => word.execute({ verb: "word.insert_comment", args: { index: 0 } }), (e) => e.code === CODES.INVALID);
  const cSel = await word.execute({ verb: "word.insert_comment", args: { text: "Selection note" } });
  assert.equal(typeof cSel.on_text, "string");

  // insert_table resets cell paragraph style to Normal (via styleBuiltIn, never inherits Heading 1)
  assert.equal(state.tables.at(-1).range.styleBuiltIn, "Normal");

  // insert_content_control with location start/end/before_paragraph/after_paragraph (+ bounds error)
  const ccStart = await word.execute({ verb: "word.insert_content_control", args: { tag: "t_start", location: "start", text: "Top" } });
  assert.equal(ccStart.paragraph, 0);
  const ccEnd = await word.execute({ verb: "word.insert_content_control", args: { tag: "t_end", location: "end" } });
  assert.equal(typeof ccEnd.paragraph, "number");
  const ccBefore = await word.execute({ verb: "word.insert_content_control", args: { tag: "t_bef", location: "before_paragraph", index: 0, text: "Before" } });
  assert.equal(ccBefore.paragraph, 0);
  const ccAfter = await word.execute({ verb: "word.insert_content_control", args: { tag: "t_aft", location: "after_paragraph", index: 0 } });
  assert.equal(ccAfter.paragraph, 1);
  const ccSel = await word.execute({ verb: "word.insert_content_control", args: { tag: "t_sel", location: "selection", text: "SelText" } });
  assert.equal(ccSel.tag, "t_sel");
  assert.equal(ccSel.paragraph, undefined);
  await assert.rejects(
    () => word.execute({ verb: "word.insert_content_control", args: { tag: "t_oob", location: "before_paragraph", index: 99 } }),
    /no paragraph 99/,
  );

  // search_replace inverse checks whether query exists (returns inverse on match, null on 0 matches or search error)
  state.changeTrackingMode = "Off";
  const invMatch = await word.captureInverse({ verb: "word.search_replace", args: { query: "Top", replace: "Bottom" } });
  assert.deepEqual(invMatch, { verb: "word.search_replace", args: { query: "Bottom", replace: "Top", all: false } });
  const invNoMatch = await word.captureInverse({ verb: "word.search_replace", args: { query: "NOT_PRESENT_999", replace: "X" } });
  assert.equal(invNoMatch, null);
  const badWord = createWordAdapter({
    Word: {
      run: (fn) => fn({
        document: {
          body: { search() { throw new Error("search failed"); } },
          changeTrackingMode: "Off",
          load() {},
        },
        sync: async () => {},
      }),
    },
  });
  assert.equal(await badWord.captureInverse({ verb: "word.search_replace", args: { query: "Top", replace: "X" } }), null);

  // apply_redline_diff must pass a Promise-returning batch callback to Word.run (Office.js rejects non-Promise callbacks)
  const strictWord = makeWord({ paragraphs: [{ text: "Encrypt data at rest." }] });
  const rawRun = strictWord.Word.run;
  strictWord.Word.run = (fn) => {
    let ret;
    const p = rawRun((ctx) => {
      ret = fn(ctx);
      assert.equal(typeof ret?.then, "function", "Word.run batch callback must return a Promise");
      return ret;
    });
    return p;
  };
  const strictRed = await strictWord.word.execute({
    verb: "word.apply_redline_diff",
    args: { index: 0, new_text: "Encrypt all data at rest." },
  });
  assert.equal(strictRed.changed, true);
  assert.equal(strictRed.tracked, true);

  // Adjacent edits separated by <= 24 chars merge cleanly without duplicating shared context,
  // and widely separated edits (> 24 chars apart) stay disjoint and apply cleanly too.
  const closeRed = makeWord({ paragraphs: [{ text: "All cloud workloads must encrypt data at rest." }] });
  const rClose = await closeRed.word.execute({
    verb: "word.apply_redline_diff",
    args: { index: 0, new_text: "All cloud workloads must encrypt all data at rest and in transit." },
  });
  assert.equal(rClose.surgical, true);
  assert.equal(rClose.edits, 1);
  assert.equal(closeRed.state.paragraphs[0].text, "All cloud workloads must encrypt all data at rest and in transit.");

  const farRed = makeWord({
    paragraphs: [{ text: "First clause covers every internal server and database cluster across all regional offices today." }],
  });
  const rFar = await farRed.word.execute({
    verb: "word.apply_redline_diff",
    args: { index: 0, new_text: "Primary clause covers every internal server and database cluster across all global offices today." },
  });
  assert.equal(rFar.surgical, true);
  assert.equal(rFar.edits, 2);
  assert.equal(
    farRed.state.paragraphs[0].text,
    "Primary clause covers every internal server and database cluster across all global offices today.",
  );
});

// ─────────────────────────────────────────────────────── 10 complex-workflow regression tests

test("Fix 1: end-insertions resolve true index before trailing empty paragraph, plus multiline Undo and completeInverse", async () => {
  // Simulate Mac Word's trailing empty paragraph mark (indices 0, 1, 2 where ¶2 is "")
  // and WordApi 1.1 body.getRange("Start").expandTo(para.getRange("Start")).paragraphs
  const paragraphs = [{ text: "Title" }, { text: "Body" }, { text: "" }];
  let syncCalls = 0;
  const wrapP = (p) => ({
    get text() { return p.text; },
    set text(v) { p.text = v; },
    style: p.style ?? "Normal",
    isListItem: false,
    load() {},
    delete() {
      const i = paragraphs.indexOf(p);
      if (i >= 0) paragraphs.splice(i, 1);
    },
    insertParagraph(t, loc) {
      const idx = paragraphs.indexOf(p);
      const np = { text: t, style: "Normal" };
      paragraphs.splice(loc === "Before" ? idx : idx + 1, 0, np);
      return wrapP(np);
    },
    startNewList() {
      return { id: "L1", load() {}, setLevelBullet() {}, setLevelNumbering() {} };
    },
    attachToList() {},
    insertOoxml() {},
    getRange() {
      return {
        _para: p,
        load() {},
        insertContentControl() {
          return { id: 7, tag: "", title: "", load() {}, insertText() {} };
        },
      };
    },
  });
  const Word = {
    async run(fn) {
      const body = {
        paragraphs: { get items() { return paragraphs.map(wrapP); }, load() {} },
        tables: { items: [], load() {} },
        insertParagraph(t, loc) {
          const np = { text: t, style: "Normal" };
          if (loc === "Start") paragraphs.unshift(np);
          else if (paragraphs.length > 0 && paragraphs.at(-1).text === "") paragraphs.splice(paragraphs.length - 1, 0, np);
          else paragraphs.push(np);
          return wrapP(np);
        },
        insertOoxml() {},
        getRange() {
          return {
            expandTo(other) {
              const idx = paragraphs.indexOf(other._para);
              return { paragraphs: { items: idx >= 0 ? paragraphs.slice(0, idx + 1) : undefined, load() {} } };
            },
          };
        },
      };
      return fn({ document: { body, changeTrackingMode: "Off", load() {} }, async sync() { syncCalls += 1; } });
    },
  };
  const word = createWordAdapter({ Word });

  // append_paragraphs lands at index 2 (not 3!) and trailing "" stays at the end
  const app = await exec(word, "word.append_paragraphs", { paragraphs: ["P1", "P2"] });
  assert.equal(app.paragraph, 2);
  assert.equal(paragraphs[2].text, "P1");
  assert.equal(paragraphs[3].text, "P2");
  assert.equal(paragraphs[4].text, "");

  // insert_text, insert_list, insert_content_control, insert_ooxml all report exact index
  const tRes = await exec(word, "word.insert_text", { text: "Single", location: "end" });
  assert.equal(tRes.paragraph, 4);
  const lRes = await exec(word, "word.insert_list", { items: ["B1", "B2"], location: "end" });
  assert.equal(lRes.paragraph, 5);
  const ccRes = await exec(word, "word.insert_content_control", { tag: "k", location: "end", text: "V" });
  assert.equal(ccRes.paragraph, 7);
  const xmlRes = await exec(word, "word.insert_ooxml", { ooxml: "<w:p><w:r><w:t>X</w:t></w:r></w:p>", location: "end" });
  assert.equal(xmlRes.paragraph, 8);

  // Multiline Undo counts actual paragraphs created, and completeInverse refines index & comment_id
  const invMultiText = await word.captureInverse({ verb: "word.insert_text", args: { text: "L1\\nL2\\nL3", location: "end" } });
  assert.deepEqual(invMultiText, { verb: "word.delete_range", args: { target: "paragraph", index: 9, count: 3 } });
  const invMultiAppend = await word.captureInverse({ verb: "word.append_paragraphs", args: { paragraphs: ["A\nB", "C"] } });
  assert.deepEqual(invMultiAppend, { verb: "word.delete_range", args: { target: "paragraph", index: 9, count: 3 } });

  assert.deepEqual(
    word.completeInverse({ verb: "word.insert_comment", result: { comment_id: "c42" } }),
    { verb: "word.delete_comment", args: { comment_id: "c42" } },
  );
  assert.deepEqual(
    word.completeInverse({
      verb: "word.append_paragraphs",
      inverse: { verb: "word.delete_range", args: { target: "paragraph", index: 99, count: 2 } },
      result: { paragraph: 23 },
    }),
    { verb: "word.delete_range", args: { target: "paragraph", index: 23, count: 2 } },
  );
  assert.equal(word.completeInverse({ verb: "word.replace_paragraph", result: {} }), undefined);
  assert.ok(syncCalls > 0);
});

test("Fix 2: apply_redline_diff preserves footnotes/endnotes (\\u0002), narrows surgical sub-ranges, restores fallback style, and honours track: false", async () => {
  const ops = [];
  const makeNarrowableWord = (initialText, initialStyle = "Heading 2") => {
    const p = { text: initialText, style: initialStyle, alignment: "Centered" };
    const Word = {
      async run(fn) {
        const makeSubRange = (spanText, isAmbiguous = false) => ({
          search(subNeedle) {
            const matches = [];
            let pos = 0;
            while (subNeedle && (pos = spanText.indexOf(subNeedle, pos)) !== -1) {
              matches.push({
                insertText(rep, mode) {
                  ops.push({ subNeedle, rep, mode });
                  if (mode === "Replace") p.text = p.text.replace(subNeedle, rep);
                  else if (mode === "After") p.text = p.text.replace(subNeedle, subNeedle + rep);
                  else if (mode === "Before") p.text = p.text.replace(subNeedle, rep + subNeedle);
                },
              });
              pos += subNeedle.length;
            }
            if (isAmbiguous) matches.push(matches[0]);
            return { items: matches, load() {} };
          },
          insertText(rep, mode) {
            ops.push({ fullSpan: spanText, rep, mode });
            p.text = p.text.replace(spanText, rep);
          },
        });
        const paraProxy = {
          get text() { return p.text; },
          get style() { return p.style; },
          set style(v) { p.style = v; },
          get alignment() { return p.alignment; },
          set alignment(v) { p.alignment = v; },
          listItemOrNullObject: { isNullObject: true, load() {} },
          listOrNullObject: { isNullObject: true, load() {} },
          load() {},
          search(needle) {
            const hit = needle && p.text.includes(needle);
            return { items: hit ? [makeSubRange(needle, needle.includes("dup dup"))] : [], load() {} };
          },
          insertText(rep) {
            p.text = rep;
            p.style = "Normal"; // simulate Word resetting style on full replace
            p.alignment = "Left";
            return { set style(v) { p.style = v; } };
          },
        };
        return fn({
          document: {
            body: { paragraphs: { items: [paraProxy], load() {} } },
            changeTrackingMode: "Off",
            load() {},
          },
          async sync() {},
        });
      },
    };
    return { word: createWordAdapter({ Word }), p };
  };

  // 1. Footnote/endnote anchors (\u0002\u0002) preserved on no-op and on surgical word edit (only "readiness" replaced!)
  const { word: wFn, p: pFn } = makeNarrowableWord("This report covers cloud security and audit readiness.\u0002\u0002");
  const noop = await exec(wFn, "word.apply_redline_diff", {
    index: 0,
    new_text: "This report covers cloud security and audit readiness.",
  });
  assert.equal(noop.changed, false);
  assert.ok(pFn.text.endsWith("\u0002\u0002"));

  const edited = await exec(wFn, "word.apply_redline_diff", {
    index: 0,
    new_text: "This report covers cloud security and audit compliance.",
  });
  assert.equal(edited.surgical, true);
  assert.equal(pFn.text, "This report covers cloud security and audit compliance.\u0002\u0002");
  assert.equal(ops.at(-1).subNeedle, "readiness.");
  assert.equal(ops.at(-1).rep, "compliance.");
  assert.equal(ops.at(-1).mode, "Replace");

  // 2. Pure insertion after leftCtx (mode: "After") and at very start before rightCtx (mode: "Before")
  const { word: wInsAfter, p: pInsAfter } = makeNarrowableWord("Encrypt data at rest.");
  await exec(wInsAfter, "word.apply_redline_diff", { index: 0, new_text: "Encrypt all data at rest." });
  assert.equal(pInsAfter.text, "Encrypt all data at rest.");
  assert.equal(ops.at(-1).mode, "After");

  const { word: wInsBefore, p: pInsBefore } = makeNarrowableWord("Quarterly results improved.");
  await exec(wInsBefore, "word.apply_redline_diff", { index: 0, new_text: "Final Quarterly results improved." });
  assert.equal(pInsBefore.text, "Final Quarterly results improved.");
  assert.equal(ops.at(-1).mode, "Before");

  // 3. Ambiguous narrowed sub-search falls back cleanly to replacing the context span
  const { word: wAmb, p: pAmb } = makeNarrowableWord("prefix dup dup suffix");
  await exec(wAmb, "word.apply_redline_diff", { index: 0, new_text: "prefix dup ok suffix" });
  assert.equal(pAmb.text, "prefix dup ok suffix");

  // 4. Whole-paragraph fallback restores heading style & alignment; track: false honoured even with setTrackEdits(true)
  const { word: wFb, p: pFb } = makeNarrowableWord("", "Heading 2");
  wFb.setTrackEdits(true);
  const fbRes = await exec(wFb, "word.apply_redline_diff", { index: 0, new_text: "Restored heading", track: false });
  assert.equal(fbRes.surgical, false);
  assert.equal(fbRes.tracked, false);
  assert.equal(pFb.style, "Heading 2");
  assert.equal(pFb.alignment, "Centered");
  // captureInverse returns an inverse when track: false even with UI Track toggle ON
  const invUntracked = await wFb.captureInverse({ verb: "word.apply_redline_diff", args: { index: 0, new_text: "Other", track: false } });
  assert.deepEqual(invUntracked, { verb: "word.replace_paragraph", args: { index: 0, text: "Restored heading" } });
});

test("Fix 3: review_matrix never loads nonexistent TrackedChange.id and supports document.getComments fallback", async () => {
  const loadedTracked = [];
  const Word = {
    async run(fn) {
      return fn({
        document: {
          getComments: () => ({
            items: [{ id: "c1", authorName: "Alice", content: "Check", resolved: false, creationDate: "2026-12-01" }],
            load() {},
          }),
          body: {
            getTrackedChanges: () => ({
              load(props) {
                loadedTracked.push(props);
                if (/\bid\b/.test(props)) throw new Error("PropertyNotLoaded: id");
              },
              items: [{ author: "Bob", type: "Added", text: "revised clause", date: "2026-12-02" }],
            }),
          },
        },
        async sync() {},
      });
    },
  };
  const word = createWordAdapter({ Word });
  const res = await exec(word, "word.review_matrix");
  assert.equal(res.open_comments, 1);
  assert.equal(res.tracked_changes, 1);
  assert.equal(res.revisions[0].index, 0);
  assert.equal(res.revisions[0].text, "revised clause");
  assert.ok(!/\bid\b/.test(loadedTracked[0]));

  // When neither body.getComments nor document.getComments exists
  const WordNoComments = {
    async run(fn) {
      return fn({ document: { body: {} }, async sync() {} });
    },
  };
  const wEmpty = createWordAdapter({ Word: WordNoComments });
  const rEmpty = await exec(wEmpty, "word.review_matrix");
  assert.equal(rEmpty.open_comments, 0);
  assert.equal(rEmpty.tracked_changes, 0);
});

test("Fix 4: non-uniform (merged) tables work across read_tables, set_table_cell, style_table, merge_table_cells and normalise \\r", async () => {
  const cells = [
    [{ value: "Merged Header", shadingColor: "#112233", body: { font: { color: "#FFFFFF", bold: true, load() {} } } }],
    [
      { value: "DR Drill", shadingColor: "auto", body: { font: { color: "#000000", bold: false, load() {} } } },
      { value: "Pending\rPass", shadingColor: "auto", body: { font: { color: "#000000", bold: false, load() {} } } },
      { value: "SRE", shadingColor: "auto", body: { font: { color: "#000000", bold: false, load() {} } } },
    ],
  ];
  const makeMergedTable = (mode) => ({
    rowCount: 2,
    isUniform: mode === "flag" ? false : undefined,
    get values() {
      if (mode === "throw") throw new Error("GeneralException: non-uniform table");
      if (mode === "jagged-values") return [["H"], ["A", "B"], null];
      return undefined;
    },
    load(props) {
      if (mode === "throw" && props.includes("values")) throw new Error("GeneralException: non-uniform table");
    },
    getCell(r, c) {
      const cell = cells[r][c];
      return {
        get value() { return cell.value; },
        set value(v) { cell.value = v; },
        get shadingColor() { return cell.shadingColor; },
        set shadingColor(v) { cell.shadingColor = v; },
        body: cell.body,
        load() {},
      };
    },
    rows: mode === "no-rows"
      ? undefined
      : {
          items: mode === "empty-items"
            ? undefined
            : cells.map((row) => ({
                cells: {
                  items: mode === "undef-cells" ? undefined : row.map((c) => ({ ...c, load() {} })),
                  load() {},
                },
              })),
          load() {},
        },
    mergeCells() {},
  });

  const makeNonUniformAdapter = (mode) =>
    createWordAdapter({
      Word: {
        async run(fn) {
          return fn({
            document: { body: { tables: { items: [makeMergedTable(mode)], load() {} } } },
            async sync() {},
          });
        },
      },
    });

  // 1. table.values throws -> falls back to table.rows -> row.cells -> cell.value and normalises \r -> \n
  const wThrow = makeNonUniformAdapter("throw");
  const read1 = await exec(wThrow, "word.read_tables");
  assert.equal(read1.tables[0].is_uniform, false);
  assert.equal(read1.tables[0].cols, 3);
  assert.deepEqual(read1.tables[0].values, [["Merged Header"], ["DR Drill", "Pending\nPass", "SRE"]]);

  // 2. set_table_cell allows row 1 col 2 even though row 0 only has 1 cell, and rejects row 0 col 1
  const setOk = await exec(wThrow, "word.set_table_cell", { table: 0, row: 1, col: 2, text: "SecOps" });
  assert.equal(setOk.text, "SecOps");
  await assert.rejects(() => exec(wThrow, "word.set_table_cell", { table: 0, row: 0, col: 1, text: "X" }), (e) => e.code === CODES.BOUNDS);
  assert.equal(await wThrow.captureInverse({ verb: "word.set_table_cell", args: { table: 0, row: 0, col: 1, text: "X" } }), null);

  // 3. merge_table_cells rejects 1x1 self-merge and checks per-row bounds
  await assert.rejects(
    () => exec(wThrow, "word.merge_table_cells", { table: 0, top_row: 0, left_col: 0, bottom_row: 0, right_col: 0 }),
    (e) => e.code === CODES.INVALID,
  );
  await assert.rejects(
    () => exec(wThrow, "word.merge_table_cells", { table: 0, top_row: 0, left_col: 1, bottom_row: 1, right_col: 2 }),
    (e) => e.code === CODES.BOUNDS,
  );
  const mergedOk = await exec(wThrow, "word.merge_table_cells", { table: 0, top_row: 1, left_col: 0, bottom_row: 1, right_col: 2 });
  assert.equal(mergedOk.ok, true);

  // 4. isUniform === false flag, jagged table.values, missing table.rows, undefined items/cells branches
  const wFlag = makeNonUniformAdapter("flag");
  assert.equal((await exec(wFlag, "word.read_tables")).tables[0].is_uniform, false);
  const wJag = makeNonUniformAdapter("jagged-values");
  assert.equal((await exec(wJag, "word.read_tables")).tables[0].is_uniform, false);
  const wNoRows = makeNonUniformAdapter("no-rows");
  assert.deepEqual((await exec(wNoRows, "word.read_tables")).tables[0].values, []);
  await assert.rejects(
    () => exec(wNoRows, "word.merge_table_cells", { table: 0, top_row: 0, left_col: 0, bottom_row: 1, right_col: 0 }),
    (e) => e.code === CODES.BOUNDS,
  );
  const wEmptyItems = makeNonUniformAdapter("empty-items");
  assert.deepEqual((await exec(wEmptyItems, "word.read_tables")).tables[0].values, []);
  const wUndefCells = makeNonUniformAdapter("undef-cells");
  assert.deepEqual((await exec(wUndefCells, "word.read_tables")).tables[0].values, [[], []]);
});

test("Fix 5: delete_range rejects string, negative, and non-integer index/count before slicing", async () => {
  const { word, state } = makeWord({
    paragraphs: Array.from({ length: 10 }, (_, i) => ({ text: `P${i}`, style: "Normal" })),
  });
  await assert.rejects(() => exec(word, "word.delete_range", { target: "paragraph", index: "2", count: 1 }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.delete_range", { target: "paragraph", index: -2, count: 1 }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.delete_range", { target: "paragraph", index: 0, count: 0 }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.delete_range", { target: "paragraph", index: 0, count: 1.5 }), (e) => e.code === CODES.INVALID);
  assert.equal(state.paragraphs.length, 10, "no paragraphs were silently deleted");
});

test("Fix 6: search_replace handles >255-char, multiline, Word-error queries, all='false', reverse order, and safe Undo", async () => {
  const longNeedle = "clause ".repeat(45).trim(); // > 255 chars
  assert.ok(longNeedle.length > 255);
  const { word, state } = makeWord({
    paragraphs: [
      { text: "Alpha Target Beta Target", style: "Normal" },
      { text: `Intro ${longNeedle} outro`, style: "Heading 2" },
      { text: "Line1\nLine2 stays", style: undefined },
      { text: undefined, style: "Normal" },
    ],
  });

  // Rejects empty query
  await assert.rejects(() => exec(word, "word.search_replace", { query: "", replace: "X" }), (e) => e.code === CODES.INVALID);

  // all: "false" replaces only once (does not coerce "false" to true)
  const rOnce = await exec(word, "word.search_replace", { query: "Target", replace: "Hit", all: "false" });
  assert.equal(rOnce.replaced, 1);

  // >255-char query falls back to paragraph-level literal case-insensitive replacement and preserves style
  const invLong = await word.captureInverse({ verb: "word.search_replace", args: { query: longNeedle, replace: "SHORT" } });
  assert.equal(invLong.verb, "word.replace_paragraph");
  assert.equal(invLong.args.index, 1);
  const rLong = await exec(word, "word.search_replace", { query: longNeedle.toUpperCase(), replace: "SHORT", all: true });
  assert.equal(rLong.replaced, 1);
  assert.equal(state.paragraphs[1].text, "Intro SHORT outro");
  assert.equal(state.paragraphs[1].style, "Heading 2");

  // Multiline query is rejected with CODES.INVALID; no-match >255-char paragraph fallback returns 0
  await assert.rejects(
    () => exec(word, "word.search_replace", { query: "Line1\nLine2", replace: "Merged\\nLine" }),
    (e) => e.code === CODES.INVALID,
  );
  const rMiss = await exec(word, "word.search_replace", { query: "x".repeat(260), replace: "y" });
  assert.equal(rMiss.replaced, 0);

  // Caret query routes to literal fallback; native search throwing SearchStringInvalidOrTooLong falls back; other errors rethrow
  let errToThrow = { code: "SearchStringInvalidOrTooLong" };
  const pCaret = [{ text: "x^2 + y^2 + alpha", style: "Normal", load() {}, insertText(t) { this.text = t; return {}; } }];
  const wSearchErr = createWordAdapter({
    Word: {
      async run(fn) {
        return fn({
          document: {
            body: {
              paragraphs: { items: pCaret, load() {} },
              search() { throw errToThrow; },
            },
          },
          async sync() {},
        });
      },
    },
  });
  const rCaret = await exec(wSearchErr, "word.search_replace", { query: "x^2", replace: "x²" });
  assert.equal(rCaret.replaced, 1);
  assert.equal(pCaret[0].text, "x² + y^2 + alpha");
  const rSearchFb = await exec(wSearchErr, "word.search_replace", { query: "alpha", replace: "beta" });
  assert.equal(rSearchFb.replaced, 1);
  assert.equal(pCaret[0].text, "x² + y^2 + beta");
  errToThrow = new Error("DiskFull");
  await assert.rejects(() => exec(wSearchErr, "word.search_replace", { query: "x", replace: "y" }), /DiskFull/);

  // Safe Undo: when args.replace ALREADY exists earlier in document, captureInverse snapshots the matched paragraph instead of corrupting reverse search_replace
  const { word: wPre } = makeWord({
    paragraphs: [
      { text: "2026 forecast already here", style: "Normal" },
      { text: "2025 legacy figure", style: "Normal" },
    ],
  });
  const invSafe = await wPre.captureInverse({ verb: "word.search_replace", args: { query: "2025", replace: "2026" } });
  assert.deepEqual(invSafe, {
    verb: "word.replace_paragraph",
    args: { index: 1, text: "2025 legacy figure", keep_style: true },
  });
  // Long replacement (>255) also snapshots the paragraph; empty query, undefined paragraph text, throwing run, or no paragraphs returns null
  const invLongRep = await wPre.captureInverse({ verb: "word.search_replace", args: { query: "2025", replace: "R".repeat(260) } });
  assert.equal(invLongRep.verb, "word.replace_paragraph");
  assert.equal(await wPre.captureInverse({ verb: "word.search_replace", args: { query: "", replace: "X" } }), null);
  assert.equal(await wPre.captureInverse({ verb: "word.search_replace", args: { query: "NOPE".repeat(70), replace: "X" } }), null);
  const { word: wUndefText } = makeWord({ paragraphs: [{ text: undefined }] });
  assert.equal(await wUndefText.captureInverse({ verb: "word.search_replace", args: { query: "X".repeat(260), replace: "Y" } }), null);
  const { word: wRunThrow } = makeWord({ onRun() { throw new Error("boom"); } });
  assert.equal(await wRunThrow.captureInverse({ verb: "word.search_replace", args: { query: "X".repeat(260), replace: "Y" } }), null);
  const wNoParas = createWordAdapter({
    Word: {
      async run(fn) {
        return fn({
          document: { body: { search: () => ({ items: [{ text: "a" }], load() {} }) } },
          async sync() {},
        });
      },
    },
  });
  assert.equal(await wNoParas.captureInverse({ verb: "word.search_replace", args: { query: "a", replace: "a" } }), null);
});

test("Fix 7: range-based index avoids duplicate-paragraph collisions, returns null out-of-body, loads comment replies, and strips control chars", async () => {
  const paras = [
    { text: "Notes" },
    { text: "Section A" },
    { text: "Notes" }, // duplicate text at index 2!
  ];
  let selInHeader = false;
  const Word = {
    async run(fn) {
      const makeRangeObj = (p) => ({
        getRange: () => ({ _p: p }),
        text: p?.text,
        isNullObject: false,
        load() {},
      });
      return fn({
        document: {
          body: {
            paragraphs: { items: paras.map((p) => ({ text: p.text, load() {} })), load() {} },
            footnotes: { items: [{ body: { text: "\u0002 Footnote 1: Verified" } }], load() {} },
            fields: { items: [{ code: 'HYPERLINK "https://example.com"\u0001', result: { text: "Link\u0002" } }], load() {} },
            getRange() {
              return {
                expandTo(other) {
                  if (other._p === "header") throw new Error("InvalidArgument: different stories");
                  const idx = paras.indexOf(other._p);
                  return { paragraphs: { items: idx >= 0 ? paras.slice(0, idx + 1) : [], load() {} } };
                },
              };
            },
            getComments: () => ({
              load() {},
              items: [
                {
                  id: "c1",
                  content: "Check duplicate",
                  authorName: "Alice",
                  resolved: false,
                  replies: {
                    load() {},
                    items: [{ id: "r1", authorName: "Bob", content: "Fixed" }, { id: undefined, authorName: undefined, content: undefined }],
                  },
                  getRange: () => ({ paragraphs: { getFirstOrNullObject: () => makeRangeObj(paras[2]) } }),
                },
                {
                  id: "c2",
                  content: "Comment on footnote text",
                  authorName: "Carol",
                  resolved: false,
                  get replies() { throw new Error("replies unavailable"); },
                  getRange: () => ({
                    paragraphs: {
                      getFirstOrNullObject: () => ({ isNullObject: false, text: "Audit.\u0002\u0002", getRange: () => ({ _p: "header" }), load() {} }),
                    },
                  }),
                },
              ],
            }),
          },
          getSelection() {
            return {
              text: "Selected\u0002",
              style: "Normal",
              load() {},
              paragraphs: {
                getFirstOrNullObject: () => (selInHeader ? makeRangeObj("header") : makeRangeObj(paras[2])),
              },
              insertComment: () => ({ id: "c3", load() {} }),
            };
          },
        },
        async sync() {},
      });
    },
  };
  const word = createWordAdapter({ Word });

  // Selection on duplicate "Notes" at index 2 resolves to 2 (not 0!); undefined first.text falls back to sel.text
  const selBody = await exec(word, "word.read_selection");
  assert.equal(selBody.paragraph, 2);
  assert.match(selBody.anchor, /^word:¶2#/);
  assert.equal((await word.selection()).label, "¶2");
  paras[2].text = undefined;
  const selUndefParaText = await exec(word, "word.read_selection");
  assert.equal(selUndefParaText.paragraph, 2);
  assert.match(selUndefParaText.anchor, /^word:¶2#/);
  paras[2].text = "Notes";

  // Selection in header/footer returns paragraph: null, anchor: null, label: "selection"
  selInHeader = true;
  const selHdr = await exec(word, "word.read_selection");
  assert.equal(selHdr.paragraph, null);
  assert.equal(selHdr.anchor, null);
  assert.equal((await word.selection()).label, "selection");

  // Selection whose expandTo returns undefined items also returns paragraph: null (never 0)
  const wUndefSpan = createWordAdapter({
    Word: {
      async run(fn) {
        return fn({
          document: {
            body: {
              paragraphs: { items: [{ text: "A", load() {} }], load() {} },
              getRange: () => ({ expandTo: () => ({ paragraphs: { items: undefined, load() {} } }) }),
            },
            getSelection: () => ({
              text: "A",
              style: "Normal",
              load() {},
              paragraphs: { getFirstOrNullObject: () => ({ isNullObject: false, text: "A", getRange: () => ({}), load() {} }) },
            }),
          },
          async sync() {},
        });
      },
    },
  });
  assert.equal((await exec(wUndefSpan, "word.read_selection")).paragraph, null);

  // list_comments resolves duplicate paragraph index 2, includes replies, and strips \u0002 from on
  const comments = await exec(word, "word.list_comments");
  assert.match(comments.comments[0].anchor, /^word:¶2#/);
  assert.deepEqual(comments.comments[0].replies, [
    { id: "r1", author: "Bob", text: "Fixed" },
    { id: null, author: "", text: "" },
  ]);
  assert.equal(comments.comments[1].on, "Audit.");
  assert.equal(comments.comments[1].anchor, null);
  assert.deepEqual(comments.comments[1].replies, []);

  // Control characters stripped from list_footnotes, read_fields, and insert_comment
  assert.equal((await exec(word, "word.list_footnotes")).footnotes[0].text, "Footnote 1: Verified");
  const fields = await exec(word, "word.read_fields");
  assert.equal(fields.fields[0].code, 'HYPERLINK "https://example.com"');
  assert.equal(fields.fields[0].result, "Link");
  assert.equal((await exec(word, "word.insert_comment", { text: "Note" })).on_text, "Selected");
});

test("Fix 8: insert_table normalises jagged/non-string cells, resets styleBuiltIn before table style, and returns table index", async () => {
  const inserted = [];
  const makeTableWord = (throwBuiltIn = false, withExpandTo = true) =>
    createWordAdapter({
      Word: {
        async run(fn) {
          const p0 = {
            text: "Intro",
            load() {},
            getRange: () => ({ _p: 0 }),
            insertTable(r, c, loc, vals) {
              const range = throwBuiltIn
                ? { set styleBuiltIn(_) { throw new Error("no styleBuiltIn"); }, style: null }
                : { styleBuiltIn: null, style: null };
              const t = { r, c, loc, vals, style: null, range, getRange: () => range };
              inserted.push(t);
              return t;
            },
          };
          return fn({
            document: {
              body: {
                paragraphs: { items: [p0], load() {} },
                tables: { items: [{}, {}], load() {} },
                getRange: () =>
                  withExpandTo
                    ? { expandTo: () => ({ tables: { items: [{}], load() {} } }) }
                    : {},
                insertTable(r, c, loc, vals) {
                  const t = { r, c, loc, vals, style: null };
                  inserted.push(t);
                  return t;
                },
              },
            },
            async sync() {},
          });
        },
      },
    });

  const word = makeTableWord(false, true);
  // Validation errors for malformed cells
  await assert.rejects(() => exec(word, "word.insert_table", { rows: 2, cols: 2, cells: "nope" }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.insert_table", { rows: 1, cols: 2, cells: [["a"], ["b"]] }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.insert_table", { rows: 2, cols: 2, cells: ["bad-row"] }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.insert_table", { rows: 2, cols: 2, cells: [["a", "b", "c"]] }), (e) => e.code === CODES.INVALID);

  // Jagged rows + numbers/booleans/null normalised to strings; cols inferred from widest row
  const r1 = await exec(word, "word.insert_table", { cells: [["Name"], ["Alice", 42, null, true]], location: "end" });
  assert.equal(r1.index, 2);
  assert.equal(r1.rows, 2);
  assert.equal(r1.cols, 4);
  assert.deepEqual(inserted.at(-1).vals, [["Name", "", "", ""], ["Alice", "42", "", "true"]]);

  // Missing rows padded; before_paragraph returns tablesBeforeParagraph index; styleBuiltIn fallback works
  const wFb = makeTableWord(true, true);
  const r2 = await exec(wFb, "word.insert_table", { rows: 3, cols: 2, cells: [["H1"]], location: "before_paragraph", index: 0, style: "Grid Table 4" });
  assert.equal(r2.index, 1);
  assert.equal(inserted.at(-1).range.style, "Normal");
  assert.equal(inserted.at(-1).style, "Grid Table 4");
  assert.deepEqual(inserted.at(-1).vals, [["H1", ""], ["", ""], ["", ""]]);

  // tablesBeforeParagraph and resolveParagraphIndex fallback when body/anchor lack getRange
  const wNoRange = createWordAdapter({
    Word: {
      async run(fn) {
        const p0 = { text: "P", load() {}, insertTable: () => ({}) };
        return fn({
          document: {
            body: {
              paragraphs: { items: [p0], load() {} },
              tables: { items: [{}], load() {} },
            },
            getSelection: () => ({
              text: "P",
              style: "Normal",
              load() {},
              paragraphs: { getFirstOrNullObject: () => ({ isNullObject: false, text: "P", load() {} }) },
            }),
          },
          async sync() {},
        });
      },
    },
  });
  assert.equal((await exec(wNoRange, "word.insert_table", { rows: 1, cols: 1, location: "after_paragraph", index: 0 })).index, 1);
  assert.equal((await exec(wNoRange, "word.read_selection")).paragraph, 0);
  const wNoItems = createWordAdapter({
    Word: {
      async run(fn) {
        const p0 = { text: "P", load() {}, getRange: () => ({}), insertTable: () => ({}) };
        return fn({
          document: {
            body: {
              paragraphs: { items: [p0], load() {} },
              tables: { items: [{}, {}, {}], load() {} },
              getRange: () => ({ expandTo: () => ({ tables: { items: undefined, load() {} } }) }),
            },
          },
          async sync() {},
        });
      },
    },
  });
  assert.equal((await exec(wNoItems, "word.insert_table", { rows: 1, cols: 1, location: "after_paragraph", index: 0 })).index, 3);
});

test("Fix 9: set_table_cell clearFill falls back to #FFFFFF on InvalidArgument and Undo preserves mixed-bold (null)", async () => {
  const cellState = { value: "Old", shadingColor: "#112233", body: { font: { color: "#000000", bold: null, load() {} } } };
  let rejectEmptyShading = true;
  const Word = {
    async run(fn) {
      let pendingEmpty = false;
      const tbl = {
        rowCount: 1,
        values: [["Old"]],
        load() {},
        getCell: () => ({
          get value() { return cellState.value; },
          set value(v) { cellState.value = v; },
          get shadingColor() { return cellState.shadingColor; },
          set shadingColor(v) {
            if (rejectEmptyShading && v === "") pendingEmpty = true;
            else cellState.shadingColor = v;
          },
          body: cellState.body,
          load() {},
        }),
      };
      return fn({
        document: { body: { tables: { items: [tbl], load() {} } } },
        async sync() {
          if (pendingEmpty) {
            pendingEmpty = false;
            throw new Error("InvalidArgument: shadingColor cannot be empty");
          }
        },
      });
    },
  };
  const word = createWordAdapter({ Word });

  // Mixed-bold (null) is omitted from Undo instead of coerced to false
  const inv = await word.captureInverse({ verb: "word.set_table_cell", args: { table: 0, row: 0, col: 0, text: "New", bold: true } });
  assert.equal("bold" in inv.args, false);

  // Clearing shading ("") falls back cleanly to #FFFFFF when Mac Word rejects ""
  const res = await exec(word, "word.set_table_cell", { table: 0, row: 0, col: 0, text: "New", fill: "" });
  assert.equal(res.fill, "");
  assert.equal(cellState.shadingColor, "#FFFFFF");
});

test("Fix 10: insert_ooxml handles <?xml?>/<?mso-application?> packages, bare <w:r>, XML comments, orphan cleanup, plus arg/image/section fixes", async () => {
  // 1. Round-tripping Word's own get_ooxml() with <?xml?> + <?mso-application?> succeeds
  const wordPkg = '<?xml version="1.0" standalone="yes"?><?mso-application progid="Word.Document"?><pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage"/>';
  const parsedPkg = asOoxmlPackage(wordPkg);
  assert.equal(parsedPkg.wrapped, false);

  // 2. <?xml ...?><w:document> is not double-wrapped and has no inner <?xml?>
  const docWithPi = '<?xml version="1.0" encoding="UTF-8"?><w:document><w:body><w:p><w:r><w:t>Hi</w:t></w:r></w:p></w:body></w:document>';
  const wrappedDoc = asOoxmlPackage(docWithPi);
  assert.equal(wrappedDoc.wrapped, true);
  assert.equal(wrappedDoc.xml.includes("<?xml"), false);
  assert.equal((wrappedDoc.xml.match(/<w:document/g) ?? []).length, 1);

  // 3. Bare <w:r> and <w:hyperlink> are wrapped in <w:p> with Normal style (both asOoxmlPackage & ooxmlPackage)
  const bareRun = asOoxmlPackage("<w:r><w:t>Inline</w:t></w:r>");
  assert.match(bareRun.xml, /<w:body><w:p><w:pPr><w:pStyle w:val="Normal"\/><\/w:pPr><w:r><w:t>Inline<\/w:t><\/w:r><\/w:p><\/w:body>/);
  assert.match(ooxmlPackage("<w:r><w:t>Direct</w:t></w:r>"), /<w:body><w:p><w:r><w:t>Direct<\/w:t><\/w:r><\/w:p><\/w:body>/);
  assert.match(ooxmlPackage("<w:hyperlink><w:r><w:t>Link</w:t></w:r></w:hyperlink>"), /<w:body><w:p><w:hyperlink>/);
  assert.match(ooxmlPackage(null), /<w:body><\/w:body>/);

  // 4. explicitParagraphStyles ignores XML comments and CDATA
  const withComment = explicitParagraphStyles("<!-- <w:p>ignored</w:p> --><![CDATA[<w:p/>]]><w:p><w:r><w:t>Real</w:t></w:r></w:p>");
  assert.equal(withComment.paragraphs, 1);
  assert.ok(withComment.xml.startsWith("<!-- <w:p>ignored</w:p> --><![CDATA[<w:p/>]]>"));

  // 5. insert_ooxml deletes orphan blank anchor paragraph when insertOoxml fails at location: "end" (even if cleanup sync also rejects)
  const { word: wFailXml, state: sFailXml } = makeWord({
    onInsertOoxml() { throw new Error("corrupt OOXML"); },
    onSync(n) { if (n >= 4) throw new Error("cleanup sync failed"); },
  });
  const countBefore = sFailXml.paragraphs.length;
  await assert.rejects(() => exec(wFailXml, "word.insert_ooxml", { ooxml: "<w:p><w:r><w:t>Bad</w:t></w:r></w:p>" }), /corrupt OOXML/);
  assert.equal(sFailXml.paragraphs.length, countBefore, "orphan anchor paragraph cleaned up");

  // 6. add_table_column accepts lowercase "start", rejects bad position, omits 3rd arg when values undefined
  const { word: wCol, state: sCol } = makeWord();
  const rStart = await exec(wCol, "word.add_table_column", { table: 0, position: "start" });
  assert.equal(rStart.position, "Start");
  assert.equal(sCol.log.at(-1).vals, undefined);
  await assert.rejects(() => exec(wCol, "word.add_table_column", { table: 0, position: "middle" }), (e) => e.code === CODES.INVALID);

  // 7. insert_image unlocks lockAspectRatio when BOTH width and height are provided
  const { word: wImg, state: sImg } = makeWord();
  await exec(wImg, "word.insert_image", { base64: "AA==", width: 200, height: 100 });
  assert.equal(sImg.log.at(-1).pic.lockAspectRatio, false);

  // 8. read_section reports truncated: true when stopped at LIMITS.chars and false otherwise
  const { word: wSec } = makeWord({
    paragraphs: [
      { text: "Overview", style: "Heading 1" },
      { text: "a".repeat(7000), style: "Normal" },
      { text: "b".repeat(7000), style: "Normal" },
    ],
  });
  assert.equal((await exec(wSec, "word.read_section", { heading: "Overview" })).truncated, true);
  const { word: wSecSmall } = makeWord();
  assert.equal((await exec(wSecSmall, "word.read_section", { heading: "Heading One" })).truncated, false);
});
