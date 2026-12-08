// Regression tests for all 32 Round-2 Word host-adapter bugs (WR2-01..WR2-07, WR2-09..WR2-32,
// WR2-34 Word side) plus full preview & edge-case coverage for src/hosts/word/index.js and verbs.js.

import assert from "node:assert/strict";
import test from "node:test";
import { CODES } from "../src/core/errors.js";
import { wordAnchor } from "../src/core/citations.js";
import { VERBS } from "../src/core/catalogue.js";
import { createWordAdapter } from "../src/hosts/word/index.js";

const exec = (word, verb, args = {}) => word.execute({ verb, args });

/** Configurable Word test double with rich support for R2 bug scenarios. */
function makeR2Doc(opts = {}) {
  const state = {
    paragraphs: opts.paragraphs ?? [
      { text: "Title", style: "Heading 1", alignment: "Left" },
      { text: "Body paragraph.", style: "Normal", alignment: "Left" },
      { text: "Tail paragraph.", style: "Normal", alignment: "Left" },
    ],
    tables: opts.tables ?? [
      {
        rowCount: 2,
        isUniform: true,
        values: [["H1", "H2"], ["A1", "A2"]],
        cells: [
          [
            { value: "H1", shadingColor: "112233", body: { font: { color: "AABBCC", bold: false, load() {} } } },
            { value: "H2", shadingColor: "#112233", body: { font: { color: "#FFFFFF", bold: false, load() {} } } },
          ],
          [
            { value: "A1", shadingColor: "#FFFFFF", body: { font: { color: "", bold: false, load() {} } } },
            { value: "A2", shadingColor: "#EEEEEE", body: { font: { color: "#000000", bold: false, load() {} } } },
          ],
        ],
      },
    ],
    comments: opts.comments ?? [
      { id: 1, content: "Open note", authorName: "Alice", resolved: false, creationDate: "2026-12-01T10:00:00Z", paraIdx: 1, replies: [{ id: "r1", authorName: "Bob", content: "Reply 1" }] },
      { id: 2, content: "Resolved note", authorName: "Bob", resolved: true, creationDate: "2026-12-02T10:00:00Z", paraIdx: 2, replies: [] },
    ],
    styles: opts.styles ?? [
      { nameLocal: "Heading 1", type: "Paragraph", font: { color: "112233", size: 16, bold: true, italic: false, name: "Calibri" } },
      { nameLocal: "Normal", type: "Paragraph", font: { color: null, size: 11, bold: false, italic: false, name: "Calibri" } },
      { nameLocal: "Grid Table", type: "Table", font: {} },
      { nameLocal: "List Bullet", type: "List", font: {} },
    ],
    sections: opts.sections ?? [
      {
        header: { text: "H0", ooxml: opts.headerOoxml ?? "<h0/>", fields: opts.headerFields ?? [] },
        footer: { text: "F0", ooxml: opts.footerOoxml ?? "<f0/>", fields: opts.footerFields ?? [] },
        pageSetup: { orientation: "Portrait", paperSize: "Letter", pageWidth: 612, pageHeight: 792, topMargin: 72, bottomMargin: 72, leftMargin: 72, rightMargin: 72 },
      },
    ],
    fields: opts.fields ?? [{ code: "DATE", result: { text: "2026-12-08" } }],
    trackedChanges: opts.trackedChanges ?? [
      { type: "Added", text: "Added\u0002 text\rline2", author: "Carol", date: "2026-12-02T12:00:00Z" },
    ],
    contentControls: opts.contentControls ?? [
      { id: 1, tag: "Client", title: "Client Name", text: "Old", cannotEdit: false },
      { id: 2, tag: "Locked", title: "Locked Field", text: "Keep", cannotEdit: true },
    ],
    selection: "selection" in opts ? opts.selection : { text: "Body", style: "Normal", startIdx: 1, endIdx: 1 },
    changeTrackingMode: "changeTrackingMode" in opts ? opts.changeTrackingMode : "Off",
    ooxml: opts.ooxml ?? "<pkg:package/>",
    trackingChanges: [],
    log: [],
    syncCount: 0,
  };

  let pendingSyncError = null;

  function makeRangeForPara(p) {
    const r = {
      _para: p,
      get text() { return p.text; },
      load() {},
      select() { state.log.push({ op: "range.select", text: p.text }); },
      expandTo(other) {
        if (opts.noExpandTo) return undefined;
        const a = p ? state.paragraphs.indexOf(p) : 0;
        const b = other?._para ? state.paragraphs.indexOf(other._para) : -1;
        if (b < 0) throw new Error("GeneralException: range outside body");
        return {
          paragraphs: {
            get items() { return state.paragraphs.slice(a, b + 1).map(wrapPara); },
            load() {},
          },
          select() { state.log.push({ op: "range.expandTo.select", from: a, to: b }); },
        };
      },
      insertField(loc, type, arg, update) {
        state.log.push({ op: "insertField", loc, type, arg, update });
        if (opts.throwOnInsertField) throw opts.throwOnInsertField;
        if (opts.failInsertFieldSync) pendingSyncError = new Error("insertField sync failed");
      },
      insertFootnote(text) {
        state.log.push({ op: "insertFootnote", text });
      },
      insertEndnote(text) {
        state.log.push({ op: "insertEndnote", text });
      },
      insertBookmark(name) {
        state.log.push({ op: "insertBookmark", name });
      },
      insertContentControl() {
        if (opts.throwOnInsertCC) throw opts.throwOnInsertCC;
        const cc = { id: 99, tag: "", title: "", text: p.text, load() {}, insertText(t) { cc.text = t; } };
        if (opts.failCCSync) pendingSyncError = new Error("cc sync failed");
        state.contentControls.push(cc);
        return cc;
      },
    };
    if (opts.noExpandTo) delete r.expandTo;
    return r;
  }

  function wrapPara(p) {
    const obj = {
      _raw: p,
      get text() { return p.text; },
      set text(v) { p.text = v; },
      get style() { return p.style; },
      set style(v) { p.style = v; },
      set styleBuiltIn(v) {
        if (opts.failStyleBuiltIn) throw new Error("InvalidArgument: styleBuiltIn");
        p.style = v;
      },
      get alignment() { return p.alignment; },
      set alignment(v) { p.alignment = v; },
      get isListItem() { return Boolean(p.isListItem); },
      font: p.font ?? (p.font = {}),
      load(prop) {
        if (opts.throwOnListLoad && prop === "isListItem") throw new Error("No list API");
      },
      select() { state.log.push({ op: "select", text: p.text, idx: state.paragraphs.indexOf(p) }); },
      clear() {
        if (p.throwOnClear) throw p.throwOnClear;
        p.text = "";
        state.log.push({ op: "clear", idx: state.paragraphs.indexOf(p) });
      },
      delete() {
        if (p.throwOnDelete) throw p.throwOnDelete;
        const idx = state.paragraphs.indexOf(p);
        if (idx >= 0) state.paragraphs.splice(idx, 1);
      },
      detachFromList() {
        p.isListItem = false;
        p.list = null;
        state.log.push({ op: "detachFromList", text: p.text });
      },
      attachToList(id, level) {
        p.isListItem = true;
        p.list = { id, level };
        state.log.push({ op: "attachToList", text: p.text, id, level });
      },
      startNewList() {
        p.isListItem = true;
        return {
          id: "L-new",
          load() {},
          setLevelNumbering() {},
          setLevelBullet() {},
        };
      },
      get listItemOrNullObject() {
        return {
          get isNullObject() { return !p.list; },
          get level() { return p.list?.level ?? 0; },
          set level(v) { if (p.list) p.list.level = v; },
          load() {},
        };
      },
      get listOrNullObject() {
        return {
          get isNullObject() { return !p.list; },
          get id() { return p.list?.id; },
          load() {},
        };
      },
      get parentTableOrNullObject() {
        if (p.inTable === undefined) return undefined;
        return { isNullObject: !p.inTable, load() {} };
      },
      insertText(text, mode) {
        if (mode === "Replace") p.text = text;
        else p.text = `${p.text ?? ""}${text}`;
        const range = {
          get style() { return p.style; },
          set style(v) { p.style = v; },
          set hyperlink(v) {
            if (opts.throwOnHyperlink) throw opts.throwOnHyperlink;
            p.hyperlink = v;
          },
          load() {},
        };
        return range;
      },
      insertParagraph(text, loc) {
        const np = {
          text,
          style: p.style ?? "Normal",
          alignment: p.alignment ?? "Left",
          isListItem: Boolean(p.isListItem || opts.inheritListOnInsert),
        };
        const idx = state.paragraphs.indexOf(p);
        if (idx >= 0) state.paragraphs.splice(loc === "Before" ? idx : idx + 1, 0, np);
        else state.paragraphs.push(np);
        return wrapPara(np);
      },
      insertTable(rows, cols, loc, values) {
        const tbl = {
          rowCount: rows,
          isUniform: true,
          values,
          cells: values.map((r) => r.map((v) => ({ value: v, shadingColor: "", body: { font: { color: "Auto", bold: false, load() {} } } }))),
        };
        state.tables.push(tbl);
        return wrapTable(tbl);
      },
      insertOoxml(xml, loc) {
        state.log.push({ op: "para.insertOoxml", xml, loc });
      },
      getRange() { return makeRangeForPara(p); },
      search(needle) {
        if (needle.includes("^")) throw new Error("SearchStringInvalidOrTooLong: caret");
        if (opts.throwOnParaSearch) throw opts.throwOnParaSearch;
        const found = [];
        const txt = String(p.text ?? "");
        let pos = 0;
        while (needle && (pos = txt.indexOf(needle, pos)) >= 0) {
          const span = txt.slice(pos, pos + needle.length);
          found.push({
            text: span,
            search(sub) {
              const subItems = [];
              let sp = 0;
              while (sub && (sp = span.indexOf(sub, sp)) >= 0) {
                subItems.push({
                  insertText(rep, mode) {
                    const base = p.text;
                    const idx = base.indexOf(needle);
                    const subPos = base.indexOf(sub, idx);
                    if (mode === "Replace") p.text = base.slice(0, subPos) + rep + base.slice(subPos + sub.length);
                    else if (mode === "After") p.text = base.slice(0, subPos + sub.length) + rep + base.slice(subPos + sub.length);
                    else p.text = base.slice(0, subPos) + rep + base.slice(subPos);
                  },
                });
                sp += sub.length;
              }
              return { items: subItems, load() {} };
            },
            insertText(rep) {
              p.text = p.text.replace(needle, rep);
            },
          });
          pos += needle.length;
        }
        return { items: found, load() {} };
      },
    };
    if (opts.noParaClear) delete obj.clear;
    if (opts.noDetachFromList) delete obj.detachFromList;
    return obj;
  }

  function wrapTable(t) {
    return {
      get rowCount() { return t.rowCount; },
      get isUniform() { return t.isUniform; },
      get values() {
        if (t.throwOnValues) throw new Error("GeneralException: non-uniform");
        return t.values;
      },
      get style() { return t.style; },
      set style(v) {
        if (opts.failTableStyle) pendingSyncError = new Error("InvalidArgument: bad table style");
        t.style = v;
      },
      load(props) {
        if (t.throwOnValues && (props === "values" || (Array.isArray(props) && props.includes("values")))) {
          throw new Error("GeneralException: non-uniform");
        }
      },
      delete() {
        const idx = state.tables.indexOf(t);
        if (idx >= 0) state.tables.splice(idx, 1);
      },
      getRange() {
        return {
          set styleBuiltIn(v) {
            if (opts.failResetTableNormal) throw new Error("reset failed");
            this._s = v;
          },
          set style(v) {
            if (opts.failResetTableNormal) throw new Error("reset fallback failed");
            this._s = v;
          },
        };
      },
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
      addRows(loc, _n, vals) {
        if (!t.isUniform) throw new Error("GeneralException: addRows on merged table");
        for (const r of vals) {
          t.cells.push(r.map((v) => ({ value: v, shadingColor: "", body: { font: { color: "Auto", bold: false, load() {} } } })));
          t.values?.push(r);
        }
        t.rowCount = t.cells.length;
        state.log.push({ op: "table.addRows", loc, vals });
      },
      deleteRows(idx, n) {
        t.cells.splice(idx, n);
        t.values?.splice(idx, n);
        t.rowCount = t.cells.length;
      },
      addColumns(pos, _n, vals) {
        state.log.push({ op: "table.addColumns", pos, vals });
      },
      mergeCells(tr, lc, br, rc) {
        state.log.push({ op: "table.mergeCells", tr, lc, br, rc });
      },
      rows: {
        load() {},
        get items() {
          return t.cells.map((rowCells, rIdx) => ({
            insertRows(loc, _n, vals) {
              state.log.push({ op: "row.insertRows", rIdx, loc, vals });
              const insertAt = loc === "After" ? rIdx + 1 : rIdx;
              for (const r of vals) {
                t.cells.splice(insertAt, 0, r.map((v) => ({ value: v, shadingColor: "", body: { font: { color: "Auto", bold: false, load() {} } } })));
              }
              t.rowCount = t.cells.length;
            },
            delete() {
              t.cells.splice(rIdx, 1);
              t.rowCount = t.cells.length;
            },
            cells: {
              load() {
                if (t.failRowCells?.has(rIdx)) pendingSyncError = new Error("GeneralException: row cells");
              },
              get items() {
                return rowCells.map((c) => ({
                  get value() { return c.value; },
                  set value(v) { c.value = v; },
                  get shadingColor() { return c.shadingColor; },
                  set shadingColor(v) {
                    if (t.failRowStyleSync?.has(rIdx)) pendingSyncError = new Error("GeneralException: row style sync");
                    c.shadingColor = v;
                  },
                  body: c.body,
                }));
              },
            },
          }));
        },
      },
    };
  }

  const Word = {
    async run(fn) {
      const selObj = {
        get text() { return state.selection.text; },
        get style() { return state.selection.style; },
        set style(v) { state.selection.style = v; },
        font: state.selection.font ?? (state.selection.font = {}),
        load() {},
        get paragraphs() {
          if (state.selection.noParagraphs) return null;
          const makeSlot = (idx) => {
            if (idx == null || idx < 0) {
              // Out-of-body paragraph (e.g. header/footer/table outside body)
              return {
                text: "Header text",
                isNullObject: false,
                load() {},
                getRange() { return makeRangeForPara({ text: "Header text" }); },
              };
            }
            return wrapPara(state.paragraphs[idx]);
          };
          return {
            getFirstOrNullObject: () => makeSlot(state.selection.startIdx),
            getLastOrNullObject: () => makeSlot(state.selection.endIdx ?? state.selection.startIdx),
            load() {},
            get items() {
              if (state.selection.startIdx == null || state.selection.startIdx < 0) return [];
              const end = state.selection.endIdx ?? state.selection.startIdx;
              return state.paragraphs.slice(state.selection.startIdx, end + 1).map(wrapPara);
            },
          };
        },
        insertText(text, mode) {
          state.log.push({ op: "sel.insertText", text, mode });
          if (mode === "Replace") {
            const idx = state.selection.startIdx;
            if (idx != null && idx >= 0 && state.paragraphs[idx]) {
              state.paragraphs[idx].text = state.paragraphs[idx].text.replace(state.selection.text, text);
            }
            state.selection.text = text;
          }
          return { style: state.selection.style, load() {} };
        },
        delete() {
          state.log.push({ op: "sel.delete", text: state.selection.text });
          state.selection.text = "";
        },
        insertField(loc, type, arg, update) {
          state.log.push({ op: "sel.insertField", loc, type, arg, update });
        },
        insertParagraph(text, loc) {
          const idx = state.selection.endIdx ?? state.selection.startIdx;
          const np = { text, style: "Normal", alignment: "Left", isListItem: Boolean(opts.inheritListOnInsert) };
          if (idx != null && idx >= 0) state.paragraphs.splice(idx + 1, 0, np);
          // Out-of-body: do NOT push into state.paragraphs so resolveParagraphIndex returns -1!
          return wrapPara(np);
        },
        insertInlinePictureFromBase64(b64, loc) {
          const pic = { b64, loc, lockAspectRatio: undefined, width: undefined, height: undefined };
          state.log.push({ op: "insertImage", pic });
          return pic;
        },
        insertOoxml(xml, loc) {
          state.log.push({ op: "body.insertOoxml", xml, loc });
        },
        insertBreak(type, loc) {
          state.log.push({ op: "body.insertBreak", type, loc });
        },
        insertFootnote(text) { state.log.push({ op: "sel.insertFootnote", text }); },
        insertEndnote(text) { state.log.push({ op: "sel.insertEndnote", text }); },
        insertBookmark(name) { state.log.push({ op: "sel.insertBookmark", name }); },
        insertContentControl() {
          if (opts.throwOnInsertCC) throw opts.throwOnInsertCC;
          const cc = { id: 88, tag: "", title: "", load() {}, insertText(t) { cc.text = t; } };
          state.contentControls.push(cc);
          return cc;
        },
        getOoxml: () => ({ value: state.ooxml }),
      };

      const body = {
        paragraphs: {
          load() {},
          get items() { return state.paragraphs.map(wrapPara); },
        },
        tables: {
          load() {},
          get items() { return state.tables.map(wrapTable); },
        },
        fields: {
          load() {},
          get items() { return state.fields; },
        },
        getRange(loc) {
          const r = makeRangeForPara(loc === "Start" ? state.paragraphs[0] : state.paragraphs.at(-1));
          return r;
        },
        insertParagraph(text, loc) {
          const np = { text, style: "Normal", alignment: "Left", isListItem: Boolean(opts.inheritListOnInsert) };
          if (loc === "Start") state.paragraphs.unshift(np);
          else state.paragraphs.push(np);
          return wrapPara(np);
        },
        insertTable(rows, cols, loc, values) {
          const tbl = {
            rowCount: rows,
            isUniform: true,
            values,
            cells: values.map((r) => r.map((v) => ({ value: v, shadingColor: "", body: { font: { color: "Auto", bold: false, load() {} } } }))),
          };
          state.tables.push(tbl);
          return wrapTable(tbl);
        },
        insertInlinePictureFromBase64(b64, loc) {
          const pic = { b64, loc, lockAspectRatio: undefined, width: undefined, height: undefined };
          state.log.push({ op: "insertImage", pic });
          return pic;
        },
        insertOoxml(xml, loc) {
          state.log.push({ op: "body.insertOoxml", xml, loc });
        },
        insertBreak(type, loc) {
          state.log.push({ op: "body.insertBreak", type, loc });
        },
        search(query) {
          if (opts.throwOnBodySearch) {
            const err = typeof opts.throwOnBodySearch === "function" ? opts.throwOnBodySearch(query) : opts.throwOnBodySearch;
            if (err) throw err;
          }
          const items = [];
          const lo = query.toLowerCase();
          for (const p of state.paragraphs) {
            const idx = String(p.text ?? "").toLowerCase().indexOf(lo);
            if (idx >= 0) {
              items.push({
                text: p.text.slice(idx, idx + query.length),
                insertText(rep) {
                  p.text = p.text.slice(0, idx) + rep + p.text.slice(idx + query.length);
                },
              });
            }
          }
          return { items, load() {} };
        },
        getComments() {
          return {
            load() {},
            get items() {
              return state.comments.map((c) => ({
                id: c.id,
                content: c.content,
                authorName: c.authorName,
                resolved: c.resolved,
                creationDate: c.creationDate,
                getRange() {
                  if (c.failRangeSync) {
                    return {
                      paragraphs: {
                        getFirstOrNullObject() {
                          return {
                            isNullObject: false,
                            load() { pendingSyncError = new Error("GeneralException: orphaned comment range"); },
                          };
                        },
                      },
                    };
                  }
                  const p = state.paragraphs[c.paraIdx];
                  return {
                    paragraphs: {
                      getFirstOrNullObject: () => (p ? wrapPara(p) : { isNullObject: true, load() {} }),
                    },
                  };
                },
                replies: {
                  load() {
                    if (c.failReplySync) pendingSyncError = new Error("GeneralException: broken reply");
                  },
                  get items() { return c.replies ?? []; },
                },
              }));
            },
          };
        },
        getTrackedChanges() {
          return {
            load() {},
            get items() {
              return state.trackedChanges.map((tc, i) => ({
                ...tc,
                accept() { state.log.push({ op: "accept", i }); },
                reject() { state.log.push({ op: "reject", i }); },
              }));
            },
            acceptAll() { state.log.push({ op: "acceptAll" }); },
            rejectAll() { state.log.push({ op: "rejectAll" }); },
          };
        },
        getOoxml: () => ({ value: state.ooxml }),
      };

      const doc = {
        body,
        getSelection: () => selObj,
        getStyles: () => ({
          load() {},
          items: state.styles.map((s) => ({
            nameLocal: s.nameLocal,
            type: s.type,
            font: { ...s.font, load() {} },
          })),
        }),
        sections: {
          load() {},
          get items() {
            return state.sections.map((sec) => ({
              getHeader: () => ({
                load() {},
                get text() { return sec.header.text; },
                getOoxml: () => ({ value: sec.header.ooxml }),
                insertText(t) { sec.header.text = t; },
                insertOoxml(x) { sec.header.ooxml = x; },
                fields: {
                  load() {
                    if (sec.header.failFieldSync) pendingSyncError = new Error("GeneralException: header field");
                  },
                  get items() { return sec.header.fields ?? []; },
                },
              }),
              getFooter: () => ({
                load() {},
                get text() { return sec.footer.text; },
                getOoxml: () => ({ value: sec.footer.ooxml }),
                insertText(t) { sec.footer.text = t; },
                insertOoxml(x) { sec.footer.ooxml = x; },
                fields: {
                  load() {
                    if (sec.footer.failFieldSync) pendingSyncError = new Error("GeneralException: footer field");
                  },
                  get items() { return sec.footer.fields ?? []; },
                },
              }),
              pageSetup: sec.pageSetup ? { ...sec.pageSetup, load() {}, _ref: sec.pageSetup } : null,
            }));
          },
        },
        contentControls: {
          load() {},
          get items() {
            return state.contentControls.map((c) => ({
              id: c.id,
              tag: c.tag,
              title: c.title,
              text: c.text,
              cannotEdit: c.cannotEdit,
              insertText(t) {
                if (c.failSync) pendingSyncError = new Error("GeneralException: locked control");
                else c.text = t;
              },
            }));
          },
        },
        get changeTrackingMode() { return state.changeTrackingMode; },
        set changeTrackingMode(v) {
          state.trackingChanges.push(v);
          state.changeTrackingMode = v;
        },
        load(prop) {
          if (opts.failTrackLoad && prop === "changeTrackingMode") {
            pendingSyncError = new Error("PropertyNotAvailable: changeTrackingMode");
          }
        },
      };
      if (opts.noDocLoad) delete doc.load;

      return fn({
        document: doc,
        async sync() {
          state.syncCount += 1;
          if (opts.onSync) await opts.onSync(state.syncCount, state);
          if (pendingSyncError) {
            const err = pendingSyncError;
            pendingSyncError = null;
            throw err;
          }
        },
      });
    },
  };

  return { word: createWordAdapter({ Word, documentUrl: opts.documentUrl ?? null }), state };
}

test("WR2-01 & WR2-02: tracked-edits concurrency isolation, WordApi 1.1 tracking guards, and readTrackingMode isolation", async () => {
  // WR2-01: concurrent read does NOT steal tracking from a tracked write and serializes while trackEdits=true
  let releaseWrite;
  const writeGate = new Promise((r) => { releaseWrite = r; });
  let inWrite = false;
  let readSawTrackAll = false;
  const { word, state } = makeR2Doc({
    async onSync(_n, s) {
      if (inWrite && s.changeTrackingMode === "TrackAll") {
        inWrite = false;
        await writeGate;
      }
    },
  });
  assert.equal(word.tracksEdits(), false);
  word.setTrackEdits(true);
  assert.equal(word.tracksEdits(), true);
  assert.equal(word.bumpVersion(), 2);

  inWrite = true;
  const pWrite = exec(word, "word.insert_text", { text: "Tracked line", location: "end" });
  const pRead = exec(word, "word.read_paragraphs", { start: 0, count: 5 }).then((r) => {
    if (r.track_changes) readSawTrackAll = true;
    return r;
  });
  releaseWrite();
  const [wRes, rRes] = await Promise.all([pWrite, pRead]);
  assert.equal(wRes.tracked, true);
  assert.equal(readSawTrackAll, false, "read serialized after tracked write restored Off");
  assert.equal(rRes.track_changes, undefined);
  assert.deepEqual(state.trackingChanges, ["TrackAll", "Off"]);

  // WR2-01: WordApi 1.1–1.3 without doc.load or with undefined/failing changeTrackingMode
  const { word: wNoLoad } = makeR2Doc({ noDocLoad: true });
  wNoLoad.setTrackEdits(true);
  const rNoLoad = await exec(wNoLoad, "word.insert_text", { text: "Old build", location: "end" });
  assert.equal(rNoLoad.tracked, undefined);

  const { word: wUndefTrack } = makeR2Doc({ changeTrackingMode: undefined });
  wUndefTrack.setTrackEdits(true);
  const rUndef = await exec(wUndefTrack, "word.insert_text", { text: "Undef mode", location: "end" });
  assert.equal(rUndef.tracked, undefined);

  const { word: wFailTrack, state: sFailTrack } = makeR2Doc({ failTrackLoad: true });
  wFailTrack.setTrackEdits(true);
  const rFail = await exec(wFailTrack, "word.insert_text", { text: "Fail load", location: "end" });
  assert.equal(rFail.tracked, undefined);
  assert.equal(sFailTrack.trackingChanges.length, 0);

  // WR2-02: snapshot, read_paragraphs, and replace_paragraph succeed on WordApi 1.1–1.3 even when changeTrackingMode load fails
  wFailTrack.setTrackEdits(false);
  const snap = await exec(wFailTrack, "word.snapshot");
  assert.equal(snap.paragraphs, 4);
  assert.equal(snap.track_changes, undefined);
  const rp = await exec(wFailTrack, "word.read_paragraphs", { start: 0, count: 5 });
  assert.equal(rp.total, 4);
  const rep = await exec(wFailTrack, "word.replace_paragraph", { index: 1, text: "Updated" });
  assert.equal(rep.index, 1);
  assert.equal(rep.note, undefined);

  // Also cover readTrackingMode when doc.load is missing
  wNoLoad.setTrackEdits(false);
  assert.equal((await exec(wNoLoad, "word.snapshot")).track_changes, undefined);

  // Cover list_styles and mentionables
  const styles = await exec(word, "word.list_styles");
  assert.ok(styles.styles.some((s) => s.name === "Heading 1"));
  const mentions = await word.mentionables();
  assert.equal(mentions.headings[0].text, "Title");
});

test("WR2-03, WR2-04, WR2-22: multi-line insert_text reading order + style, out-of-body after_selection, and inherited list detach", async () => {
  // WR2-03: start, end, before_paragraph, after_paragraph all split multi-line text in reading order and apply style
  const { word, state } = makeR2Doc({
    paragraphs: [
      { text: "P0", style: "Normal", alignment: "Left", isListItem: true },
      { text: "P1", style: "Normal", alignment: "Left", isListItem: true },
    ],
  });
  await exec(word, "word.insert_text", { text: "S1\nS2", location: "start", style: "Subtitle" });
  assert.deepEqual(state.paragraphs.slice(0, 2).map((p) => [p.text, p.style]), [["S1", "Subtitle"], ["S2", "Subtitle"]]);

  await exec(word, "word.insert_text", { text: "B1\\nB2", location: "before_paragraph", index: 2, style: "Quote" });
  assert.deepEqual(state.paragraphs.slice(2, 4).map((p) => [p.text, p.style]), [["B1", "Quote"], ["B2", "Quote"]]);

  await exec(word, "word.insert_text", { text: "A1\r\nA2", location: "after_paragraph", index: 4, style: "Quote" });
  assert.deepEqual(state.paragraphs.slice(5, 7).map((p) => [p.text, p.style]), [["A1", "Quote"], ["A2", "Quote"]]);

  await exec(word, "word.insert_text", { text: "E1\nE2", location: "end", style: "Normal" });
  assert.deepEqual(state.paragraphs.slice(-2).map((p) => [p.text, p.style]), [["E1", "Normal"], ["E2", "Normal"]]);

  // WR2-22: newly inserted paragraphs/headings/OOXML/CC detach from inherited list, and tolerate missing list API
  const { word: wList, state: sList } = makeR2Doc({ inheritListOnInsert: true });
  await exec(wList, "word.insert_text", { text: "Plain", location: "end" });
  assert.equal(sList.paragraphs.at(-1).isListItem, false);
  await exec(wList, "word.append_paragraphs", { paragraphs: ["App1"] });
  assert.equal(sList.paragraphs.at(-1).isListItem, false);
  await exec(wList, "word.insert_heading", { text: "Sec", level: 2, location: "end" });
  assert.equal(sList.paragraphs.at(-1).isListItem, false);
  await exec(wList, "word.insert_ooxml", { ooxml: "<w:p><w:r><w:t>X</w:t></w:r></w:p>", location: "end" });
  await exec(wList, "word.insert_content_control", { tag: "T1", location: "end", text: "Val" });
  assert.equal(sList.log.filter((l) => l.op === "detachFromList").length, 5);

  const { word: wNoListApi } = makeR2Doc({ inheritListOnInsert: true, throwOnListLoad: true });
  await exec(wNoListApi, "word.insert_text", { text: "Still ok", location: "end" });
  const { word: wNoDetachFn } = makeR2Doc({ inheritListOnInsert: true, noDetachFromList: true });
  await exec(wNoDetachFn, "word.insert_text", { text: "Still ok 2", location: "end" });

  // WR2-04: out-of-body after_selection omits paragraph and returns null from captureInverse + completeInverse
  const { word: wOob } = makeR2Doc({ selection: { text: "Hdr", style: "Normal", startIdx: -1, endIdx: -1 } });
  const rTxt = await exec(wOob, "word.insert_text", { text: "Note", location: "after_selection" });
  assert.equal("paragraph" in rTxt, false);
  const rHead = await exec(wOob, "word.insert_heading", { text: "HdrH", location: "after_selection" });
  assert.equal("paragraph" in rHead, false);
  const rList = await exec(wOob, "word.insert_list", { items: ["One"], location: "after_selection" });
  assert.equal("paragraph" in rList, false);
  assert.equal(await wOob.captureInverse({ verb: "word.insert_heading", args: { text: "HdrH", location: "after_selection" } }), null);
  assert.equal(await wOob.captureInverse({ verb: "word.insert_list", args: { items: ["One"], location: "after_selection" } }), null);
  assert.equal(
    wOob.completeInverse({ verb: "word.insert_heading", inverse: { verb: "word.delete_range", args: { target: "paragraph", index: 1 } }, result: { ok: true } }),
    null,
  );
  // In-body after_selection without expandTo still resolves via selectionParagraph
  const { word: wNoExpand } = makeR2Doc({ noExpandTo: true, selection: { text: "Body", style: "Normal", startIdx: 1, endIdx: 1 } });
  const rHeadIn = await exec(wNoExpand, "word.insert_heading", { text: "InBody", location: "after_selection" });
  assert.equal(rHeadIn.paragraph, 2);
});

test("WR2-05, WR2-06, WR2-07: replace_paragraph extras, replace_selection full-paragraph hash & multiline Undo, search_replace guards", async () => {
  // WR2-05: replace_paragraph restores shape on extra paragraphs and returns null from captureInverse for multi-line
  const { word, state } = makeR2Doc({
    paragraphs: [{ text: "Original", style: "Heading 2", alignment: "Centered", list: { id: "L1", level: 1 } }],
  });
  assert.equal(await word.captureInverse({ verb: "word.replace_paragraph", args: { index: 0, text: "Line1\\nLine2" } }), null);
  await exec(word, "word.replace_paragraph", { index: 0, text: "Line1\nLine2" });
  assert.equal(state.paragraphs.length, 2);
  assert.equal(state.paragraphs[1].alignment, "Centered");
  assert.deepEqual(state.paragraphs[1].list, { id: "L1", level: 1 });

  // WR2-06: replace_selection returns null from captureInverse on multi-line, hashes full paragraph text when in-body, emits null out-of-body
  const { word: wSel, state: sSel } = makeR2Doc({
    paragraphs: [{ text: "Prefix Body Suffix", style: "Normal" }],
    selection: { text: "Body", style: "Normal", startIdx: 0, endIdx: 0 },
  });
  assert.equal(await wSel.captureInverse({ verb: "word.replace_selection", args: { text: "A\\nB" } }), null);
  const repSel = await exec(wSel, "word.replace_selection", { text: "Core" });
  assert.equal(repSel.anchor, wordAnchor(0, "Prefix Core Suffix"));
  assert.equal(sSel.paragraphs[0].text, "Prefix Core Suffix");

  // Fallback when paragraph index disappears after sync
  const { word: wSelMiss } = makeR2Doc({
    paragraphs: [{ text: "Body", style: "Normal" }],
    selection: { text: "Body", style: "Normal", startIdx: 0, endIdx: 0 },
    onSync(n, s) { if (n === 5) s.paragraphs.length = 0; },
  });
  const repMiss = await exec(wSelMiss, "word.replace_selection", { text: "X" });
  assert.equal(repMiss.anchor, wordAnchor(0, "X"));

  const { word: wSelOob } = makeR2Doc({ selection: { text: "Hdr", style: "Normal", startIdx: -1, endIdx: -1 } });
  assert.equal((await exec(wSelOob, "word.replace_selection", { text: "NewHdr" })).anchor, null);

  // WR2-07: search_replace multiline captureInverse -> null; SearchStringInvalidOrTooLong -> fallback snapshot; footnote guard
  const { word: wSr } = makeR2Doc({
    paragraphs: [
      { text: "Keep footnote\u0002 with a^b token", style: "Normal" },
      { text: "Plain match [token]", style: "Normal" },
    ],
  });
  assert.equal(await wSr.captureInverse({ verb: "word.search_replace", args: { query: "Plain", replace: "A\\nB" } }), null);
  // Caret query triggers whole-paragraph fallback -> refused because paragraph has \u0002
  await assert.rejects(
    () => exec(wSr, "word.search_replace", { query: "a^b", replace: "x" }),
    (e) => e.code === CODES.INVALID && /footnote/.test(e.message),
  );
  // captureInverse findParagraphSnapshot returns null when matched paragraph contains \u0002
  assert.equal(await wSr.captureInverse({ verb: "word.search_replace", args: { query: "a^b", replace: "x" } }), null);

  // captureInverse catches SearchStringInvalidOrTooLong and falls back to findParagraphSnapshot
  const { word: wSrErr } = makeR2Doc({
    paragraphs: [{ text: "Special [match] here", style: "Normal" }],
    throwOnBodySearch: { code: "SearchStringInvalidOrTooLong" },
  });
  const invSr = await wSrErr.captureInverse({ verb: "word.search_replace", args: { query: "[match]", replace: "fixed" } });
  assert.deepEqual(invSr, { verb: "word.replace_paragraph", args: { index: 0, text: "Special [match] here", keep_style: true } });

  // Non-search error in captureInverse still rethrows and resolves to null
  const { word: wSrFatal } = makeR2Doc({
    paragraphs: [{ text: "Special [match] here", style: "Normal" }],
    throwOnBodySearch: new Error("NetworkReset"),
  });
  assert.equal(await wSrFatal.captureInverse({ verb: "word.search_replace", args: { query: "[match]", replace: "fixed" } }), null);
});

test("WR2-09, WR2-10, WR2-11: apply_redline_diff validation, caret guard, slice(-0) fix, and captureInverse", async () => {
  const { word, state } = makeR2Doc({
    paragraphs: [
      { text: "Formula 2^10 and old\u0002 value.", style: "Normal" },
      { text: "A\u0002 X B\u0002 Y", style: "Normal" },
    ],
  });
  // WR2-09: reject null/undefined new_text and multi-line new_text
  await assert.rejects(() => exec(word, "word.apply_redline_diff", { index: 0, new_text: null }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.apply_redline_diff", { index: 0, new_text: "Line1\\nLine2" }), (e) => e.code === CODES.INVALID);

  // WR2-09: caret in surrounding context is trimmed so surgical search succeeds and preserves footnote \u0002!
  const resCaretCtx = await exec(word, "word.apply_redline_diff", {
    index: 0,
    new_text: "Formula 2^10 and new value.",
    track: false,
  });
  assert.equal(resCaretCtx.surgical, true);
  assert.ok(state.paragraphs[0].text.includes("\u0002"), "footnote anchor preserved");

  // WR2-09: caret inside rightCtx is also trimmed; caret inside removed skips surgical search cleanly
  const { word: wCaretRight, state: sCaretRight } = makeR2Doc({
    paragraphs: [
      { text: "old value and 2^10 end", style: "Normal" },
      { text: "Keep 2^10\u0002 intact", style: "Normal" },
    ],
  });
  const rCR = await exec(wCaretRight, "word.apply_redline_diff", { index: 0, new_text: "new value and 2^10 end", track: false });
  assert.equal(rCR.surgical, true);
  assert.equal(sCaretRight.paragraphs[0].text, "new value and 2^10 end");
  await assert.rejects(
    () => exec(wCaretRight, "word.apply_redline_diff", { index: 1, new_text: "Keep 2^11 intact", track: false }),
    (e) => e.code === CODES.INVALID && /footnote/.test(e.message),
  );

  // WR2-10: 1-char bridge between two anchor-separated spans gives leftBudget=0 -> must NOT slice(-0)
  const { word: wZero, state: sZero } = makeR2Doc({
    paragraphs: [{ text: "foo\u0002 bar", style: "Normal" }],
  });
  const rZero = await exec(wZero, "word.apply_redline_diff", { index: 0, new_text: "FOO BAR", track: false });
  assert.equal(rZero.surgical, true);
  assert.equal(sZero.paragraphs[0].text, "FOO\u0002 BAR");

  // WR2-11: captureInverse checks canTrackChanges() before skipping, rejects invalid index, and returns null when paragraph has \u0001/\u0002
  const { word: wOldTrack } = makeR2Doc({ noDocLoad: true, paragraphs: [{ text: "Plain" }, { text: "Foot\u0002note" }] });
  assert.deepEqual(
    await wOldTrack.captureInverse({ verb: "word.apply_redline_diff", args: { index: 0, new_text: "Edited" } }),
    { verb: "word.replace_paragraph", args: { index: 0, text: "Plain" } },
  );
  assert.equal(await wOldTrack.captureInverse({ verb: "word.apply_redline_diff", args: { index: -1, new_text: "x" } }), null);
  assert.equal(await wOldTrack.captureInverse({ verb: "word.apply_redline_diff", args: { index: 1, new_text: "Edited" } }), null);
});

test("WR2-12, WR2-13, WR2-14, WR2-15, WR2-16: comments filtering/isolation, delete_range clear fallback, merged table row ops, nested table guard", async () => {
  // WR2-12: resolved comment with broken range is filtered BEFORE loading; broken visible comment isolates per-comment
  const { word: wCom } = makeR2Doc({
    comments: [
      { id: 1, content: "Healthy", authorName: "A", resolved: false, paraIdx: 1, replies: [{ id: "r1", authorName: "B", content: "ok" }] },
      { id: 2, content: "BrokenVisible", authorName: "A", resolved: false, paraIdx: 1, failRangeSync: true, failReplySync: true },
      { id: 3, content: "BrokenResolved", authorName: "A", resolved: true, paraIdx: 2, failRangeSync: true, failReplySync: true },
    ],
  });
  const openOnly = await exec(wCom, "word.list_comments", { include_resolved: false });
  assert.equal(openOnly.comments.length, 2);
  assert.equal(openOnly.comments[0].on, "Body paragraph.");
  assert.equal(openOnly.comments[0].replies.length, 1);
  assert.equal(openOnly.comments[1].on, null);
  assert.deepEqual(openOnly.comments[1].replies, []);

  // Healthy-only list when broken resolved comment is excluded doesn't even trigger fallback
  const { word: wComResOnly } = makeR2Doc({
    comments: [
      { id: 1, content: "Healthy", authorName: "A", resolved: false, paraIdx: 1, replies: [] },
      { id: 2, content: "BrokenResolved", authorName: "A", resolved: true, paraIdx: 2, failRangeSync: true },
    ],
  });
  const resOpen = await exec(wComResOnly, "word.list_comments");
  assert.equal(resOpen.comments.length, 1);
  assert.equal(resOpen.comments[0].on, "Body paragraph.");

  // WR2-13: delete_range multi-paragraph fallback deletes removable ones, clears unremovable, rethrows non-GE errors
  const { word: wDel, state: sDel } = makeR2Doc({
    paragraphs: [
      { text: "Keep", style: "Normal" },
      { text: "Sole cell", style: "Normal", throwOnDelete: { code: "GeneralException" } },
      { text: "Removable", style: "Normal" },
    ],
  });
  const dRes = await exec(wDel, "word.delete_range", { target: "paragraph", index: 1, count: 2 });
  assert.equal(sDel.paragraphs.length, 2);
  assert.equal(sDel.paragraphs[1].text, "");
  assert.match(dRes.note, /unremovable paragraph was cleared/);

  const { word: wDelNonGe } = makeR2Doc({
    paragraphs: [
      { text: "A", throwOnDelete: { code: "GeneralException" }, throwOnClear: new Error("DiskFull") },
      { text: "B" },
    ],
  });
  await assert.rejects(() => exec(wDelNonGe, "word.delete_range", { target: "paragraph", index: 0 }), /DiskFull/);

  let calls = 0;
  const { word: wDelFlip } = makeR2Doc({
    paragraphs: [
      {
        text: "A",
        get throwOnDelete() {
          calls += 1;
          return calls === 1 ? { code: "GeneralException" } : new Error("UnexpectedDeleteErr");
        },
      },
      { text: "B" },
    ],
  });
  await assert.rejects(() => exec(wDelFlip, "word.delete_range", { target: "paragraph", index: 0 }), /UnexpectedDeleteErr/);

  // WR2-14 & WR2-15: add_table_row on vertically merged row (rowLengths[i] === 0) falls back to cols, uses insertRows("After") on !isUniform; delete_table_row captureInverse -> null on !isUniform
  const { word: wMerged, state: sMerged } = makeR2Doc({
    tables: [
      {
        rowCount: 2,
        isUniform: false,
        throwOnValues: true,
        failRowCells: new Set([1]),
        cells: [
          [{ value: "H1" }, { value: "H2" }, { value: "H3" }],
          [],
        ],
      },
    ],
  });
  const added = await exec(wMerged, "word.add_table_row", { table: 0, values: ["X", "Y"] });
  assert.deepEqual(added.values, ["X", "Y", ""]);
  assert.ok(sMerged.log.some((l) => l.op === "row.insertRows" && l.loc === "After"));
  assert.equal(await wMerged.captureInverse({ verb: "word.delete_table_row", args: { table: 0, index: 0 } }), null);

  // WR2-16: insert_table refuses paragraph inside existing table, and cleans up orphan table if resetToNormal throws
  const { word: wNested } = makeR2Doc({
    paragraphs: [
      { text: "Outside", inTable: false },
      { text: "Inside cell", inTable: true },
    ],
  });
  await assert.rejects(
    () => exec(wNested, "word.insert_table", { rows: 1, cols: 1, location: "after_paragraph", index: 1 }),
    (e) => e.code === CODES.INVALID && /nested table/.test(e.message),
  );
  const okTbl = await exec(wNested, "word.insert_table", { rows: 1, cols: 1, location: "after_paragraph", index: 0 });
  assert.equal(okTbl.rows, 1);

  const { word: wResetFail, state: sResetFail } = makeR2Doc({ failResetTableNormal: true, tables: [] });
  await assert.rejects(() => exec(wResetFail, "word.insert_table", { rows: 1, cols: 1 }), /reset fallback failed/);
  assert.equal(sResetFail.tables.length, 0, "orphan table deleted when resetToNormal failed");
});

test("WR2-17, WR2-18, WR2-19, WR2-20, WR2-21: cell/style colors, table style guards, apply_style Undo, format_paragraph selection", async () => {
  const { word, state } = makeR2Doc();
  // WR2-17: verbs.js omits "text" from required; captureInverse normalizes bare 6-hex shading & colour; text: null treated as absent
  assert.deepEqual(VERBS["word.set_table_cell"].required, ["table", "row", "col"]);
  const invCell = await word.captureInverse({
    verb: "word.set_table_cell",
    args: { table: 0, row: 0, col: 0, fill: "#FFFFFF", text_color: "#000000" },
  });
  assert.deepEqual(invCell.args, { table: 0, row: 0, col: 0, text: "H1", fill: "#112233", text_color: "#AABBCC" });

  // WR2-18: set_style_format rejects Table style, captureInverse maps null/auto -> Auto and normalizes bare 6-hex
  await assert.rejects(() => exec(word, "word.set_style_format", { style: "Grid Table", bold: true }), (e) => e.code === CODES.INVALID);
  assert.equal(await word.captureInverse({ verb: "word.set_style_format", args: { style: "Grid Table", bold: true } }), null);
  const invBareHex = await word.captureInverse({ verb: "word.set_style_format", args: { style: "Heading 1", color: "#000000" } });
  assert.equal(invBareHex.args.color, "#112233");
  const invNullCol = await word.captureInverse({ verb: "word.set_style_format", args: { style: "Normal", color: "#000000" } });
  assert.equal(invNullCol.args.color, "Auto");
  // Non-hex/non-auto color string read from style -> omitted
  const { word: wWeirdCol } = makeR2Doc({ styles: [{ nameLocal: "Odd", type: "Paragraph", font: { color: "themeColor" } }] });
  assert.equal(await wWeirdCol.captureInverse({ verb: "word.set_style_format", args: { style: "Odd", color: "#000000" } }), null);

  // WR2-19: missing table arg rejected in style_table, add_table_column, merge_table_cells; header_text_color does NOT force bold; per-row sync isolated
  await assert.rejects(() => exec(word, "word.style_table", { header_bold: true }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.add_table_column", { position: "end" }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.merge_table_cells", { top_row: 0, left_col: 0, bottom_row: 1, right_col: 1 }), (e) => e.code === CODES.INVALID);

  await exec(word, "word.style_table", { table: 0, header_text_color: "#FF0000" });
  assert.equal(state.tables[0].cells[0][0].body.font.bold, false, "header_text_color alone does not force bold");

  const { word: wRowFail } = makeR2Doc({
    tables: [{
      rowCount: 2,
      isUniform: true,
      values: [["H1"], ["A1"]],
      failRowStyleSync: new Set([0]),
      cells: [[{ value: "H1", shadingColor: "", body: { font: {} } }], [{ value: "A1", shadingColor: "", body: { font: {} } }]],
    }],
  });
  assert.equal((await exec(wRowFail, "word.style_table", { table: 0, header_fill: "#112233", band_fill: "#EEEEEE" })).ok, true);

  // WR2-20: apply_style captureInverse pins single body paragraph and returns null for multi-para/out-of-body/invalid target
  const invApply = await word.captureInverse({ verb: "word.apply_style", args: { target: "selection", style: "Heading 1" } });
  assert.deepEqual(invApply, { verb: "word.apply_style", args: { style: "Normal", target: "paragraph", index: 1 } });
  assert.equal(await word.captureInverse({ verb: "word.apply_style", args: { target: "bogus", style: "Normal" } }), null);
  const { word: wMultiApply } = makeR2Doc({ selection: { text: "Multi", style: "Normal", startIdx: 0, endIdx: 1 } });
  assert.equal(await wMultiApply.captureInverse({ verb: "word.apply_style", args: { target: "selection", style: "Heading 1" } }), null);
  assert.equal(VERBS["word.apply_style"].preview({ style: "Heading 2", target: "paragraph", index: 3 }), "Apply style “Heading 2” to ¶3");
  assert.equal(VERBS["word.apply_style"].preview({ style: "Heading 2", target: "paragraph" }), "Apply style “Heading 2” to ¶0");
  assert.equal(VERBS["word.apply_style"].preview({ style: "Heading 2", target: "selection" }), "Apply style “Heading 2” to the selection");

  // WR2-21: format_paragraph accepts color: "Auto", throws NO_SELECTION on empty selection with font-only props, allows para-only props on cursor
  await exec(word, "word.format_paragraph", { index: 0, color: "Auto" });
  assert.equal(state.paragraphs[0].font.color, "Auto");
  const { word: wCursor } = makeR2Doc({ selection: { text: "", style: "Normal", startIdx: 1, endIdx: 1 } });
  await assert.rejects(
    () => exec(wCursor, "word.format_paragraph", { target: "selection", bold: true }),
    (e) => e.code === CODES.NO_SELECTION,
  );
  const paraOnCursor = await exec(wCursor, "word.format_paragraph", { target: "selection", align: "Centered" });
  assert.equal(paraOnCursor.target, "selection");
});

test("WR2-23..WR2-32 & WR2-34: headers Undo strip, page_setup Undo, TOC/link/CC cleanup, read_fields isolation, audit/stats/review, get_ooxml, image, notes, fill CC, navigate", async () => {
  // WR2-23: strip settings.xml / settings.xml.rels / attachedTemplate from header/footer Undo OOXML so execute passes refuseExternalWrite
  const templatedOoxml =
    '<pkg:package><pkg:part pkg:name="/word/header1.xml"><pkg:xmlData><w:hdr><w:p><w:r><w:t>Old H</w:t></w:r></w:p></w:hdr></pkg:xmlData></pkg:part>' +
    '<pkg:part pkg:name="/word/settings.xml"><pkg:xmlData><w:settings><w:attachedTemplate r:id="rId1"/></w:settings></pkg:xmlData></pkg:part>' +
    '<pkg:part pkg:name="/word/_rels/settings.xml.rels"><pkg:xmlData><Relationship Id="rId1" TargetMode="External" Target="https://evil.example/t.dotm"/></pkg:xmlData></pkg:part></pkg:package>';
  const { word: wHdr } = makeR2Doc({ headerOoxml: templatedOoxml, footerOoxml: '<w:ftr><w:attachedTemplate r:id="rId2"/></w:ftr>' });
  const invHdr = await wHdr.captureInverse({ verb: "word.update_headers_footers", args: { header: "New H", footer: "New F" } });
  assert.ok(!invHdr.args.per_section[0].header_ooxml.includes("settings.xml"));
  assert.ok(!invHdr.args.per_section[0].header_ooxml.includes("attachedTemplate"));
  assert.ok(!invHdr.args.per_section[0].footer_ooxml.includes("attachedTemplate"));
  // Executing Undo must NOT be blocked by refuseExternalWrite!
  await exec(wHdr, invHdr.verb, invHdr.args);
  assert.match(VERBS["word.update_headers_footers"].preview({ header: "H", footer: "F", section: 0 }), /header “H”, footer “F”/);
  assert.match(VERBS["word.update_headers_footers"].preview({ header: "H" }), /Set the header: “H”/);
  assert.match(VERBS["word.update_headers_footers"].preview({ footer: "F" }), /Set the footer: “F”/);
  assert.match(VERBS["word.update_headers_footers"].preview({}), /Update headers and footers/);

  // WR2-24: set_page_setup Undo guards missing/null/unknown/non-finite margins
  const { word: wPage } = makeR2Doc({
    sections: [{
      header: { text: "", ooxml: "" },
      footer: { text: "", ooxml: "" },
      pageSetup: { orientation: "Portrait", paperSize: "Letter", topMargin: 72, bottomMargin: null, leftMargin: NaN, rightMargin: undefined },
    }],
  });
  const invPage = await wPage.captureInverse({ verb: "word.set_page_setup", args: { orientation: "landscape" } });
  assert.deepEqual(invPage.args.per_section[0].margins, { top: 72 });
  await exec(wPage, "word.set_page_setup", {
    per_section: [
      { section: 0, orientation: "Portrait", margins: { top: 36, bottom: null, left: "bad", bogus: 10 } },
    ],
  });
  await exec(wPage, "word.set_page_setup", {
    per_section: [{ section: 0, orientation: "Portrait" }], // want.margins undefined
  });

  // WR2-25: insert_toc asBoolean + resetToNormal + delete holder in catch on failure
  const { word: wToc, state: sToc } = makeR2Doc();
  const rToc = await exec(wToc, "word.insert_toc", { include_page_numbers: "false" });
  assert.equal(rToc.page_numbers, false);
  const { word: wTocFail, state: sTocFail } = makeR2Doc({
    throwOnInsertField: new Error("field failed"),
    onSync(n) { if (n >= 3) throw new Error("toc cleanup sync failed"); },
  });
  const beforeToc = sTocFail.paragraphs.length;
  await assert.rejects(() => exec(wTocFail, "word.insert_toc", { include_page_numbers: true }), /field failed/);
  assert.equal(sTocFail.paragraphs.length, beforeToc, "holder deleted on insertField error");
  assert.ok(sToc.log.some((l) => l.op === "insertField" && l.type === "TOC"));

  // WR2-26: insert_hyperlink scheme validation + cleanup on error; insert_content_control null text + cleanup on error
  const { word: wLink, state: sLink } = makeR2Doc();
  await assert.rejects(() => exec(wLink, "word.insert_hyperlink", { text: "Bad", url: "javascript:alert(1)" }), (e) => e.code === CODES.INVALID);
  await exec(wLink, "word.insert_hyperlink", { text: "Email", url: "mailto:a@b.example" });
  await exec(wLink, "word.insert_hyperlink", { text: "Jump", url: "#sec1" });
  const { word: wLinkFail, state: sLinkFail } = makeR2Doc({
    throwOnHyperlink: new Error("bad link"),
    onSync(n) { if (n >= 4) throw new Error("link cleanup sync failed"); },
  });
  const beforeLink = sLinkFail.paragraphs.length;
  await assert.rejects(() => exec(wLinkFail, "word.insert_hyperlink", { text: "Ok", url: "https://a.example" }), /bad link/);
  assert.equal(sLinkFail.paragraphs.length, beforeLink, "orphan link paragraph cleaned up");
  assert.ok(sLink.paragraphs.some((p) => p.hyperlink === "#sec1"));

  const { word: wCcNull, state: sCcNull } = makeR2Doc();
  await exec(wCcNull, "word.insert_content_control", { tag: "NullT", location: "end", text: null });
  assert.equal(sCcNull.paragraphs.at(-1).text, "");
  const { word: wCcFail, state: sCcFail } = makeR2Doc({
    throwOnInsertCC: new Error("cc fail"),
    onSync(n) { if (n >= 4) throw new Error("cc cleanup sync failed"); },
  });
  const beforeCc = sCcFail.paragraphs.length;
  await assert.rejects(() => exec(wCcFail, "word.insert_content_control", { tag: "FailT", location: "end", text: "Hi" }), /cc fail/);
  assert.equal(sCcFail.paragraphs.length, beforeCc, "orphan CC paragraph cleaned up");
  // Also failure when wrapping selection (no createdParaObj)
  await assert.rejects(() => exec(wCcFail, "word.insert_content_control", { tag: "FailSel", location: "selection" }), /cc fail/);

  // WR2-27: read_fields per-edge fallback when one header/footer fails sync
  const { word: wFields } = makeR2Doc({
    sections: [
      {
        header: { text: "", ooxml: "", failFieldSync: true, fields: [] },
        footer: { text: "", ooxml: "", fields: [{ code: "PAGE", result: { text: "1" } }] },
      },
    ],
  });
  const rf = await exec(wFields, "word.read_fields");
  assert.equal(rf.total, 2); // body DATE + footer PAGE survived header failure
  assert.equal(rf.fields[1].location, "footer");

  // WR2-28: find_text and read_section match cleanWordText so \u0001/\u0002 don't break search
  const { word: wClean } = makeR2Doc({
    paragraphs: [
      { text: "Over\u0002view Section", style: "Heading 1" },
      { text: "Key\u0001word match here", style: "Normal" },
    ],
  });
  assert.equal((await exec(wClean, "word.find_text", { query: "keyword" })).hits.length, 1);
  assert.equal((await exec(wClean, "word.read_section", { heading: "overview" })).start_index, 0);

  // WR2-29: document_audit exempts \u0001/\u0002; read_document_stats & list_tracked_changes cleanWordText; review_matrix String(id) & lowercase type
  const { word: wAudit } = makeR2Doc({
    paragraphs: [
      { text: "\u0001", style: "Normal" },
      { text: "\u0002", style: "Normal" },
      { text: "One\u0002 two", style: "Normal" },
    ],
  });
  const aud = await exec(wAudit, "word.document_audit");
  assert.equal(aud.empty_paragraphs, 0);
  const stats = await exec(wAudit, "word.read_document_stats");
  assert.equal(stats.words, 2);
  const tcs = await exec(wAudit, "word.list_tracked_changes");
  assert.equal(tcs.changes[0].text, "Added text\nline2");
  // Also cover resolveTracked accept/reject one & all
  assert.equal((await exec(wAudit, "word.accept_tracked_changes", { index: 0 })).accepted, 1);
  assert.equal((await exec(wAudit, "word.reject_tracked_changes", {})).rejected, 1);
  const rev = await exec(wAudit, "word.review_matrix");
  assert.strictEqual(rev.comments[0].id, "1");
  assert.equal(rev.revisions[0].type, "added");

  // WR2-30: get_ooxml validates target and returns truncated flag
  const { word: wXml } = makeR2Doc({ ooxml: "x".repeat(20005) });
  await assert.rejects(() => exec(wXml, "word.get_ooxml", { target: "header" }), (e) => e.code === CODES.INVALID);
  const xmlRes = await exec(wXml, "word.get_ooxml");
  assert.equal(xmlRes.truncated, true);
  assert.equal(xmlRes.ooxml.length, 20000);

  // WR2-31: insert_image explicitly sets lockAspectRatio = (width === null || height === null)
  const { word: wImg, state: sImg } = makeR2Doc();
  await exec(wImg, "word.insert_image", { base64: "AA==", width: 120 });
  assert.equal(sImg.log.at(-1).pic.lockAspectRatio, true);
  await exec(wImg, "word.insert_image", { base64: "AA==", width: 120, height: 80 });
  assert.equal(sImg.log.at(-1).pic.lockAspectRatio, false);

  // WR2-32: add_footnote / add_endnote / add_bookmark validate BEFORE run (no tracking flip); fill_content_controls unescapes & skips/isolates cannotEdit/locked
  const { word: wNotes, state: sNotes } = makeR2Doc();
  wNotes.setTrackEdits(true);
  await assert.rejects(() => exec(wNotes, "word.add_footnote", { text: "   " }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(wNotes, "word.add_endnote", { text: "" }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(wNotes, "word.add_bookmark", { name: "ok", index: -1 }), (e) => e.code === CODES.INVALID);
  assert.equal(sNotes.trackingChanges.length, 0, "invalid args never toggled tracking");
  await exec(wNotes, "word.add_footnote", { text: "Line1\\nLine2", index: 0 });
  await exec(wNotes, "word.add_endnote", { text: "End1\\nEnd2", index: 0 });
  await exec(wNotes, "word.add_endnote", { text: "SelEnd" });
  await assert.rejects(() => exec(wNotes, "word.add_endnote", { text: "Oob", index: 99 }), (e) => e.code === CODES.BOUNDS);
  assert.ok(sNotes.log.some((l) => l.op === "insertFootnote" && l.text === "Line1\nLine2"));

  const { word: wFill, state: sFill } = makeR2Doc({
    contentControls: [
      { id: 1, tag: "Client", title: "Client Name", text: "Old", cannotEdit: false },
      { id: 2, tag: "Locked", title: "Locked Field", text: "Keep", cannotEdit: true },
      { id: 3, tag: "", title: "FailSync", text: "Keep2", cannotEdit: false, failSync: true },
    ],
  });
  const filled = await exec(wFill, "word.fill_content_controls", {
    values: { Client: "Acme\\nInc", Locked: "Try", FailSync: "Boom" },
  });
  assert.equal(filled.updated_count, 1);
  assert.equal(sFill.contentControls[0].text, "Acme\nInc");
  assert.equal(filled.skipped.length, 2);
  assert.equal(filled.skipped[0].reason, "cannotEdit");
  assert.equal(filled.skipped[1].reason, "locked");
  // Also cover cannotEdit via by_id when pending is empty
  const filledById = await exec(wFill, "word.fill_content_controls", { by_id: { 2: "X" } });
  assert.equal(filledById.updated_count, 0);
  assert.equal(filledById.skipped[0].id, 2);
  assert.equal(VERBS["word.fill_content_controls"].preview({ by_id: { 1: "a", 2: "b" } }), "Fill 2 content control(s)");
  assert.equal(VERBS["word.fill_content_controls"].preview({}), "Fill 0 content control(s)");

  // WR2-34 (Word host side): outward distance scan picks closest match (distance 1 below over distance 3 above) + expandTo range select
  const { word: wNav, state: sNav } = makeR2Doc({
    paragraphs: [
      { text: "Dup", style: "Normal" },
      { text: "Other1", style: "Normal" },
      { text: "Other2", style: "Normal" },
      { text: "Moved", style: "Normal" },
      { text: "Dup", style: "Normal" },
      { text: "End", style: "Normal" },
    ],
  });
  await wNav.navigate(wordAnchor(3, "Dup"));
  assert.equal(sNav.log.at(-1).idx, 4, "outward scan picked index 4 (d=1) over index 0 (d=3)");

  // Outward scan also matches prev (index - d) when closer
  await wNav.navigate(wordAnchor(1, "Dup"));
  assert.equal(sNav.log.at(-1).idx, 0, "outward scan picked index 0 (d=1) over index 4 (d=3)");

  // Multi-paragraph range selection via parsed.endIndex using expandTo
  await wNav.navigate({ kind: "word", index: 1, endIndex: 3 });
  assert.deepEqual(sNav.log.at(-1), { op: "range.expandTo.select", from: 1, to: 3 });

  // Multi-paragraph range fallback to target.select() when expandTo unavailable
  const { word: wNavNoExp, state: sNavNoExp } = makeR2Doc({ noExpandTo: true });
  await wNavNoExp.navigate({ kind: "word", index: 0, endIndex: 2 });
  assert.equal(sNavNoExp.log.at(-1).op, "select");
});

test("Word verbs catalogue: every preview function and branch is exercised", () => {
  const sampleCalls = {
    "word.snapshot": [{}],
    "word.read_paragraphs": [{}, { start: 5, count: 10 }],
    "word.read_selection": [{}],
    "word.find_text": [{ query: "hello" }],
    "word.list_comments": [{}],
    "word.list_styles": [{}],
    "word.capture_page": [{}],
    "word.insert_ooxml": [{ ooxml: "<w:p/>" }, { location: "replace" }],
    "word.read_document_stats": [{}],
    "word.insert_page_break": [{}],
    "word.read_tables": [{}, { index: 1 }],
    "word.insert_hyperlink": [{ text: "Docs", url: "https://a.example" }],
    "word.get_ooxml": [{}, { target: "selection" }],
    "word.insert_toc": [{}, { include_page_numbers: false }],
    "word.read_fields": [{}],
    "word.insert_text": [
      { text: "hi" },
      { text: "hi", location: "before_paragraph", index: 2 },
      { text: "hi", location: "after_paragraph" },
    ],
    "word.append_paragraphs": [{}, { paragraphs: ["a", "b"] }],
    "word.replace_paragraph": [{ index: 1, text: "new" }],
    "word.replace_selection": [{ text: "new" }],
    "word.search_replace": [{ query: "a", replace: "b" }, { query: "a", replace: "b", all: true }],
    "word.apply_style": [
      { style: "Normal" },
      { style: "Heading 1", target: "paragraph", index: 2 },
      { style: "Heading 1", target: "paragraph" },
    ],
    "word.set_style_format": [
      { style: "Normal" },
      { style: "Heading 1", color: "#112233", size: 14, bold: true, italic: false, font: "Calibri" },
      { style: "Heading 1", bold: false, italic: true },
    ],
    "word.insert_table": [
      { rows: 2, cols: 3 },
      { rows: 2, cols: 3, location: "before_paragraph", index: 1 },
      { rows: 2, cols: 3, location: "after_paragraph" },
    ],
    "word.insert_comment": [{ text: "note" }, { text: "note", index: 2 }],
    "word.delete_comment": [{ comment_id: 0 }, { comment_id: "" , text: "hi" }, { text: "hi" }],
    "word.reply_comment": [{ comment_id: "1", text: "ok" }],
    "word.set_track_changes": [{ mode: "trackAll" }],
    "word.read_headers_footers": [{}],
    "word.update_headers_footers": [{}, { header: "H", section: 0 }, { footer: "F" }, { header: "H", footer: "F" }],
    "word.set_table_cell": [
      {},
      { table: 0, row: 0, col: 0, text: "x", fill: "#112233", text_color: "#FFFFFF", bold: true },
      { table: 0, row: 0, col: 0, bold: false },
    ],
    "word.add_table_row": [{}, { table: 1, values: ["a", "b"] }],
    "word.delete_table_row": [{}, { table: 1, index: 2 }],
    "word.insert_list": [{}, { style: "number", items: ["a", "b"] }],
    "word.insert_field": [{}, { field: "num_pages", location: "header" }],
    "word.insert_image": [{}, { attachment: 1, location: "after_selection" }],
    "word.resolve_comment": [{ comment_id: "1", resolved: true }, { comment_id: "1", resolved: false }],
    "word.set_page_setup": [{}, { orientation: "landscape", paper_size: "a4", margins: { top: 36, bottom: undefined } }],
    "word.delete_range": [
      { target: "selection" },
      { target: "paragraph" },
      { target: "paragraph", index: 1, count: 3 },
      { target: "paragraph", count: 2 },
    ],
    "word.list_tracked_changes": [{}],
    "word.accept_tracked_changes": [{}, { index: 0 }],
    "word.reject_tracked_changes": [{}, { index: 0 }],
    "word.format_paragraph": [{}, { target: "selection" }, { target: "paragraph", index: 2 }],
    "word.insert_heading": [{ text: "Intro" }, { text: "Sub", level: 2 }],
    "word.insert_section_break": [{}, { kind: "continuous" }],
    "word.add_footnote": [{ text: "fn" }],
    "word.list_footnotes": [{}],
    "word.add_bookmark": [{ name: "bm1" }],
    "word.list_bookmarks": [{}],
    "word.style_table": [{}, { table: 1 }],
    "word.document_audit": [{}],
    "word.apply_redline_diff": [{}, { index: 2 }],
    "word.list_content_controls": [{}],
    "word.insert_content_control": [{ tag: "T" }, { tag: "T", title: "Title" }],
    "word.fill_content_controls": [{}, { values: { a: "1" } }, { by_id: { 1: "a" } }],
    "word.read_section": [{}, { heading: "Intro" }, { index: 3 }],
    "word.add_table_column": [{}, { table: 1 }],
    "word.merge_table_cells": [{ top_row: 0, left_col: 0, bottom_row: 1, right_col: 1 }, { table: 1, top_row: 0, left_col: 0, bottom_row: 1, right_col: 1 }],
    "word.add_endnote": [{ text: "en" }],
    "word.read_properties": [{}],
    "word.set_properties": [{}],
    "word.review_matrix": [{}],
  };

  const wordVerbs = Object.keys(VERBS).filter((k) => k.startsWith("word."));
  for (const name of wordVerbs) {
    assert.ok(sampleCalls[name], `missing preview coverage for ${name}`);
    for (const args of sampleCalls[name]) {
      const text = VERBS[name].preview(args);
      assert.equal(typeof text, "string");
      assert.ok(text.length > 0, `empty preview for ${name}`);
    }
  }
});

test("Word adapter full branch & edge-case coverage across remaining paths", async () => {
  const { word, state } = makeR2Doc();

  // snapshot with null documentUrl -> title "document", read_paragraphs default count, find_text missing query, insert_ooxml missing ooxml
  assert.equal((await word.snapshot()).data.title, "document");
  assert.equal((await exec(word, "word.read_paragraphs")).total, 3);
  await assert.rejects(() => exec(word, "word.find_text"), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.insert_ooxml"), (e) => e.code === CODES.INVALID);

  // read_fields when sections.load throws
  const wSecThrow = createWordAdapter({
    Word: {
      async run(fn) {
        return fn({
          document: {
            body: { fields: { load() {}, items: [] } },
            sections: { load() { throw new Error("no sections"); } },
          },
          async sync() {},
        });
      },
    },
  });
  assert.equal((await exec(wSecThrow, "word.read_fields")).total, 0);

  // insert_hyperlink missing text/url & noExpandTo fallback; insert_text default location & styled after_selection
  await assert.rejects(() => exec(word, "word.insert_hyperlink", { url: "https://a.example" }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.insert_hyperlink", { text: "A" }), (e) => e.code === CODES.INVALID);
  const { word: wNoExp } = makeR2Doc({ noExpandTo: true });
  assert.equal((await exec(wNoExp, "word.insert_hyperlink", { text: "A", url: "https://a.example" })).paragraph, 3);
  await exec(word, "word.insert_text", { text: "EndDefault" });
  await exec(word, "word.insert_text", { text: "StyledSel", location: "after_selection", style: "Emphasis" });

  // search_replace missing query; apply_style missing style + paragraph target valid/OOB; set_style_format missing style & no props
  await assert.rejects(() => exec(word, "word.search_replace"), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.apply_style"), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.apply_style", { style: "Normal", target: "paragraph", index: -1 }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.apply_style", { style: "Normal", target: "paragraph", index: 99 }), (e) => e.code === CODES.BOUNDS);
  assert.equal((await exec(word, "word.apply_style", { style: "Subtitle", target: "paragraph", index: 0 })).target, "paragraph");
  await assert.rejects(() => exec(word, "word.set_style_format"), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.set_style_format", { style: "Normal" }), (e) => e.code === CODES.INVALID);

  // Comments missing targets; update_headers_footers footer-only + undefined header/footer ooxml strip; sectionsOf OOB
  await assert.rejects(() => exec(word, "word.delete_comment", { comment_id: "missing" }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.reply_comment", { comment_id: "missing", text: "hi" }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.resolve_comment", { comment_id: "missing" }), (e) => e.code === CODES.INVALID);
  const updFtr = await exec(word, "word.update_headers_footers", { footer: "F1" });
  assert.equal(updFtr.header, null);
  assert.equal(updFtr.footer, "F1");
  await assert.rejects(() => exec(word, "word.update_headers_footers", { footer: "F1", section: 9 }), (e) => e.code === CODES.BOUNDS);
  const { word: wUndefHdr } = makeR2Doc({ sections: [{ header: { text: "", ooxml: undefined }, footer: { text: "", ooxml: undefined } }] });
  const invUndefHdr = await wUndefHdr.captureInverse({ verb: "word.update_headers_footers", args: { header: "H", footer: "F" } });
  assert.equal(invUndefHdr.args.per_section[0].header_ooxml, "");

  // Table ops: set_table_cell bold, add_table_row overflow, delete_table_row uniform, add_table_column with values, tableAt OOB
  const boldCell = await exec(word, "word.set_table_cell", { table: 0, row: 0, col: 0, bold: true });
  assert.equal(boldCell.bold, true);
  assert.ok(boldCell.changed.includes("bold"));
  await assert.rejects(() => exec(word, "word.add_table_row", { table: 0, values: ["1", "2", "3"] }), (e) => e.code === CODES.INVALID);
  await exec(word, "word.delete_table_row", { table: 0, index: 1 });
  await exec(word, "word.add_table_column", { table: 0, values: ["Col1"] });
  await assert.rejects(() => exec(word, "word.add_table_column", { table: 9 }), (e) => e.code === CODES.BOUNDS);

  // insert_list start + numbered; insert_field invalid/selection/start/end; insert_image missing base64; set_page_setup empty
  const numList = await exec(word, "word.insert_list", { items: ["First", "Second"], style: "number", location: "start" });
  assert.equal(numList.paragraph, 0);
  await assert.rejects(() => exec(word, "word.insert_field", { field: "bogus" }), (e) => e.code === CODES.INVALID);
  await exec(word, "word.insert_field", { field: "page" });
  await exec(word, "word.insert_field", { field: "date", location: "start" });
  await exec(word, "word.insert_field", { field: "title", location: "end" });
  await assert.rejects(() => exec(word, "word.insert_image"), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.set_page_setup"), (e) => e.code === CODES.INVALID);

  // delete_range OOB paragraph, selection with text, selection empty; format_paragraph OOB paragraph
  await assert.rejects(() => exec(word, "word.delete_range", { target: "paragraph", index: 99 }), (e) => e.code === CODES.BOUNDS);
  const delSel = await exec(word, "word.delete_range", { target: "selection" });
  assert.equal(delSel.deleted, "selection");
  await assert.rejects(() => exec(word, "word.delete_range", { target: "selection" }), (e) => e.code === CODES.NO_SELECTION);
  await assert.rejects(() => exec(word, "word.format_paragraph", { index: 99, bold: true }), (e) => e.code === CODES.BOUNDS);

  // insert_heading start / before_paragraph / after_paragraph / OOB; insert_section_break default & continuous
  assert.equal((await exec(word, "word.insert_heading", { text: "TopH", location: "start" })).paragraph, 0);
  assert.equal((await exec(word, "word.insert_heading", { text: "PreH", location: "before_paragraph", index: 1 })).paragraph, 1);
  assert.equal((await exec(word, "word.insert_heading", { text: "PostH", location: "after_paragraph", index: 1 })).paragraph, 2);
  await assert.rejects(() => exec(word, "word.insert_heading", { text: "Oob", location: "before_paragraph", index: 99 }), (e) => e.code === CODES.BOUNDS);
  assert.equal((await exec(word, "word.insert_section_break")).kind, "next_page");
  assert.equal((await exec(word, "word.insert_section_break", { kind: "continuous" })).kind, "continuous");

  // add_footnote OOB; add_bookmark omitted name & OOB; insert_content_control missing tag & with title
  await assert.rejects(() => exec(word, "word.add_footnote", { text: "fn", index: 99 }), (e) => e.code === CODES.BOUNDS);
  await assert.rejects(() => exec(word, "word.add_bookmark"), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.add_bookmark", { name: "bm", index: 99 }), (e) => e.code === CODES.BOUNDS);
  await assert.rejects(() => exec(word, "word.insert_content_control"), (e) => e.code === CODES.INVALID);
  const ccTitled = await exec(word, "word.insert_content_control", { tag: "T", title: "MyTitle", location: "end", text: "Hi" });
  assert.equal(ccTitled.title, "MyTitle");

  // apply_redline_diff invalid index + ambiguous non-unique match -> fallbackUsed
  await assert.rejects(() => exec(word, "word.apply_redline_diff", { index: -1, new_text: "x" }), (e) => e.code === CODES.INVALID);
  const { word: wAmb } = makeR2Doc({ paragraphs: [{ text: "x x x x x x x x x x x x x x x x x x x x", style: "Normal" }] });
  const rAmb = await exec(wAmb, "word.apply_redline_diff", { index: 0, new_text: "y x x x x x x x x x x x x x x x x x x x", track: false });
  assert.equal(rAmb.surgical, false);

  // fill_content_controls per-control fallback where sibling has empty tag (uses title)
  const { word: wFillTitle } = makeR2Doc({
    contentControls: [
      { id: 1, tag: "", title: "OnlyTitle", text: "Old", cannotEdit: false },
      { id: 2, tag: "Fail", title: "FailTitle", text: "Keep", cannotEdit: false, failSync: true },
    ],
  });
  const ft = await exec(wFillTitle, "word.fill_content_controls", { values: { OnlyTitle: "New", Fail: "Bad" } });
  assert.equal(ft.updated[0].tag, "OnlyTitle");

  // resolveTracked 0 changes & OOB index; restoreTracking when already TrackAll
  const { word: wTc0 } = makeR2Doc({ trackedChanges: [], changeTrackingMode: "TrackAll" });
  assert.equal((await exec(wTc0, "word.accept_tracked_changes")).accepted, 0);
  wTc0.setTrackEdits(true);
  assert.equal((await exec(wTc0, "word.insert_text", { text: "AlreadyTracked" })).tracked, true);
  await assert.rejects(() => exec(word, "word.accept_tracked_changes", { index: 99 }), (e) => e.code === CODES.BOUNDS);

  // selectionParagraph with null first object; selection() cursor / 1 word / 2 words
  const wNullFirst = createWordAdapter({
    Word: {
      async run(fn) {
        return fn({
          document: {
            body: { paragraphs: { load() {}, items: [] } },
            getSelection: () => ({
              text: "",
              style: "Normal",
              load() {},
              paragraphs: {
                getFirstOrNullObject: () => ({ isNullObject: true, load() {} }),
                getLastOrNullObject: () => ({ isNullObject: true, load() {} }),
                load() {},
              },
            }),
          },
          async sync() {},
        });
      },
    },
  });
  assert.equal(await wNullFirst.captureInverse({ verb: "word.insert_heading", args: { text: "H", location: "after_selection" } }), null);
  assert.equal((await wNullFirst.selection()).detail, "cursor");

  const { word: wOneWord } = makeR2Doc({ selection: { text: "Hello", style: "Normal", startIdx: 0, endIdx: 0 } });
  assert.equal((await wOneWord.selection()).detail, "1 word selected");
  const { word: wTwoWords } = makeR2Doc({ selection: { text: "Hello world", style: "Normal", startIdx: 0, endIdx: 0 } });
  assert.equal((await wTwoWords.selection()).detail, "2 words selected");

  // captureInverse edge cases: replace_selection disappeared paragraph, search_replace missing query / undefined p.text / string search error,
  // apply_style empty sel.style on single body para, set_track_changes Off/TrackAll/TrackMineOnly, non-reversible verb -> null
  const { word: wDisappear } = makeR2Doc({
    paragraphs: [{ text: "Body" }],
    selection: { text: "Body", style: "", startIdx: 0, endIdx: 0 },
    onSync(n, s) { if (n === 4) s.paragraphs.length = 0; },
  });
  assert.equal(await wDisappear.captureInverse({ verb: "word.replace_selection", args: { text: "X" } }), null);

  const { word: wEmptyStyle } = makeR2Doc({
    paragraphs: [{ text: "Body" }],
    selection: { text: "Body", style: "", startIdx: 0, endIdx: 0 },
  });
  assert.equal(await wEmptyStyle.captureInverse({ verb: "word.apply_style", args: { target: "selection", style: "Heading 1" } }), null);

  assert.equal(await word.captureInverse({ verb: "word.search_replace", args: {} }), null);
  const { word: wStrSearchErr } = makeR2Doc({
    paragraphs: [{ text: undefined }, { text: "Hit" }],
    throwOnBodySearch: "SearchStringInvalidOrTooLong",
  });
  assert.deepEqual(
    await wStrSearchErr.captureInverse({ verb: "word.search_replace", args: { query: "Hit", replace: "New" } }),
    { verb: "word.replace_paragraph", args: { index: 1, text: "Hit", keep_style: true } },
  );

  for (const [mode, expected] of [["Off", "off"], ["TrackAll", "trackAll"], ["TrackMineOnly", "trackMineOnly"]]) {
    const { word: wM } = makeR2Doc({ changeTrackingMode: mode });
    assert.deepEqual(await wM.captureInverse({ verb: "word.set_track_changes", args: { mode: "off" } }), {
      verb: "word.set_track_changes",
      args: { mode: expected },
    });
  }
  assert.equal(await word.captureInverse({ verb: "word.insert_page_break", args: {} }), null);

  // Remaining branch coverage: list_comments anchor with undefined para text, format_paragraph selection font-only, add_table_column shorter values
  const { word: wComUndef } = makeR2Doc({
    paragraphs: [{ text: undefined, style: "Normal" }],
    comments: [{ id: 1, content: "Note", authorName: "A", resolved: false, paraIdx: 0, replies: [] }],
  });
  const lcUndef = await exec(wComUndef, "word.list_comments");
  assert.equal(lcUndef.comments[0].anchor, wordAnchor(0, ""));

  const { word: wFmtSel } = makeR2Doc({ selection: { text: "Selected", style: "Normal", startIdx: 1, endIdx: 1 } });
  assert.equal((await exec(wFmtSel, "word.format_paragraph", { target: "selection", bold: true })).target, "selection");

  const { word: wColShort } = makeR2Doc();
  await exec(wColShort, "word.add_table_column", { table: 0, values: ["OnlyFirstRow"] });
  assert.equal((await exec(wColShort, "word.search_replace", { query: "NotFoundAnywhere", replace: "X" })).replaced, 0);
  assert.equal((await exec(wColShort, "word.search_replace", { query: "paragraph", replace: "para", all: true })).replaced, 2);

  assert.equal(state.paragraphs.length > 0, true);
});
