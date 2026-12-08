// Dedicated regression tests covering all 50 Word complex-workflow bug fixes
// (OOXML safety, input validation, merged tables, anchor preservation, tracking hygiene,
// audit/review accuracy, concurrency serialization, and lossless Undo/completeInverse).

import assert from "node:assert/strict";
import test from "node:test";
import { CODES, HostError } from "../src/core/errors.js";
import { wordAnchor } from "../src/core/citations.js";
import { VERBS } from "../src/core/catalogue.js";
import {
  createWordAdapter,
  ooxmlPackage,
  explicitParagraphStyles,
  asOoxmlPackage,
  replaceLiteralCI,
} from "../src/hosts/word/index.js";

const exec = (word, verb, args = {}) => word.execute({ verb, args });

/** Flexible stateful Word double for exercising complex multi-step workflows. */
function makeDoc(opts = {}) {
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
            { value: "H1", shadingColor: "#112233", body: { font: { color: "Auto", bold: true, load() {} } } },
            { value: "H2", shadingColor: "#112233", body: { font: { color: "#FFFFFF", bold: true, load() {} } } },
          ],
          [
            { value: "A1", shadingColor: "#FFFFFF", body: { font: { color: "", bold: false, load() {} } } },
            { value: "A2", shadingColor: "#EEEEEE", body: { font: { color: "#000000", bold: false, load() {} } } },
          ],
        ],
      },
    ],
    comments: opts.comments ?? [
      { id: 0, content: "Zero-id comment", authorName: "Alice", resolved: false, creationDate: "2026-12-01T10:00:00Z", paraIdx: 1 },
      { id: "c2", content: "Resolved note", authorName: "Bob", resolved: true, creationDate: "not-a-date", paraIdx: 2 },
    ],
    styles: opts.styles ?? [
      { nameLocal: "Heading 1", type: "Paragraph", font: { color: "Auto", size: 16, bold: true, italic: false, name: "Calibri" } },
      { nameLocal: "Normal", type: "Paragraph", font: { color: "", size: 11, bold: false, italic: false, name: "Calibri" } },
      { nameLocal: "List Bullet", type: "List", font: {} },
    ],
    sections: opts.sections ?? [
      {
        header: { text: "H0", ooxml: "<h0/>", fields: opts.headerFields ?? [] },
        footer: { text: "F0", ooxml: "<f0/>", fields: opts.footerFields ?? [] },
        pageSetup: opts.noPageSetup
          ? null
          : { orientation: "Portrait", paperSize: "Letter", pageWidth: 612, pageHeight: 792, topMargin: 72, bottomMargin: 72, leftMargin: 72, rightMargin: 72 },
      },
    ],
    fields: opts.fields ?? [{ code: "DATE", result: { text: "2026-12-07" } }],
    trackedChanges: opts.trackedChanges ?? [
      { type: "Added", text: "Added\u0002 text\rline2", author: "Carol", date: "2026-12-02T12:00:00Z" },
      { type: "Deleted", text: "Old", author: "Carol", date: "bad-date" },
    ],
    contentControls: opts.contentControls ?? [
      { id: 10, tag: "Clause", title: "Clause Title", text: "First value", appearance: "BoundingBox" },
      { id: 11, tag: "Clause", title: "Clause Title", text: "Second value", appearance: "BoundingBox" },
    ],
    selection: opts.selection ?? { text: "Body", style: "Normal", startIdx: 1, endIdx: 1 },
    properties: "properties" in opts ? opts.properties : { title: "Doc", author: "Ann", subject: "", keywords: "", category: "", comments: "" },
    changeTrackingMode: "changeTrackingMode" in opts ? opts.changeTrackingMode : "Off",
    trackingChanges: [],
    log: [],
    syncCount: 0,
  };

  function wrapPara(p) {
    const obj = {
      _raw: p,
      get text() { return p.text; },
      set text(v) { p.text = v; },
      get style() { return p.style; },
      set style(v) { p.style = v; },
      get alignment() { return p.alignment; },
      set alignment(v) { p.alignment = v; },
      get isListItem() { return Boolean(p.isListItem); },
      font: p.font ?? {},
      load() {},
      select() { state.log.push({ op: "select", text: p.text }); },
      clear() { p.text = ""; state.log.push({ op: "clear" }); },
      delete() {
        const idx = state.paragraphs.indexOf(p);
        if (idx >= 0) state.paragraphs.splice(idx, 1);
      },
      insertText(text, mode) {
        if (mode === "Replace") p.text = text;
        else p.text = `${p.text ?? ""}${text}`;
        const range = {
          get style() { return p.style; },
          set style(v) { p.style = v; },
          set hyperlink(v) { p.hyperlink = v; },
          load() {},
        };
        return range;
      },
      insertParagraph(text, loc) {
        const np = { text, style: p.style ?? "Normal", alignment: "Left" };
        const idx = state.paragraphs.indexOf(p);
        if (idx >= 0) state.paragraphs.splice(loc === "Before" ? idx : idx + 1, 0, np);
        else state.paragraphs.push(np);
        return wrapPara(np);
      },
      insertTable(rows, cols, loc, values) {
        const tbl = makeTableObj(rows, cols, values);
        state.tables.push(tbl);
        return wrapTable(tbl);
      },
      insertOoxml(xml, loc) {
        state.log.push({ op: "para.insertOoxml", xml, loc });
        if (opts.onInsertOoxml) opts.onInsertOoxml(xml, loc);
      },
      startNewList() {
        return { id: "L1", load() {}, setLevelNumbering() {}, setLevelBullet() {} };
      },
      detachFromList() { p.list = null; },
      attachToList(id, level) { p.list = { id, level }; },
      getRange(scope) {
        state.log.push({ op: "para.getRange", scope });
        const r = {
          _para: p,
          load() {},
          insertContentControl() {
            const cc = { id: state.contentControls.length + 100, tag: "", title: "", text: "", load() {}, insertText(t) { cc.text = t; } };
            state.contentControls.push(cc);
            return cc;
          },
        };
        if (!opts.noInsertComment) {
          r.insertComment = (t) => {
            const c = { id: `c_${state.comments.length}`, content: t, load() {} };
            state.comments.push(c);
            return c;
          };
        }
        if (!opts.noInsertBookmark) r.insertBookmark = (n) => state.log.push({ op: "insertBookmark", n, scope });
        return r;
      },
      search(needle) {
        if (opts.throwOnParaSearch) throw new Error("SearchStringInvalidOrTooLong");
        const text = String(p.text ?? "");
        const count = needle ? text.split(needle).length - 1 : 0;
        const items = Array.from({ length: count }, () => ({
          search(sub) {
            const subCount = sub ? needle.split(sub).length - 1 : 0;
            return {
              items: Array.from({ length: subCount }, () => ({
                insertText(rep, mode) {
                  if (mode === "Replace") p.text = p.text.replace(sub, rep);
                  else if (mode === "After") p.text = p.text.replace(sub, sub + rep);
                  else if (mode === "Before") p.text = p.text.replace(sub, rep + sub);
                },
              })),
              load() {},
            };
          },
          insertText(rep) { p.text = p.text.replace(needle, rep); },
        }));
        return { items, load() {} };
      },
    };
    if (opts.asyncFailStyleBuiltIn) {
      Object.defineProperty(obj, "styleBuiltIn", {
        set(v) {
          obj._pendingBadStyleBuiltIn = v;
          pendingSyncError = new Error("InvalidArgument: styleBuiltIn unsupported");
        },
        get() { return obj._pendingBadStyleBuiltIn; },
        configurable: true,
      });
    } else {
      Object.defineProperty(obj, "styleBuiltIn", {
        set(v) { p.style = v === "Normal" ? "Normal" : v.replace(/^Heading(\d)$/, "Heading $1"); obj._styleBuiltIn = v; },
        get() { return obj._styleBuiltIn; },
        configurable: true,
      });
    }
    obj.listItemOrNullObject = p.list
      ? { isNullObject: false, get level() { return p.list.level; }, set level(v) { p.list.level = v; }, load() {} }
      : { isNullObject: true, load() {} };
    obj.listOrNullObject = p.list
      ? { isNullObject: false, id: p.list.id, load() {} }
      : { isNullObject: true, load() {} };
    return obj;
  }

  function makeTableObj(rows, cols, values) {
    return {
      rowCount: rows,
      isUniform: true,
      values: values ?? Array.from({ length: rows }, () => Array(cols).fill("")),
      cells: (values ?? Array.from({ length: rows }, () => Array(cols).fill(""))).map((row) =>
        row.map((v) => ({ value: v, shadingColor: "#FFFFFF", body: { font: { color: "#000000", bold: false, load() {} } } })),
      ),
      style: "",
    };
  }

  let pendingSyncError = null;

  function wrapTable(t) {
    const tbl = {
      get rowCount() { return t.rowCount; },
      get isUniform() { return t.isUniform; },
      get values() {
        if (t.throwOnValues) throw new Error("GeneralException: non-uniform table");
        return t.values;
      },
      get style() { return t.style; },
      set style(v) {
        if (opts.failTableStyle) pendingSyncError = new Error("InvalidArgument: unknown table style");
        t.style = v;
      },
      load(props) {
        if (t.throwOnValues && (props === "values" || (Array.isArray(props) && props.includes("values")))) {
          throw new Error("GeneralException: non-uniform table");
        }
      },
      delete() {
        const idx = state.tables.indexOf(t);
        if (idx >= 0) state.tables.splice(idx, 1);
        state.log.push({ op: "table.delete" });
      },
      getRange() {
        const r = { style: null };
        if (opts.asyncFailStyleBuiltIn) {
          Object.defineProperty(r, "styleBuiltIn", {
            set() { pendingSyncError = new Error("styleBuiltIn rejected at sync"); },
          });
        } else {
          r.styleBuiltIn = "";
        }
        return r;
      },
      getCell(r, c) {
        if (t.throwOnGetCell) throw new Error("GeneralException: getCell fails on merged table");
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
          return (t.cells ?? []).map((rowCells, rIdx) => ({
            insertRows(pos, n, vals) { state.log.push({ op: "insertRows", rIdx, pos, n, vals }); },
            delete() {
              t.cells.splice(rIdx, 1);
              t.rowCount = t.cells.length;
              state.log.push({ op: "row.delete", rIdx });
            },
            cells: {
              load() {
                if (t.failRowCells?.has(rIdx)) pendingSyncError = new Error("GeneralException: vertically merged row");
              },
              get items() {
                return rowCells.map((c) => ({
                  get value() { return c.value; },
                  set value(v) { c.value = v; },
                  get shadingColor() { return c.shadingColor; },
                  set shadingColor(v) { c.shadingColor = v; },
                  body: c.body,
                  load() {},
                }));
              },
            },
          }));
        },
        load() {},
      },
      addRows(pos, n, vals) { state.log.push({ op: "addRows", pos, n, vals }); },
      deleteRows(idx, n) { state.log.push({ op: "deleteRows", idx, n }); },
      addColumns(pos, n, vals) { state.log.push({ op: "addColumns", pos, n, vals }); },
      mergeCells(tr, lc, br, rc) { state.log.push({ op: "mergeCells", tr, lc, br, rc }); },
    };
    return tbl;
  }

  function makeSelection() {
    const sel = state.selection;
    const makeSelPara = (idx) => {
      if (idx === null || idx === undefined) return { isNullObject: true, load() {} };
      if (idx === "header") return { isNullObject: false, text: "Header", getRange: () => ({ _para: "header" }), load() {} };
      const p = state.paragraphs[idx];
      return { isNullObject: false, text: p?.text, getRange: () => ({ _para: p }), load() {} };
    };
    const obj = {
      get text() { return sel.text; },
      set text(v) { sel.text = v; },
      get style() { return sel.style; },
      set style(v) { sel.style = v; },
      font: sel.font ?? {},
      load() {},
      delete() { sel.text = ""; },
      insertText(t, loc) {
        state.log.push({ op: "sel.insertText", t, loc });
        sel.text = t;
        return { style: sel.style, load() {} };
      },
      insertParagraph(t) {
        const np = { text: t, style: "Normal", alignment: "Left" };
        const afterIdx = typeof sel.endIdx === "number" ? sel.endIdx + 1 : state.paragraphs.length;
        state.paragraphs.splice(afterIdx, 0, np);
        return wrapPara(np);
      },
      insertOoxml(xml, loc) { state.log.push({ op: "sel.insertOoxml", xml, loc }); },
      insertInlinePictureFromBase64(b64, loc) {
        const pic = { b64, loc };
        state.log.push({ op: "sel.picture", pic });
        return pic;
      },
      insertContentControl() {
        const cc = { id: state.contentControls.length + 100, tag: "", title: "", text: "", load() {}, insertText(t) { cc.text = t; } };
        state.contentControls.push(cc);
        return cc;
      },
    };
    if (!opts.noSelectionParagraphs) {
      obj.paragraphs = opts.useGetFirstLast
        ? {
            getFirst: () => makeSelPara(sel.startIdx),
            getLast: () => makeSelPara(sel.endIdx ?? sel.startIdx),
            items: typeof sel.startIdx === "number" && state.paragraphs[sel.startIdx] ? [wrapPara(state.paragraphs[sel.startIdx])] : [],
            load() {},
          }
        : {
            getFirstOrNullObject: () => makeSelPara(sel.startIdx),
            getLastOrNullObject: () => makeSelPara(sel.endIdx ?? sel.startIdx),
            items: typeof sel.startIdx === "number" && state.paragraphs[sel.startIdx] ? [wrapPara(state.paragraphs[sel.startIdx])] : [],
            load() {},
          };
    }
    if (!opts.noInsertComment) obj.insertComment = (t) => ({ id: "c_sel", content: t, load() {} });
    if (!opts.noInsertField) obj.insertField = (...a) => state.log.push({ op: "sel.insertField", a });
    return obj;
  }

  const Word = {
    async run(fn) {
      const body = {
        paragraphs: { get items() { return state.paragraphs.map(wrapPara); }, load() {} },
        tables: opts.noTables
          ? undefined
          : opts.throwTables
            ? { load() { throw new Error("tables unavailable"); } }
            : { get items() { return state.tables.map(wrapTable); }, load() {} },
        insertParagraph(text, loc) {
          const np = { text, style: "Heading 1", alignment: "Left" };
          if (loc === "Start") state.paragraphs.unshift(np);
          else state.paragraphs.push(np);
          return wrapPara(np);
        },
        insertTable(rows, cols, loc, values) {
          const tbl = makeTableObj(rows, cols, values);
          state.tables.push(tbl);
          return wrapTable(tbl);
        },
        insertOoxml(xml, loc) { state.log.push({ op: "body.insertOoxml", xml, loc }); },
        insertInlinePictureFromBase64(b64, loc) {
          const pic = { b64, loc };
          state.log.push({ op: "body.picture", pic });
          return pic;
        },
        getRange(scope) {
          return {
            expandTo(other) {
              if (other._para === "header") throw new Error("InvalidArgument: different stories");
              const idx = state.paragraphs.indexOf(other._para);
              return { paragraphs: { items: idx >= 0 ? state.paragraphs.slice(0, idx + 1) : [], load() {} } };
            },
            getBookmarks(includeHidden, includeCustom) {
              state.log.push({ op: "getBookmarks", includeHidden, includeCustom, scope });
              return { value: ["UserMark"] };
            },
            ...(opts.noInsertField ? {} : { insertField: (...a) => state.log.push({ op: "body.insertField", a }) }),
          };
        },
        search(q) {
          const hits = [];
          for (const p of state.paragraphs) {
            const m = String(p.text ?? "").match(new RegExp(q.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"), "i"));
            if (m) hits.push({ text: m[0], insertText(rep) { p.text = p.text.replace(m[0], rep); } });
          }
          return { items: hits, load() {} };
        },
      };
      if (!opts.noFields) body.fields = { items: state.fields, load() {} };
      if (!opts.noComments) {
        body.getComments = () => ({
          load() {},
          items: state.comments.map((c) => ({
            id: c.id,
            content: c.content,
            authorName: c.authorName,
            creationDate: c.creationDate,
            get resolved() { return c.resolved; },
            set resolved(v) { c.resolved = v; },
            reply(t) { state.log.push({ op: "reply", id: c.id, t }); },
            delete() { state.log.push({ op: "deleteComment", id: c.id }); },
            getRange: () => ({
              paragraphs: {
                getFirstOrNullObject: () => {
                  const p = state.paragraphs[c.paraIdx ?? 0];
                  return p ? { isNullObject: false, text: p.text, getRange: () => ({ _para: p }), load() {} } : { isNullObject: true, load() {} };
                },
              },
            }),
            replies: c.throwRepliesItems
              ? { load() {}, get items() { throw new Error("PropertyNotLoaded"); } }
              : { load() {}, items: c.replies ?? [] },
          })),
        });
      }
      if (!opts.noTrackedChanges) {
        body.getTrackedChanges = () => ({
          load() {},
          items: state.trackedChanges.map((tc, i) => ({
            ...tc,
            accept() { state.log.push({ op: "accept", i }); },
            reject() { state.log.push({ op: "reject", i }); },
          })),
          acceptAll() { state.log.push({ op: "acceptAll" }); },
          rejectAll() { state.log.push({ op: "rejectAll" }); },
        });
      }

      const doc = {
        body,
        getSelection: opts.noGetSelection ? undefined : () => makeSelection(),
        getStyles: () => ({
          load() {},
          items: state.styles.map((s) => ({ nameLocal: s.nameLocal, type: s.type, font: { ...s.font, load() {} } })),
        }),
        sections: opts.noSections
          ? undefined
          : {
              load() {},
              items: state.sections.map((sec) => ({
                getHeader: () => ({
                  get text() { return sec.header.text; },
                  load() {},
                  insertText(t) { sec.header.text = t; },
                  insertOoxml(x) { sec.header.ooxml = x; },
                  getOoxml: () => ({ value: sec.header.ooxml }),
                  getRange: () => (opts.noInsertField ? {} : { insertField: (...a) => state.log.push({ op: "hdr.insertField", a }) }),
                  fields: sec.header.throwFields
                    ? { load() { throw new Error("fields unavailable"); } }
                    : sec.header.fields
                      ? { items: sec.header.fields, load() {} }
                      : undefined,
                }),
                getFooter: () => ({
                  get text() { return sec.footer.text; },
                  load() {},
                  insertText(t) { sec.footer.text = t; },
                  insertOoxml(x) { sec.footer.ooxml = x; },
                  getOoxml: () => ({ value: sec.footer.ooxml }),
                  getRange: () => (opts.noInsertField ? {} : { insertField: (...a) => state.log.push({ op: "ftr.insertField", a }) }),
                  fields: sec.footer.fields ? { items: sec.footer.fields, load() {} } : undefined,
                }),
                pageSetup: sec.pageSetup ? Object.assign(sec.pageSetup, { load() {} }) : null,
              })),
            },
        contentControls: {
          load() {},
          items: state.contentControls.map((c) => ({
            ...c,
            insertText(t) { c.text = t; },
          })),
        },
        properties: state.properties ? Object.assign(state.properties, { load() {} }) : null,
        get changeTrackingMode() { return state.changeTrackingMode; },
        set changeTrackingMode(v) {
          state.trackingChanges.push(v);
          state.changeTrackingMode = v;
        },
        load(prop) {
          if (opts.throwOnTrackLoad && prop === "changeTrackingMode") throw new Error("WordApi 1.4 required");
        },
      };
      if (opts.noDocLoad) delete doc.load;

      const ctx = {
        document: doc,
        async sync() {
          state.syncCount += 1;
          if (pendingSyncError) {
            const err = pendingSyncError;
            pendingSyncError = null;
            throw err;
          }
          if (opts.onSync) await opts.onSync(state.syncCount);
        },
      };
      return fn(ctx);
    },
  };

  return { word: createWordAdapter({ Word, documentUrl: opts.documentUrl ?? null }), state, Word };
}

// ─────────────────────────────────────────────────────── Bugs 1–4: OOXML & newlines

test("Bugs 1–3: OOXML protects DrawingML <a:p>, handles '>' in quotes, full QNames, <w:body>, and inline replace", () => {
  // Bug 1: DrawingML <a:p> and <a:p/> must never be mutated into malformed </w:p>
  const withDrawing = '<w:p><w:r><w:drawing><a:txBody><a:p><a:pPr/><a:r><a:t>Label</a:t></a:r></a:p><a:p/></a:txBody></w:drawing></w:r></w:p>';
  const styled = explicitParagraphStyles(withDrawing);
  assert.equal(styled.paragraphs, 1);
  assert.equal(styled.styled, 1);
  assert.ok(styled.xml.includes("<a:p><a:pPr/><a:r><a:t>Label</a:t></a:r></a:p><a:p/>"));
  assert.ok(!styled.xml.includes("<a:p><w:pPr>"));

  // Bug 2: '>' inside quoted attribute values parses cleanly, and QName prefix mismatch fails
  const quotedGt = asOoxmlPackage('<w:p w:attr="a > b" w:other=\'c > d\'><w:r><w:t>ok</w:t></w:r></w:p>');
  assert.equal(quotedGt.wrapped, true);
  assert.throws(() => asOoxmlPackage("<w:p><w:r></a:r></w:p>"), /closes <w:r>, which is still open/);
  assert.throws(() => asOoxmlPackage("<w:p></a:p>"), /closes <w:p>, which is still open/);

  // Bug 3: OOXML_ROOT handles leading comments for <w:document> & <w:body> (no double <w:body>),
  // and replacing with bare <w:r>/<w:hyperlink> skips explicitParagraphStyles
  const commentDoc = "<!-- header --><w:document><w:body><w:p/></w:body></w:document>";
  assert.equal((ooxmlPackage(commentDoc).match(/<w:document/g) ?? []).length, 1);

  const bodyOnly = "<!-- body --><w:body><w:p><w:r><w:t>Hi</w:t></w:r></w:p></w:body>";
  const pkgBody = ooxmlPackage(bodyOnly);
  assert.equal((pkgBody.match(/<w:body/g) ?? []).length, 1);

  const inlineReplace = asOoxmlPackage("<w:r><w:t>Bold</w:t></w:r>", { replacing: true });
  assert.equal(inlineReplace.wrapped, true);
  assert.equal(inlineReplace.styled, 0);
  assert.ok(!inlineReplace.xml.includes('<w:pStyle w:val="Normal"/>'));
  assert.ok(inlineReplace.xml.includes("<w:body><w:p><w:r><w:t>Bold</w:t></w:r></w:p></w:body>"));
});

test("Bug 4: unescapeNewlines handles consecutive \\n\\n while protecting multi-segment Windows & UNC paths", async () => {
  const { word, state } = makeDoc({ paragraphs: [{ text: "Old", style: "Normal" }] });
  await exec(word, "word.replace_paragraph", {
    index: 0,
    text: "a\\n\\nb C:\\Users\\new_report.docx \\\\server\\new_share\\notes.txt",
  });
  assert.deepEqual(
    state.paragraphs.map((p) => p.text),
    ["a", "", "b C:\\Users\\new_report.docx \\\\server\\new_share\\notes.txt"],
  );
});

// ─────────────────────────────────────────────────────── Bugs 5–10: reads, comments, OOXML, tables

test("Bugs 5–10: snapshot selection, stats comments/tables guard, read_paragraphs/find_text/read_tables validation, list_comments isolation, insert_ooxml", async () => {
  // Bug 5: word.snapshot includes best-effort selection; read_document_stats includes comments & guards tables
  const { word } = makeDoc();
  const snap = await exec(word, "word.snapshot");
  assert.deepEqual(snap.selection, { text: "Body", style: "Normal", paragraph: 1 });
  const stats = await exec(word, "word.read_document_stats");
  assert.equal(stats.comments, 2);
  assert.equal(stats.tables, 1);

  const { word: wNoTables } = makeDoc({ noTables: true, noComments: true, noGetSelection: true });
  const snapNoSel = await exec(wNoTables, "word.snapshot");
  assert.equal(snapNoSel.selection, null);
  const statsNoTbl = await exec(wNoTables, "word.read_document_stats");
  assert.equal(statsNoTbl.tables, 0);
  assert.equal("comments" in statsNoTbl, false);

  const { word: wThrowTbl } = makeDoc({ throwTables: true });
  assert.equal((await exec(wThrowTbl, "word.read_document_stats")).tables, 0);

  // Bug 6: read_paragraphs validation + preview coercion
  await assert.rejects(() => exec(word, "word.read_paragraphs", { start: -1 }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.read_paragraphs", { start: "0" }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.read_paragraphs", { count: 0 }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.read_paragraphs", { count: 51 }), (e) => e.code === CODES.INVALID);
  assert.equal(VERBS["word.read_paragraphs"].preview({ start: "5", count: "10" }), "Read paragraphs 5–14");

  // Bug 7: find_text rejects empty query & out-of-range max
  await assert.rejects(() => exec(word, "word.find_text", { query: "" }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.find_text", { query: "Body", max: 0 }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.find_text", { query: "Body", max: 51 }), (e) => e.code === CODES.INVALID);

  // Bug 8: list_comments isolates replyCols & parses include_resolved via asBoolean
  const { word: wCom } = makeDoc({
    comments: [
      { id: "c1", content: "Open", authorName: "A", resolved: false, throwRepliesItems: true },
      { id: "c2", content: "Done", authorName: "B", resolved: true, replies: [{ id: "r1", authorName: "A", content: "Ok" }] },
    ],
  });
  const openOnly = await exec(wCom, "word.list_comments", { include_resolved: "false" });
  assert.equal(openOnly.comments.length, 1);
  assert.deepEqual(openOnly.comments[0].replies, []);
  const allCom = await exec(wCom, "word.list_comments", { include_resolved: "true" });
  assert.equal(allCom.comments.length, 2);
  assert.equal(allCom.comments[1].replies.length, 1);

  // Bug 9: insert_ooxml validates location, async styleBuiltIn fallback, out-of-body replace note
  await assert.rejects(() => exec(word, "word.insert_ooxml", { ooxml: "<w:p/>", location: "middle" }), (e) => e.code === CODES.INVALID);
  const { word: wAsyncOoxml } = makeDoc({ asyncFailStyleBuiltIn: true });
  const resAsync = await exec(wAsyncOoxml, "word.insert_ooxml", { ooxml: "<w:p><w:r><w:t>X</w:t></w:r></w:p>" });
  assert.equal(resAsync.wrapped, true);

  const { word: wOutOfBody } = makeDoc({ selection: { text: "", style: "Normal", startIdx: "header", endIdx: "header" } });
  const resHdr = await exec(wOutOfBody, "word.insert_ooxml", { ooxml: "<w:r><w:t>X</w:t></w:r>", location: "replace" });
  assert.equal(resHdr.paragraph, undefined);
  assert.match(resHdr.note, /at the cursor\./);

  // Bug 10: read_tables index validation, bounds, null = all, preview
  assert.equal((await exec(word, "word.read_tables", { index: null })).tables.length, 1);
  assert.equal((await exec(word, "word.read_tables", { index: 0 })).tables.length, 1);
  await assert.rejects(() => exec(word, "word.read_tables", { index: -1 }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.read_tables", { index: "0" }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.read_tables", { index: 5 }), (e) => e.code === CODES.BOUNDS);
  assert.equal(VERBS["word.read_tables"].preview({ index: null }), "Read all tables");
  assert.equal(VERBS["word.read_tables"].preview({ index: 0 }), "Read table 1");
});

// ─────────────────────────────────────────────────────── Bugs 11–18: text, search, styles

test("Bugs 11–18: hyperlink, insert_text, append_paragraphs, replace_paragraph/selection, search_replace, apply_style/set_style_format", async () => {
  // Bug 11: insert_hyperlink validates trimmed text/url, resets style to Normal, returns landedAt
  const { word, state } = makeDoc();
  await assert.rejects(() => exec(word, "word.insert_hyperlink", { text: "  ", url: "https://a.example" }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.insert_hyperlink", { text: "Docs", url: "  " }), (e) => e.code === CODES.INVALID);
  const link = await exec(word, "word.insert_hyperlink", { text: " Docs ", url: " https://a.example " });
  assert.equal(link.text, "Docs");
  assert.equal(link.url, "https://a.example");
  assert.equal(link.paragraph, 3);
  assert.equal(state.paragraphs[3].style, "Normal");

  // Bug 12: insert_text validates location/text/index, reports at.index (no +1) for after_selection
  await assert.rejects(() => exec(word, "word.insert_text", { text: "x", location: "bogus" }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.insert_text", { location: "end" }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.insert_text", { text: "x", location: "before_paragraph", index: -1 }), (e) => e.code === CODES.INVALID);
  const afterSel = await exec(word, "word.insert_text", { text: " added", location: "after_selection" });
  assert.equal(afterSel.paragraph, 1);

  // Bug 13: append_paragraphs validates non-empty array and splits newlines so every para gets style
  await assert.rejects(() => exec(word, "word.append_paragraphs", { paragraphs: "not-array" }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.append_paragraphs", { paragraphs: [] }), (e) => e.code === CODES.INVALID);
  const app = await exec(word, "word.append_paragraphs", { paragraphs: ["One\\nTwo", "Three"], style: "Quote" });
  assert.equal(app.appended, 3);
  assert.deepEqual(state.paragraphs.slice(-3).map((p) => [p.text, p.style]), [["One", "Quote"], ["Two", "Quote"], ["Three", "Quote"]]);

  // Bug 14: replace_paragraph validates index & text, parses keep_style via asBoolean, handles multiline
  await assert.rejects(() => exec(word, "word.replace_paragraph", { index: -1, text: "x" }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.replace_paragraph", { index: 0 }), (e) => e.code === CODES.INVALID);
  const repKeepFalse = await exec(word, "word.replace_paragraph", { index: 0, text: "H1\\nSub", keep_style: "false" });
  assert.equal(repKeepFalse.anchor, wordAnchor(0, "H1"));

  // Bug 15: replace_selection requires text, unescapes newlines, guards empty selection, uses selectionParagraph
  await assert.rejects(() => exec(word, "word.replace_selection", {}), (e) => e.code === CODES.INVALID);
  const repSel = await exec(word, "word.replace_selection", { text: "A\\nB" });
  assert.equal(repSel.after, "A\nB");
  assert.match(repSel.anchor, /^word:¶1#/);
  const { word: wEmptySel } = makeDoc({ selection: { text: "", style: "Normal", startIdx: 0, endIdx: 0 } });
  await assert.rejects(() => exec(wEmptySel, "word.replace_selection", { text: "x" }), (e) => e.code === CODES.NO_SELECTION);

  // Bugs 16 & 17: search_replace requires replace != null, caret -> fallback, multiline -> INVALID,
  // replaceLiteralCI immune to Turkish İ & regex metachars & empty query
  await assert.rejects(() => exec(word, "word.search_replace", { query: "Body" }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.search_replace", { query: "A\nB", replace: "C" }), (e) => e.code === CODES.INVALID);
  assert.deepEqual(replaceLiteralCI("Hello", "", "X", true), { text: "Hello", count: 0 });
  const turkish = replaceLiteralCI("İSTANBUL and istanbul", "istanbul", "$1$$", true);
  assert.equal(turkish.text, "İSTANBUL and $1$$");
  assert.equal(turkish.count, 1);

  // Bug 18: apply_style validation & set_style_format rejects List styles
  await assert.rejects(() => exec(word, "word.apply_style", { style: "  " }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.apply_style", { style: "Normal", target: "body" }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.apply_style", { style: "Normal", target: "paragraph", index: "0" }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.set_style_format", { style: "List Bullet", bold: true }), (e) => e.code === CODES.INVALID);
  assert.equal(await word.captureInverse({ verb: "word.set_style_format", args: { style: "List Bullet", bold: true } }), null);
});

// ─────────────────────────────────────────────────────── Bugs 19–28: tables, comments, sections, list, field, image

test("Bugs 19–28: insert_table cleanup, comments id=0, sectionsOf, merged table ops, insert_list/field/image", async () => {
  // Bug 19: insert_table location/index validation + orphan delete if style fails
  const { word: wTblFail, state: sTblFail } = makeDoc({ failTableStyle: true, asyncFailStyleBuiltIn: true });
  await assert.rejects(() => exec(wTblFail, "word.insert_table", { rows: 1, cols: 1, location: "bogus" }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(wTblFail, "word.insert_table", { rows: 1, cols: 1, location: "before_paragraph", index: -1 }), (e) => e.code === CODES.INVALID);
  const beforeCount = sTblFail.tables.length;
  await assert.rejects(() => exec(wTblFail, "word.insert_table", { rows: 1, cols: 1, style: "NonExistent" }), /unknown table style/);
  assert.equal(sTblFail.tables.length, beforeCount, "orphan table removed on style error");

  // Bug 20: insert_comment rejects string index, empty text, missing insertComment
  const { word } = makeDoc();
  await assert.rejects(() => exec(word, "word.insert_comment", { index: "1", text: "Hi" }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.insert_comment", { text: "  " }), (e) => e.code === CODES.INVALID);
  const { word: wNoComApi } = makeDoc({ noInsertComment: true });
  await assert.rejects(() => exec(wNoComApi, "word.insert_comment", { index: 0, text: "Hi" }), (e) => e.code === CODES.UNSUPPORTED);
  await assert.rejects(() => exec(wNoComApi, "word.insert_comment", { text: "Hi" }), (e) => e.code === CODES.UNSUPPORTED);

  // Bug 21: comment_id: 0 works across delete/reply/resolve & preview, empty args refused
  assert.equal(VERBS["word.delete_comment"].preview({ comment_id: 0 }), "Delete comment #0");
  await assert.rejects(() => exec(word, "word.delete_comment", {}), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.reply_comment", { text: "x" }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.resolve_comment", { resolved: true }), (e) => e.code === CODES.INVALID);
  const resZero = await exec(word, "word.resolve_comment", { comment_id: 0, resolved: true });
  assert.equal(resZero.comment_id, "0");
  const repZero = await exec(word, "word.reply_comment", { comment_id: 0, text: "Ack" });
  assert.equal(repZero.comment_id, "0");
  const delZero = await exec(word, "word.delete_comment", { comment_id: 0 });
  assert.equal(delZero.comment_id, "0");

  // Bug 22: update_headers_footers ignores null (never writes "null") & sectionsOf rejects non-integers
  const { word: wSec, state: sSec } = makeDoc();
  await assert.rejects(() => exec(wSec, "word.update_headers_footers", { header: null, footer: null }), (e) => e.code === CODES.INVALID);
  await exec(wSec, "word.update_headers_footers", { header: "New H", footer: null });
  assert.equal(sSec.sections[0].header.text, "New H");
  assert.equal(sSec.sections[0].footer.text, "F0");
  await assert.rejects(() => exec(wSec, "word.update_headers_footers", { header: "X", section: "0" }), (e) => e.code === CODES.INVALID);

  // Bugs 23, 24, 25: non-uniform merged table set_table_cell, add_table_row, delete_table_row + validation
  const { word: wMerged, state: sMerged } = makeDoc({
    tables: [
      {
        rowCount: 2,
        isUniform: false,
        throwOnValues: true,
        throwOnGetCell: true,
        cells: [
          [{ value: "Merged", shadingColor: "#FFFFFF", body: { font: { color: "Auto", bold: false, load() {} } } }],
          [
            { value: "C0", shadingColor: "#FFFFFF", body: { font: { color: "#000000", bold: false, load() {} } } },
            { value: "C1", shadingColor: "#FFFFFF", body: { font: { color: "#000000", bold: false, load() {} } } },
            { value: "C2", shadingColor: "#FFFFFF", body: { font: { color: "#000000", bold: false, load() {} } } },
          ],
        ],
      },
    ],
  });
  await assert.rejects(() => exec(wMerged, "word.set_table_cell", { table: -1, row: 0, col: 0, text: "x" }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(wMerged, "word.set_table_cell", { table: 0, row: "0", col: 0, text: "x" }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(wMerged, "word.set_table_cell", { table: 0, row: 0, col: 0 }), (e) => e.code === CODES.INVALID);
  const cellRes = await exec(wMerged, "word.set_table_cell", { table: 0, row: 1, col: 2, text_color: "Auto" });
  assert.equal(cellRes.text, "C2");
  assert.deepEqual(cellRes.changed, ["text colour"]);

  // Bug 24: add_table_row rejects non-array values, negative/OOB index, pads to target row length
  await assert.rejects(() => exec(wMerged, "word.add_table_row", { table: 0, values: "bad" }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(wMerged, "word.add_table_row", { table: 0, index: -1 }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(wMerged, "word.add_table_row", { table: 0, index: 5 }), (e) => e.code === CODES.BOUNDS);
  const addRow0 = await exec(wMerged, "word.add_table_row", { table: 0, index: 0, values: ["Only1"] });
  assert.deepEqual(addRow0.values, ["Only1"]);
  const addRowEnd = await exec(wMerged, "word.add_table_row", { table: 0, values: ["A"] });
  assert.deepEqual(addRowEnd.values, ["A", "", ""]);

  // Bug 25: delete_table_row requires integer index & uses row.delete() on non-uniform tables
  await assert.rejects(() => exec(wMerged, "word.delete_table_row", { table: 0, index: "0" }), (e) => e.code === CODES.INVALID);
  const delRow = await exec(wMerged, "word.delete_table_row", { table: 0, index: 1 });
  assert.equal(delRow.rows, 1);
  assert.ok(sMerged.log.some((l) => l.op === "row.delete" && l.rIdx === 1));

  // Bug 26: insert_list validates array/style/location, resets Normal, splits newlines, resolves after_selection
  await assert.rejects(() => exec(word, "word.insert_list", { items: "nope" }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.insert_list", { items: ["a"], style: "roman" }), (e) => e.code === CODES.INVALID);
  const listRes = await exec(word, "word.insert_list", { items: ["First\\nSecond"], style: "bullet", location: "after_selection" });
  assert.equal(listRes.items, 2);
  assert.equal(listRes.paragraph, 2);

  // Bug 27: insert_field validates location & guards insertField
  await assert.rejects(() => exec(word, "word.insert_field", { field: "page", location: "body" }), (e) => e.code === CODES.INVALID);
  const { word: wNoField } = makeDoc({ noInsertField: true });
  await assert.rejects(() => exec(wNoField, "word.insert_field", { field: "page", location: "selection" }), (e) => e.code === CODES.UNSUPPORTED);

  // Bug 28: insert_image validates width/height/location & strips whitespace/MIME params
  await assert.rejects(() => exec(word, "word.insert_image", { base64: "AA==", location: "middle" }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.insert_image", { base64: "AA==", width: 0 }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.insert_image", { base64: "AA==", height: 3000 }), (e) => e.code === CODES.INVALID);
  const { word: wImg, state: sImg } = makeDoc();
  await exec(wImg, "word.insert_image", { base64: "DATA:image/png;charset=utf-8;base64, A A \n = = ", width: 100 });
  assert.equal(sImg.log.at(-1).pic.b64, "AA==");
});

// ─────────────────────────────────────────────────────── Bugs 29–39: page setup, delete_range, tracked, format, heading, redline, CCs

test("Bugs 29–39: page setup custom Undo, delete_range final mark, tracked changes, format_paragraph, insert_heading, redline anchors/tracking, CCs", async () => {
  // Bug 29: set_page_setup case-insensitive, rejects array margins, ignores null margin, guards pageSetup, custom Undo
  const { word, state } = makeDoc();
  await assert.rejects(() => exec(word, "word.set_page_setup", { margins: [72] }), (e) => e.code === CODES.INVALID);
  const psRes = await exec(word, "word.set_page_setup", { orientation: "LANDSCAPE", paper_size: "A4", margins: { top: null, left: 36 } });
  assert.equal(psRes.orientation, "landscape");
  assert.equal(psRes.paper_size, "a4");
  assert.deepEqual(psRes.margins, { left: 36 });
  assert.equal(state.sections[0].pageSetup.topMargin, 72, "null margin entry was ignored, not coerced to 0");

  const { word: wNoPs } = makeDoc({ noPageSetup: true });
  await assert.rejects(() => exec(wNoPs, "word.set_page_setup", { orientation: "portrait" }), (e) => e.code === CODES.UNSUPPORTED);
  await assert.rejects(() => wNoPs.captureInverse({ verb: "word.set_page_setup", args: { orientation: "portrait" } }), (e) => e.code === CODES.UNSUPPORTED);

  const { word: wCustomPs, state: sCustomPs } = makeDoc();
  sCustomPs.sections[0].pageSetup.paperSize = "Custom";
  sCustomPs.sections[0].pageSetup.pageWidth = 500;
  sCustomPs.sections[0].pageSetup.pageHeight = 700;
  const invCustomPs = await wCustomPs.captureInverse({ verb: "word.set_page_setup", args: { paper_size: "a4" } });
  assert.equal(invCustomPs.args.per_section[0].page_width, 500);
  assert.equal(invCustomPs.args.per_section[0].page_height, 700);
  await exec(wCustomPs, invCustomPs.verb, invCustomPs.args);
  assert.equal(sCustomPs.sections[0].pageSetup.pageWidth, 500);

  // Bug 30: delete_range validates target strictly & clears final remaining paragraph mark cleanly
  await assert.rejects(() => exec(word, "word.delete_range", { target: "paragraphs", index: 0 }), (e) => e.code === CODES.INVALID);
  const { word: wOnePara, state: sOnePara } = makeDoc({ paragraphs: [{ text: "Only one", style: "Normal" }] });
  const delAll = await exec(wOnePara, "word.delete_range", { target: "paragraph", index: 0, count: 1 });
  assert.equal(sOnePara.paragraphs.length, 1);
  assert.equal(sOnePara.paragraphs[0].text, "");
  assert.match(delAll.note, /final paragraph mark/);

  // Bug 31: resolveTracked rejects string index, list_tracked_changes validates max & bad dates, set_track_changes requires mode
  await assert.rejects(() => exec(word, "word.accept_tracked_changes", { index: "0" }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.list_tracked_changes", { max: 0 }), (e) => e.code === CODES.INVALID);
  const tcList = await exec(word, "word.list_tracked_changes", { max: 10 });
  assert.equal(tcList.changes[0].date, "2026-12-02T12:00:00.000Z");
  assert.equal(tcList.changes[1].date, null);
  await assert.rejects(() => exec(word, "word.set_track_changes", { mode: null }), (e) => e.code === CODES.INVALID);

  // Bug 32: format_paragraph validates target/index/booleans/ranges/no-op
  await assert.rejects(() => exec(word, "word.format_paragraph", { target: "doc", bold: true }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.format_paragraph", { target: "paragraph", index: -1, bold: true }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.format_paragraph", { index: 0, font: "  " }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.format_paragraph", { index: 0, size: 0 }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.format_paragraph", { index: 0, space_before: -1 }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.format_paragraph", { index: 0, space_after: 1500 }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.format_paragraph", { index: 0, line_spacing: 0 }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.format_paragraph", { index: 0 }), (e) => e.code === CODES.INVALID);
  const fmtOk = await exec(word, "word.format_paragraph", {
    index: 0,
    bold: "true",
    italic: "false",
    underline: "true",
    font: "Georgia",
    size: 14,
    color: "#112233",
    space_before: 6,
    space_after: 12,
    line_spacing: 18,
  });
  assert.equal(fmtOk.ok, true);

  // Bugs 33 & 34: insert_heading async styleBuiltIn fallback, validation, newline normalization, landedAt + after_selection
  await assert.rejects(() => exec(word, "word.insert_heading", { level: 1 }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.insert_heading", { text: "H", location: "bogus" }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.insert_heading", { text: "H", location: "before_paragraph", index: -1 }), (e) => e.code === CODES.INVALID);
  const { word: wHeadAsync } = makeDoc({ asyncFailStyleBuiltIn: true });
  const hAfterSel = await exec(wHeadAsync, "word.insert_heading", { text: "Line1\\nLine2", level: 3, location: "after_selection" });
  assert.equal(hAfterSel.text, "Line1 Line2");
  assert.equal(hAfterSel.paragraph, 2);

  // Bugs 35, 36, 37: apply_redline_diff anchor segmentation, no blind-wipe, search error fallback, tracking hygiene
  // 1. Mid-paragraph footnote anchor: edit adjacent to \u0002 succeeds surgically without crossing anchor
  const { word: wMidAnchor, state: sMidAnchor } = makeDoc({
    paragraphs: [{ text: "Fee is $10\u0002 per month for cloud hosting.", style: "Normal", alignment: "Centered" }],
  });
  const rMid = await exec(wMidAnchor, "word.apply_redline_diff", { index: 0, new_text: "Fee is $20 per month for cloud hosting." });
  assert.equal(rMid.surgical, true);
  assert.equal(sMidAnchor.paragraphs[0].text, "Fee is $20\u0002 per month for cloud hosting.");

  // 2. Edit strictly after mid-paragraph anchor (tests leftFloor clamping!)
  const { word: wRightAnchor, state: sRightAnchor } = makeDoc({
    paragraphs: [{ text: "Alpha\u0002 old beta gamma.", style: "Normal", alignment: "Left" }],
  });
  const rRight = await exec(wRightAnchor, "word.apply_redline_diff", { index: 0, new_text: "Alpha new beta gamma." });
  assert.equal(rRight.surgical, true);
  assert.equal(sRightAnchor.paragraphs[0].text, "Alpha\u0002 new beta gamma.");

  // 3. Edit directly abutting right side of anchor (maxLeft === 0)
  const { word: wAbutAnchor, state: sAbutAnchor } = makeDoc({
    paragraphs: [{ text: "Note \u0002old term remains.", style: "Normal", alignment: "Left" }],
  });
  const rAbut = await exec(wAbutAnchor, "word.apply_redline_diff", { index: 0, new_text: "Note new term remains." });
  assert.equal(rAbut.surgical, true);
  assert.equal(sAbutAnchor.paragraphs[0].text, "Note \u0002new term remains.");

  // 4. Fallback refuses to blind-wipe anchors when edit crosses an anchor
  const { word: wCrossAnchor, state: sCrossAnchor } = makeDoc({
    paragraphs: [{ text: "Before\u0002After", style: "Normal" }],
  });
  await assert.rejects(
    () => exec(wCrossAnchor, "word.apply_redline_diff", { index: 0, new_text: "CompletelyDifferent" }),
    (e) => e.code === CODES.INVALID && /anchors/.test(e.message),
  );
  assert.equal(sCrossAnchor.paragraphs[0].text, "Before\u0002After");

  // 5. Search error falls back cleanly & restores alignment even when beforeStyle is falsy
  const { word: wSearchErr, state: sSearchErr } = makeDoc({
    paragraphs: [{ text: "Original clause here.", style: "", alignment: "Centered" }],
    throwOnParaSearch: true,
  });
  const rFb = await exec(wSearchErr, "word.apply_redline_diff", { index: 0, new_text: "Revised clause here." });
  assert.equal(rFb.surgical, false);
  assert.equal(sSearchErr.paragraphs[0].alignment, "Centered");

  // 6. Tracking hygiene: no-op never toggles changeTrackingMode; WordApi < 1.4 probe returns false; no double-wrap
  const { word: wTrackNoop, state: sTrackNoop } = makeDoc();
  wTrackNoop.setTrackEdits(true);
  const rNoop = await exec(wTrackNoop, "word.apply_redline_diff", { index: 1, new_text: "Body paragraph." });
  assert.equal(rNoop.changed, false);
  assert.equal(rNoop.tracked, false);
  assert.deepEqual(sTrackNoop.trackingChanges, []);

  // Even when setTrackEdits(true) is ON, apply_redline_diff toggles tracking ONCE (TrackAll -> Off, length 2)
  const rOnce = await exec(wTrackNoop, "word.apply_redline_diff", { index: 1, new_text: "Body updated." });
  assert.equal(rOnce.tracked, true);
  assert.deepEqual(sTrackNoop.trackingChanges, ["TrackAll", "Off"]);

  // WordApi < 1.4 throwing on doc.load("changeTrackingMode") degrades gracefully
  const { word: wOldApi } = makeDoc({ throwOnTrackLoad: true });
  const rOld = await exec(wOldApi, "word.apply_redline_diff", { index: 1, new_text: "Updated." });
  assert.equal(rOld.tracked, false);

  // OOB index in apply_redline_diff
  await assert.rejects(() => exec(wOldApi, "word.apply_redline_diff", { index: 99, new_text: "X" }), (e) => e.code === CODES.BOUNDS);

  // Bug 38: fill_content_controls rejects arrays & restores duplicate-tagged controls via by_id
  await assert.rejects(() => exec(word, "word.fill_content_controls", { values: ["a"] }), (e) => e.code === CODES.INVALID);
  assert.equal(await word.captureInverse({ verb: "word.fill_content_controls", args: { values: ["a"] } }), null);
  const invDup = await word.captureInverse({ verb: "word.fill_content_controls", args: { values: { Clause: "Unified" } } });
  assert.deepEqual(invDup, { verb: "word.fill_content_controls", args: { by_id: { "10": "First value", "11": "Second value" } } });
  await exec(word, "word.fill_content_controls", { values: { Clause: "Unified" } });
  assert.deepEqual(state.contentControls.map((c) => c.text), ["Unified", "Unified"]);
  const undoneDup = await exec(word, invDup.verb, invDup.args);
  assert.equal(undoneDup.updated_count, 2);
  assert.deepEqual(state.contentControls.map((c) => c.text), ["First value", "Second value"]);
  const missingById = await exec(word, "word.fill_content_controls", { by_id: { "999": "X" } });
  assert.deepEqual(missingById.missing, ["999"]);

  // Bug 39: insert_content_control validates location, honors "selection" before index, uses getRange("Content")
  await assert.rejects(() => exec(word, "word.insert_content_control", { tag: "t", location: "bogus" }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.insert_content_control", { tag: "t", location: "before_paragraph", index: -1 }), (e) => e.code === CODES.INVALID);
  const ccSelOverIdx = await exec(word, "word.insert_content_control", { tag: "selTag", location: "selection", index: 0, text: "Selected" });
  assert.equal(ccSelOverIdx.paragraph, undefined);
  await exec(word, "word.insert_content_control", { tag: "pTag", index: 0 });
  assert.ok(state.log.some((l) => l.op === "para.getRange" && l.scope === "Content"));
});

// ─────────────────────────────────────────────────────── Bugs 40–50: bookmarks, fields, tables, audit, review, section, adapter, Undo

test("Bugs 40–50: bookmarks, header/footer fields, table styling/columns/merge, audit, review_matrix, read_section, properties, adapter, Undo", async () => {
  // Bug 40: add_bookmark trims before sanitizing & uses Content; list_bookmarks uses includeHidden=false
  const { word, state } = makeDoc();
  const bmAdd = await exec(word, "word.add_bookmark", { name: "  Section 1  ", index: 0 });
  assert.equal(bmAdd.name, "Section_1");
  assert.ok(state.log.some((l) => l.op === "insertBookmark" && l.scope === "Content"));
  await exec(word, "word.list_bookmarks");
  assert.ok(state.log.some((l) => l.op === "getBookmarks" && l.includeHidden === false && l.includeCustom === true));

  // Bug 41: read_fields reads section Primary header/footer fields and returns total & truncated
  const manyFields = Array.from({ length: 101 }, (_, i) => ({ code: `F${i}`, result: { text: `${i}` } }));
  const { word: wFields } = makeDoc({
    fields: [{ code: "TOC", result: { text: "Contents" } }],
    headerFields: [{ code: "TITLE", result: { text: "Annual Report" } }],
    footerFields: [{ code: "PAGE", result: "1" }, { code: "NUMPAGES", result: undefined }],
  });
  const fRes = await exec(wFields, "word.read_fields");
  assert.equal(fRes.total, 4);
  assert.equal(fRes.truncated, false);
  assert.equal(fRes.fields[1].location, "header");
  assert.equal(fRes.fields[1].section, 0);
  assert.equal(fRes.fields[2].location, "footer");

  const { word: wFieldsTrunc } = makeDoc({ fields: manyFields });
  const fTrunc = await exec(wFieldsTrunc, "word.read_fields");
  assert.equal(fTrunc.total, 101);
  assert.equal(fTrunc.truncated, true);
  assert.equal(fTrunc.fields.length, 100);

  const { word: wFieldsErr } = makeDoc({
    sections: [{ header: { text: "", throwFields: true }, footer: { text: "" }, pageSetup: {} }],
  });
  assert.equal((await exec(wFieldsErr, "word.read_fields")).total, 1);

  // Bug 42: style_table validates empty style, isolates vertically merged rows, resets odd body rows on band_fill
  await assert.rejects(() => exec(word, "word.style_table", { table: 0, style: "   " }), (e) => e.code === CODES.INVALID);
  const { word: wBand, state: sBand } = makeDoc({
    tables: [
      {
        rowCount: 4,
        isUniform: true,
        failRowCells: new Set([3]),
        values: [["H"], ["R1"], ["R2"], ["R3"]],
        cells: [
          [{ value: "H", shadingColor: "#FFFFFF", body: { font: { color: "#000000", bold: false, load() {} } } }],
          [{ value: "R1", shadingColor: "#ABCDEF", body: { font: { color: "#000000", bold: false, load() {} } } }],
          [{ value: "R2", shadingColor: "#FFFFFF", body: { font: { color: "#000000", bold: false, load() {} } } }],
          [{ value: "R3", shadingColor: "#FFFFFF", body: { font: { color: "#000000", bold: false, load() {} } } }],
        ],
      },
    ],
  });
  await exec(wBand, "word.style_table", { table: 0, header_fill: "#112233", header_bold: "true", band_fill: "#F0F0F0", text_color: "#222222", style: "Grid Table 1" });
  assert.equal(sBand.tables[0].cells[1][0].shadingColor, "#FFFFFF", "odd body row reset to white");
  assert.equal(sBand.tables[0].cells[2][0].shadingColor, "#F0F0F0", "even body row shaded");

  // Bug 43: add_table_column defaults null position to End, rejects non-array values, >rows values, and non-uniform tables
  await exec(word, "word.add_table_column", { table: 0, position: null });
  await assert.rejects(() => exec(word, "word.add_table_column", { table: 0, values: "bad" }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.add_table_column", { table: 0, values: ["1", "2", "3"] }), (e) => e.code === CODES.INVALID);
  const { word: wNonUniCol } = makeDoc({
    tables: [{ rowCount: 2, isUniform: false, throwOnValues: true, cells: [[{ value: "A" }], [{ value: "B" }, { value: "C" }]] }],
  });
  await assert.rejects(() => exec(wNonUniCol, "word.add_table_column", { table: 0 }), (e) => e.code === CODES.INVALID);

  // Bug 44: merge_table_cells rejects null/""/boolean coords, validates every row tr..br, requires WordApi 1.4
  assert.deepEqual(VERBS["word.merge_table_cells"].requires, { set: "WordApi", version: "1.4" });
  await assert.rejects(() => exec(word, "word.merge_table_cells", { table: 0, top_row: null, left_col: 0, bottom_row: 1, right_col: 1 }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.merge_table_cells", { table: 0, top_row: true, left_col: 0, bottom_row: 1, right_col: 1 }), (e) => e.code === CODES.INVALID);
  const { word: wMidRagged } = makeDoc({
    tables: [
      {
        rowCount: 3,
        isUniform: false,
        throwOnValues: true,
        cells: [[{ value: "a" }, { value: "b" }], [{ value: "c" }], [{ value: "d" }, { value: "e" }]],
      },
    ],
  });
  await assert.rejects(
    () => exec(wMidRagged, "word.merge_table_cells", { table: 0, top_row: 0, left_col: 0, bottom_row: 2, right_col: 1 }),
    (e) => e.code === CODES.BOUNDS && /row 2/.test(e.message),
  );

  // Bug 45: readTableData isolates vertically merged rows & tableAt rejects non-integer table index
  const { word: wVertMerge } = makeDoc({
    tables: [
      {
        rowCount: 2,
        isUniform: false,
        throwOnValues: true,
        failRowCells: new Set([1]),
        cells: [[{ value: "Top" }], [{ value: "Merged" }]],
      },
    ],
  });
  const vmRead = await exec(wVertMerge, "word.read_tables");
  assert.deepEqual(vmRead.tables[0].values, [["Top"], []]);
  await assert.rejects(() => exec(word, "word.style_table", { table: -1, header_bold: true }), (e) => e.code === CODES.INVALID);

  // Bug 46: document_audit strips \f/\u0007, matches Heading2 (no space), flags initial Heading 2+ skip
  const { word: wAudit } = makeDoc({
    paragraphs: [
      { text: "\f", style: "Normal" },
      { text: "\u0007", style: "Normal" },
      { text: "Subheading first", style: "Heading2" },
      { text: "Hello\u0002 world\u0007", style: "Normal" },
    ],
  });
  const audit = await exec(wAudit, "word.document_audit");
  assert.equal(audit.empty_paragraphs, 0, "page break and cell marker are not bogus empty paragraphs");
  assert.equal(audit.words, 4);
  assert.equal(audit.heading_skips.length, 1);
  assert.equal(audit.heading_skips[0].from, "start");

  // Bug 47: review_matrix exposes availability & truncation flags, cleans control chars, formats ISO dates
  const rev = await exec(word, "word.review_matrix");
  assert.equal(rev.comments_available, true);
  assert.equal(rev.tracked_changes_available, true);
  assert.equal(rev.comments_truncated, false);
  assert.equal(rev.revisions_truncated, false);
  assert.equal(rev.revisions[0].text, "Added text\nline2");
  assert.equal(rev.revisions[0].date, "2026-12-02T12:00:00.000Z");
  assert.equal(rev.revisions[1].date, null);
  assert.equal(rev.comments[0].date, "2026-12-01T10:00:00.000Z");
  assert.equal(rev.comments[1].date, null);

  // Bug 48: read_section sets end_index to last returned + section_end_index, clips oversized 1st para, trims heading; set_properties skips null & rejects {}
  const { word: wBigSec } = makeDoc({
    paragraphs: [
      { text: "  Oversized  ", style: "Heading1" },
      { text: "A".repeat(13000), style: "Normal" },
      { text: "After", style: "Normal" },
    ],
  });
  await assert.rejects(() => exec(wBigSec, "word.read_section", { index: -1 }), (e) => e.code === CODES.INVALID);
  const bigFirst = await exec(wBigSec, "word.read_section", { index: 1 });
  assert.equal(bigFirst.truncated, true);
  assert.equal(bigFirst.paragraphs[0].text.length, 12000);
  assert.equal(bigFirst.end_index, 1);
  assert.equal(bigFirst.section_end_index, 2);
  const trimmedHeading = await exec(wBigSec, "word.read_section", { heading: "  oversized  " });
  assert.equal(trimmedHeading.level, 1);
  assert.equal(trimmedHeading.end_index, 0);
  assert.equal(trimmedHeading.section_end_index, 2);

  await assert.rejects(() => exec(word, "word.set_properties", {}), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(word, "word.set_properties", { title: null }), (e) => e.code === CODES.INVALID);
  const propUpd = await exec(word, "word.set_properties", { title: "Updated", author: null });
  assert.deepEqual(propUpd.updated, ["title"]);
  assert.equal(state.properties.author, "Ann");

  // Bug 49: snapshot SharePoint URL decode + track_changes, navigate re-anchor when index >= length,
  // execute validates BEFORE toggling tracking & serializes concurrent writes, selectionParagraph getLast fallback
  const { word: wSp, state: sSp } = makeDoc({
    documentUrl: "https://contoso.sharepoint.com/sites/eng/Shared%20Documents/Q4%20Report.docx?d=w123&web=1",
    changeTrackingMode: "TrackAll",
  });
  const spSnap = await wSp.snapshot();
  assert.equal(spSnap.data.title, "Q4 Report.docx");
  assert.equal(spSnap.data.track_changes, "TrackAll");

  const { word: wBadUrl } = makeDoc({ documentUrl: "https://contoso.example/docs/%E0%A4%A.docx" });
  assert.equal((await wBadUrl.snapshot()).data.title, "%E0%A4%A.docx");
  const { word: wSlashUrl } = makeDoc({ documentUrl: "/" });
  assert.equal((await wSlashUrl.snapshot()).data.title, "document");

  // navigate re-anchors even when index >= paragraphs.length
  await wSp.navigate(wordAnchor(10, "Tail paragraph."));
  assert.equal(sSp.log.at(-1).text, "Tail paragraph.");

  // execute validates BEFORE toggling tracking
  const { word: wTrackVal, state: sTrackVal } = makeDoc();
  wTrackVal.setTrackEdits(true);
  await assert.rejects(() => exec(wTrackVal, "word.insert_text", { location: "bogus", text: "x" }), (e) => e.code === CODES.INVALID);
  assert.deepEqual(sTrackVal.trackingChanges, [], "invalid call never toggled changeTrackingMode");

  // concurrent mutating execute calls serialize cleanly
  const order = [];
  const { word: wConc } = makeDoc({
    onSync: async (n) => {
      if (n === 1) await new Promise((r) => setTimeout(r, 15));
      order.push(n);
    },
  });
  await Promise.all([
    exec(wConc, "word.insert_page_break"),
    exec(wConc, "word.insert_page_break"),
  ]);
  assert.deepEqual(order, [1, 2]);

  // selectionParagraph with getFirst/getLast (non-OrNullObject) and multi-paragraph selection
  const { word: wMultiSel } = makeDoc({
    useGetFirstLast: true,
    selection: { text: "Body\nTail", style: "", startIdx: 1, endIdx: 2 },
  });
  assert.equal(await wMultiSel.captureInverse({ verb: "word.replace_selection", args: { text: "X" } }), null);
  assert.equal(await wMultiSel.captureInverse({ verb: "word.apply_style", args: { style: "Normal" } }), null);

  // Bug 50: Undo fixes
  // 1. replace_selection Undo snapshots single paragraph (no "FinalDraft" duplication)
  const { word: wUndo } = makeDoc();
  const invSel = await wUndo.captureInverse({ verb: "word.replace_selection", args: { text: "Final" } });
  assert.deepEqual(invSel, { verb: "word.replace_paragraph", args: { index: 1, text: "Body paragraph.", keep_style: true } });

  // 2. search_replace Undo preserves matched original casing AND handles "" deletions
  const { word: wCase } = makeDoc({ paragraphs: [{ text: "ACME Corp Policy", style: "Normal" }] });
  const invCase = await wCase.captureInverse({ verb: "word.search_replace", args: { query: "acme", replace: "Beta" } });
  assert.deepEqual(invCase, { verb: "word.search_replace", args: { query: "Beta", replace: "ACME", all: false } });
  const invDel = await wCase.captureInverse({ verb: "word.search_replace", args: { query: "ACME ", replace: "" } });
  assert.deepEqual(invDel, { verb: "word.replace_paragraph", args: { index: 0, text: "ACME Corp Policy", keep_style: true } });

  // 3. resolve_comment Undo uses change.result.before via completeInverse & asBoolean
  assert.equal(await wUndo.captureInverse({ verb: "word.resolve_comment", args: {} }), null);
  const invResInit = await wUndo.captureInverse({ verb: "word.resolve_comment", args: { comment_id: 0, resolved: "false" } });
  assert.deepEqual(invResInit, { verb: "word.resolve_comment", args: { comment_id: "0", resolved: true } });
  assert.deepEqual(
    wUndo.completeInverse({ verb: "word.resolve_comment", args: { comment_id: 0 }, result: { comment_id: "0", before: true } }),
    { verb: "word.resolve_comment", args: { comment_id: "0", resolved: true } },
  );

  // 4. set_style_format & set_table_cell Undo handle "Auto"/"" colors
  const invStyleAuto = await wUndo.captureInverse({ verb: "word.set_style_format", args: { style: "Heading 1", color: "#112233" } });
  assert.equal(invStyleAuto.args.color, "Auto");
  await exec(wUndo, invStyleAuto.verb, invStyleAuto.args);

  const invCellAuto = await wUndo.captureInverse({ verb: "word.set_table_cell", args: { table: 0, row: 0, col: 0, text: "X", text_color: "#FF0000" } });
  assert.equal(invCellAuto.args.text_color, "Auto");
  const invCellEmpty = await wUndo.captureInverse({ verb: "word.set_table_cell", args: { table: 0, row: 1, col: 0, text: "X", text_color: "#FF0000" } });
  assert.equal(invCellEmpty.args.text_color, "Auto");

  // 5. insert_text & append_paragraphs Undo split \r\n|\r|\n and guard non-array
  assert.equal(await wUndo.captureInverse({ verb: "word.append_paragraphs", args: { paragraphs: "bad" } }), null);
  const invCrLf = await wUndo.captureInverse({ verb: "word.append_paragraphs", args: { paragraphs: ["a\r\nb\rc"] } });
  assert.equal(invCrLf.args.count, 3);
  assert.equal(await wUndo.captureInverse({ verb: "word.insert_text", args: { location: "end" } }), null);
  const invTextCr = await wUndo.captureInverse({ verb: "word.insert_text", args: { text: "a\r\nb", location: "end" } });
  assert.equal(invTextCr.args.count, 2);

  // 6. add_table_row, delete_table_row, replace_paragraph, insert_heading, insert_list captureInverse invalid args return null
  assert.equal(await wUndo.captureInverse({ verb: "word.replace_paragraph", args: { index: -1, text: "x" } }), null);
  assert.equal(await wUndo.captureInverse({ verb: "word.add_table_row", args: { table: 0, index: -1 } }), null);
  assert.equal(await wUndo.captureInverse({ verb: "word.add_table_row", args: { table: 0, index: 99 } }), null);
  assert.equal(await wUndo.captureInverse({ verb: "word.delete_table_row", args: { table: 0, index: "0" } }), null);
  assert.equal(await wUndo.captureInverse({ verb: "word.insert_heading", args: { text: "H", location: "bogus" } }), null);
  assert.equal(await wUndo.captureInverse({ verb: "word.insert_list", args: { items: "bad" } }), null);
  assert.equal(await wUndo.captureInverse({ verb: "word.insert_list", args: { items: ["a"], location: "bogus" } }), null);
});

test("Additional edge-case & branch coverage across all 50 Word fixes", async () => {
  // 1. Date instances in safeIsoDate (review_matrix & list_tracked_changes)
  const { word: wDates } = makeDoc({
    comments: [{ id: "d1", content: "Hi", authorName: "A", resolved: false, creationDate: new Date("2026-12-03T00:00:00Z") }],
    trackedChanges: [{ type: "Added", text: "X", author: "B", date: new Date("2026-12-04T00:00:00Z") }],
  });
  const revDates = await exec(wDates, "word.review_matrix");
  assert.equal(revDates.comments[0].date, "2026-12-03T00:00:00.000Z");
  assert.equal(revDates.revisions[0].date, "2026-12-04T00:00:00.000Z");

  // 2. read_document_stats with undefined tables.items, comments.items, and throwing getComments; read_fields with undefined items
  const wSparse = createWordAdapter({
    Word: {
      async run(fn) {
        return fn({
          document: {
            body: {
              paragraphs: { items: [{ text: "Hi", style: "Normal" }], load() {} },
              tables: { items: undefined, load() {} },
              fields: { items: undefined, load() {} },
              getComments: () => ({ items: undefined, load() {} }),
            },
          },
          async sync() {},
        });
      },
    },
  });
  const stSparse = await exec(wSparse, "word.read_document_stats");
  assert.equal(stSparse.tables, 0);
  assert.equal(stSparse.comments, 0);
  assert.equal((await exec(wSparse, "word.read_fields")).total, 0);

  const wThrowCom = createWordAdapter({
    Word: {
      async run(fn) {
        return fn({
          document: {
            body: {
              paragraphs: { items: [{ text: "Hi", style: "Normal" }], load() {} },
              getComments() { throw new Error("comments failed"); },
            },
          },
          async sync() {},
        });
      },
    },
  });
  assert.equal("comments" in (await exec(wThrowCom, "word.read_document_stats")), false);

  // 3. list_comments isolated replyCols sync failure
  const { word: wReplySyncFail } = makeDoc({
    onSync(n) {
      if (n === 3) throw new Error("reply sync failed");
    },
  });
  const lcRes = await exec(wReplySyncFail, "word.list_comments");
  assert.equal(lcRes.comments.length, 1);

  // 4. replace_selection with undefined sel.text, selectionParagraph with no paragraphs & undefined text
  const { word: wUndefSel } = makeDoc({ noSelectionParagraphs: true, selection: { text: undefined, style: "Normal" } });
  await assert.rejects(() => exec(wUndefSel, "word.replace_selection", { text: "x" }), (e) => e.code === CODES.NO_SELECTION);
  const resInsNoPara = await exec(wUndefSel, "word.insert_text", { text: "x", location: "after_selection" });
  assert.equal(resInsNoPara.paragraph, undefined);

  // 5. delete_comment by exact text (no comment_id), insert_list all-blank items
  const { word: wDelText } = makeDoc();
  const dtRes = await exec(wDelText, "word.delete_comment", { text: "Zero-id comment" });
  assert.equal(dtRes.deleted, true);
  await assert.rejects(() => exec(wDelText, "word.insert_list", { items: ["   ", ""] }), (e) => e.code === CODES.INVALID);

  // 6. insert_table orphan cleanup when BOTH style sync AND cleanup sync fail
  const { word: wTblCleanupErr } = makeDoc({
    failTableStyle: true,
    onSync(n) {
      if (n >= 5) throw new Error("cleanup sync failed");
    },
  });
  await assert.rejects(() => exec(wTblCleanupErr, "word.insert_table", { rows: 1, cols: 1, style: "BadStyle" }), /unknown table style/);

  // 7. add_table_row on a 0-row table falls back to cols
  const wZeroRowTbl = createWordAdapter({
    Word: {
      async run(fn) {
        return fn({
          document: {
            body: {
              tables: {
                items: [{ rowCount: 0, isUniform: true, values: [], load() {}, addRows() {} }],
                load() {},
              },
            },
          },
          async sync() {},
        });
      },
    },
  });
  assert.deepEqual((await exec(wZeroRowTbl, "word.add_table_row", { table: 0 })).values, []);

  // 8. delete_range deletesAll fallback to insertText("", "Replace") when paragraph lacks .clear()
  const paraNoClear = { text: "Sole", insertText(t) { this.text = t; }, delete() {}, load() {} };
  const wNoClear = createWordAdapter({
    Word: {
      async run(fn) {
        return fn({
          document: { body: { paragraphs: { items: [paraNoClear], load() {} } } },
          async sync() {},
        });
      },
    },
  });
  const delNoClear = await exec(wNoClear, "word.delete_range", { target: "paragraph", index: 0 });
  assert.equal(paraNoClear.text, "");
  assert.match(delNoClear.note, /final paragraph mark/);

  // 9. style_table with explicit table index, header_bold: true alone, header_text_color alone, undefined rows/cells items
  const { word: wStyleTbl } = makeDoc();
  assert.equal((await exec(wStyleTbl, "word.style_table", { table: 0, header_bold: true })).table, 0);
  assert.equal((await exec(wStyleTbl, "word.style_table", { table: 0, header_text_color: "#112233" })).table, 0);
  const wUndefRowCells = createWordAdapter({
    Word: {
      async run(fn) {
        return fn({
          document: {
            body: {
              tables: {
                items: [
                  { rowCount: 1, isUniform: true, values: [["a"]], load() {}, rows: { items: undefined, load() {} } },
                  { rowCount: 1, isUniform: true, values: [["a"]], load() {}, rows: { items: [{ cells: { items: undefined, load() {} } }], load() {} } },
                ],
                load() {},
              },
            },
          },
          async sync() {},
        });
      },
    },
  });
  assert.equal((await exec(wUndefRowCells, "word.style_table", { table: 0, header_bold: true })).ok, true);
  assert.equal((await exec(wUndefRowCells, "word.style_table", { table: 1, header_bold: true })).ok, true);

  // 10. restoreShape isolated numbering sync error
  let failListSync = false;
  const pList = {
    text: "Item",
    style: "Normal",
    alignment: "Left",
    list: { id: "L1", level: 0 },
    load() {},
    insertText(t) { this.text = t; this.list = null; return { style: "Normal", load() {} }; },
    attachToList() { failListSync = true; },
    get listItemOrNullObject() { return this.list ? { isNullObject: false, level: this.list.level, load() {} } : { isNullObject: true, load() {} }; },
    get listOrNullObject() { return this.list ? { isNullObject: false, id: this.list.id, load() {} } : { isNullObject: true, load() {} }; },
  };
  const wListErr = createWordAdapter({
    Word: {
      async run(fn) {
        return fn({
          document: { body: { paragraphs: { items: [pList], load() {} } }, load() {} },
          async sync() {
            if (failListSync) {
              failListSync = false;
              throw new Error("attachToList rejected");
            }
          },
        });
      },
    },
  });
  const repList = await exec(wListErr, "word.replace_paragraph", { index: 0, text: "Updated" });
  assert.match(repList.note, /list numbering/);

  // 11. apply_redline_diff: two close edits separated by an anchor are NOT merged across the anchor;
  // plus paragraph disappearing between pre-check and doEdit throws BOUNDS
  const { word: wBridgeAnchor, state: sBridgeAnchor } = makeDoc({
    paragraphs: [{ text: "Change alpha and\u0002 beta here.", style: "Normal" }],
  });
  const rBridge = await exec(wBridgeAnchor, "word.apply_redline_diff", { index: 0, new_text: "Change ALPHA and BETA here." });
  assert.equal(rBridge.surgical, true);
  assert.equal(rBridge.edits, 2, "edits on opposite sides of an anchor stay separate hunks");
  assert.equal(sBridgeAnchor.paragraphs[0].text, "Change ALPHA and\u0002 BETA here.");

  let shrinkRuns = 0;
  const shrinkParas = [{ text: "Old text", style: "Normal", load() {} }];
  const wShrink = createWordAdapter({
    Word: {
      async run(fn) {
        shrinkRuns += 1;
        if (shrinkRuns === 2) shrinkParas.length = 0;
        return fn({
          document: { body: { paragraphs: { items: shrinkParas, load() {} } } },
          async sync() {},
        });
      },
    },
  });
  await assert.rejects(() => exec(wShrink, "word.apply_redline_diff", { index: 0, new_text: "New text", track: false }), (e) => e.code === CODES.BOUNDS);

  // 12. insert_content_control OOB index without location; read_section missing heading
  const { word: wMisc } = makeDoc();
  await assert.rejects(() => exec(wMisc, "word.insert_content_control", { tag: "t", index: 99 }), (e) => e.code === CODES.BOUNDS);
  await assert.rejects(() => exec(wMisc, "word.read_section", { heading: "NonExistentHeading" }), (e) => e.code === CODES.INVALID);

  // 13. captureInverse replace_selection run failure -> null; fill_content_controls two keys matching same id -> by_id;
  // completeInverse resolve_comment falls back to change.args.comment_id
  const wThrowRun = createWordAdapter({ Word: { async run() { throw new Error("boom"); } } });
  assert.equal(await wThrowRun.captureInverse({ verb: "word.replace_selection", args: { text: "x" } }), null);

  const { word: wSameId } = makeDoc({
    contentControls: [{ id: 7, tag: "TagA", title: "TitleA", text: "Orig" }],
  });
  const invSameId = await wSameId.captureInverse({ verb: "word.fill_content_controls", args: { values: { TagA: "X", TitleA: "Y" } } });
  assert.deepEqual(invSameId, { verb: "word.fill_content_controls", args: { by_id: { "7": "Orig" } } });

  assert.deepEqual(
    wSameId.completeInverse({ verb: "word.resolve_comment", args: { comment_id: "c9" }, result: { before: false } }),
    { verb: "word.resolve_comment", args: { comment_id: "c9", resolved: false } },
  );

  // 14. Remaining branch checks: by_id with null val & title-only control, read_fields undefined edge items,
  // add_table_column default table in error messages, resolve_comment captureInverse default resolved,
  // set_table_cell text: null, format_paragraph invalid align with valid index, add_footnote invalid index
  const { word: wByIdEdge } = makeDoc({
    contentControls: [{ id: 5, tag: "", title: "OnlyTitle", text: "old" }],
    headerFields: undefined,
  });
  const byIdEdge = await exec(wByIdEdge, "word.fill_content_controls", { by_id: { "5": null } });
  assert.equal(byIdEdge.updated[0].tag, "OnlyTitle");
  assert.equal(byIdEdge.updated[0].value, "");

  const wEdgeFieldsUndef = createWordAdapter({
    Word: {
      async run(fn) {
        return fn({
          document: {
            body: { fields: { items: [], load() {} } },
            sections: {
              items: [{
                getHeader: () => ({ fields: { items: undefined, load() {} } }),
                getFooter: () => ({ fields: undefined }),
              }],
              load() {},
            },
          },
          async sync() {},
        });
      },
    },
  });
  assert.equal((await exec(wEdgeFieldsUndef, "word.read_fields")).total, 0);

  const { word: wColDef } = makeDoc({
    tables: [{ rowCount: 1, isUniform: false, throwOnValues: true, cells: [[{ value: "A" }]] }],
  });
  await assert.rejects(() => exec(wColDef, "word.add_table_column", { table: 0 }), (e) => e.code === CODES.INVALID);
  const { word: wColOver } = makeDoc();
  await assert.rejects(() => exec(wColOver, "word.add_table_column", { table: 0, values: ["1", "2", "3"] }), (e) => e.code === CODES.INVALID);

  const invResDef = await wColOver.captureInverse({ verb: "word.resolve_comment", args: { comment_id: "c1" } });
  assert.equal(invResDef.args.resolved, false);

  await assert.rejects(() => exec(wColOver, "word.set_table_cell", { table: 0, row: 0, col: 0, text: null }), (e) => e.code === CODES.INVALID);
  const nullCell = await exec(wColOver, "word.set_table_cell", { table: 0, row: 0, col: 0, text: null, fill: "#112233" });
  assert.equal(nullCell.text, "H1");

  await assert.rejects(() => exec(wColOver, "word.format_paragraph", { index: 0, align: "skewed" }), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(wColOver, "word.add_footnote", { text: "fn", index: -1 }), (e) => e.code === CODES.INVALID);
});
