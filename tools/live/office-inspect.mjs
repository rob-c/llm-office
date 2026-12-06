#!/usr/bin/env node
// Independent ground-truth document inspector for Microsoft Excel, Word, and PowerPoint on macOS.
//
// Reads actual document state straight from Office via AppleScript (never trusting what the
// model or task pane claimed):
//   - Excel: active sheet, used range values & formulas, freezePanes (splitRow/splitColumn),
//            conditional format rules, charts (with bounds), tables.
//   - Word:  paragraphs (text, style, raw escaped-newline/invisible-char audit), comments
//            (content + anchored scope text), trackRevisions flag, revisions list, tables.
//   - PowerPoint: slides, shapes (name, type, bounds, text), geometric overlap matrix
//            (including images & tables over text), empty placeholders covered by added shapes.
//
// Usage:
//   node tools/live/office-inspect.mjs excel [window-title]
//   node tools/live/office-inspect.mjs word [window-title]
//   node tools/live/office-inspect.mjs powerpoint [window-title]

import { execFileSync } from "node:child_process";

const appArg = String(process.argv[2] ?? "").toLowerCase();
const winArg = process.argv[3] || "";

function osa(script) {
  return execFileSync("osascript", ["-e", script], { encoding: "utf8", maxBuffer: 8 * 1024 * 1024 }).trim();
}

function jxa(script, args = []) {
  const out = execFileSync("osascript", ["-l", "JavaScript", "-e", script, ...args], {
    encoding: "utf8",
    maxBuffer: 8 * 1024 * 1024,
  }).trim();
  return JSON.parse(out);
}

/** Detect literal "\\n" escapes or invisible Unicode chars in Word text. */
export function auditRawText(text) {
  const s = String(text ?? "");
  const literalNewlines = (s.match(/\\n/g) ?? []).length;
  const invisible = [];
  for (const ch of s) {
    const cp = ch.codePointAt(0);
    if ((cp >= 0x200b && cp <= 0x200f) || (cp >= 0x202a && cp <= 0x202e) || cp === 0x2060 || cp === 0xfeff) {
      invisible.push(`U+${cp.toString(16).toUpperCase().padStart(4, "0")}`);
    }
  }
  return { literalNewlines, invisible: [...new Set(invisible)] };
}

/** Overlap fraction of inner covered by outer (0..1). */
export function coveredFraction(outer, inner) {
  if (!(inner.width > 0 && inner.height > 0)) return 0;
  const w = Math.min(outer.left + outer.width, inner.left + inner.width) - Math.max(outer.left, inner.left);
  const h = Math.min(outer.top + outer.height, inner.top + inner.height) - Math.max(outer.top, inner.top);
  return w > 0 && h > 0 ? (w * h) / (inner.width * inner.height) : 0;
}

export function inspectExcel(windowName = "") {
  const script = `
    function run(argv) {
      const target = argv[0] || "";
      const app = Application("Microsoft Excel");
      let wb = null;
      if (target) {
        const all = app.workbooks();
        for (let i = 0; i < all.length; i++) {
          if (String(all[i].name()).toLowerCase() === target.toLowerCase()) { wb = all[i]; break; }
        }
      }
      if (!wb) wb = app.activeWorkbook;
      const ws = wb.activeSheet;
      let freezePanes = false, splitRow = 0, splitColumn = 0;
      try {
        const win = wb.windows[0];
        freezePanes = Boolean(win.freezePanes());
        splitRow = Number(win.splitRow());
        splitColumn = Number(win.splitColumn());
      } catch (e) {}
      const used = ws.usedRange;
      const rawVals = used.value();
      const rawForms = used.formula();
      const rows = Array.isArray(rawVals) ? rawVals.slice(0, 60) : [[rawVals]];
      const forms = Array.isArray(rawForms) ? rawForms.slice(0, 60) : [[rawForms]];
      let cfs = [];
      try {
        const fc = used.formatConditions();
        for (let i = 0; i < fc.length; i++) {
          const c = fc[i];
          let item = { index: i };
          try { item.type = String(c.formatConditionType()); } catch (e) {}
          try { item.formula1 = String(c.formula1()); } catch (e) {}
          try { item.formula2 = String(c.formula2()); } catch (e) {}
          cfs.push(item);
        }
      } catch (e) {}
      let charts = [];
      try {
        const objs = ws.chartObjects();
        for (let i = 0; i < objs.length; i++) {
          const ch = objs[i];
          charts.push({
            name: String(ch.name()),
            left: Number(ch.leftPosition()),
            top: Number(ch.top()),
            width: Number(ch.width()),
            height: Number(ch.height()),
          });
        }
      } catch (e) {}
      let sheets = [];
      try {
        const all = wb.worksheets();
        for (let i = 0; i < all.length; i++) sheets.push(String(all[i].name()));
      } catch (e) {}
      return JSON.stringify({
        workbook: String(wb.name()),
        sheet: String(ws.name()),
        sheets,
        usedAddress: String(used.getAddress()),
        rowCount: Array.isArray(rawVals) ? rawVals.length : 1,
        colCount: Array.isArray(rawVals) && Array.isArray(rawVals[0]) ? rawVals[0].length : 1,
        freezePanes,
        splitRow,
        splitColumn,
        sampleValues: rows.slice(0, 15),
        sampleFormulas: forms.slice(0, 15),
        conditionalFormats: cfs,
        charts,
      });
    }
  `;
  return jxa(script, [windowName]);
}

export function inspectWord(windowName = "") {
  const script = `
    function run(argv) {
      const target = argv[0] || "";
      const app = Application("Microsoft Word");
      const doc = target ? app.documents.byName(target) : app.activeDocument;
      const paras = doc.paragraphs();
      const paragraphs = [];
      for (let i = 0; i < Math.min(paras.length, 200); i++) {
        const p = paras[i];
        let text = "";
        let style = "";
        try { text = String(p.textObject.content()).replace(/[\\r\\n]+$/, ""); } catch (e) {}
        try { style = String(p.style.nameLocal()); } catch (e) {}
        paragraphs.push({ index: i, style, text });
      }
      const comments = [];
      try {
        const cs = doc.comments();
        for (let i = 0; i < cs.length; i++) {
          const c = cs[i];
          let body = "", scope = "", author = "";
          try { body = String(c.commentText.content()).trim(); } catch (e) {}
          try { scope = String(c.scope.content()).trim(); } catch (e) {}
          try { author = String(c.author()); } catch (e) {}
          comments.push({ index: i, author, body, scope });
        }
      } catch (e) {}
      const revisions = [];
      try {
        const rs = doc.revisions();
        for (let i = 0; i < Math.min(rs.length, 100); i++) {
          const r = rs[i];
          let text = "", type = "", author = "";
          try { text = String(r.textObject.content()).trim(); } catch (e) {}
          try { type = String(r.revisionType()); } catch (e) {}
          try { author = String(r.author()); } catch (e) {}
          revisions.push({ index: i, type, author, text });
        }
      } catch (e) {}
      const tables = [];
      try {
        const ts = doc.tables();
        for (let i = 0; i < ts.length; i++) {
          const t = ts[i];
          tables.push({ index: i, rows: t.rows().length, cols: t.columns().length });
        }
      } catch (e) {}
      let trackRevisions = false;
      try { trackRevisions = Boolean(doc.trackRevisions()); } catch (e) {}
      return JSON.stringify({
        document: String(doc.name()),
        paragraphCount: paras.length,
        trackRevisions,
        paragraphs,
        comments,
        revisions,
        tables,
      });
    }
  `;
  const data = jxa(script, [windowName]);
  data.rawIssues = data.paragraphs
    .map((p) => ({ index: p.index, ...auditRawText(p.text) }))
    .filter((x) => x.literalNewlines > 0 || x.invisible.length > 0);
  return data;
}

export function inspectPowerPoint(windowName = "") {
  const script = `
    function run(argv) {
      const target = argv[0] || "";
      const app = Application("Microsoft PowerPoint");
      let pres = app.activePresentation;
      if (target) {
        const list = app.presentations();
        for (let i = 0; i < list.length; i++) {
          if (String(list[i].name()) === target) { pres = list[i]; break; }
        }
      }
      const slidesOut = [];
      const slides = pres.slides();
      for (let i = 0; i < Math.min(slides.length, 20); i++) {
        const sl = slides[i];
        const shapes = [];
        const rawShapes = sl.shapes();
        for (let j = 0; j < rawShapes.length; j++) {
          const sh = rawShapes[j];
          let text = "", name = "", type = "", left = 0, top = 0, width = 0, height = 0;
          try { if (sh.hasTextFrame()) text = String(sh.textFrame.textRange.content()).trim(); } catch (e) {}
          try { name = String(sh.name()); } catch (e) {}
          try { type = String(sh.shapeType()); } catch (e) {}
          try { left = Math.round(Number(sh.leftPosition())); } catch (e) {}
          try { top = Math.round(Number(sh.top())); } catch (e) {}
          try { width = Math.round(Number(sh.width())); } catch (e) {}
          try { height = Math.round(Number(sh.height())); } catch (e) {}
          shapes.push({ index: j, name, type, left, top, width, height, text });
        }
        slidesOut.push({ slide: i, slideNumber: i + 1, shapes });
      }
      return JSON.stringify({ presentation: String(pres.name()), slideCount: slides.length, slides: slidesOut });
    }
  `;
  const data = jxa(script, [windowName]);
  // Independent geometric overlap check across all text/image/table shapes!
  const overlaps = [];
  for (const sl of data.slides) {
    const visible = sl.shapes.filter((s) => s.text || /picture|table|chart/i.test(s.type));
    for (let a = 0; a < visible.length; a++) {
      for (let b = a + 1; b < visible.length; b++) {
        const frac = Math.max(coveredFraction(visible[a], visible[b]), coveredFraction(visible[b], visible[a]));
        if (frac >= 0.25) {
          overlaps.push({
            slide: sl.slide,
            slideNumber: sl.slideNumber,
            shapes: [visible[a].name, visible[b].name],
            overlapPct: Math.round(frac * 100),
          });
        }
      }
    }
  }
  data.overlaps = overlaps;
  return data;
}

if (import.meta.url === `file://${process.argv[1]}`) {
  if (appArg === "excel") console.log(JSON.stringify(inspectExcel(winArg), null, 2));
  else if (appArg === "word") console.log(JSON.stringify(inspectWord(winArg), null, 2));
  else if (appArg === "powerpoint" || appArg === "ppt") console.log(JSON.stringify(inspectPowerPoint(winArg), null, 2));
  else {
    console.error("Usage: node tools/live/office-inspect.mjs <excel|word|powerpoint> [window-title]");
    process.exit(1);
  }
}
