#!/usr/bin/env node
// Independent ground-truth document inspector for Microsoft Excel, Word, and PowerPoint on macOS.
//
// Reads actual document state straight from Office via AppleScript/JXA (never trusting what the
// model or task pane claimed):
//   - Excel: ordered sheets with used-range address, values, formulas, numberFormats, bold,
//            fillColors (capped at 200x30 with overflow hash), tables, namedRanges,
//            conditionalFormats, dataValidations, per-sheet freezePanes (splitRow/splitColumn),
//            charts (type, title, series formulas, bounds + covered cell range estimate),
//            pivots, comments/notes, hidden sheets/rows/cols, activeSheet & selection.
//   - Word:  paragraphs (0-based & 1-based index, text, style, listType, listString, alignment,
//            rawControlFlags), revisions (type, author, text, paragraphIndex), comments
//            (author, text/body, scopeText/scope, paragraphIndex), footnotes/endnotes, tables
//            (rows, cols, cellGrid, precedingParagraphIndex), headers/footers per section,
//            trackRevisions, charCount, selection, fields & contentControls.
//   - PowerPoint: slideCount, per-slide layoutName, titleText, notesText, shapes (name, type,
//            paragraphs array read per paragraph so bullets aren't merged, bounds, zOrder,
//            isPicture, isChart), pairwise overlaps matrix, emptyPlaceholders, untitledSlides.
//
// Usage:
//   node tools/live/office-inspect.mjs excel [window-title]
//   node tools/live/office-inspect.mjs word [window-title]
//   node tools/live/office-inspect.mjs powerpoint [window-title]

import { execFileSync } from "node:child_process";
import { createHash } from "node:crypto";

export const EXCEL_MAX_ROWS = 200;
export const EXCEL_MAX_COLS = 30;
export const WORD_MAX_PARAGRAPHS = 500;
export const PPT_MAX_SLIDES = 150;

const appArg = String(process.argv[2] ?? "").toLowerCase();
const winArg = process.argv[3] || "";

function jxa(script, args = []) {
  const out = execFileSync("osascript", ["-l", "JavaScript", "-e", script, ...args], {
    encoding: "utf8",
    maxBuffer: 32 * 1024 * 1024,
  }).trim();
  return JSON.parse(out);
}

/** Convert 0-based column index (0 -> A, 25 -> Z, 26 -> AA) to Excel column letter. */
export function colIndexToLetter(colIdx) {
  let n = Math.max(0, Math.floor(Number(colIdx) || 0)) + 1;
  let out = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

/** Convert Excel column letters (e.g. "A" -> 0, "AA" -> 26) to 0-based column index. */
export function colLetterToIndex(letters) {
  const s = String(letters ?? "").toUpperCase().replace(/[^A-Z]/g, "");
  if (!s) return -1;
  let n = 0;
  for (let i = 0; i < s.length; i++) {
    n = n * 26 + (s.charCodeAt(i) - 64);
  }
  return n - 1;
}

/** Parse an A1 cell address (e.g. "$F$4" or "KN40") into { row, col } (0-based), or null. */
export function parseA1Cell(addr) {
  const m = String(addr ?? "").trim().match(/^\$?([A-Za-z]+)\$?(\d+)$/);
  if (!m) return null;
  const col = colLetterToIndex(m[1]);
  const row = Number(m[2]) - 1;
  if (col < 0 || row < 0 || !Number.isFinite(row)) return null;
  return { row, col };
}

/**
 * Estimate the A1 cell range covered by an Excel chart rectangle given column/row geometry.
 * `colEdges`: [{ col: 0, left, width }, ...] (sorted by col)
 * `rowEdges`: [{ row: 0, top, height }, ...] (sorted by row)
 */
export function estimateChartCoveredRange(bounds, colEdges = [], rowEdges = []) {
  if (!bounds || !(bounds.width > 0 && bounds.height > 0)) return null;
  const left = Number(bounds.left) || 0;
  const top = Number(bounds.top) || 0;
  const right = left + Number(bounds.width);
  const bottom = top + Number(bounds.height);

  let startCol = -1;
  let endCol = -1;
  for (const c of colEdges) {
    const cLeft = Number(c.left) || 0;
    const cRight = cLeft + (Number(c.width) || 0);
    if (cRight > left && cLeft < right) {
      if (startCol === -1 || c.col < startCol) startCol = c.col;
      if (c.col > endCol) endCol = c.col;
    }
  }
  // Extrapolate past measured columns if chart lies further right.
  if (startCol === -1 && colEdges.length > 0) {
    const last = colEdges[colEdges.length - 1];
    const avgW = Math.max(10, Number(last.width) || 64);
    const lastRight = (Number(last.left) || 0) + avgW;
    if (right > lastRight) {
      startCol = last.col + 1 + Math.max(0, Math.floor((left - lastRight) / avgW));
      endCol = last.col + 1 + Math.max(0, Math.floor((Math.max(left, right - 1) - lastRight) / avgW));
    }
  } else if (endCol !== -1 && colEdges.length > 0) {
    const last = colEdges[colEdges.length - 1];
    const avgW = Math.max(10, Number(last.width) || 64);
    const lastRight = (Number(last.left) || 0) + avgW;
    if (right > lastRight) {
      endCol = last.col + 1 + Math.max(0, Math.floor((right - 1 - lastRight) / avgW));
    }
  }

  let startRow = -1;
  let endRow = -1;
  for (const r of rowEdges) {
    const rTop = Number(r.top) || 0;
    const rBottom = rTop + (Number(r.height) || 0);
    if (rBottom > top && rTop < bottom) {
      if (startRow === -1 || r.row < startRow) startRow = r.row;
      if (r.row > endRow) endRow = r.row;
    }
  }
  if (startRow === -1 && rowEdges.length > 0) {
    const last = rowEdges[rowEdges.length - 1];
    const avgH = Math.max(6, Number(last.height) || 16);
    const lastBottom = (Number(last.top) || 0) + avgH;
    if (bottom > lastBottom) {
      startRow = last.row + 1 + Math.max(0, Math.floor((top - lastBottom) / avgH));
      endRow = last.row + 1 + Math.max(0, Math.floor((Math.max(top, bottom - 1) - lastBottom) / avgH));
    }
  } else if (endRow !== -1 && rowEdges.length > 0) {
    const last = rowEdges[rowEdges.length - 1];
    const avgH = Math.max(6, Number(last.height) || 16);
    const lastBottom = (Number(last.top) || 0) + avgH;
    if (bottom > lastBottom) {
      endRow = last.row + 1 + Math.max(0, Math.floor((bottom - 1 - lastBottom) / avgH));
    }
  }

  if (startCol < 0 || startRow < 0) return null;
  return `${colIndexToLetter(startCol)}${startRow + 1}:${colIndexToLetter(endCol)}${endRow + 1}`;
}

/**
 * Detect literal "\\n"/"\\t"/"\\r" escape sequences, invisible Unicode characters,
 * and Word special control characters (U+0001 inline object, U+0002 footnote/endnote ref).
 */
export function auditRawText(text) {
  const s = String(text ?? "");
  const literalNewlines = (s.match(/\\n/g) ?? []).length;
  const literalTabs = (s.match(/\\t/g) ?? []).length;
  const literalCR = (s.match(/\\r/g) ?? []).length;
  const invisible = [];
  const controlChars = [];
  let hasControl01 = false;
  let hasControl02 = false;
  for (const ch of s) {
    const cp = ch.codePointAt(0);
    if ((cp >= 0x200b && cp <= 0x200f) || (cp >= 0x202a && cp <= 0x202e) || cp === 0x2060 || cp === 0xfeff) {
      invisible.push(`U+${cp.toString(16).toUpperCase().padStart(4, "0")}`);
    } else if (cp === 0x0001) {
      hasControl01 = true;
      controlChars.push("U+0001");
    } else if (cp === 0x0002) {
      hasControl02 = true;
      controlChars.push("U+0002");
    }
  }
  const uniqInvisible = [...new Set(invisible)];
  const uniqControls = [...new Set(controlChars)];
  const hasIssues = literalNewlines > 0 || literalTabs > 0 || literalCR > 0 || uniqInvisible.length > 0;
  return {
    literalNewlines,
    literalTabs,
    literalCR,
    invisible: uniqInvisible,
    controlChars: uniqControls,
    hasControl01,
    hasControl02,
    hasIssues,
  };
}

/** Resolve a character offset to a 0-based paragraph index given sorted [{ index, start, end }]. */
export function findParagraphIndexByOffset(spans, offset) {
  if (!Array.isArray(spans) || spans.length === 0 || typeof offset !== "number" || !Number.isFinite(offset)) {
    return -1;
  }
  let lo = 0;
  let hi = spans.length - 1;
  while (lo <= hi) {
    const mid = (lo + hi) >> 1;
    const sp = spans[mid];
    if (offset < sp.start) hi = mid - 1;
    else if (offset >= sp.end) lo = mid + 1;
    else return sp.index;
  }
  // Fallback to nearest preceding paragraph if offset falls exactly at boundary.
  if (hi >= 0 && hi < spans.length) return spans[hi].index;
  return -1;
}

/** Overlap fraction of inner covered by outer (0..1). */
export function coveredFraction(outer, inner) {
  if (!outer || !inner) return 0;
  if (!(inner.width > 0 && inner.height > 0)) return 0;
  if (!(outer.width > 0 && outer.height > 0)) return 0;
  const w = Math.min(outer.left + outer.width, inner.left + inner.width) - Math.max(outer.left, inner.left);
  const h = Math.min(outer.top + outer.height, inner.top + inner.height) - Math.max(outer.top, inner.top);
  return w > 0 && h > 0 ? (w * h) / (inner.width * inner.height) : 0;
}

/**
 * Pure PowerPoint slide analysis: computes pairwise overlap matrix between text-bearing
 * shapes and other shapes, significant overlaps, empty placeholders, and untitled slides.
 */
export function analyzePowerPointSlides(slides = [], { overlapThreshold = 0.05 } = {}) {
  const overlaps = [];
  const overlapMatrix = [];
  const emptyPlaceholders = [];
  const untitledSlides = [];

  for (const sl of slides) {
    const shapes = Array.isArray(sl.shapes) ? sl.shapes : [];
    const slideIdx = sl.slide ?? 0;
    const slideNum = sl.slideNumber ?? slideIdx + 1;

    // Untitled slides check
    const title = String(sl.titleText ?? "").trim();
    if (!title) {
      untitledSlides.push({
        slide: slideIdx,
        slideNumber: slideNum,
        layoutName: sl.layoutName || "",
      });
    }

    // Empty placeholders check
    for (const sh of shapes) {
      const text = String(sh.text ?? "").trim();
      const isPh = Boolean(sh.isPlaceholder || /placeholder/i.test(String(sh.type || "")) || /placeholder/i.test(String(sh.name || "")));
      if (isPh && !text && !sh.isPicture && !sh.isChart && !sh.isTable) {
        emptyPlaceholders.push({
          slide: slideIdx,
          slideNumber: slideNum,
          shapeIndex: sh.index,
          shapeName: sh.name,
          placeholderType: sh.placeholderType || "",
        });
      }
    }

    // Pairwise overlap matrix: fraction of each text-bearing shape covered by any other visible shape
    const textShapes = shapes.filter((s) => String(s.text ?? "").trim().length > 0);
    const visibleShapes = shapes.filter(
      (s) =>
        String(s.text ?? "").trim().length > 0 ||
        s.isPicture ||
        s.isChart ||
        s.isTable ||
        /picture|table|chart|autoShape|group/i.test(String(s.type || "")),
    );

    const seenPairs = new Set();
    for (const ts of textShapes) {
      for (const other of visibleShapes) {
        if (other === ts || (other.index === ts.index && other.name === ts.name)) continue;
        const frac = coveredFraction(other, ts);
        if (frac > 0.001) {
          overlapMatrix.push({
            slide: slideIdx,
            slideNumber: slideNum,
            textShape: ts.name,
            otherShape: other.name,
            otherType: other.type || "",
            isChart: Boolean(other.isChart || /chart/i.test(String(other.type || ""))),
            isPicture: Boolean(other.isPicture || /picture/i.test(String(other.type || ""))),
            coveredFraction: Math.round(frac * 10000) / 10000,
            overlapPct: Math.round(frac * 100),
          });
        }
        // Symmetric significant overlap entry (backwards-compatible shape + enriched fields)
        const pairKey = [ts.index ?? ts.name, other.index ?? other.name].sort().join("::");
        if (!seenPairs.has(pairKey)) {
          const maxFrac = Math.max(frac, coveredFraction(ts, other));
          if (maxFrac >= overlapThreshold) {
            seenPairs.add(pairKey);
            overlaps.push({
              slide: slideIdx,
              slideNumber: slideNum,
              shapes: [ts.name, other.name],
              textShape: ts.name,
              otherShape: other.name,
              coveredFraction: Math.round(frac * 10000) / 10000,
              maxCoveredFraction: Math.round(maxFrac * 10000) / 10000,
              overlapPct: Math.round(maxFrac * 100),
            });
          }
        }
      }
    }
  }

  return { overlaps, overlapMatrix, emptyPlaceholders, untitledSlides };
}

/** Hash overflow Excel cell entries deterministically when a sheet exceeds the cap. */
export function hashOverflowCells(overflowEntries) {
  if (!Array.isArray(overflowEntries) || overflowEntries.length === 0) return null;
  const h = createHash("sha256");
  for (const entry of overflowEntries) {
    h.update(JSON.stringify(entry));
    h.update("\n");
  }
  return h.digest("hex");
}

export function inspectExcel(windowName = "", options = {}) {
  const maxRows = Number(options.maxRows) || EXCEL_MAX_ROWS;
  const maxCols = Number(options.maxCols) || EXCEL_MAX_COLS;
  const allSheetFreeze = options.allSheetFreeze !== false ? "1" : "0";
  const script = `
    function run(argv) {
      const target = argv[0] || "";
      const MAX_ROWS = Number(argv[1]) || 200;
      const MAX_COLS = Number(argv[2]) || 30;
      const ALL_FREEZE = argv[3] !== "0";
      const app = Application("Microsoft Excel");
      let wb = null;
      if (target) {
        const all = app.workbooks();
        for (let i = 0; i < all.length; i++) {
          if (String(all[i].name()).toLowerCase() === target.toLowerCase()) { wb = all[i]; break; }
        }
      }
      if (!wb) wb = app.activeWorkbook;
      const origSheet = wb.activeSheet;
      const activeSheetName = String(origSheet.name());
      let selectionAddr = "";
      try { selectionAddr = String(app.selection.getAddress()); } catch (e) {}

      function normGrid(raw) {
        if (!Array.isArray(raw)) return [[raw]];
        if (raw.length === 0) return [];
        if (!Array.isArray(raw[0])) return [raw];
        return raw;
      }

      function readFreeze(win) {
        let freezePanes = false, splitRow = 0, splitColumn = 0;
        try {
          freezePanes = Boolean(win.freezePanes());
          splitRow = Number(win.splitRow());
          splitColumn = Number(win.splitColumn());
        } catch (e) {}
        return { freezePanes, splitRow, splitColumn };
      }

      function colLetter(colIdx) {
        let n = colIdx + 1, s = "";
        while (n > 0) {
          const rem = (n - 1) % 26;
          s = String.fromCharCode(65 + rem) + s;
          n = Math.floor((n - 1) / 26);
        }
        return s;
      }

      function a1(r, c) {
        return colLetter(c) + String(r + 1);
      }

      function a1Range(r1, c1, r2, c2) {
        return a1(r1, c1) + ":" + a1(r2, c2);
      }

      function readPropGrid(ws, startRow, startCol, rows, cols, getter) {
        const grid = [];
        if (rows <= 0 || cols <= 0) return grid;
        const rng = ws.ranges[a1Range(startRow, startCol, startRow + rows - 1, startCol + cols - 1)];
        let whole;
        try { whole = getter(rng); } catch (e) { whole = undefined; }
        if (whole !== undefined && whole !== null) {
          for (let r = 0; r < rows; r++) {
            const rowArr = [];
            for (let c = 0; c < cols; c++) rowArr.push(whole);
            grid.push(rowArr);
          }
          return grid;
        }
        // Mixed across sheet: check row-by-row, only drilling into mixed rows
        const fmtRows = Math.min(rows, 80);
        for (let r = 0; r < fmtRows; r++) {
          let rowVal;
          try {
            const rowRng = ws.ranges[a1Range(startRow + r, startCol, startRow + r, startCol + cols - 1)];
            rowVal = getter(rowRng);
          } catch (e) { rowVal = undefined; }
          if (rowVal !== undefined && rowVal !== null) {
            const rowArr = [];
            for (let c = 0; c < cols; c++) rowArr.push(rowVal);
            grid.push(rowArr);
          } else {
            const rowArr = [];
            for (let c = 0; c < cols; c++) {
              let v = null;
              try { v = getter(ws.ranges[a1(startRow + r, startCol + c)]); } catch (e) {}
              rowArr.push(v === undefined ? null : v);
            }
            grid.push(rowArr);
          }
        }
        return grid;
      }

      let win = null;
      try {
        const wbName = String(wb.name()).toLowerCase();
        const wins = app.windows();
        for (let i = 0; i < wins.length; i++) {
          const wName = String(wins[i].name()).toLowerCase();
          if (wName === wbName || wName.startsWith(wbName)) { win = wins[i]; break; }
        }
        if (!win) win = app.activeWindow;
      } catch (e) {}
      const allSheets = wb.worksheets();
      const sheetNames = [];
      const sheets = [];
      const hiddenSheets = [];

      for (let s = 0; s < allSheets.length; s++) {
        const ws = allSheets[s];
        const name = String(ws.name());
        sheetNames.push(name);

        let visibility = "visible";
        let hidden = false;
        try {
          const vis = String(ws.visible());
          if (/very/i.test(vis)) { visibility = "veryHidden"; hidden = true; }
          else if (/hidden|false/i.test(vis)) { visibility = "hidden"; hidden = true; }
        } catch (e) {}
        if (hidden) hiddenSheets.push(name);

        let usedAddress = "";
        let startRow = 0, startCol = 0;
        let rawVals = [[]], rawForms = [[]];
        try {
          const used = ws.usedRange;
          usedAddress = String(used.getAddress());
          try { startRow = Math.max(0, Number(used.firstRowIndex()) - 1); } catch (e) {}
          try { startCol = Math.max(0, Number(used.firstColumnIndex()) - 1); } catch (e) {}
          rawVals = normGrid(used.value());
          rawForms = normGrid(used.formula());
        } catch (e) {}

        const rowCount = rawVals.length;
        const colCount = rowCount > 0 && Array.isArray(rawVals[0]) ? rawVals[0].length : 0;
        const capR = Math.min(rowCount, MAX_ROWS);
        const capC = Math.min(colCount, MAX_COLS);
        const truncatedRows = rowCount > MAX_ROWS;
        const truncatedCols = colCount > MAX_COLS;

        const values = [];
        const formulas = [];
        for (let r = 0; r < capR; r++) {
          const vr = Array.isArray(rawVals[r]) ? rawVals[r].slice(0, capC) : [];
          const fr = Array.isArray(rawForms[r]) ? rawForms[r].slice(0, capC) : [];
          values.push(vr);
          formulas.push(fr);
        }

        // Collect bounded summary of non-empty overflow cells for deterministic hashing in Node
        const overflowEntries = [];
        if (truncatedRows || truncatedCols) {
          for (let r = 0; r < rowCount && overflowEntries.length < 5000; r++) {
            const vr = Array.isArray(rawVals[r]) ? rawVals[r] : [];
            const fr = Array.isArray(rawForms[r]) ? rawForms[r] : [];
            const cStart = r < MAX_ROWS ? MAX_COLS : 0;
            for (let c = cStart; c < vr.length && overflowEntries.length < 5000; c++) {
              const v = vr[c];
              const f = fr[c];
              if ((v !== null && v !== "" && v !== undefined) || (f !== null && f !== "" && f !== undefined)) {
                overflowEntries.push([r, c, v, f]);
              }
            }
          }
        }

        // Number formats, font bold, fill color
        let numberFormats = [];
        try {
          const capRng = capR > 0 && capC > 0 ? ws.ranges[a1Range(startRow, startCol, startRow + capR - 1, startCol + capC - 1)] : null;
          if (capRng) {
            const nfRaw = capRng.numberFormat();
            if (Array.isArray(nfRaw)) numberFormats = normGrid(nfRaw);
            else if (nfRaw !== null && nfRaw !== undefined) {
              for (let r = 0; r < capR; r++) numberFormats.push(Array(capC).fill(String(nfRaw)));
            }
          }
        } catch (e) {}

        const bold = readPropGrid(ws, startRow, startCol, capR, capC, (r) => {
          const b = r.fontObject.bold();
          return typeof b === "boolean" ? b : null;
        });
        const fillColors = readPropGrid(ws, startRow, startCol, capR, capC, (r) => {
          try {
            const idx = r.interiorObject.colorIndex();
            if (idx === -4142 || idx === null || idx === undefined) return null;
            const col = r.interiorObject.color();
            return col !== null && col !== undefined ? String(col) : null;
          } catch (e) { return null; }
        });

        // Tables (ListObjects)
        const tables = [];
        try {
          const los = ws.listObjects();
          for (let i = 0; i < los.length; i++) {
            const lo = los[i];
            let tName = "", tRange = "", showHeaders = true, tRows = 0, tCols = 0;
            try { tName = String(lo.name()); } catch (e) {}
            try { tRange = String(lo.listObjectRange.getAddress()); } catch (e) {}
            try { showHeaders = Boolean(lo.showHeaders()); } catch (e) {}
            try { tRows = lo.listRows().length; } catch (e) {}
            try { tCols = lo.listColumns().length; } catch (e) {}
            tables.push({ name: tName, range: tRange, showHeaders, rowCount: tRows, colCount: tCols });
          }
        } catch (e) {}

        // Conditional formats
        const conditionalFormats = [];
        try {
          const fc = ws.usedRange.formatConditions();
          for (let i = 0; i < fc.length; i++) {
            const c = fc[i];
            const item = { index: i };
            try { item.type = String(c.formatConditionType()); } catch (e) {}
            try { item.operator = String(c.formatConditionOperator()); } catch (e) {}
            try { item.formula1 = String(c.formula1()); } catch (e) {}
            try { item.formula2 = String(c.formula2()); } catch (e) {}
            try { item.appliesTo = String(c.appliesTo.getAddress()); } catch (e) {}
            try { item.priority = Number(c.priority()); } catch (e) {}
            conditionalFormats.push(item);
          }
        } catch (e) {}

        // Data validations (scan header/sample cells where validation type is set)
        const dataValidations = [];
        try {
          const dvMap = {};
          const scanR = Math.min(capR, 50);
          const scanC = Math.min(capC, 20);
          for (let r = 0; r < scanR; r++) {
            for (let c = 0; c < scanC; c++) {
              try {
                const cell = ws.ranges[a1(startRow + r, startCol + c)];
                const v = cell.validation;
                const vType = String(v.validationType());
                if (vType && !/anyValue|none/i.test(vType)) {
                  let f1 = "", f2 = "", op = "";
                  try { f1 = String(v.formula1()); } catch (e) {}
                  try { f2 = String(v.formula2()); } catch (e) {}
                  try { op = String(v.validationOperator()); } catch (e) {}
                  const key = vType + "|" + op + "|" + f1 + "|" + f2;
                  const addr = String(cell.getAddress());
                  if (!dvMap[key]) dvMap[key] = { type: vType, operator: op, formula1: f1, formula2: f2, cells: [] };
                  dvMap[key].cells.push(addr);
                }
              } catch (e) {}
            }
          }
          for (const k of Object.keys(dvMap)) {
            const dv = dvMap[k];
            const range = dv.cells.length > 1 ? dv.cells[0] + ":" + dv.cells[dv.cells.length - 1] : dv.cells[0];
            dataValidations.push({ range, type: dv.type, operator: dv.operator, formula1: dv.formula1, formula2: dv.formula2, cellCount: dv.cells.length });
          }
        } catch (e) {}

        // Freeze state per sheet
        let freeze = { freezePanes: false, splitRow: 0, splitColumn: 0 };
        if (win) {
          if (name === activeSheetName) {
            freeze = readFreeze(win);
          } else if (ALL_FREEZE && !hidden) {
            try {
              ws.activateObject();
              freeze = readFreeze(win);
            } catch (e) {}
          }
        }

        // Charts + geometry for covered cell range estimation
        const charts = [];
        let colEdges = [];
        let rowEdges = [];
        try {
          const objs = ws.chartObjects();
          if (objs.length > 0) {
            const measureC = Math.min(Math.max(colCount + 12, 20), 40);
            const measureR = Math.min(Math.max(rowCount + 25, 40), 100);
            for (let c = 0; c < measureC; c++) {
              try {
                const colObj = ws.columns[c];
                colEdges.push({ col: c, left: Number(colObj.leftPosition()), width: Number(colObj.width()) });
              } catch (e) {}
            }
            for (let r = 0; r < measureR; r++) {
              try {
                const rowObj = ws.rows[r];
                rowEdges.push({ row: r, top: Number(rowObj.top()), height: Number(rowObj.height()) });
              } catch (e) {}
            }
          }
          for (let i = 0; i < objs.length; i++) {
            const chObj = objs[i];
            const entry = {
              name: String(chObj.name()),
              chartType: "",
              title: "",
              seriesFormulas: [],
              plotBy: "",
              left: Number(chObj.leftPosition()),
              top: Number(chObj.top()),
              width: Number(chObj.width()),
              height: Number(chObj.height()),
            };
            try {
              const ch = chObj.chart;
              try { entry.chartType = String(ch.chartType()); } catch (e) {}
              try { if (ch.hasTitle()) entry.title = String(ch.chartTitle.caption()); } catch (e) {}
              try { entry.plotBy = String(ch.plotBy()); } catch (e) {}
              try {
                const sers = ch.seriesCollection();
                for (let k = 0; k < sers.length; k++) {
                  try { entry.seriesFormulas.push(String(sers[k].formula())); } catch (e) {}
                }
              } catch (e) {}
            } catch (e) {}
            charts.push(entry);
          }
        } catch (e) {}

        // Pivots
        const pivots = [];
        try {
          const pts = ws.pivotTables();
          for (let i = 0; i < pts.length; i++) {
            const pt = pts[i];
            const p = { name: "", location: "", rowFields: [], dataFields: [] };
            try { p.name = String(pt.name()); } catch (e) {}
            try { p.location = String(pt.tableRange2.getAddress()); } catch (e) {}
            try {
              const rfs = pt.rowFields();
              for (let k = 0; k < rfs.length; k++) p.rowFields.push(String(rfs[k].name()));
            } catch (e) {}
            try {
              const dfs = pt.dataFields();
              for (let k = 0; k < dfs.length; k++) p.dataFields.push(String(dfs[k].name()));
            } catch (e) {}
            pivots.push(p);
          }
        } catch (e) {}

        // Comments / notes
        const comments = [];
        try {
          const cs = ws.comments();
          for (let i = 0; i < cs.length; i++) {
            const cm = cs[i];
            let cell = "", author = "", text = "";
            try { cell = String(cm.parent.getAddress()); } catch (e) {}
            try { author = String(cm.author()); } catch (e) {}
            try { text = String(cm.text()); } catch (e) {}
            comments.push({ cell, author, text });
          }
        } catch (e) {}

        // Hidden rows & columns (within used range, capped)
        const hiddenRows = [];
        const hiddenCols = [];
        try {
          for (let r = 0; r < capR; r++) {
            try { if (ws.rows[startRow + r].hidden()) hiddenRows.push(startRow + r + 1); } catch (e) {}
          }
          for (let c = 0; c < capC; c++) {
            try { if (ws.columns[startCol + c].hidden()) hiddenCols.push(startCol + c + 1); } catch (e) {}
          }
        } catch (e) {}

        sheets.push({
          name,
          index: s,
          hidden,
          visibility,
          usedAddress,
          startRow,
          startCol,
          rowCount,
          colCount,
          capped: { maxRows: MAX_ROWS, maxCols: MAX_COLS, truncatedRows, truncatedCols },
          overflowEntries,
          values,
          formulas,
          numberFormats,
          bold,
          fillColors,
          tables,
          conditionalFormats,
          dataValidations,
          freeze,
          charts,
          colEdges,
          rowEdges,
          pivots,
          comments,
          hiddenRows,
          hiddenCols,
        });
      }

      // Restore original active sheet
      try { origSheet.activateObject(); } catch (e) {}

      // Workbook named ranges
      const namedRanges = [];
      try {
        const nms = wb.names();
        for (let i = 0; i < nms.length; i++) {
          const nm = nms[i];
          let nName = "", refersTo = "";
          try { nName = String(nm.name()); } catch (e) {}
          try { refersTo = String(nm.refersTo()); } catch (e) {}
          namedRanges.push({ name: nName, refersTo });
        }
      } catch (e) {}

      return JSON.stringify({
        workbook: String(wb.name()),
        sheet: activeSheetName,
        activeSheet: activeSheetName,
        selection: selectionAddr,
        sheetNames,
        hiddenSheets,
        namedRanges,
        sheets,
      });
    }
  `;
  const data = jxa(script, [windowName, String(maxRows), String(maxCols), allSheetFreeze]);

  // Post-process in Node: compute overflow hashes and chart covered cell ranges, clean temp arrays
  for (const sh of data.sheets) {
    sh.overflowHash = hashOverflowCells(sh.overflowEntries);
    delete sh.overflowEntries;
    for (const ch of sh.charts) {
      ch.coveredRange = estimateChartCoveredRange(ch, sh.colEdges, sh.rowEdges);
    }
    delete sh.colEdges;
    delete sh.rowEdges;
  }

  // Mirror active-sheet properties at top level for 100% backwards compatibility
  const active = data.sheets.find((s) => s.name === data.activeSheet) ?? data.sheets[0] ?? {};
  data.usedAddress = active.usedAddress ?? "";
  data.rowCount = active.rowCount ?? 0;
  data.colCount = active.colCount ?? 0;
  data.freezePanes = Boolean(active.freeze?.freezePanes);
  data.splitRow = Number(active.freeze?.splitRow ?? 0);
  data.splitColumn = Number(active.freeze?.splitColumn ?? 0);
  data.sampleValues = (active.values ?? []).slice(0, 15);
  data.sampleFormulas = (active.formulas ?? []).slice(0, 15);
  data.conditionalFormats = active.conditionalFormats ?? [];
  data.charts = active.charts ?? [];
  data.tables = active.tables ?? [];
  data.pivots = active.pivots ?? [];
  data.comments = active.comments ?? [];
  data.dataValidations = active.dataValidations ?? [];
  return data;
}

export function inspectWord(windowName = "", options = {}) {
  const maxParagraphs = Number(options.maxParagraphs) || WORD_MAX_PARAGRAPHS;
  const script = `
    function run(argv) {
      const target = argv[0] || "";
      const MAX_PARAS = Number(argv[1]) || 500;
      const app = Application("Microsoft Word");
      const doc = target ? app.documents.byName(target) : app.activeDocument;

      let trackRevisions = false;
      try { trackRevisions = Boolean(doc.trackRevisions()); } catch (e) {}

      let charCount = 0;
      try { charCount = Number(doc.textObject.endOfContent()) - Number(doc.textObject.startOfContent()); } catch (e) {}

      const selection = { start: 0, end: 0, text: "" };
      try {
        const sel = app.selection;
        try { selection.start = Number(sel.selectionStart()); } catch (e) {}
        try { selection.end = Number(sel.selectionEnd()); } catch (e) {}
        try { selection.text = String(sel.content()).replace(/[\\r\\n]+$/, ""); } catch (e) {}
      } catch (e) {}

      const paras = doc.paragraphs();
      const paragraphs = [];
      const spans = [];
      const limit = Math.min(paras.length, MAX_PARAS);
      for (let i = 0; i < limit; i++) {
        const p = paras[i];
        let text = "", style = "", listType = "", listString = "", alignment = "";
        let start = -1, end = -1;
        try {
          const to = p.textObject;
          text = String(to.content()).replace(/[\\r\\n]+$/, "");
          try { start = Number(to.startOfContent()); } catch (e) {}
          try { end = Number(to.endOfContent()); } catch (e) {}
        } catch (e) {}
        try { style = String(p.style.nameLocal()); } catch (e) {}
        try { listType = String(p.textObject.listFormat.listType()); } catch (e) {}
        try { listString = String(p.textObject.listFormat.listString()); } catch (e) {}
        try { alignment = String(p.alignment()); } catch (e) {}
        spans.push({ index: i, start, end });
        paragraphs.push({
          index: i,
          index1: i + 1,
          style,
          text,
          listType,
          listString,
          alignment,
        });
      }

      const comments = [];
      try {
        const cs = doc.comments();
        for (let i = 0; i < cs.length; i++) {
          const c = cs[i];
          let body = "", scope = "", author = "", scopeStart = -1;
          try { body = String(c.commentText.content()).trim(); } catch (e) {}
          try {
            scope = String(c.scope.content()).trim();
            try { scopeStart = Number(c.scope.startOfContent()); } catch (e) {}
          } catch (e) {}
          try { author = String(c.author()); } catch (e) {}
          comments.push({ index: i, author, body, text: body, scope, scopeText: scope, scopeStart });
        }
      } catch (e) {}

      const revisions = [];
      try {
        const rs = doc.revisions();
        for (let i = 0; i < Math.min(rs.length, 200); i++) {
          const r = rs[i];
          let text = "", type = "", author = "", revStart = -1;
          try {
            text = String(r.textObject.content()).trim().slice(0, 200);
            try { revStart = Number(r.textObject.startOfContent()); } catch (e) {}
          } catch (e) {}
          try { type = String(r.revisionType()); } catch (e) {}
          try { author = String(r.author()); } catch (e) {}
          revisions.push({ index: i, type, author, text, revStart });
        }
      } catch (e) {}

      const footnotes = [];
      try {
        const fns = doc.footnotes();
        for (let i = 0; i < fns.length; i++) {
          const fn = fns[i];
          let text = "", refStart = -1;
          try { text = String(fn.textObject.content()).trim(); } catch (e) {}
          try { refStart = Number(fn.reference.startOfContent()); } catch (e) {}
          footnotes.push({ index: i, text, refStart });
        }
      } catch (e) {}

      const endnotes = [];
      try {
        const ens = doc.endnotes();
        for (let i = 0; i < ens.length; i++) {
          const en = ens[i];
          let text = "", refStart = -1;
          try { text = String(en.textObject.content()).trim(); } catch (e) {}
          try { refStart = Number(en.reference.startOfContent()); } catch (e) {}
          endnotes.push({ index: i, text, refStart });
        }
      } catch (e) {}

      const tables = [];
      try {
        const ts = doc.tables();
        for (let i = 0; i < ts.length; i++) {
          const t = ts[i];
          const rCount = t.rows().length;
          const cCount = t.columns().length;
          let tblStart = -1;
          try { tblStart = Number(t.textObject.startOfContent()); } catch (e) {}
          const cellGrid = [];
          const maxR = Math.min(rCount, 100);
          const maxC = Math.min(cCount, 30);
          for (let r = 0; r < maxR; r++) {
            const rowVals = [];
            for (let c = 0; c < maxC; c++) {
              let cv = "";
              try { cv = String(t.getCell({ row: r + 1, column: c + 1 }).textObject.content()).replace(/[\\r\\n\\u0007]+$/g, "").trim(); } catch (e) {}
              rowVals.push(cv);
            }
            cellGrid.push(rowVals);
          }
          tables.push({ index: i, rows: rCount, cols: cCount, cellGrid, tblStart });
        }
      } catch (e) {}

      const headersFooters = [];
      try {
        const secs = doc.sections();
        for (let i = 0; i < secs.length; i++) {
          const sec = secs[i];
          function readHF(getter) {
            try { return String(getter().content.content()).replace(/[\\r\\n]+$/, "").trim(); } catch (e) {
              try { return String(getter().textObject.content()).replace(/[\\r\\n]+$/, "").trim(); } catch (e2) { return ""; }
            }
          }
          headersFooters.push({
            sectionIndex: i,
            headers: {
              primary: readHF(() => sec.getHeader({ index: "header footer primary" })),
              firstPage: readHF(() => sec.getHeader({ index: "header footer first page" })),
              evenPages: readHF(() => sec.getHeader({ index: "header footer even pages" })),
            },
            footers: {
              primary: readHF(() => sec.getFooter({ index: "header footer primary" })),
              firstPage: readHF(() => sec.getFooter({ index: "header footer first page" })),
              evenPages: readHF(() => sec.getFooter({ index: "header footer even pages" })),
            },
          });
        }
      } catch (e) {}

      const fields = [];
      try {
        const fs = doc.fields();
        for (let i = 0; i < Math.min(fs.length, 200); i++) {
          const f = fs[i];
          let code = "", result = "", type = "";
          try { code = String(f.fieldCode.content()).trim(); } catch (e) {}
          try { result = String(f.resultRange.content()).trim().slice(0, 200); } catch (e) {}
          try { type = String(f.fieldType()); } catch (e) {}
          fields.push({ index: i, type, code, result });
        }
      } catch (e) {}

      const contentControls = [];
      try {
        const ccs = doc.contentControls();
        for (let i = 0; i < Math.min(ccs.length, 200); i++) {
          const cc = ccs[i];
          let title = "", tag = "", text = "", type = "";
          try { title = String(cc.title()); } catch (e) {}
          try { tag = String(cc.tag()); } catch (e) {}
          try { text = String(cc.textObject.content()).trim().slice(0, 200); } catch (e) {}
          try { type = String(cc.controlType()); } catch (e) {}
          contentControls.push({ index: i, title, tag, text, type });
        }
      } catch (e) {}

      return JSON.stringify({
        document: String(doc.name()),
        paragraphCount: paras.length,
        truncated: paras.length > MAX_PARAS,
        trackRevisions,
        charCount,
        selection,
        spans,
        paragraphs,
        comments,
        revisions,
        footnotes,
        endnotes,
        tables,
        headersFooters,
        fields,
        contentControls,
      });
    }
  `;
  const data = jxa(script, [windowName, String(maxParagraphs)]);
  const spans = data.spans ?? [];
  delete data.spans;

  for (const p of data.paragraphs) {
    p.rawControlFlags = auditRawText(p.text);
  }
  for (const c of data.comments) {
    c.paragraphIndex = findParagraphIndexByOffset(spans, c.scopeStart);
    delete c.scopeStart;
  }
  for (const r of data.revisions) {
    r.paragraphIndex = findParagraphIndexByOffset(spans, r.revStart);
    delete r.revStart;
  }
  for (const fn of data.footnotes) {
    fn.paragraphIndex = findParagraphIndexByOffset(spans, fn.refStart);
    delete fn.refStart;
  }
  for (const en of data.endnotes) {
    en.paragraphIndex = findParagraphIndexByOffset(spans, en.refStart);
    delete en.refStart;
  }
  for (const t of data.tables) {
    const at = findParagraphIndexByOffset(spans, t.tblStart);
    t.precedingParagraphIndex = at > 0 ? at - 1 : at === 0 ? -1 : -1;
    delete t.tblStart;
  }
  data.hasToc = (data.fields ?? []).some((f) => /\bTOC\b/i.test(f.code || "") || /toc/i.test(f.type || ""));
  data.rawIssues = data.paragraphs
    .map((p) => ({ index: p.index, ...p.rawControlFlags }))
    .filter((x) => x.hasIssues);
  return data;
}

export function buildPowerPointInspectScript() {
  return `
    function run(argv) {
      const target = argv[0] || "";
      const MAX_SLIDES = Number(argv[1]) || 150;
      const app = Application("Microsoft PowerPoint");
      let pres = app.activePresentation;
      if (target) {
        const list = app.presentations();
        for (let i = 0; i < list.length; i++) {
          if (String(list[i].name()) === target) { pres = list[i]; break; }
        }
      }
      function tryNum(targets, getters, fallback) {
        for (let t = 0; t < targets.length; t++) {
          const obj = targets[t];
          if (!obj) continue;
          for (let g = 0; g < getters.length; g++) {
            try {
              const raw = getters[g](obj);
              const n = Number(raw);
              if (Number.isFinite(n)) return Math.round(n);
            } catch (e) {}
          }
        }
        return fallback;
      }
      function tryStr(targets, getters) {
        for (let t = 0; t < targets.length; t++) {
          const obj = targets[t];
          if (!obj) continue;
          for (let g = 0; g < getters.length; g++) {
            try {
              const raw = getters[g](obj);
              if (raw !== undefined && raw !== null) {
                const s = String(raw);
                if (s) return s;
              }
            } catch (e) {}
          }
        }
        return "";
      }
      const slidesOut = [];
      const slides = pres.slides();
      const limit = Math.min(slides.length, MAX_SLIDES);
      for (let i = 0; i < limit; i++) {
        const sl = slides[i];
        let layoutName = "";
        try { layoutName = String(sl.layout()); } catch (e) {}
        try { if (!layoutName) layoutName = String(sl.customLayout.name()); } catch (e) {}

        let notesText = "";
        try {
          const npShapes = sl.notesPage.shapes();
          for (let n = 0; n < npShapes.length; n++) {
            const ns = npShapes[n];
            let nsRef = null;
            try { nsRef = sl.notesPage.shapes[n]; } catch (e) {}
            const nTargets = nsRef ? [ns, nsRef] : [ns];
            let isNotesBody = false;
            const pType = tryStr(nTargets, [(o) => o.placeholderFormat.placeholderType()]);
            if (/body/i.test(pType)) isNotesBody = true;
            if (isNotesBody || (npShapes.length >= 2 && n === 1)) {
              const nt = tryStr(nTargets, [
                (o) => (o.hasTextFrame() ? o.textFrame.textRange.content() : ""),
                (o) => o.textFrame.textRange.content(),
                (o) => o.textFrame.textRange.text(),
              ]).trim();
              if (nt) { notesText = nt; break; }
            }
          }
        } catch (e) {}

        const shapes = [];
        const rawShapes = sl.shapes();
        let titleText = "";
        for (let j = 0; j < rawShapes.length; j++) {
          const sh = rawShapes[j];
          let shRef = null;
          try { shRef = sl.shapes[j]; } catch (e) {}
          const targets = shRef ? [sh, shRef] : [sh];
          let name = "", type = "", placeholderType = "", isPlaceholder = false;
          let left = 0, top = 0, width = 0, height = 0, zOrder = j + 1;
          let isPicture = false, isChart = false, isTable = false;
          const paragraphs = [];
          let text = "";

          name = tryStr(targets, [(o) => o.name()]);
          type = tryStr(targets, [(o) => o.shapeType()]);
          left = tryNum(targets, [(o) => o.leftPosition(), (o) => o.left()], 0);
          top = tryNum(targets, [(o) => o.topPosition(), (o) => o.top()], 0);
          width = tryNum(targets, [(o) => o.width()], 0);
          height = tryNum(targets, [(o) => o.height()], 0);
          zOrder = tryNum(targets, [(o) => o.zOrderPosition()], j + 1);
          try { isChart = Boolean(sh.hasChart()) || /chart/i.test(type); } catch (e) { isChart = /chart/i.test(type); }
          try { isTable = Boolean(sh.hasTable()) || /table/i.test(type); } catch (e) { isTable = /table/i.test(type); }
          isPicture = /picture|linkedPicture/i.test(type);

          try {
            if (/placeholder/i.test(type)) isPlaceholder = true;
            placeholderType = tryStr(targets, [(o) => o.placeholderFormat.placeholderType()]);
            if (placeholderType) isPlaceholder = true;
          } catch (e) {}

          // Read paragraphs individually so bullets are NOT merged into a single string (§10.2)
          for (let t = 0; t < targets.length; t++) {
            const cur = targets[t];
            if (!cur) continue;
            try {
              let hasTf = true;
              try { hasTf = Boolean(cur.hasTextFrame()); } catch (e) {}
              if (hasTf) {
                const tr = cur.textFrame.textRange;
                let paraList = null;
                try { paraList = tr.paragraphs(); } catch (e) {}
                if (paraList && paraList.length > 0) {
                  for (let p = 0; p < paraList.length; p++) {
                    const pt = tryStr([paraList[p]], [(o) => o.content(), (o) => o.text()]).replace(/[\\r\\n]+$/, "");
                    paragraphs.push(pt);
                  }
                  text = paragraphs.join("\\n").trim();
                } else {
                  const rawText = tryStr([tr], [(o) => o.content(), (o) => o.text()]).trim();
                  text = rawText;
                  if (rawText) {
                    for (const line of rawText.split(/[\\r\\n]+/)) paragraphs.push(line);
                  }
                }
                if (text || paragraphs.length) break;
              }
            } catch (e) {}
          }

          if (!titleText && text && (/title/i.test(placeholderType) || /^title\\b/i.test(name))) {
            titleText = text;
          }

          shapes.push({
            index: j,
            name,
            type,
            placeholderType,
            isPlaceholder,
            left,
            top,
            width,
            height,
            zOrder,
            isPicture,
            isChart,
            isTable,
            paragraphs,
            text,
          });
        }

        slidesOut.push({
          slide: i,
          slideNumber: i + 1,
          layoutName,
          titleText,
          notesText,
          shapes,
        });
      }
      return JSON.stringify({
        presentation: String(pres.name()),
        slideCount: slides.length,
        truncated: slides.length > MAX_SLIDES,
        slides: slidesOut,
      });
    }
  `;
}

export function inspectPowerPoint(windowName = "", options = {}) {
  const maxSlides = Number(options.maxSlides) || PPT_MAX_SLIDES;
  const overlapThreshold = options.overlapThreshold ?? 0.05;
  const runner = options.runJxa ?? jxa;
  const script = buildPowerPointInspectScript();
  const data = runner(script, [windowName, String(maxSlides)]);
  const analysis = analyzePowerPointSlides(data.slides, { overlapThreshold });
  data.overlaps = analysis.overlaps;
  data.overlapMatrix = analysis.overlapMatrix;
  data.emptyPlaceholders = analysis.emptyPlaceholders;
  data.untitledSlides = analysis.untitledSlides;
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
