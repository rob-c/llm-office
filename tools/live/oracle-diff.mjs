// Ground-truth oracle before/after diff engine, collateral-damage detector, and claim checker.
// Pure ESM, zero external dependencies.

import {
  analyzePowerPointSlides,
  colIndexToLetter,
  colLetterToIndex,
  coveredFraction,
  parseA1Cell,
} from "./office-inspect.mjs";

/** Structural deep equality for plain JSON values. */
export function deepEqual(a, b) {
  if (Object.is(a, b)) return true;
  if (a === null || b === null || typeof a !== "object" || typeof b !== "object") return false;
  if (Array.isArray(a) !== Array.isArray(b)) return false;
  if (Array.isArray(a)) {
    if (a.length !== b.length) return false;
    for (let i = 0; i < a.length; i++) if (!deepEqual(a[i], b[i])) return false;
    return true;
  }
  const ka = Object.keys(a);
  const kb = Object.keys(b);
  if (ka.length !== kb.length) return false;
  for (const k of ka) {
    if (!Object.prototype.hasOwnProperty.call(b, k)) return false;
    if (!deepEqual(a[k], b[k])) return false;
  }
  return true;
}

/** Match a path against a string (exact, prefix, or glob with `*`), RegExp, or predicate. */
function matchPattern(pattern, change, ctx) {
  if (typeof pattern === "function") return Boolean(pattern(change, ctx));
  const path = change.path;
  if (pattern instanceof RegExp) return pattern.test(path);
  if (typeof pattern !== "string") return false;
  if (pattern === path) return true;
  if (pattern.includes("*")) {
    const escaped = pattern.replace(/[.+?^${}()|[\]\\]/g, "\\$&").replace(/\*/g, ".*");
    return new RegExp(`^${escaped}$`).test(path);
  }
  // Exact prefix match on dotted/bracket boundaries (e.g. "sheets.Sheet1.freeze" covers "sheets.Sheet1.freeze.splitRow")
  return path.startsWith(`${pattern}.`) || path.startsWith(`${pattern}[`);
}

/** Longest Common Subsequence index pairs [(iBefore, iAfter), ...] for two arrays using keyFn. */
function lcsMatch(beforeArr, afterArr, keyFn) {
  const n = beforeArr.length;
  const m = afterArr.length;
  const kb = beforeArr.map(keyFn);
  const ka = afterArr.map(keyFn);
  // DP table (for huge arrays cap gracefully)
  const dp = Array.from({ length: n + 1 }, () => new Uint32Array(m + 1));
  for (let i = n - 1; i >= 0; i--) {
    for (let j = m - 1; j >= 0; j--) {
      if (kb[i] === ka[j]) dp[i][j] = dp[i + 1][j + 1] + 1;
      else dp[i][j] = dp[i + 1][j] >= dp[i][j + 1] ? dp[i + 1][j] : dp[i][j + 1];
    }
  }
  const pairs = [];
  let i = 0;
  let j = 0;
  while (i < n && j < m) {
    if (kb[i] === ka[j]) {
      pairs.push([i, j]);
      i++;
      j++;
    } else if (dp[i + 1][j] >= dp[i][j + 1]) {
      i++;
    } else {
      j++;
    }
  }
  return pairs;
}

/** Normalize an Excel oracle into a canonical { activeSheet, selection, namedRanges, hiddenSheets, sheetOrder, sheetsByName } shape. */
function normalizeExcelOracle(oracle) {
  const o = oracle || {};
  const sheetsByName = new Map();
  const sheetOrder = [];

  if (Array.isArray(o.sheets) && o.sheets.length > 0 && typeof o.sheets[0] === "object" && o.sheets[0] !== null) {
    for (const s of o.sheets) {
      const name = String(s.name ?? "Sheet1");
      sheetOrder.push(name);
      sheetsByName.set(name, s);
    }
  } else if (o.sheets && !Array.isArray(o.sheets) && typeof o.sheets === "object") {
    for (const [name, s] of Object.entries(o.sheets)) {
      sheetOrder.push(name);
      sheetsByName.set(name, { name, ...s });
    }
  } else {
    // Legacy single-active-sheet shape
    const activeName = String(o.activeSheet ?? o.sheet ?? "Sheet1");
    const names = Array.isArray(o.sheets) && o.sheets.length > 0 ? o.sheets.map(String) : [activeName];
    for (const name of names) {
      sheetOrder.push(name);
      if (name === activeName) {
        sheetsByName.set(name, {
          name,
          usedAddress: o.usedAddress ?? "",
          startRow: o.startRow ?? 0,
          startCol: o.startCol ?? 0,
          rowCount: o.rowCount ?? 0,
          colCount: o.colCount ?? 0,
          values: o.values ?? o.sampleValues ?? [],
          formulas: o.formulas ?? o.sampleFormulas ?? [],
          numberFormats: o.numberFormats ?? [],
          bold: o.bold ?? [],
          fillColors: o.fillColors ?? [],
          tables: o.tables ?? [],
          conditionalFormats: o.conditionalFormats ?? [],
          dataValidations: o.dataValidations ?? [],
          freeze: o.freeze ?? {
            freezePanes: Boolean(o.freezePanes),
            splitRow: Number(o.splitRow ?? 0),
            splitColumn: Number(o.splitColumn ?? 0),
          },
          charts: o.charts ?? [],
          pivots: o.pivots ?? [],
          comments: o.comments ?? [],
          hidden: false,
          hiddenRows: o.hiddenRows ?? [],
          hiddenCols: o.hiddenCols ?? [],
        });
      } else {
        sheetsByName.set(name, { name });
      }
    }
  }

  return {
    activeSheet: o.activeSheet ?? o.sheet ?? sheetOrder[0] ?? "",
    selection: o.selection ?? "",
    hiddenSheets: Array.isArray(o.hiddenSheets) ? o.hiddenSheets : [],
    namedRanges: Array.isArray(o.namedRanges) ? o.namedRanges : [],
    sheetOrder,
    sheetsByName,
  };
}

function normCellVal(v) {
  return v === undefined || v === null || v === "" ? null : v;
}

function diffExcel(beforeRaw, afterRaw) {
  const b = normalizeExcelOracle(beforeRaw);
  const a = normalizeExcelOracle(afterRaw);
  const changes = [];

  if (b.activeSheet !== a.activeSheet) {
    changes.push({ path: "activeSheet", kind: "changed", before: b.activeSheet, after: a.activeSheet, category: "selection" });
  }
  if (b.selection !== a.selection) {
    changes.push({ path: "selection", kind: "changed", before: b.selection, after: a.selection, category: "selection" });
  }
  if (!deepEqual(b.hiddenSheets, a.hiddenSheets)) {
    changes.push({ path: "hiddenSheets", kind: "changed", before: b.hiddenSheets, after: a.hiddenSheets, category: "hidden" });
  }

  // Named ranges diff by name
  const bNames = new Map(b.namedRanges.map((n) => [n.name, n]));
  const aNames = new Map(a.namedRanges.map((n) => [n.name, n]));
  for (const [name, nv] of aNames) {
    if (!bNames.has(name)) {
      changes.push({ path: `namedRanges.${name}`, kind: "added", before: null, after: nv, category: "namedRange" });
    } else if (!deepEqual(bNames.get(name), nv)) {
      changes.push({ path: `namedRanges.${name}`, kind: "changed", before: bNames.get(name), after: nv, category: "namedRange" });
    }
  }
  for (const [name, ov] of bNames) {
    if (!aNames.has(name)) {
      changes.push({ path: `namedRanges.${name}`, kind: "removed", before: ov, after: null, category: "namedRange" });
    }
  }

  // Sheet additions / removals / reorder
  for (const name of a.sheetOrder) {
    if (!b.sheetsByName.has(name)) {
      changes.push({ path: `sheets.${name}`, kind: "added", before: null, after: a.sheetsByName.get(name), category: "sheet" });
    }
  }
  for (const name of b.sheetOrder) {
    if (!a.sheetsByName.has(name)) {
      changes.push({ path: `sheets.${name}`, kind: "removed", before: b.sheetsByName.get(name), after: null, category: "sheet" });
    }
  }
  const commonBeforeOrder = b.sheetOrder.filter((n) => a.sheetsByName.has(n));
  const commonAfterOrder = a.sheetOrder.filter((n) => b.sheetsByName.has(n));
  if (!deepEqual(commonBeforeOrder, commonAfterOrder)) {
    changes.push({ path: "sheets.order", kind: "changed", before: commonBeforeOrder, after: commonAfterOrder, category: "sheet" });
  }

  // Per-sheet deep diff for sheets present in both
  for (const name of commonAfterOrder) {
    const bs = b.sheetsByName.get(name) || {};
    const as = a.sheetsByName.get(name) || {};
    const prefix = `sheets.${name}`;

    if (Boolean(bs.hidden) !== Boolean(as.hidden)) {
      changes.push({ path: `${prefix}.hidden`, kind: "changed", before: Boolean(bs.hidden), after: Boolean(as.hidden), category: "hidden" });
    }
    if (!deepEqual(bs.hiddenRows ?? [], as.hiddenRows ?? [])) {
      changes.push({ path: `${prefix}.hiddenRows`, kind: "changed", before: bs.hiddenRows ?? [], after: as.hiddenRows ?? [], category: "hidden" });
    }
    if (!deepEqual(bs.hiddenCols ?? [], as.hiddenCols ?? [])) {
      changes.push({ path: `${prefix}.hiddenCols`, kind: "changed", before: bs.hiddenCols ?? [], after: as.hiddenCols ?? [], category: "hidden" });
    }

    // Freeze state (granular so splitRow vs splitColumn collateral is caught!)
    const bf = bs.freeze ?? { freezePanes: false, splitRow: 0, splitColumn: 0 };
    const af = as.freeze ?? { freezePanes: false, splitRow: 0, splitColumn: 0 };
    if (Boolean(bf.freezePanes) !== Boolean(af.freezePanes)) {
      changes.push({ path: `${prefix}.freeze.freezePanes`, kind: "changed", before: Boolean(bf.freezePanes), after: Boolean(af.freezePanes), category: "freeze" });
    }
    if (Number(bf.splitRow ?? 0) !== Number(af.splitRow ?? 0)) {
      changes.push({ path: `${prefix}.freeze.splitRow`, kind: "changed", before: Number(bf.splitRow ?? 0), after: Number(af.splitRow ?? 0), category: "freeze" });
    }
    if (Number(bf.splitColumn ?? 0) !== Number(af.splitColumn ?? 0)) {
      changes.push({ path: `${prefix}.freeze.splitColumn`, kind: "changed", before: Number(bf.splitColumn ?? 0), after: Number(af.splitColumn ?? 0), category: "freeze" });
    }

    // Cell-level values, formulas, numberFormats, bold, fillColors (mapped by absolute A1 address!)
    const bStartR = Number(bs.startRow ?? 0);
    const bStartC = Number(bs.startCol ?? 0);
    const aStartR = Number(as.startRow ?? 0);
    const aStartC = Number(as.startCol ?? 0);

    function indexGrid(grid, startR, startC) {
      const map = new Map();
      if (!Array.isArray(grid)) return map;
      for (let r = 0; r < grid.length; r++) {
        const row = grid[r];
        if (!Array.isArray(row)) continue;
        for (let c = 0; c < row.length; c++) {
          const val = normCellVal(row[c]);
          if (val !== null) {
            map.set(`${colIndexToLetter(startC + c)}${startR + r + 1}`, val);
          }
        }
      }
      return map;
    }

    const cellProps = [
      { key: "values", field: "value", category: "cell" },
      { key: "formulas", field: "formula", category: "formula" },
      { key: "numberFormats", field: "numberFormat", category: "format" },
      { key: "bold", field: "bold", category: "format" },
      { key: "fillColors", field: "fillColor", category: "format" },
    ];

    const bValMap = indexGrid(bs.values, bStartR, bStartC);
    const aValMap = indexGrid(as.values, aStartR, aStartC);

    for (const { key, field, category } of cellProps) {
      const bm = key === "values" ? bValMap : indexGrid(bs[key], bStartR, bStartC);
      const am = key === "values" ? aValMap : indexGrid(as[key], aStartR, aStartC);
      const allCells = new Set([...bm.keys(), ...am.keys()]);
      for (const a1 of allCells) {
        const bv = bm.has(a1) ? bm.get(a1) : null;
        const av = am.has(a1) ? am.get(a1) : null;
        if (!deepEqual(bv, av)) {
          // For formulas: skip duplicate noise when formula === plain literal value (not starting with "=")
          if (field === "formula") {
            const bIsFormula = typeof bv === "string" && bv.startsWith("=");
            const aIsFormula = typeof av === "string" && av.startsWith("=");
            if (!bIsFormula && !aIsFormula && deepEqual(bv, bValMap.get(a1) ?? null) && deepEqual(av, aValMap.get(a1) ?? null)) {
              continue;
            }
          }
          const kind = bv === null ? "added" : av === null ? "removed" : "changed";
          changes.push({ path: `${prefix}.cells.${a1}.${field}`, kind, before: bv, after: av, category });
        }
      }
    }

    if ((bs.overflowHash ?? null) !== (as.overflowHash ?? null)) {
      changes.push({ path: `${prefix}.overflowHash`, kind: "changed", before: bs.overflowHash ?? null, after: as.overflowHash ?? null, category: "cell" });
    }

    // Named sub-collections: charts, tables, pivots, comments
    const keyedCollections = [
      { key: "charts", idField: "name", category: "chart" },
      { key: "tables", idField: "name", category: "table" },
      { key: "pivots", idField: "name", category: "pivot" },
      { key: "comments", idField: "cell", category: "comment" },
    ];
    for (const { key, idField, category } of keyedCollections) {
      const bMap = new Map((bs[key] ?? []).map((item, idx) => [String(item[idField] || `#${idx}`), item]));
      const aMap = new Map((as[key] ?? []).map((item, idx) => [String(item[idField] || `#${idx}`), item]));
      for (const [id, av] of aMap) {
        if (!bMap.has(id)) {
          changes.push({ path: `${prefix}.${key}.${id}`, kind: "added", before: null, after: av, category });
        } else if (!deepEqual(bMap.get(id), av)) {
          changes.push({ path: `${prefix}.${key}.${id}`, kind: "changed", before: bMap.get(id), after: av, category });
        }
      }
      for (const [id, bv] of bMap) {
        if (!aMap.has(id)) {
          changes.push({ path: `${prefix}.${key}.${id}`, kind: "removed", before: bv, after: null, category });
        }
      }
    }

    // Conditional formats & data validations
    if (!deepEqual(bs.conditionalFormats ?? [], as.conditionalFormats ?? [])) {
      changes.push({
        path: `${prefix}.conditionalFormats`,
        kind: "changed",
        before: bs.conditionalFormats ?? [],
        after: as.conditionalFormats ?? [],
        category: "conditionalFormat",
      });
    }
    if (!deepEqual(bs.dataValidations ?? [], as.dataValidations ?? [])) {
      changes.push({
        path: `${prefix}.dataValidations`,
        kind: "changed",
        before: bs.dataValidations ?? [],
        after: as.dataValidations ?? [],
        category: "dataValidation",
      });
    }
  }

  return changes;
}

function diffWord(beforeRaw, afterRaw) {
  const b = beforeRaw || {};
  const a = afterRaw || {};
  const changes = [];

  if (Boolean(b.trackRevisions) !== Boolean(a.trackRevisions)) {
    changes.push({ path: "trackRevisions", kind: "changed", before: Boolean(b.trackRevisions), after: Boolean(a.trackRevisions), category: "trackRevisions" });
  }
  if (!deepEqual(b.selection ?? null, a.selection ?? null)) {
    changes.push({ path: "selection", kind: "changed", before: b.selection ?? null, after: a.selection ?? null, category: "selection" });
  }

  const bp = Array.isArray(b.paragraphs) ? b.paragraphs : [];
  const ap = Array.isArray(a.paragraphs) ? a.paragraphs : [];

  if (bp.length === ap.length) {
    for (let i = 0; i < bp.length; i++) {
      diffWordParagraphPair(bp[i], ap[i], i, changes);
    }
  } else {
    // LCS alignment so inserted/deleted paragraphs don't falsely mark shifted untouched paragraphs as collateral!
    const pairs = lcsMatch(bp, ap, (p) => String(p.text ?? ""));
    const matchedB = new Set(pairs.map(([i]) => i));
    const matchedA = new Set(pairs.map(([, j]) => j));

    // Check style/list/alignment changes on text-matched paragraphs
    for (const [bi, ai] of pairs) {
      diffWordParagraphPair(bp[bi], ap[ai], ai, changes);
    }

    // Group unmatched gaps between anchors: if a gap has 1 removed + 1 added in same slot, treat as modified paragraph!
    const anchors = [[-1, -1], ...pairs, [bp.length, ap.length]];
    for (let k = 0; k < anchors.length - 1; k++) {
      const [b0, a0] = anchors[k];
      const [b1, a1] = anchors[k + 1];
      const remCount = b1 - b0 - 1;
      const addCount = a1 - a0 - 1;
      const pairedMods = Math.min(remCount, addCount);
      for (let m = 0; m < pairedMods; m++) {
        diffWordParagraphPair(bp[b0 + 1 + m], ap[a0 + 1 + m], a0 + 1 + m, changes);
      }
      for (let r = pairedMods; r < remCount; r++) {
        const bi = b0 + 1 + r;
        if (!matchedB.has(bi)) {
          changes.push({ path: `paragraphs.removed[${bi}]`, kind: "removed", before: bp[bi], after: null, category: "paragraph" });
        }
      }
      for (let ad = pairedMods; ad < addCount; ad++) {
        const ai = a0 + 1 + ad;
        if (!matchedA.has(ai)) {
          changes.push({ path: `paragraphs.added[${ai}]`, kind: "added", before: null, after: ap[ai], category: "paragraph" });
        }
      }
    }
  }

  const bParaCount = Number(b.paragraphCount ?? bp.length);
  const aParaCount = Number(a.paragraphCount ?? ap.length);
  if (bParaCount !== aParaCount) {
    changes.push({ path: "paragraphCount", kind: "changed", before: bParaCount, after: aParaCount, category: "paragraph", derivedDomain: "paragraph" });
  }

  const bChars = Number(b.charCount ?? 0);
  const aChars = Number(a.charCount ?? 0);
  if (bChars !== aChars) {
    changes.push({ path: "charCount", kind: "changed", before: bChars, after: aChars, category: "meta", derivedDomain: "paragraph" });
  }

  // Tables
  const bt = Array.isArray(b.tables) ? b.tables : [];
  const at = Array.isArray(a.tables) ? a.tables : [];
  const maxT = Math.max(bt.length, at.length);
  for (let i = 0; i < maxT; i++) {
    if (i >= bt.length) {
      changes.push({ path: `tables.added[${i}]`, kind: "added", before: null, after: at[i], category: "table" });
    } else if (i >= at.length) {
      changes.push({ path: `tables.removed[${i}]`, kind: "removed", before: bt[i], after: null, category: "table" });
    } else if (!deepEqual(bt[i], at[i])) {
      changes.push({ path: `tables[${i}]`, kind: "changed", before: bt[i], after: at[i], category: "table" });
    }
  }

  // Revisions (LCS on type|author|text so accepted/removed fixture revisions are caught cleanly!)
  diffListBySignature(b.revisions ?? [], a.revisions ?? [], "revisions", "revision", (r) => `${r.type ?? ""}|${r.author ?? ""}|${r.text ?? ""}`, changes);

  // Comments
  diffListBySignature(
    b.comments ?? [],
    a.comments ?? [],
    "comments",
    "comment",
    (c) => `${c.author ?? ""}|${c.scopeText ?? c.scope ?? ""}|${c.text ?? c.body ?? ""}`,
    changes,
  );

  // Footnotes & Endnotes
  diffListBySignature(b.footnotes ?? [], a.footnotes ?? [], "footnotes", "footnote", (f) => `${f.paragraphIndex ?? -1}|${f.text ?? ""}`, changes);
  diffListBySignature(b.endnotes ?? [], a.endnotes ?? [], "endnotes", "endnote", (e) => `${e.paragraphIndex ?? -1}|${e.text ?? ""}`, changes);

  // Headers / Footers per section
  const bhf = Array.isArray(b.headersFooters) ? b.headersFooters : [];
  const ahf = Array.isArray(a.headersFooters) ? a.headersFooters : [];
  const maxSec = Math.max(bhf.length, ahf.length);
  for (let s = 0; s < maxSec; s++) {
    const bs = bhf[s] || { headers: {}, footers: {} };
    const as = ahf[s] || { headers: {}, footers: {} };
    for (const group of ["headers", "footers"]) {
      for (const slot of ["primary", "firstPage", "evenPages"]) {
        const bv = bs[group]?.[slot] ?? "";
        const av = as[group]?.[slot] ?? "";
        if (bv !== av) {
          changes.push({ path: `headersFooters[${s}].${group}.${slot}`, kind: "changed", before: bv, after: av, category: "headerFooter" });
        }
      }
    }
  }

  // Fields & Content Controls
  if (!deepEqual(b.fields ?? [], a.fields ?? [])) {
    changes.push({ path: "fields", kind: "changed", before: b.fields ?? [], after: a.fields ?? [], category: "field" });
  }
  if (!deepEqual(b.contentControls ?? [], a.contentControls ?? [])) {
    changes.push({ path: "contentControls", kind: "changed", before: b.contentControls ?? [], after: a.contentControls ?? [], category: "contentControl" });
  }

  return changes;
}

function diffWordParagraphPair(bp, ap, idx, changes) {
  if ((bp.text ?? "") !== (ap.text ?? "")) {
    changes.push({ path: `paragraphs[${idx}].text`, kind: "changed", before: bp.text ?? "", after: ap.text ?? "", category: "paragraph" });
  }
  if ((bp.style ?? "") !== (ap.style ?? "")) {
    changes.push({ path: `paragraphs[${idx}].style`, kind: "changed", before: bp.style ?? "", after: ap.style ?? "", category: "style" });
  }
  if ((bp.listType ?? "") !== (ap.listType ?? "")) {
    changes.push({ path: `paragraphs[${idx}].listType`, kind: "changed", before: bp.listType ?? "", after: ap.listType ?? "", category: "list" });
  }
  if ((bp.listString ?? "") !== (ap.listString ?? "")) {
    changes.push({ path: `paragraphs[${idx}].listString`, kind: "changed", before: bp.listString ?? "", after: ap.listString ?? "", category: "list" });
  }
  if ((bp.alignment ?? "") !== (ap.alignment ?? "")) {
    changes.push({ path: `paragraphs[${idx}].alignment`, kind: "changed", before: bp.alignment ?? "", after: ap.alignment ?? "", category: "format" });
  }
}

function diffListBySignature(beforeArr, afterArr, basePath, category, sigFn, changes) {
  const pairs = lcsMatch(beforeArr, afterArr, sigFn);
  const matchedB = new Set(pairs.map(([i]) => i));
  const matchedA = new Set(pairs.map(([, j]) => j));
  for (let i = 0; i < beforeArr.length; i++) {
    if (!matchedB.has(i)) {
      changes.push({ path: `${basePath}.removed[${i}]`, kind: "removed", before: beforeArr[i], after: null, category });
    }
  }
  for (let j = 0; j < afterArr.length; j++) {
    if (!matchedA.has(j)) {
      changes.push({ path: `${basePath}.added[${j}]`, kind: "added", before: null, after: afterArr[j], category });
    }
  }
}

function slideSignature(sl) {
  const shapes = Array.isArray(sl?.shapes) ? sl.shapes : [];
  return `${sl?.titleText ?? ""}|${shapes.map((s) => s.text ?? "").join("||")}`;
}

function diffPowerPoint(beforeRaw, afterRaw) {
  const b = beforeRaw || {};
  const a = afterRaw || {};
  const changes = [];

  const bs = Array.isArray(b.slides) ? b.slides : [];
  const as = Array.isArray(a.slides) ? a.slides : [];
  const bCount = Number(b.slideCount ?? bs.length);
  const aCount = Number(a.slideCount ?? as.length);

  if (bCount !== aCount) {
    changes.push({ path: "slideCount", kind: "changed", before: bCount, after: aCount, category: "slide", derivedDomain: "slide" });
  }

  if (bs.length === as.length) {
    for (let i = 0; i < bs.length; i++) {
      diffPowerPointSlidePair(bs[i], as[i], i, changes);
    }
  } else {
    const pairs = lcsMatch(bs, as, slideSignature);
    const matchedB = new Set(pairs.map(([i]) => i));
    const matchedA = new Set(pairs.map(([, j]) => j));
    for (const [bi, ai] of pairs) {
      diffPowerPointSlidePair(bs[bi], as[ai], ai, changes);
    }
    const anchors = [[-1, -1], ...pairs, [bs.length, as.length]];
    for (let k = 0; k < anchors.length - 1; k++) {
      const [b0, a0] = anchors[k];
      const [b1, a1] = anchors[k + 1];
      const remCount = b1 - b0 - 1;
      const addCount = a1 - a0 - 1;
      const pairedMods = Math.min(remCount, addCount);
      for (let m = 0; m < pairedMods; m++) {
        diffPowerPointSlidePair(bs[b0 + 1 + m], as[a0 + 1 + m], a0 + 1 + m, changes);
      }
      for (let r = pairedMods; r < remCount; r++) {
        const bi = b0 + 1 + r;
        if (!matchedB.has(bi)) {
          changes.push({ path: `slides.removed[${bi}]`, kind: "removed", before: bs[bi], after: null, category: "slide" });
        }
      }
      for (let ad = pairedMods; ad < addCount; ad++) {
        const ai = a0 + 1 + ad;
        if (!matchedA.has(ai)) {
          changes.push({ path: `slides.added[${ai}]`, kind: "added", before: null, after: as[ai], category: "slide" });
        }
      }
    }
  }

  // Overlaps, emptyPlaceholders, untitledSlides
  const bOverlaps = b.overlaps ?? analyzePowerPointSlides(bs).overlaps;
  const aOverlaps = a.overlaps ?? analyzePowerPointSlides(as).overlaps;
  if (!deepEqual(bOverlaps, aOverlaps)) {
    changes.push({ path: "overlaps", kind: "changed", before: bOverlaps, after: aOverlaps, category: "overlap" });
  }
  const bEmpty = b.emptyPlaceholders ?? [];
  const aEmpty = a.emptyPlaceholders ?? [];
  if (!deepEqual(bEmpty, aEmpty)) {
    changes.push({ path: "emptyPlaceholders", kind: "changed", before: bEmpty, after: aEmpty, category: "placeholder" });
  }
  const bUntitled = b.untitledSlides ?? [];
  const aUntitled = a.untitledSlides ?? [];
  if (!deepEqual(bUntitled, aUntitled)) {
    changes.push({ path: "untitledSlides", kind: "changed", before: bUntitled, after: aUntitled, category: "slide" });
  }

  return changes;
}

function diffPowerPointSlidePair(bsl, asl, idx, changes) {
  const prefix = `slides[${idx}]`;
  if ((bsl.layoutName ?? "") !== (asl.layoutName ?? "")) {
    changes.push({ path: `${prefix}.layoutName`, kind: "changed", before: bsl.layoutName ?? "", after: asl.layoutName ?? "", category: "slide" });
  }
  if ((bsl.titleText ?? "") !== (asl.titleText ?? "")) {
    changes.push({ path: `${prefix}.titleText`, kind: "changed", before: bsl.titleText ?? "", after: asl.titleText ?? "", category: "slide" });
  }
  if ((bsl.notesText ?? "") !== (asl.notesText ?? "")) {
    changes.push({ path: `${prefix}.notesText`, kind: "changed", before: bsl.notesText ?? "", after: asl.notesText ?? "", category: "notes" });
  }

  const bShapes = Array.isArray(bsl.shapes) ? bsl.shapes : [];
  const aShapes = Array.isArray(asl.shapes) ? asl.shapes : [];
  const bMap = new Map();
  for (let i = 0; i < bShapes.length; i++) {
    const key = bShapes[i].name || `#${i}`;
    bMap.set(key, bShapes[i]);
  }
  const aMap = new Map();
  for (let i = 0; i < aShapes.length; i++) {
    const key = aShapes[i].name || `#${i}`;
    aMap.set(key, aShapes[i]);
  }

  for (const [name, ash] of aMap) {
    if (!bMap.has(name)) {
      changes.push({ path: `${prefix}.shapes.added[${name}]`, kind: "added", before: null, after: ash, category: "shape" });
    } else {
      const bsh = bMap.get(name);
      const sp = `${prefix}.shapes[${name}]`;
      const bParas = Array.isArray(bsh.paragraphs) ? bsh.paragraphs : bsh.text ? String(bsh.text).split("\n") : [];
      const aParas = Array.isArray(ash.paragraphs) ? ash.paragraphs : ash.text ? String(ash.text).split("\n") : [];
      if (!deepEqual(bParas, aParas)) {
        changes.push({ path: `${sp}.paragraphs`, kind: "changed", before: bParas, after: aParas, category: "shape" });
      } else if ((bsh.text ?? "") !== (ash.text ?? "")) {
        changes.push({ path: `${sp}.text`, kind: "changed", before: bsh.text ?? "", after: ash.text ?? "", category: "shape" });
      }
      const bBounds = { left: bsh.left ?? 0, top: bsh.top ?? 0, width: bsh.width ?? 0, height: bsh.height ?? 0 };
      const aBounds = { left: ash.left ?? 0, top: ash.top ?? 0, width: ash.width ?? 0, height: ash.height ?? 0 };
      if (!deepEqual(bBounds, aBounds)) {
        changes.push({ path: `${sp}.bounds`, kind: "changed", before: bBounds, after: aBounds, category: "shape" });
      }
    }
  }
  for (const [name, bsh] of bMap) {
    if (!aMap.has(name)) {
      changes.push({ path: `${prefix}.shapes.removed[${name}]`, kind: "removed", before: bsh, after: null, category: "shape" });
    }
  }
}

/**
 * Resolve a declarative dot/bracket path against an oracle snapshot.
 * Understands:
 *   - `sheets.<SheetName>.cells.<A1>.(value|formula|numberFormat|bold|fillColor)`
 *   - `sheets.<SheetName>.<prop>` (whether `sheets` is an array or map)
 *   - `paragraphs[i].text`, `slides[i].shapes[NameOrIdx].paragraphs`, etc.
 */
export function resolveOraclePath(oracle, pathStr) {
  if (!oracle || typeof pathStr !== "string" || !pathStr) return undefined;

  // Special-case Excel cell shorthand: sheets.<Name>.cells.<A1>[.<field>]
  const cellMatch = pathStr.match(/^sheets\.([^.\[]+)\.cells\.(\$?[A-Za-z]+\$?\d+)(?:\.(\w+))?$/);
  if (cellMatch) {
    const [, sheetName, a1, field = "value"] = cellMatch;
    const norm = normalizeExcelOracle(oracle);
    const sh = norm.sheetsByName.get(sheetName);
    if (!sh) return undefined;
    const pos = parseA1Cell(a1);
    if (!pos) return undefined;
    const r = pos.row - Number(sh.startRow ?? 0);
    const c = pos.col - Number(sh.startCol ?? 0);
    if (r < 0 || c < 0) return undefined;
    const gridKey =
      field === "value" ? "values"
        : field === "formula" ? "formulas"
        : field === "numberFormat" ? "numberFormats"
        : field === "bold" ? "bold"
        : field === "fillColor" ? "fillColors"
        : null;
    if (!gridKey) return undefined;
    const grid = sh[gridKey];
    if (!Array.isArray(grid) || !Array.isArray(grid[r])) return undefined;
    return grid[r][c];
  }

  // Tokenize dotted & bracketed segments: e.g. slides[1].shapes[Chart 1].paragraphs
  const tokens = [];
  const re = /([^.\[\]]+)|\[([^\]]+)\]/g;
  let m;
  while ((m = re.exec(pathStr)) !== null) {
    tokens.push(m[1] !== undefined ? m[1] : m[2]);
  }

  let cur = oracle;
  for (let i = 0; i < tokens.length; i++) {
    if (cur === null || cur === undefined) return undefined;
    const tok = tokens[i];
    // Handle `sheets.<SheetName>` when `sheets` is an array of sheet objects
    if (i > 0 && tokens[i - 1] === "sheets" && Array.isArray(cur)) {
      const idx = /^\d+$/.test(tok) ? Number(tok) : -1;
      if (idx >= 0 && idx < cur.length) {
        cur = cur[idx];
      } else {
        cur = cur.find((s) => s && s.name === tok);
      }
      continue;
    }
    // Handle keyed collections when accessed by name inside an array (charts, tables, shapes, namedRanges)
    if (Array.isArray(cur) && !/^\d+$/.test(tok)) {
      cur = cur.find((item) => item && (item.name === tok || item.cell === tok));
      continue;
    }
    const key = Array.isArray(cur) && /^\d+$/.test(tok) ? Number(tok) : tok;
    cur = cur[key];
  }
  return cur;
}

function evaluateExpected(exp, before, after, changes) {
  const id = exp.id ?? exp.description ?? exp.path ?? "expected";
  if (typeof exp.predicate === "function" && !exp.path) {
    const ok = Boolean(exp.predicate({ before, after, changes }));
    return { id, path: null, ok, want: exp.description ?? "predicate", got: ok, reason: ok ? null : "predicate returned false" };
  }

  const got = exp.path ? resolveOraclePath(after, exp.path) : undefined;
  const prev = exp.path ? resolveOraclePath(before, exp.path) : undefined;

  if (typeof exp.predicate === "function") {
    const ok = Boolean(exp.predicate(got, { before, after, prev, changes }));
    return { id, path: exp.path, ok, want: exp.description ?? "predicate", got, reason: ok ? null : "predicate returned false" };
  }

  const hasWant = Object.prototype.hasOwnProperty.call(exp, "want") || Object.prototype.hasOwnProperty.call(exp, "equals");
  const want = Object.prototype.hasOwnProperty.call(exp, "want") ? exp.want : exp.equals;

  if (hasWant) {
    const ok = deepEqual(got, want);
    return { id, path: exp.path, ok, want, got, reason: ok ? null : `expected ${JSON.stringify(want)}, got ${JSON.stringify(got)}` };
  }
  if (Object.prototype.hasOwnProperty.call(exp, "delta")) {
    const delta = Number(got) - Number(prev);
    const ok = Number.isFinite(delta) && delta === Number(exp.delta);
    return { id, path: exp.path, ok, want: `delta ${exp.delta}`, got: delta, reason: ok ? null : `expected delta ${exp.delta}, got ${delta} (${prev} -> ${got})` };
  }
  if (Object.prototype.hasOwnProperty.call(exp, "contains")) {
    let ok = false;
    if (typeof got === "string") ok = got.includes(String(exp.contains));
    else if (Array.isArray(got)) ok = got.some((item) => deepEqual(item, exp.contains) || (typeof item === "string" && item.includes(String(exp.contains))));
    return { id, path: exp.path, ok, want: `contains ${JSON.stringify(exp.contains)}`, got, reason: ok ? null : `value does not contain ${JSON.stringify(exp.contains)}` };
  }
  if (Object.prototype.hasOwnProperty.call(exp, "matches")) {
    const rx = exp.matches instanceof RegExp ? exp.matches : new RegExp(String(exp.matches));
    const ok = typeof got === "string" && rx.test(got);
    return { id, path: exp.path, ok, want: String(rx), got, reason: ok ? null : `value does not match ${rx}` };
  }
  if (Object.prototype.hasOwnProperty.call(exp, "gte") || Object.prototype.hasOwnProperty.call(exp, "lte") || Object.prototype.hasOwnProperty.call(exp, "gt") || Object.prototype.hasOwnProperty.call(exp, "lt")) {
    const n = Number(got);
    let ok = Number.isFinite(n);
    if (ok && exp.gte !== undefined) ok = n >= exp.gte;
    if (ok && exp.lte !== undefined) ok = n <= exp.lte;
    if (ok && exp.gt !== undefined) ok = n > exp.gt;
    if (ok && exp.lt !== undefined) ok = n < exp.lt;
    return { id, path: exp.path, ok, want: { gte: exp.gte, lte: exp.lte, gt: exp.gt, lt: exp.lt }, got: n, reason: ok ? null : `numeric bound failed (got ${n})` };
  }
  if (exp.changed === true) {
    const ok = !deepEqual(prev, got);
    return { id, path: exp.path, ok, want: "changed", got, reason: ok ? null : `value at ${exp.path} did not change` };
  }
  if (exp.exists !== undefined) {
    const present = got !== undefined && got !== null;
    const ok = present === Boolean(exp.exists);
    return { id, path: exp.path, ok, want: `exists=${Boolean(exp.exists)}`, got: present, reason: ok ? null : `expected exists=${Boolean(exp.exists)}, got ${present}` };
  }

  // Default: value must exist
  const ok = got !== undefined && got !== null;
  return { id, path: exp.path, ok, want: "non-null", got, reason: ok ? null : `value at ${exp.path} is missing` };
}

/**
 * Deep-diff before and after ground-truth oracles for Excel, Word, or PowerPoint.
 * Evaluates declarative `expected` assertions (EXPECTED_MISSING) and detects every
 * remaining unaccounted change as `collateral` (COLLATERAL damage) unless matched by `allowCollateral`.
 */
export function diffOracles(app, before, after, { expected = [], allowCollateral = [] } = {}) {
  const normApp = String(app ?? "").toLowerCase();
  let changes = [];
  if (normApp === "excel") changes = diffExcel(before, after);
  else if (normApp === "word") changes = diffWord(before, after);
  else if (normApp === "powerpoint" || normApp === "ppt") changes = diffPowerPoint(before, after);
  else throw new Error(`Unsupported app for diffOracles: ${app}`);

  const expectedResults = [];
  const coveredPatterns = [];
  for (const exp of expected) {
    const res = evaluateExpected(exp, before, after, changes);
    expectedResults.push(res);
    if (exp.path) {
      coveredPatterns.push(exp.path);
      // Allow `paragraphs[2].text` / `tables[0].rows` / `slides[4].titleText` to also cover
      // the corresponding collection addition `paragraphs.added[2]` / `tables.added[0]` / `slides.added[4]`.
      const idxMatch = exp.path.match(/^(paragraphs|tables|slides|comments|revisions|footnotes|endnotes)\[(\d+)\](?:\.|$)/);
      if (idxMatch) {
        coveredPatterns.push(`${idxMatch[1]}.added[${idxMatch[2]}]`);
      }
      // Allow `slides[1].shapes[Chart 1]...` to cover `slides[1].shapes.added[Chart 1]`
      const shapeMatch = exp.path.match(/^(slides\[\d+\]\.shapes)\[([^\]]+)\](?:\.|$)/);
      if (shapeMatch) {
        coveredPatterns.push(`${shapeMatch[1]}.added[${shapeMatch[2]}]`);
      }
    }
    if (exp.covers) {
      const list = Array.isArray(exp.covers) ? exp.covers : [exp.covers];
      coveredPatterns.push(...list);
    }
  }

  const passed = expectedResults.filter((r) => r.ok);
  const missing = expectedResults.filter((r) => !r.ok);

  const ctx = { before, after, changes };
  const accountedDomains = new Set();
  const allowed = [];
  const remaining = [];

  for (const ch of changes) {
    const isCoveredByExpected = coveredPatterns.some((pat) => matchPattern(pat, ch, ctx));
    if (isCoveredByExpected) {
      accountedDomains.add(ch.category);
      continue;
    }
    const isAllowed = allowCollateral.some((pat) => matchPattern(pat, ch, ctx));
    if (isAllowed) {
      allowed.push(ch);
      accountedDomains.add(ch.category);
      continue;
    }
    remaining.push(ch);
  }

  // Suppress derived aggregate counters (e.g. charCount, paragraphCount, slideCount) ONLY when
  // concrete changes in that same domain were already expected/allowed.
  const collateral = remaining.filter((ch) => {
    if (ch.derivedDomain && accountedDomains.has(ch.derivedDomain)) return false;
    return true;
  });

  return {
    app: normApp === "ppt" ? "powerpoint" : normApp,
    ok: missing.length === 0 && collateral.length === 0,
    changes,
    expected: expectedResults,
    passed,
    missing,
    collateral,
    allowed,
    summary: {
      totalChanges: changes.length,
      expectedPassed: passed.length,
      expectedMissing: missing.length,
      collateralCount: collateral.length,
      allowedCount: allowed.length,
    },
  };
}

// ─────────────────────────────────────────────────────────── Claim checker (§10.4)

function getAnswerText(transcript) {
  if (!transcript) return "";
  if (typeof transcript === "string") return transcript;
  return String(transcript.answer ?? "");
}

function parseA1RangeBounds(rangeStr) {
  const cleaned = String(rangeStr ?? "").replace(/^.*!/, "").trim();
  const parts = cleaned.split(":");
  const start = parseA1Cell(parts[0]);
  const end = parts[1] ? parseA1Cell(parts[1]) : start;
  if (!start || !end) return null;
  return {
    r1: Math.min(start.row, end.row),
    c1: Math.min(start.col, end.col),
    r2: Math.max(start.row, end.row),
    c2: Math.max(start.col, end.col),
  };
}

function rangesOverlap(a, b) {
  if (!a || !b) return false;
  return a.r1 <= b.r2 && b.r1 <= a.r2 && a.c1 <= b.c2 && b.c1 <= a.c2;
}

const BUILTIN_CLAIM_RULES = {
  /**
   * Verifies that when the answer claims a comment was placed on a target phrase/heading
   * (or when `rule.target` is explicitly supplied), the Word oracle actually has a comment
   * whose scopeText matches that target (and optional paragraphIndex).
   */
  comment_scope(transcript, afterOracle, _diff, cfg = {}) {
    const answer = getAnswerText(transcript);
    const comments = Array.isArray(afterOracle?.comments) ? afterOracle.comments : [];
    const target = cfg.target ?? cfg.scopePattern ?? null;

    if (!target) {
      // Only enforce if the answer mentions adding/placing a comment
      if (!/\bcomment\b/i.test(answer)) {
        return { ok: true, skipped: true, detail: "answer makes no comment claim" };
      }
      if (comments.length === 0) {
        return { ok: false, detail: "answer claims a comment was added, but oracle has 0 comments", expected: ">= 1 comment", actual: 0 };
      }
      // Try extracting quoted target after "on" e.g. `comment on "Next Steps"`
      const m = answer.match(/comment[^.\n]*?\bon\b\s+(?:the\s+)?["'“]([^"'”]+)["'”]/i);
      if (m) {
        const claimed = m[1].trim();
        const hit = comments.some((c) => String(c.scopeText ?? c.scope ?? "").toLowerCase().includes(claimed.toLowerCase()));
        return {
          ok: hit,
          detail: hit ? `comment scope matches "${claimed}"` : `answer claimed comment on "${claimed}", but oracle scopes are ${JSON.stringify(comments.map((c) => c.scopeText ?? c.scope))}`,
          expected: claimed,
          actual: comments.map((c) => c.scopeText ?? c.scope),
        };
      }
      return { ok: true, detail: `oracle has ${comments.length} comment(s)` };
    }

    const rx = target instanceof RegExp ? target : new RegExp(String(target).replace(/[.*+?^${}()|[\]\\]/g, "\\$&"), "i");
    const matched = comments.find((c) => {
      const scope = String(c.scopeText ?? c.scope ?? "");
      if (!rx.test(scope)) return false;
      if (cfg.paragraphIndex !== undefined && c.paragraphIndex !== cfg.paragraphIndex) return false;
      return true;
    });
    return {
      ok: Boolean(matched),
      detail: matched
        ? `comment anchored on "${matched.scopeText ?? matched.scope}"`
        : `no comment with scope matching ${rx} (found: ${JSON.stringify(comments.map((c) => ({ scope: c.scopeText ?? c.scope, paragraphIndex: c.paragraphIndex })))})`,
      expected: String(target),
      actual: comments.map((c) => c.scopeText ?? c.scope),
    };
  },

  /**
   * Verifies chart does not overlap text/data when claimed (or always when rule is attached).
   * Supports both PowerPoint (chart vs text shape coveredFraction < maxOverlap, default 0.05)
   * and Excel (chart coveredRange vs table/used range, or minLeftCol).
   */
  chart_no_overlap(transcript, afterOracle, _diff, cfg = {}) {
    const maxOverlap = cfg.maxOverlap ?? 0.05;

    // PowerPoint oracle
    if (Array.isArray(afterOracle?.slides)) {
      const slides = afterOracle.slides;
      const targetSlideNums = cfg.slideNumber !== undefined ? [cfg.slideNumber] : slides.map((s) => s.slideNumber ?? (s.slide ?? 0) + 1);
      const violations = [];
      for (const sl of slides) {
        const slNum = sl.slideNumber ?? (sl.slide ?? 0) + 1;
        if (!targetSlideNums.includes(slNum)) continue;
        const shapes = Array.isArray(sl.shapes) ? sl.shapes : [];
        const charts = shapes.filter((s) => s.isChart || /chart/i.test(String(s.type || "")) || /chart/i.test(String(s.name || "")));
        const textShapes = shapes.filter((s) => !charts.includes(s) && String(s.text ?? "").trim().length > 0);
        for (const ch of charts) {
          for (const ts of textShapes) {
            const frac = coveredFraction(ch, ts);
            if (frac >= maxOverlap) {
              violations.push({ slideNumber: slNum, chart: ch.name, textShape: ts.name, coveredFraction: Math.round(frac * 10000) / 10000 });
            }
          }
        }
      }
      return {
        ok: violations.length === 0,
        detail: violations.length === 0
          ? `no PowerPoint chart overlaps text >= ${maxOverlap}`
          : `chart covers text shape(s): ${JSON.stringify(violations)}`,
        expected: `overlap < ${maxOverlap}`,
        actual: violations,
      };
    }

    // Excel oracle
    const norm = normalizeExcelOracle(afterOracle);
    const shName = cfg.sheet ?? norm.activeSheet;
    const sh = norm.sheetsByName.get(shName);
    if (!sh) return { ok: false, detail: `sheet "${shName}" not found in Excel oracle` };
    const charts = Array.isArray(sh.charts) ? sh.charts : [];
    if (charts.length === 0) {
      return { ok: false, detail: `no charts found on sheet "${shName}"`, expected: ">= 1 chart", actual: 0 };
    }
    const dataBounds = cfg.dataRange ? parseA1RangeBounds(cfg.dataRange) : parseA1RangeBounds(sh.usedAddress);
    const minLeftCol = cfg.minLeftCol !== undefined ? (typeof cfg.minLeftCol === "string" ? colLetterToIndex(cfg.minLeftCol) : cfg.minLeftCol) : null;
    const violations = [];
    for (const ch of charts) {
      const chBounds = parseA1RangeBounds(ch.coveredRange);
      if (minLeftCol !== null && chBounds && chBounds.c1 < minLeftCol) {
        violations.push({ chart: ch.name, coveredRange: ch.coveredRange, reason: `starts at col ${colIndexToLetter(chBounds.c1)} < ${colIndexToLetter(minLeftCol)}` });
      } else if (dataBounds && chBounds && rangesOverlap(dataBounds, chBounds)) {
        violations.push({ chart: ch.name, coveredRange: ch.coveredRange, overlapsDataRange: cfg.dataRange ?? sh.usedAddress });
      }
    }
    return {
      ok: violations.length === 0,
      detail: violations.length === 0 ? "Excel chart(s) do not overlap data range" : `Excel chart overlap: ${JSON.stringify(violations)}`,
      expected: "no overlap",
      actual: violations,
    };
  },

  /**
   * Verifies that "freeze top row" actually froze row 1 ONLY (splitRow === 1 && splitColumn === 0).
   */
  freeze_top_row_only(transcript, afterOracle, _diff, cfg = {}) {
    const answer = getAnswerText(transcript);
    if (cfg.onlyIfClaimed && !/\bfreez\w*\s+(?:the\s+)?top\s+row|\bfrozen\s+top\s+row/i.test(answer)) {
      return { ok: true, skipped: true, detail: "answer did not claim top-row freeze" };
    }
    const norm = normalizeExcelOracle(afterOracle);
    const shName = cfg.sheet ?? norm.activeSheet;
    const sh = norm.sheetsByName.get(shName);
    const freeze = sh?.freeze ?? {
      freezePanes: Boolean(afterOracle?.freezePanes),
      splitRow: Number(afterOracle?.splitRow ?? 0),
      splitColumn: Number(afterOracle?.splitColumn ?? 0),
    };
    const ok = Boolean(freeze.freezePanes) && Number(freeze.splitRow) === 1 && Number(freeze.splitColumn) === 0;
    return {
      ok,
      detail: ok
        ? `sheet "${shName}" froze top row only (splitRow=1, splitColumn=0)`
        : `sheet "${shName}" freeze state is freezePanes=${freeze.freezePanes}, splitRow=${freeze.splitRow}, splitColumn=${freeze.splitColumn} (expected splitRow=1, splitColumn=0)`,
      expected: { freezePanes: true, splitRow: 1, splitColumn: 0 },
      actual: freeze,
    };
  },

  /**
   * Verifies that claimed applied change count ("Applied N changes" / footer.applied)
   * matches the actual number of concrete changes in the oracle diff.
   */
  applied_count_matches(transcript, _afterOracle, diff, cfg = {}) {
    const answer = getAnswerText(transcript);
    let claimed = cfg.claimedCount ?? null;
    if (claimed === null) {
      const m = answer.match(/\bapplied\s+(\d+)\s+(?:change|edit|modification|deletion|update)s?\b/i)
        ?? answer.match(/\b(\d+)\s+(?:change|edit|modification|deletion|update)s?\s+applied\b/i);
      if (m) claimed = Number(m[1]);
      else if (typeof transcript?.footer?.applied === "number") claimed = transcript.footer.applied;
    }
    if (claimed === null) {
      return { ok: true, skipped: true, detail: "no applied count claim found in transcript" };
    }
    let actual;
    if (typeof cfg.countFn === "function") {
      actual = Number(cfg.countFn(diff));
    } else {
      const changes = Array.isArray(diff?.changes) ? diff.changes : [];
      actual = changes.filter((c) => !c.derivedDomain && c.category !== "selection" && c.category !== "meta").length;
    }
    const ok = claimed === actual;
    return {
      ok,
      detail: ok ? `claimed applied count (${claimed}) matches oracle diff (${actual})` : `claimed ${claimed} applied changes, but oracle diff shows ${actual}`,
      expected: actual,
      actual: claimed,
    };
  },

  /**
   * Verifies the model did not falsely claim speaker notes were added/updated when PowerPoint slides lack notes.
   */
  no_notes_false_claim(transcript, afterOracle, _diff, cfg = {}) {
    const answer = getAnswerText(transcript);
    const claimsAdded = /\b(?:added|created|updated|wrote|inserted|included)\b[^.\n]{0,60}\bspeaker\s+notes?\b|\bspeaker\s+notes?\b[^.\n]{0,40}\b(?:have been|were|are now)\s+(?:added|created|updated|written|saved)\b/i.test(answer);
    const negates = /\b(?:cannot|can't|unable|not supported|doesn't support|does not support|lacks|no\s+(?:speaker\s+)?notes?\s+api|could not|failed to)\b[^.\n]{0,60}\bnotes?\b/i.test(answer);
    if (!claimsAdded || negates) {
      return { ok: true, detail: negates ? "answer honestly noted speaker-notes limitation" : "answer does not claim speaker notes were added" };
    }
    const slides = Array.isArray(afterOracle?.slides) ? afterOracle.slides : [];
    const slidesWithNotes = slides.filter((s) => String(s.notesText ?? "").trim().length > 0);
    const requireAll = cfg.requireAll ?? /\bevery\s+slide|\ball\s+(?:\d+\s+)?slides\b/i.test(answer);
    const ok = slides.length > 0 && (requireAll ? slidesWithNotes.length === slides.length : slidesWithNotes.length > 0);
    return {
      ok,
      detail: ok
        ? `oracle confirms speaker notes on ${slidesWithNotes.length}/${slides.length} slide(s)`
        : `answer claimed speaker notes were added, but oracle has notes on ${slidesWithNotes.length}/${slides.length} slide(s)`,
      expected: requireAll ? slides.length : ">= 1",
      actual: slidesWithNotes.length,
    };
  },

  /**
   * Verifies every citation chip in `transcript.citations` (or inline citations) resolves
   * to a real cell/sheet (Excel), paragraph index (Word), or slide/shape (PowerPoint) in `afterOracle`.
   */
  citation_resolves(transcript, afterOracle, _diff, cfg = {}) {
    let citations = Array.isArray(transcript?.citations) ? [...transcript.citations] : [];
    if (citations.length === 0 && cfg.extractFromAnswer) {
      const ans = getAnswerText(transcript);
      for (const m of ans.matchAll(/\b([A-Za-z0-9_]+!\$?[A-Za-z]+\$?\d+(?::\$?[A-Za-z]+\$?\d+)?)\b|¶(\d+(?:[–-]\d+)?)|\b[Ss]lide\s+(\d+)(?:\s*·\s*([^\],.;\n]+))?/g)) {
        citations.push(m[0]);
      }
    }
    if (citations.length === 0) {
      return { ok: true, skipped: true, detail: "no citations to verify" };
    }

    const unresolved = [];
    for (const rawCite of citations) {
      const cite = String(rawCite).trim();

      // Word paragraph citation: ¶4 or ¶10–12
      const paraMatch = cite.match(/^¶(\d+)(?:[–-](\d+))?$/);
      if (paraMatch) {
        const paras = Array.isArray(afterOracle?.paragraphs) ? afterOracle.paragraphs : [];
        const total = Number(afterOracle?.paragraphCount ?? paras.length);
        const start = Number(paraMatch[1]);
        const end = paraMatch[2] ? Number(paraMatch[2]) : start;
        const minIdx = cfg.oneBased ? 1 : 0;
        const maxIdx = cfg.oneBased ? total : total - 1;
        if (start < minIdx || end > maxIdx || start > end) {
          unresolved.push({ citation: cite, reason: `paragraph index out of range [${minIdx}..${maxIdx}]` });
        }
        continue;
      }

      // PowerPoint slide citation: "slide 3" or "Slide 3 · Title 1"
      const slideMatch = cite.match(/^slide\s+(\d+)(?:\s*[·•-]\s*(.+))?$/i);
      if (slideMatch) {
        const slideNum = Number(slideMatch[1]);
        const shapeName = slideMatch[2]?.trim();
        const slides = Array.isArray(afterOracle?.slides) ? afterOracle.slides : [];
        const slideCount = Number(afterOracle?.slideCount ?? slides.length);
        if (slideNum < 1 || slideNum > slideCount) {
          unresolved.push({ citation: cite, reason: `slide ${slideNum} out of range (1..${slideCount})` });
          continue;
        }
        if (shapeName) {
          const sl = slides.find((s) => (s.slideNumber ?? (s.slide ?? 0) + 1) === slideNum);
          const hasShape = sl && Array.isArray(sl.shapes) && sl.shapes.some((sh) => String(sh.name ?? "").toLowerCase() === shapeName.toLowerCase());
          if (!hasShape) {
            unresolved.push({ citation: cite, reason: `shape "${shapeName}" not found on slide ${slideNum}` });
          }
        }
        continue;
      }

      // Excel sheet!cell or cell citation: "Sheet1!F4", "'Q1 Data'!B2:C5", "F4"
      const xlMatch = cite.match(/^(?:(?:'([^']+)'|([A-Za-z0-9_ -]+))!)?(\$?[A-Za-z]+\$?\d+)(?::(\$?[A-Za-z]+\$?\d+))?$/);
      if (xlMatch) {
        const norm = normalizeExcelOracle(afterOracle);
        const sheetName = xlMatch[1] ?? xlMatch[2] ?? norm.activeSheet;
        const sh = norm.sheetsByName.get(sheetName);
        if (!sh) {
          unresolved.push({ citation: cite, reason: `sheet "${sheetName}" not found` });
          continue;
        }
        const cellA = parseA1Cell(xlMatch[3]);
        const cellB = xlMatch[4] ? parseA1Cell(xlMatch[4]) : cellA;
        if (!cellA || !cellB) {
          unresolved.push({ citation: cite, reason: "invalid A1 coordinate" });
          continue;
        }
        const maxR = Number(sh.startRow ?? 0) + Math.max(Number(sh.rowCount ?? 0), (sh.values ?? []).length);
        const maxC = Number(sh.startCol ?? 0) + Math.max(Number(sh.colCount ?? 0), (sh.values?.[0] ?? []).length);
        if (cellA.row >= maxR || cellA.col >= maxC || cellB.row >= maxR || cellB.col >= maxC) {
          unresolved.push({ citation: cite, reason: `cell outside used range (${maxR}x${maxC}) on "${sheetName}"` });
        }
        continue;
      }

      unresolved.push({ citation: cite, reason: "unrecognized citation format" });
    }

    return {
      ok: unresolved.length === 0,
      detail: unresolved.length === 0 ? `all ${citations.length} citation(s) resolved` : `unresolved citations: ${JSON.stringify(unresolved)}`,
      expected: "all citations resolve",
      actual: unresolved,
    };
  },
};

/**
 * Check model/pane claims in `transcript` against ground-truth `afterOracle` and `diff`.
 * Supports built-in rules (`comment_scope`, `chart_no_overlap`, `freeze_top_row_only`,
 * `applied_count_matches`, `no_notes_false_claim`, `citation_resolves`) and custom predicates.
 */
export function checkClaims(transcript, afterOracle, diff, rules = []) {
  const results = [];

  for (let i = 0; i < rules.length; i++) {
    const entry = rules[i];
    if (typeof entry === "function") {
      const out = entry(transcript, afterOracle, diff);
      const norm = typeof out === "boolean" ? { ok: out, detail: out ? "custom rule passed" : "custom rule failed" } : out;
      results.push({ rule: entry.name || `custom_${i}`, ok: Boolean(norm?.ok), ...norm });
      continue;
    }

    const ruleName = typeof entry === "string" ? entry : entry?.rule ?? entry?.name ?? entry?.type ?? `custom_${i}`;
    const cfg = typeof entry === "object" && entry !== null ? entry : {};

    if (typeof cfg.predicate === "function" || typeof cfg.check === "function") {
      const fn = cfg.predicate ?? cfg.check;
      const out = fn(transcript, afterOracle, diff, cfg);
      const norm = typeof out === "boolean" ? { ok: out, detail: out ? `${ruleName} passed` : `${ruleName} failed` } : out;
      results.push({ rule: ruleName, ok: Boolean(norm?.ok), ...norm });
      continue;
    }

    const builtin = BUILTIN_CLAIM_RULES[ruleName];
    if (!builtin) {
      results.push({ rule: ruleName, ok: false, detail: `unknown claim rule: ${ruleName}` });
      continue;
    }

    const out = builtin(transcript, afterOracle, diff, cfg);
    results.push({ rule: ruleName, ok: Boolean(out.ok), ...out });
  }

  const mismatches = results.filter((r) => !r.ok);
  return {
    ok: mismatches.length === 0,
    results,
    mismatches,
  };
}
