// Round-2 Excel host-adapter bug regression suite (ER2-01..ER2-07, ER2-13..ER2-33, ER2-35, UI-22, UI-26)
// plus complete line/branch/function coverage for src/hosts/excel/{index,extra,inverse,verbs}.js.

import assert from "node:assert/strict";
import test from "node:test";
import { createExcelAdapter, LIMITS, restoreCell } from "../src/hosts/excel/index.js";
import { inverseFor } from "../src/hosts/excel/inverse.js";
import { VERBS } from "../src/core/verbs.js";
import { CODES } from "../src/core/errors.js";

const exec = (excel, verb, args = {}) => excel.execute({ verb, args });

function makeRange(opts = {}) {
  const vals = opts.values ?? [[1, 2], [3, 4]];
  const fmls = opts.formulas ?? vals.map((r) => [...r]);
  const r = {
    address: opts.address ?? "Sheet1!A1:B2",
    rowIndex: opts.rowIndex ?? 0,
    columnIndex: opts.columnIndex ?? 0,
    rowCount: opts.rowCount ?? vals.length,
    columnCount: opts.columnCount ?? (vals[0]?.length ?? 1),
    values: vals,
    formulas: fmls,
    text: opts.text ?? vals.map((row) => row.map((v) => String(v ?? ""))),
    numberFormat: "numberFormat" in opts ? opts.numberFormat : vals.map((row) => row.map(() => "General")),
    hasSpill: opts.hasSpill ?? false,
    isNullObject: opts.isNullObject ?? false,
    rowHidden: opts.rowHidden ?? false,
    columnHidden: opts.columnHidden ?? false,
    format: {
      font: { bold: false, italic: false, color: "#000000", size: 11, name: "Calibri", load() {} },
      fill: { color: "#FFFFFF", clear() { this.cleared = true; }, load() {} },
      borders: { getItem() { return { style: "None", weight: "Thin", color: "" }; } },
      columnWidth: opts.columnWidth ?? 60,
      rowHeight: opts.rowHeight ?? 18,
      horizontalAlignment: "General",
      verticalAlignment: "Bottom",
      wrapText: false,
      autofitColumns() {},
      autofitRows() {},
      load() {},
    },
    conditionalFormats: {
      items: [],
      add(type) {
        const cf = {
          type,
          priority: 1,
          cellValue: { format: { fill: {}, font: {} }, rule: null },
          textComparison: { format: { fill: {}, font: {} }, rule: null },
          topBottom: { format: { fill: {}, font: {} }, rule: null },
          preset: { format: { fill: {}, font: {} }, rule: null },
          custom: { format: { fill: {}, font: {} }, rule: {} },
          colorScale: { criteria: null },
        };
        this.items.push(cf);
        return cf;
      },
      clearAll() { this.items = []; },
      load() {},
    },
    dataValidation: { rule: null, errorAlert: null, clear() { this.rule = null; } },
    sort: { apply(fields, matchCase, hasHeader) { this.last = { fields, matchCase, hasHeader }; } },
    clear(kind) { this._cleared = kind; },
    merge() { this._merged = true; },
    unmerge() { this._unmerged = true; },
    autoFill(target, type) { this._autoFill = { target, type }; },
    copyFrom(src, type) { this._copiedFrom = { src, type }; },
    insert(dir) { this._inserted = dir; },
    delete(dir) { this._deleted = dir; },
    select() { this._selected = true; },
    group(by) { this._grouped = by; },
    ungroup(by) { this._ungrouped = by; },
    replaceAll() { return { value: 0 }; },
    removeDuplicates() { return { removed: 0, uniqueRemaining: 1, load() {} }; },
    getCell(row, col) {
      const cell = makeRange({
        address: r.address,
        rowIndex: r.rowIndex + row,
        columnIndex: r.columnIndex + col,
        rowCount: 1,
        columnCount: 1,
        values: [[r.values[row]?.[col] ?? ""]],
        formulas: [[r.formulas[row]?.[col] ?? ""]],
        extra: opts.cellExtra?.(row, col),
      });
      cell.getResizedRange = (dr, dc) => {
        const rc = dr + 1;
        const cc = dc + 1;
        return makeRange({
          address: r.address,
          rowIndex: r.rowIndex + row,
          columnIndex: r.columnIndex + col,
          rowCount: rc,
          columnCount: cc,
          values: r.values.slice(row, row + rc).map((rw) => rw.slice(col, col + cc)),
          formulas: r.formulas.slice(row, row + rc).map((rw) => rw.slice(col, col + cc)),
          ...(opts.formulas2 ? { formulas2: opts.formulas2.slice(row, row + rc).map((rw) => rw.slice(col, col + cc)) } : {}),
          text: Array.isArray(r.text) ? r.text.slice(row, row + rc).map((rw) => rw.slice(col, col + cc)) : r.text,
          numberFormat: Array.isArray(r.numberFormat) ? r.numberFormat.slice(row, row + rc).map((rw) => rw.slice(col, col + cc)) : r.numberFormat,
        });
      };
      return cell;
    },
    getResizedRange(dr, dc) {
      const rc = dr + 1;
      const cc = dc + 1;
      return makeRange({
        address: r.address,
        rowIndex: r.rowIndex,
        columnIndex: r.columnIndex,
        rowCount: rc,
        columnCount: cc,
        values: r.values.slice(0, rc).map((row) => row.slice(0, cc)),
        formulas: r.formulas.slice(0, rc).map((row) => row.slice(0, cc)),
        ...(opts.formulas2 ? { formulas2: opts.formulas2.slice(0, rc).map((row) => row.slice(0, cc)) } : {}),
        text: r.text.slice(0, rc).map((row) => row.slice(0, cc)),
        numberFormat: Array.isArray(r.numberFormat) ? r.numberFormat.slice(0, rc).map((row) => row.slice(0, cc)) : r.numberFormat,
      });
    },
    getEntireRow() { return r; },
    getEntireColumn() { return r; },
    getColumn(c) { return opts.columns?.[c] ?? makeRange({ columnWidth: r.format.columnWidth }); },
    getRow(i) { return opts.rows?.[i] ?? makeRange({ rowHeight: r.format.rowHeight }); },
    load() {},
    ...(opts.extra ?? {}),
  };
  if (opts.formulas2 !== undefined) r.formulas2 = opts.formulas2;
  return r;
}

function makeTable(name = "Sales", sheetName = "Sheet1", opts = {}) {
  const rowItems = opts.rowItems ?? [
    { values: [["North", 100]], formulas: [["North", "=B2*1"]], load() {}, delete() { this._deleted = true; } },
    { values: [["South", 200]], formulas: [["South", "=B3*1"]], load() {}, delete() { this._deleted = true; } },
  ];
  const colItems = opts.colItems ?? [
    { name: "Region", filter: { criteria: null, apply(c) { this.criteria = c; } }, getTotalRowRange: () => makeRange({ address: `${sheetName}!A4`, values: [["Total"]] }), load() {} },
    { name: "Revenue", filter: { criteria: null, apply(c) { this.criteria = c; } }, getTotalRowRange: () => makeRange({ address: `${sheetName}!B4`, values: [[300]] }), load() {} },
  ];
  const table = {
    name,
    showHeaders: opts.showHeaders ?? true,
    showTotals: opts.showTotals ?? false,
    isNullObject: false,
    worksheet: opts.noWorksheet ? null : { name: sheetName, load() {} },
    rows: {
      items: rowItems,
      get count() { return rowItems.length; },
      added: [],
      add(idx, vals) {
        this.added.push({ idx, vals });
        for (const row of vals) rowItems.push({ values: [row], formulas: [row], load() {}, delete() {} });
      },
      getItemAt(i) {
        return {
          ...rowItems[i],
          delete() { rowItems.splice(i, 1); },
          getRange() { return makeRange({ values: rowItems[i].values, formulas: rowItems[i].formulas }); },
        };
      },
      load() {},
    },
    columns: {
      items: colItems,
      add(idx, _vals, colName) {
        const body = makeRange({ address: `${sheetName}!C2:C3`, rowCount: rowItems.length, columnCount: 1 });
        const col = { name: colName, getDataBodyRange: () => body, getTotalRowRange: () => makeRange({ address: `${sheetName}!C4` }), load() {} };
        colItems.push(col);
        return col;
      },
      getItem(n) {
        const hit = colItems.find((c) => c.name === n);
        if (!hit) throw new Error("ItemNotFound");
        return hit;
      },
      getItemOrNullObject(n) {
        const hit = colItems.find((c) => c.name === n);
        return hit ? { ...hit, isNullObject: false, load() {} } : { isNullObject: true, load() {} };
      },
      getItemAt(i) { return colItems[i]; },
      load() {},
    },
    getRange: () => makeRange({ address: opts.address ?? `${sheetName}!A1:B3`, rowCount: rowItems.length + 1, columnCount: colItems.length }),
    getHeaderRowRange: () => makeRange({ address: `${sheetName}!A1:B1`, values: [colItems.map((c) => c.name)] }),
    getDataBodyRange: () => makeRange({ address: `${sheetName}!A2:B3`, rowCount: rowItems.length, columnCount: colItems.length, values: rowItems.map((r) => r.values[0]) }),
    getTotalRowRange: () => makeRange({
      address: `${sheetName}!A4:B4`,
      rowCount: 1,
      columnCount: colItems.length,
      values: [opts.totalValues ?? ["Total", 300]],
      formulas: [opts.totalFormulas ?? ["Total", "=SUBTOTAL(109,[Revenue])"]],
    }),
    clearFilters() { this._clearedFilters = true; },
    convertToRange() { this._converted = true; },
    delete() { this._deleted = true; },
    load() {},
    ...(opts.extra ?? {}),
  };
  return table;
}

function makeSheet(name = "Sheet1", opts = {}) {
  const used = opts.usedRange !== undefined ? opts.usedRange : makeRange({ address: `${name}!A1:B2` });
  const tables = opts.tables ?? [];
  const charts = opts.charts ?? [];
  const pivots = opts.pivots ?? [];
  const slicers = opts.slicers ?? [];
  const shapes = opts.shapes ?? [];
  const comments = opts.comments ?? [];
  const sheet = {
    name,
    visibility: opts.visibility ?? "Visible",
    tabColor: opts.tabColor ?? "",
    position: opts.position ?? 0,
    isNullObject: false,
    autoFilter: {
      enabled: false,
      isDataFiltered: false,
      criteria: [],
      apply(range, col, criteria) { this._applied = { range, col, criteria }; },
      remove() { this._removed = true; },
      getRange() { return makeRange({ address: `${name}!A1:B3` }); },
      load() {},
    },
    protection: {
      protected: opts.protected ?? false,
      protect() { this.protected = true; },
      unprotect() { this.protected = false; },
      load() {},
    },
    freezePanes: {
      calls: [],
      freezeRows(n) { this.calls.push(["rows", n]); },
      freezeColumns(n) { this.calls.push(["cols", n]); },
      freezeAt(r) { this.calls.push(["at", r.address]); },
      unfreeze() { this.calls.push(["unfreeze"]); },
      getLocationOrNullObject() { return opts.frozenLoc ?? { isNullObject: true, load() {} }; },
    },
    tables: {
      items: tables,
      add(range, hasHeaders) {
        const t = makeTable(`Table${tables.length + 1}`, name);
        t._added = { range, hasHeaders };
        tables.push(t);
        return t;
      },
      getItemOrNullObject(n) {
        const hit = tables.find((t) => t.name === n);
        return hit ?? { isNullObject: true, load() {} };
      },
      load() {},
    },
    charts: {
      items: charts,
      add(type, source) {
        const c = { name: `Chart${charts.length + 1}`, chartType: type, source, title: {}, legend: {}, axes: { categoryAxis: { title: {} }, valueAxis: { title: {} } }, dataLabels: {}, load() {} };
        charts.push(c);
        return c;
      },
      getItem(n) {
        const hit = charts.find((c) => c.name === n);
        if (!hit) throw new Error("ItemNotFound");
        return hit;
      },
      getItemOrNullObject(n) {
        return charts.find((c) => c.name === n) ?? { isNullObject: true, load() {} };
      },
      load() {},
    },
    pivotTables: {
      items: pivots,
      add(pName, source, dest) {
        const p = {
          name: pName,
          worksheet: { name, load() {} },
          source,
          dest,
          layout: { getRange: () => makeRange({ address: `${name}!A3:C8` }) },
          hierarchies: { items: [{ name: "Region" }, { name: "Revenue" }], getItem(n) { return { name: n, fields: { getItem: () => ({ sortByLabels() {}, sortByValues() {}, applyFilter() {}, clearAllFilters() {} }) } }; }, load() {} },
          rowHierarchies: { items: [], add(h) { this.items.push(h); }, remove() {}, load() {} },
          columnHierarchies: { items: [], add(h) { this.items.push(h); }, remove() {}, load() {} },
          filterHierarchies: { items: [], add(h) { this.items.push(h); }, remove() {}, load() {} },
          dataHierarchies: { items: [], add(h) { const d = { name: `Sum of ${h.name}`, field: h, summarizeBy: "Sum" }; this.items.push(d); return d; }, remove() {}, load() {} },
          delete() { this._deleted = true; },
          refresh() {},
          load() {},
        };
        pivots.push(p);
        return p;
      },
      getItemOrNullObject(n) { return pivots.find((p) => p.name === n) ?? { isNullObject: true, load() {} }; },
      load() {},
    },
    slicers: {
      items: slicers,
      add(source, field) {
        const s = { name: `Slicer${slicers.length + 1}`, source, field, left: 0, top: 0, delete() { this._deleted = true; }, load() {} };
        slicers.push(s);
        return s;
      },
      getItemOrNullObject(n) { return slicers.find((s) => s.name === n) ?? { isNullObject: true, load() {} }; },
      load() {},
    },
    shapes: {
      items: shapes,
      addImage(b64) {
        const sh = { name: `Picture ${shapes.length + 1}`, base64: b64, left: 0, top: 0, width: 100, height: 100, lockAspectRatio: true, altTextDescription: "", delete() { this._deleted = true; }, load() {} };
        shapes.push(sh);
        return sh;
      },
      getItemOrNullObject(n) { return shapes.find((s) => s.name === n) ?? { isNullObject: true, load() {} }; },
      load() {},
    },
    comments: { items: comments, load() {} },
    names: { items: opts.names ?? [], load() {} },
    pageLayout: { setPrintTitleRows() {}, load() {} },
    getUsedRangeOrNullObject: () => used ?? { isNullObject: true, load() {} },
    getRange: opts.getRange ?? ((addr) => makeRange({ address: `${name}!${addr}`, rowCount: 2, columnCount: 2 })),
    getRangeByIndexes: opts.getRangeByIndexes ?? ((r, c, rc, cc) => makeRange({ address: `${name}!A1`, rowIndex: r, columnIndex: c, rowCount: rc, columnCount: cc })),
    activate() { this._activated = true; },
    copy() {
      const c = makeSheet(`${name} (2)`);
      c.delete = () => { c._deleted = true; };
      return c;
    },
    delete() { this._deleted = true; },
    load() {},
    ...(opts.extra ?? {}),
  };
  return sheet;
}

function makeExcel(opts = {}) {
  const sheets = opts.sheets ?? [makeSheet("Sheet1")];
  const names = opts.names ?? [];
  const allTables = () => sheets.flatMap((s) => s.tables.items);
  const allPivots = () => sheets.flatMap((s) => s.pivotTables.items);
  let activeDepth = 0;
  let maxDepth = 0;
  const workbook = {
    application: {
      calculationMode: opts.calculationMode ?? "Automatic",
      cultureInfo: { name: "en-US", numberFormat: { numberDecimalSeparator: ".", numberGroupSeparator: ",", load() {} }, load() {} },
      calculate(mode) { this._calculated = mode; },
      load() {},
      ...(opts.applicationExtra ?? {}),
    },
    worksheets: {
      items: sheets,
      getActiveWorksheet() { return opts.activeSheet ?? sheets[0]; },
      getItem(n) {
        const hit = sheets.find((s) => s.name === n);
        if (!hit) {
          const e = new Error("ItemNotFound");
          e.code = "ItemNotFound";
          throw e;
        }
        return hit;
      },
      getItemOrNullObject(n) {
        return sheets.find((s) => s.name === n) ?? { isNullObject: true, load() {} };
      },
      add(n) {
        const s = makeSheet(n ?? `Sheet${sheets.length + 1}`);
        sheets.push(s);
        return s;
      },
      load() {},
    },
    tables: {
      get items() { return allTables(); },
      getItemOrNullObject(n) { return allTables().find((t) => t.name === n) ?? { isNullObject: true, load() {} }; },
      load() {},
    },
    pivotTables: {
      get items() { return allPivots(); },
      getItemOrNullObject(n) { return allPivots().find((p) => p.name === n) ?? { isNullObject: true, load() {} }; },
      refreshAll() {},
      load() {},
    },
    names: {
      items: names,
      getItem(n) {
        const hit = names.find((x) => x.name === n);
        if (!hit) throw new Error("ItemNotFound");
        return hit;
      },
      getItemOrNullObject(n) { return names.find((x) => x.name === n) ?? { isNullObject: true, load() {} }; },
      add(n, range) {
        const item = { name: n, formula: `=${range.address}`, visible: true, isNullObject: false, load() {}, delete() { names.splice(names.indexOf(item), 1); } };
        names.push(item);
        return item;
      },
      load() {},
    },
    comments: {
      add(_range, text) { return { content: text, load() {} }; },
      getItemByCell() { return { id: "c1", replies: { add() {} }, delete() {}, load() {} }; },
    },
    getSelectedRange: opts.getSelectedRange ?? (() => makeRange({ address: `${(opts.activeSheet ?? sheets[0]).name}!A1:B2` })),
    ...(opts.workbookExtra ?? {}),
  };
  const Excel = {
    async run(fn) {
      activeDepth += 1;
      if (activeDepth > maxDepth) maxDepth = activeDepth;
      try {
        const ctx = {
          workbook,
          async sync() {
            if (opts.onSync) await opts.onSync(ctx);
          },
        };
        return await fn(ctx);
      } finally {
        activeDepth -= 1;
      }
    },
  };
  return { Excel, workbook, sheets, names, getMaxDepth: () => maxDepth };
}

// ── ER2-01, ER2-02 + UI-22, ER2-03, ER2-04: PropertyNotLoaded & Nested Excel.run ──────────
test("ER2-01, ER2-02, UI-22, ER2-03, ER2-04: strict ws.name loads, get_selection formula, zero nested Excel.run", async () => {
  // ER2-01: excel.filter clear with table syncs ws.load("name") BEFORE reading ws.name
  let nameLoaded = false;
  let nameQueued = false;
  const tbl = makeTable("Sales", "Data");
  const sData = makeSheet("Data", { tables: [tbl] });
  Object.defineProperty(sData, "name", {
    get() {
      if (!nameLoaded) throw new Error("PropertyNotLoaded: ws.name");
      return "Data";
    },
  });
  sData.load = (p) => {
    if (String(p).includes("name")) nameQueued = true;
  };
  const ex01 = makeExcel({
    sheets: [sData],
    onSync() {
      if (nameQueued) nameLoaded = true;
    },
  });
  // Override getItem so name check doesn't touch getter before load
  ex01.workbook.worksheets.getItem = () => sData;
  const ad01 = createExcelAdapter({ Excel: ex01.Excel });
  const clr = await exec(ad01, "excel.filter", { sheet: "Data", table: "Sales", clear: true });
  assert.deepEqual(clr, { sheet: "Data", filtered: false });
  assert.equal(tbl._clearedFilters, true);

  // ER2-02: get_selection multi-area fallback re-calls ws.load("name") after first sync throws
  let selNameLoaded = false;
  let selNameQueued = false;
  let syncAttempts = 0;
  const sMulti = makeSheet("Multi");
  Object.defineProperty(sMulti, "name", {
    get() {
      if (!selNameLoaded) throw new Error("PropertyNotLoaded: ws.name");
      return "Multi";
    },
  });
  sMulti.load = (p) => { if (String(p).includes("name")) selNameQueued = true; };
  sMulti.getRange = (addr) => makeRange({
    address: `Multi!${addr}`,
    rowCount: 1,
    columnCount: 1,
    values: [[42]],
    formulas: [["=21*2"]],
  });
  const ex02 = makeExcel({
    sheets: [sMulti],
    workbookExtra: {
      getSelectedRange() {
        return { load() {} };
      },
      getSelectedRanges() {
        return { address: "Multi!A1, Multi!C3", load() {} };
      },
    },
    onSync() {
      syncAttempts += 1;
      if (syncAttempts === 1) {
        // First batch fails (simulating Office.js discarding ws.load("name") on multi-area)
        selNameQueued = false;
        selNameLoaded = false;
        throw new Error("GeneralException: multi-area selection");
      }
      if (selNameQueued) selNameLoaded = true;
    },
  });
  ex02.workbook.worksheets.getItem = () => sMulti;
  const ad02 = createExcelAdapter({ Excel: ex02.Excel });
  const selRes = await exec(ad02, "excel.get_selection");
  assert.equal(selRes.sheet, "Multi");
  assert.deepEqual(selRes.areas, ["A1", "C3"]);
  // UI-22: get_selection returns top-left cell formula string alongside formulas array
  assert.equal(selRes.formula, "=21*2");
  assert.deepEqual(selRes.formulas, [{ cell: "A1", formula: "=21*2" }]);

  // UI-22: get_selection when read_range returns empty (isNullObject) omits formula cleanly
  const sEmptySel = makeSheet("EmptySel", {
    getRange: () => makeRange({ address: "EmptySel!A1", isNullObject: true }),
  });
  const adEmptySel = createExcelAdapter({ Excel: makeExcel({ sheets: [sEmptySel] }).Excel });
  const emptySelRes = await exec(adEmptySel, "excel.get_selection");
  assert.equal(emptySelRes.formula, undefined);

  // ER2-03: list_comments fallback sync re-loads ws.load("name") when first sync rejects `resolved`
  let cmNameLoaded = false;
  let cmNameQueued = false;
  let cmFailFirst = true;
  const sCm = makeSheet("Notes", {
    comments: [{ content: "Check", authorName: "Ada", getLocation: () => ({ address: "Notes!B2", load() {} }) }],
  });
  Object.defineProperty(sCm, "name", {
    get() {
      if (!cmNameLoaded) throw new Error("PropertyNotLoaded: ws.name");
      return "Notes";
    },
  });
  sCm.load = (p) => { if (String(p).includes("name")) cmNameQueued = true; };
  sCm.comments.load = (props) => {
    if (String(props).includes("resolved") && cmFailFirst) {
      sCm._failNextSync = true;
    }
  };
  const ex03 = makeExcel({
    sheets: [sCm],
    onSync() {
      if (sCm._failNextSync) {
        sCm._failNextSync = false;
        cmFailFirst = false;
        cmNameQueued = false;
        cmNameLoaded = false;
        throw new Error("PropertyNotFound: resolved");
      }
      if (cmNameQueued) cmNameLoaded = true;
    },
  });
  ex03.workbook.worksheets.getItem = () => sCm;
  const ad03 = createExcelAdapter({ Excel: ex03.Excel });
  const cmRes = await exec(ad03, "excel.list_comments");
  assert.equal(cmRes.sheet, "Notes");
  assert.equal(cmRes.comments[0].cell, "B2");

  // ER2-04: write_range, append_rows(table), and set_number_format NEVER nest Excel.run()
  const tbl04 = makeTable("T04", "Sheet1");
  const s04 = makeSheet("Sheet1", {
    tables: [tbl04],
    getRange: (addr) => makeRange({
      address: `Sheet1!${addr}`,
      rowCount: 1,
      columnCount: 1,
      values: [[999999]],
      text: [["####"]],
    }),
  });
  const ex04 = makeExcel({ sheets: [s04] });
  const ad04 = createExcelAdapter({ Excel: ex04.Excel });
  const wr = await exec(ad04, "excel.write_range", { address: "A1", values: [[999999]] });
  assert.ok(wr.too_narrow);
  const ar = await exec(ad04, "excel.append_rows", { table: "T04", values: [["East", 999999]] });
  assert.ok(ar.too_narrow);
  const nf = await exec(ad04, "excel.set_number_format", { address: "A1", format: "$#,##0" });
  assert.ok(nf.too_narrow);
  assert.equal(ex04.getMaxDepth(), 1, "Excel.run must never be nested");
});

// ── ER2-05, ER2-06, ER2-07: Older ExcelApi guards & find_errors null-object/formulas2/truncated ──
test("ER2-05, ER2-06, ER2-07: find_errors null check + formulas2 + truncated, calcMode/charts guards, list_named_ranges visible fallback", async () => {
  // ER2-05: null RangeAreas throws if areas/items/* is loaded on it; formulas2 preferred; fallback to formulas; truncated on max cap
  const sFE = makeSheet("Errs", {
    usedRange: makeRange({
      address: "Errs!A1:B5",
      extra: {
        getSpecialCellsOrNullObject(cellType) {
          if (cellType === "Constants") {
            return {
              isNullObject: true,
              load(props) {
                if (Array.isArray(props) && props.some((p) => String(p).startsWith("areas/"))) {
                  throw new Error("GeneralException: cannot load areas/items on null RangeAreas");
                }
              },
            };
          }
          let throwOnF2 = true;
          return {
            isNullObject: false,
            areas: {
              items: [
                { address: "Errs!A1:B2", rowIndex: 0, columnIndex: 0, values: [["#DIV/0!", "#REF!"], ["#N/A", 1]], formulas: [["=1/0", "=X!A1"], ["#N/A", 1]] },
              ],
            },
            load(props) {
              if (Array.isArray(props) && props.some((p) => String(p).includes("formulas2")) && throwOnF2) {
                throwOnF2 = false;
                throw new Error("ApiNotFound: formulas2");
              }
            },
          };
        },
      },
    }),
  });
  const adFE = createExcelAdapter({ Excel: makeExcel({ sheets: [sFE] }).Excel });
  const feCapped = await exec(adFE, "excel.find_errors", { sheet: "Errs", max: 2 });
  assert.equal(feCapped.errors.length, 2);
  assert.equal(feCapped.truncated, true);

  // ER2-05: formulas2 succeeds when present & multi-sheet cap sets truncated: true
  const sFE2a = makeSheet("E1", {
    usedRange: makeRange({
      address: "E1!A1:A1",
      extra: {
        getSpecialCellsOrNullObject: (t) =>
          t === "Formulas"
            ? { isNullObject: false, areas: { items: [{ address: "E1!A1", rowIndex: 0, columnIndex: 0, values: [["#CALC!"]], formulas: [["=@FILTER(A1)"]], formulas2: [["=FILTER(A1)"]] }] }, load() {} }
            : { isNullObject: true, load() {} },
      },
    }),
  });
  const sFE2b = makeSheet("E2", {
    usedRange: makeRange({ address: "E2!A1:A1", values: [["#REF!"]], formulas: [["#REF!"]] }),
  });
  const adFE2 = createExcelAdapter({ Excel: makeExcel({ sheets: [sFE2a, sFE2b] }).Excel });
  const feMulti = await exec(adFE2, "excel.find_errors", { max: 1 });
  assert.equal(feMulti.errors.length, 1);
  assert.equal(feMulti.errors[0].formula, "=FILTER(A1)");
  assert.equal(feMulti.truncated, true);

  // ER2-05: fallback banded scan hitting max cap sets truncated: true
  const sFEBand = makeSheet("Band", {
    usedRange: makeRange({ address: "Band!A1:B2", rowCount: 2, columnCount: 2 }),
    getRange: () => makeRange({ address: "Band!A1:B2", rowCount: 2, columnCount: 2, values: [["#DIV/0!", "#REF!"], ["#N/A", 1]], formulas: [["=1/0", "=2/0"], ["#N/A", 1]] }),
  });
  const adFEBand = createExcelAdapter({ Excel: makeExcel({ sheets: [sFEBand] }).Excel });
  const feBandRes = await exec(adFEBand, "excel.find_errors", { sheet: "Band", max: 1 });
  assert.equal(feBandRes.errors.length, 1);
  assert.equal(feBandRes.truncated, true);

  // ER2-06: calculationMode throwing in settle() and snapshot() + chartsBySheet throwing in snapshot()
  const sOld = makeSheet("Old");
  sOld.charts.load = () => { throw new Error("charts unsupported"); };
  const exOld = makeExcel({
    sheets: [sOld],
    applicationExtra: {
      load(prop) {
        if (String(prop).includes("calculationMode")) throw new Error("ExcelApi 1.9 required");
      },
    },
  });
  const adOld = createExcelAdapter({ Excel: exOld.Excel });
  await exec(adOld, "excel.write_range", { address: "A1", values: [[1]] });
  const afterRead = await exec(adOld, "excel.list_sheets");
  assert.equal(afterRead.calculation, undefined, "settle() recalculates cleanly even when calculationMode throws");
  assert.equal(exOld.workbook.application._calculated, "Recalculate");
  const snap = await adOld.snapshot();
  assert.ok(snap.text.includes("Old"));

  // ER2-07: list_named_ranges isolates `visible` (ExcelApi 1.7) on both workbook & worksheet names; verbs require ExcelApi 1.4
  assert.deepEqual(VERBS["excel.set_named_range"].requires, { set: "ExcelApi", version: "1.4" });
  assert.deepEqual(VERBS["excel.delete_named_range"].requires, { set: "ExcelApi", version: "1.4" });
  const sScoped = makeSheet("Scoped", {
    names: [{ name: "LocalRate", formula: "=Scoped!$A$1" }],
  });
  sScoped.names.load = (p) => {
    if (String(p).includes("visible")) throw new Error("ExcelApi 1.7 required");
  };
  const ex07 = makeExcel({
    sheets: [sScoped],
    names: [{ name: "TaxRate", formula: "=Scoped!$B$1" }, { name: "_xlfn.SEQ", formula: "=1" }],
  });
  ex07.workbook.names.load = (p) => {
    if (String(p).includes("visible")) throw new Error("ExcelApi 1.7 required");
  };
  const ad07 = createExcelAdapter({ Excel: ex07.Excel });
  const nr = await exec(ad07, "excel.list_named_ranges");
  assert.deepEqual(nr.names, [
    { name: "TaxRate", refers_to: "=Scoped!$B$1" },
    { name: "LocalRate", refers_to: "=Scoped!$A$1", scope: "Scoped" },
  ]);
});

// ── ER2-13, ER2-14, ER2-15, ER2-16, ER2-17, ER2-18, ER2-19: Undo & freeze & text escaping ──
test("ER2-13..ER2-19: freeze_panes whole-axis, hide Undo normalization, totals blank Undo, merge formula Undo, create_pivot cleanup/Undo, NEEDS_TEXT_ESCAPE, numberFormat Undo", async () => {
  // ER2-13: freeze_panes("1:2") and ("A:B") freeze rows/cols (and fallback freezeAt) instead of unfreezing
  const sFr = makeSheet("Fr", { frozenLoc: { isNullObject: false, address: "Fr!A1:XFD2", load() {} } });
  const sFc = makeSheet("Fc", { frozenLoc: { isNullObject: false, address: "Fc!A1:B1048576", load() {} } });
  const sNoAxis = makeSheet("NoAxis");
  sNoAxis.freezePanes.freezeRows = undefined;
  sNoAxis.freezePanes.freezeColumns = undefined;
  const adFr = createExcelAdapter({ Excel: makeExcel({ sheets: [sFr, sFc, sNoAxis] }).Excel });
  assert.deepEqual(await exec(adFr, "excel.freeze_panes", { sheet: "Fr", address: "1:2" }), { sheet: "Fr", frozen: true, at: "1:2" });
  assert.deepEqual(await exec(adFr, "excel.freeze_panes", { sheet: "Fr", address: "A:B" }), { sheet: "Fr", frozen: true, at: "A:B" });
  assert.deepEqual(sFr.freezePanes.calls, [["rows", 2], ["cols", 2]]);
  await exec(adFr, "excel.freeze_panes", { sheet: "NoAxis", address: "1:2" });
  await exec(adFr, "excel.freeze_panes", { sheet: "NoAxis", address: "A:B" });
  assert.deepEqual(sNoAxis.freezePanes.calls, [["at", "NoAxis!1:2"], ["at", "NoAxis!A:B"]]);

  // ER2-13: frozenRangeToCell handles A1:XFD2 -> A3 and A1:B1048576 -> C1 without XFE
  assert.deepEqual(await adFr.captureInverse({ verb: "excel.freeze_panes", args: { sheet: "Fr", freeze: false } }), {
    verb: "excel.freeze_panes",
    args: { sheet: "Fr", address: "A3", freeze: true },
  });
  assert.deepEqual(await adFr.captureInverse({ verb: "excel.freeze_panes", args: { sheet: "Fc", freeze: false } }), {
    verb: "excel.freeze_panes",
    args: { sheet: "Fc", address: "C1", freeze: true },
  });

  // ER2-14: hide_rows / hide_columns Undo normalizes "5" -> "5:5" and "B" -> "B:B" BEFORE ws.getRange
  const rangeCalls = [];
  const sHide = makeSheet("Hide", {
    getRange(addr) {
      rangeCalls.push(addr);
      return makeRange({ address: `Hide!${addr}`, rowHidden: false, columnHidden: true });
    },
  });
  const adHide = createExcelAdapter({ Excel: makeExcel({ sheets: [sHide] }).Excel });
  const invHR = await adHide.captureInverse({ verb: "excel.hide_rows", args: { sheet: "Hide", address: "5" } });
  const invHC = await adHide.captureInverse({ verb: "excel.hide_columns", args: { sheet: "Hide", address: "B", hidden: false } });
  assert.deepEqual(rangeCalls, ["5:5", "B:B"]);
  assert.equal(invHR.args.address, "5:5");
  assert.equal(invHC.args.address, "B:B");

  // ER2-15: toggle_table_totals Undo captures originally blank columns as "" too
  const tBlank = makeTable("TBlank", "Sheet1", {
    showTotals: true,
    totalValues: ["Total", ""],
    totalFormulas: ["Total", ""],
  });
  const adTot = createExcelAdapter({ Excel: makeExcel({ sheets: [makeSheet("Sheet1", { tables: [tBlank] })] }).Excel });
  const invTot = await adTot.captureInverse({ verb: "excel.toggle_table_totals", args: { table: "TBlank", show: true, totals: { Revenue: "sum" } } });
  assert.deepEqual(invTot.args.totals, { Region: "Total", Revenue: "" });

  // ER2-16: merge_cells Undo detects formula evaluating to "" in non-top-left cell
  const sMrg = makeSheet("Mrg", {
    getRange: () => makeRange({
      address: "Mrg!A1:B1",
      rowCount: 1,
      columnCount: 2,
      values: [["Header", ""]],
      formulas: [["Header", '=IF(A2>0,"","x")']],
    }),
  });
  const adMrg = createExcelAdapter({ Excel: makeExcel({ sheets: [sMrg] }).Excel });
  assert.equal(await adMrg.captureInverse({ verb: "excel.merge_cells", args: { sheet: "Mrg", address: "A1:B1" } }), null);

  // ER2-17: create_pivot uses active sheet for unqualified source (not destSheetName), cleans up auto-created destWs on error, and Undo handles "Summary!A3"
  const sSrc = makeSheet("Data");
  let capturedSrcAddr = null;
  const exPiv = makeExcel({ sheets: [sSrc] });
  const origAddWs = exPiv.workbook.worksheets.add.bind(exPiv.workbook.worksheets);
  const createdSheets = [];
  exPiv.workbook.worksheets.add = (n) => {
    const ws = origAddWs(n);
    const origAddPiv = ws.pivotTables.add.bind(ws.pivotTables);
    ws.pivotTables.add = (pName, src, dest) => {
      capturedSrcAddr = src.address;
      const p = origAddPiv(pName, src, dest);
      if (pName === "FailPivot") throw new Error("pivot failed");
      return p;
    };
    createdSheets.push(ws);
    return ws;
  };
  const adPiv = createExcelAdapter({ Excel: exPiv.Excel });
  const pivOk = await exec(adPiv, "excel.create_pivot", { name: "OkPivot", source: "A1:D10", dest_sheet: "PivotOut", dest: "A3", rows: ["Region"] });
  assert.equal(pivOk.sheet, "PivotOut");
  assert.equal(capturedSrcAddr, "Data!A1:D10", "unqualified source resolves against active sheet Data, not PivotOut");
  await assert.rejects(
    () => exec(adPiv, "excel.create_pivot", { name: "FailPivot", source: "A1:D10", dest_sheet: "OrphanDest", dest: "A3", rows: ["Region"] }),
    /pivot failed/,
  );
  assert.equal(createdSheets.find((w) => w.name === "OrphanDest")._deleted, true, "auto-created destWs must be deleted on failure");
  const invPiv = await adPiv.captureInverse({ verb: "excel.create_pivot", args: { name: "P1", source: "Data!A1:D10", dest: "Summary!A3", rows: ["Region"] } });
  assert.deepEqual(invPiv, { verb: "excel.delete_pivot", args: { sheet: "Summary", pivot: "P1" } });

  // ER2-18: broadened NEEDS_TEXT_ESCAPE protects date/time/accounting/scientific text in restoreCell & clean_range
  for (const sample of ["Mar-24", "2026-03", "12:30", "9:05 AM", "(500)", "($1,250.50)", "1e5", "1.5E-3", "02138", "TRUE"]) {
    assert.equal(restoreCell(sample, sample), `'${sample}`, `expected ${sample} to be escaped`);
  }
  assert.equal(restoreCell("North", "North"), "North");

  // ER2-19: validateNumberFormat allows "" in 2D Undo matrix (mapping to "General"), and inverse.js guards null/empty numberFormat
  const fmtWrites = [];
  const sNf = makeSheet("NF", {
    getRange(addr) {
      const r = makeRange({
        address: `NF!${addr}`,
        numberFormat: addr === "A1:B1" ? [["General", ""]] : addr === "C1" ? null : "",
      });
      return new Proxy(r, {
        set(t, p, v) {
          if (p === "numberFormat") fmtWrites.push(v);
          t[p] = v;
          return true;
        },
      });
    },
  });
  const adNf = createExcelAdapter({ Excel: makeExcel({ sheets: [sNf] }).Excel });
  await exec(adNf, "excel.set_number_format", { sheet: "NF", address: "A1:B1", format: [["$#,##0", ""]] });
  assert.deepEqual(fmtWrites.at(-1), [["$#,##0", "General"]]);
  assert.equal(await adNf.captureInverse({ verb: "excel.set_number_format", args: { sheet: "NF", address: "C1", format: "0%" } }), null);
  assert.equal(await adNf.captureInverse({ verb: "excel.set_number_format", args: { sheet: "NF", address: "D1", format: "0%" } }), null);
});

// ── ER2-20, ER2-21, ER2-22, ER2-23: spill checks, evaluate guards, orphan cleanup, set_named_range order ──
test("ER2-20..ER2-23: spill checks on 4 verbs, evaluate '=' + sheet check, orphan cleanup, set_named_range validation before delete", async () => {
  // ER2-20: spillInTheWay blocks fill_down, convert_to_values, copy_range, move_range
  const makeSpillBlocked = () => {
    const s = makeSheet("S1", {
      getRange(addr) {
        return makeRange({
          address: `S1!${addr}`,
          rowIndex: 2,
          columnIndex: 0,
          rowCount: 2,
          columnCount: 1,
          hasSpill: true,
          cellExtra: () => ({
            getSpillParentOrNullObject: () => ({
              isNullObject: false,
              address: "S1!A1",
              rowIndex: 0,
              columnIndex: 0,
              load() {},
              getSpillingToRangeOrNullObject: () => ({ isNullObject: false, address: "S1!A1:A5", load() {} }),
            }),
          }),
        });
      },
    });
    return createExcelAdapter({ Excel: makeExcel({ sheets: [s] }).Excel });
  };
  const adSpill = makeSpillBlocked();
  await assert.rejects(() => exec(adSpill, "excel.fill_down", { address: "A3:A4" }), /#SPILL!/);
  await assert.rejects(() => exec(adSpill, "excel.convert_to_values", { address: "A3:A4" }), /#SPILL!/);
  await assert.rejects(() => exec(adSpill, "excel.copy_range", { source: "B1:B2", dest: "A3" }), /#SPILL!/);
  await assert.rejects(() => exec(adSpill, "excel.move_range", { source: "B1:B2", dest: "A3" }), /#SPILL!/);

  // ER2-20: spill without extent message branch
  const sSpillNoExt = makeSheet("S1", {
    getRange: (addr) => makeRange({
      address: `S1!${addr}`,
      rowIndex: 2,
      columnIndex: 0,
      rowCount: 1,
      columnCount: 1,
      hasSpill: true,
      cellExtra: () => ({
        getSpillParentOrNullObject: () => ({
          isNullObject: false,
          address: "S1!A1",
          rowIndex: 0,
          columnIndex: 0,
          load() {},
          getSpillingToRangeOrNullObject: () => ({ isNullObject: true, load() {} }),
        }),
      }),
    }),
  });
  await assert.rejects(
    () => exec(createExcelAdapter({ Excel: makeExcel({ sheets: [sSpillNoExt] }).Excel }), "excel.convert_to_values", { address: "A3" }),
    /write outside its results/,
  );

  // ER2-21: evaluate rejects non-'=' formula & rejects missing explicit sheet BEFORE touching scratch
  const ex21 = makeExcel({ sheets: [makeSheet("Real")] });
  const ad21 = createExcelAdapter({ Excel: ex21.Excel });
  await assert.rejects(() => exec(ad21, "excel.evaluate", { formula: "SUM(A1:A5)" }), /starting with '='/);
  await assert.rejects(() => exec(ad21, "excel.evaluate", { formula: "=SUM(A1:A5)", sheet: "GhostSheet" }), /there is no sheet “GhostSheet”.*Real/);
  assert.equal(ex21.sheets.some((s) => s.name === "_llm_office_scratch"), false);
  // Empty workbook sheet list formatting branch
  const exEmptyWb = makeExcel({ sheets: [] });
  await assert.rejects(
    () => exec(createExcelAdapter({ Excel: exEmptyWb.Excel }), "excel.evaluate", { formula: "=1+1", sheet: "Nope" }),
    /there is no sheet “Nope”$/,
  );

  // ER2-22: duplicate_sheet, create_table, create_slicer clean up orphans on post-creation error
  let dupCopy = null;
  const sDup = makeSheet("Orig");
  sDup.copy = () => {
    dupCopy = {
      set name(_v) { throw new Error("DuplicateSheetName"); },
      delete() { this._deleted = true; },
      load() {},
    };
    return dupCopy;
  };
  let tblOrphan1 = null;
  let tblOrphan2 = null;
  let tblAddCall = 0;
  sDup.tables.add = () => {
    tblAddCall += 1;
    const t = {
      set name(_v) { throw new Error("DuplicateTableName"); },
      load() {},
    };
    if (tblAddCall === 1) {
      t.convertToRange = () => { t._converted = true; };
      tblOrphan1 = t;
    } else {
      t.delete = () => { throw new Error("cleanup delete failed"); };
      tblOrphan2 = t;
    }
    return t;
  };
  const existingTbl = makeTable("Sales", "Orig");
  sDup.tables.items.push(existingTbl);
  let orphanSlicer = null;
  sDup.slicers.add = () => {
    orphanSlicer = {
      set name(_v) { throw new Error("DuplicateSlicerName"); },
      delete() { this._deleted = true; },
      load() {},
    };
    return orphanSlicer;
  };
  const ad22 = createExcelAdapter({ Excel: makeExcel({ sheets: [sDup] }).Excel });
  await assert.rejects(() => exec(ad22, "excel.duplicate_sheet", { sheet: "Orig", new_name: "Dup" }), /DuplicateSheetName/);
  assert.equal(dupCopy._deleted, true);
  // duplicate_sheet cleanup catch branch
  sDup.copy = () => ({ set name(_v) { throw new Error("DupFail2"); }, delete() { throw new Error("del fail"); }, load() {} });
  await assert.rejects(() => exec(ad22, "excel.duplicate_sheet", { sheet: "Orig", new_name: "Dup2" }), /DupFail2/);
  await assert.rejects(() => exec(ad22, "excel.create_table", { sheet: "Orig", address: "A1:B2", name: "DupTbl" }), /DuplicateTableName/);
  assert.equal(tblOrphan1._converted, true);
  await assert.rejects(() => exec(ad22, "excel.create_table", { sheet: "Orig", address: "A1:B2", name: "DupTbl2" }), /DuplicateTableName/);
  assert.ok(tblOrphan2);
  await assert.rejects(() => exec(ad22, "excel.create_slicer", { sheet: "Orig", source: "Sales", field: "Region", name: "DupSl" }), /DuplicateSlicerName/);
  assert.equal(orphanSlicer._deleted, true);
  // slicer cleanup catch branch
  sDup.slicers.add = () => ({ set name(_v) { throw new Error("SlicerFail2"); }, delete() { throw new Error("del fail"); }, load() {} });
  await assert.rejects(() => exec(ad22, "excel.create_slicer", { sheet: "Orig", source: "Sales", field: "Region", name: "DupSl2" }), /SlicerFail2/);

  // ER2-23: set_named_range validates sheet and address BEFORE deleting existing name
  let oldDeleted = false;
  const ex23 = makeExcel({
    sheets: [makeSheet("Main")],
    names: [{ name: "KeepMe", formula: "=Main!$A$1", visible: true, isNullObject: false, load() {}, delete() { oldDeleted = true; } }],
  });
  const ad23 = createExcelAdapter({ Excel: ex23.Excel });
  await assert.rejects(() => exec(ad23, "excel.set_named_range", { name: "KeepMe", address: "NotAnAddress!!" }), /not a cell address/);
  assert.equal(oldDeleted, false, "invalid address must not delete existing named range");
  await assert.rejects(() => exec(ad23, "excel.set_named_range", { name: "KeepMe", sheet: "NoSuchSheet", address: "A1" }), /there is no sheet/);
  assert.equal(oldDeleted, false, "missing sheet must not delete existing named range");
});

// ── ER2-24, ER2-25, ER2-26: Table row / column / totals hardening ─────────────────────────
test("ER2-24, ER2-25, ER2-26: add_table_row, insert_table_column, toggle_table_totals", async () => {
  const tbl = makeTable("Sales", "Sheet1");
  const autoFills = [];
  const origColAdd = tbl.columns.add.bind(tbl.columns);
  tbl.columns.add = (idx, v, name) => {
    const col = origColAdd(idx, v, name);
    const body = makeRange({
      address: "Sheet1!C2:C3",
      rowCount: 2,
      columnCount: 1,
      cellExtra: () => ({
        autoFill(target, type) { autoFills.push({ name, target: target.address, type }); },
      }),
    });
    col.getDataBodyRange = () => body;
    col._body = body;
    return col;
  };
  const ad = createExcelAdapter({ Excel: makeExcel({ sheets: [makeSheet("Sheet1", { tables: [tbl] })] }).Excel });

  // ER2-24: add_table_row validation, null->"", localSeparatorIn, asLiteral
  await assert.rejects(() => exec(ad, "excel.add_table_row", { table: "Sales", values: [] }), /non-empty values array/);
  await assert.rejects(() => exec(ad, "excel.add_table_row", { table: "Sales", values: ["=SUM(A1;B1)"] }), /";"/);
  await exec(ad, "excel.add_table_row", { table: "Sales", values: ["+44 131", null, undefined, "=SUM(A1,B1)"] });
  assert.deepEqual(tbl.rows.added.at(-1).vals, [["'+44 131", "", "", "=SUM(A1,B1)"]]);

  // ER2-25: insert_table_column rejects blank name, applies asLiteral on values, autoFills hybrid [@Col]+C2 formula
  await assert.rejects(() => exec(ad, "excel.insert_table_column", { table: "Sales", name: "   " }), /non-empty column name/);
  await exec(ad, "excel.insert_table_column", { table: "Sales", name: "Phone", values: ["+44 131", null] });
  assert.deepEqual(tbl.columns.items.at(-1)._body.values, [["'+44 131"], [""], [""]]);
  await exec(ad, "excel.insert_table_column", { table: "Sales", name: "Hybrid", formula: "=[@Revenue]*C2" });
  assert.equal(autoFills.some((f) => f.name === "Hybrid"), true, "hybrid [@Col] + relative A1 formula must use autoFill");

  // ER2-26: toggle_table_totals validates all keys BEFORE mutating showTotals, checks localSeparatorIn, applies asLiteral
  tbl.showTotals = false;
  await assert.rejects(
    () => exec(ad, "excel.toggle_table_totals", { table: "Sales", show: true, totals: { Region: "Total", GhostCol: "sum" } }),
    /has no column “GhostCol”/,
  );
  assert.equal(tbl.showTotals, false, "invalid column key must not mutate table.showTotals");
  await assert.rejects(
    () => exec(ad, "excel.toggle_table_totals", { table: "Sales", show: true, totals: { Revenue: "=SUM(B2;B5)" } }),
    /";"/,
  );
  let totalWritten = null;
  tbl.columns.items[0].getTotalRowRange = () => ({
    set values(v) { totalWritten = v; },
    set formulas(v) { totalWritten = v; },
  });
  await exec(ad, "excel.toggle_table_totals", { table: "Sales", show: true, totals: { Region: "+Total", Revenue: null } });
  assert.deepEqual(totalWritten, [["'+Total"]]);
});

// ── ER2-27: goal_seek validation & large financial targets ────────────────────────────────
test("ER2-27: goal_seek validates finite goal/tolerance, single-cell, non-numeric cells, and converges on NPV=5e8", async () => {
  let x = 100;
  const s = makeSheet("Fin", {
    getRange: (addr) => {
      if (addr === "A1") {
        return {
          address: "Fin!A1",
          rowCount: 1,
          columnCount: 1,
          rowIndex: 0,
          columnIndex: 0,
          isNullObject: false,
          get values() { return [[x]]; },
          set values(v) { x = v[0][0]; },
          get formulas() { return [[x]]; },
          load() {},
        };
      }
      if (addr === "C1") {
        return makeRange({ address: "Fin!C1", rowCount: 1, columnCount: 1, values: [["TBD"]], formulas: [['="TBD"']] });
      }
      if (addr === "D1") {
        return makeRange({ address: "Fin!D1", rowCount: 1, columnCount: 1, values: [["TBD"]], formulas: [["TBD"]] });
      }
      return {
        address: "Fin!B1",
        rowCount: 1,
        columnCount: 1,
        rowIndex: 0,
        columnIndex: 1,
        isNullObject: false,
        get values() { return [[1000 * Number(x)]]; },
        formulas: [["=1000*A1"]],
        load() {},
      };
    },
  });
  const ad = createExcelAdapter({ Excel: makeExcel({ sheets: [s] }).Excel });

  await assert.rejects(() => exec(ad, "excel.goal_seek", { set_cell: "B1", by_changing: "A1", to_value: "abc" }), /finite number/);
  await assert.rejects(() => exec(ad, "excel.goal_seek", { set_cell: "B1", by_changing: "A1", to_value: 10, tolerance: 0 }), /positive finite/);
  await assert.rejects(() => exec(ad, "excel.goal_seek", { by_changing: "A1", to_value: 10 }), /requires set_cell/);
  await assert.rejects(() => exec(ad, "excel.goal_seek", { set_cell: "B1", to_value: 10 }), /requires by_changing/);
  await assert.rejects(() => exec(ad, "excel.goal_seek", { set_cell: "B1:B2", by_changing: "A1", to_value: 10 }), /must be a single cell/);
  await assert.rejects(() => exec(ad, "excel.goal_seek", { set_cell: "B1", by_changing: "A1:A2", to_value: 10 }), /must be a single cell/);
  await assert.rejects(() => exec(ad, "excel.goal_seek", { set_cell: "C1", by_changing: "A1", to_value: 10 }), /non-numeric value “TBD”/);
  await assert.rejects(() => exec(ad, "excel.goal_seek", { set_cell: "B1", by_changing: "D1", to_value: 10 }), /non-numeric value “TBD”/);

  // Large financial target: NPV = 5e8
  const res = await exec(ad, "excel.goal_seek", { set_cell: "B1", by_changing: "A1", to_value: 5e8 });
  assert.ok(Math.abs(res.achieved - 5e8) <= 5e8 * 1e-7);
  assert.ok(Math.abs(res.solution - 5e5) < 0.1);
});

// ── ER2-28, ER2-29, ER2-30: inspect_formulas, dependency_map, compare_ranges, clean_range ──
test("ER2-28, ER2-29, ER2-30: inspect_formulas string stripping & formulas2, dependency_map f!==v, compare_ranges truncation/formulas, clean_range commas/+$500/caps", async () => {
  // ER2-28: inspect_formulas resolves sheet-qualified address, guards whole col, uses formulas2, checks f!==v, strips string literals
  const sInsp = makeSheet("Audit", {
    getRange: () => makeRange({
      address: "Audit!A1:B2",
      rowCount: 2,
      columnCount: 2,
      values: [["=not a formula", 10], [20, 30]],
      formulas: [["=not a formula", '=@IF(A1="NOW()","[Other.xlsx]Sheet1!A1",10)'], ["=NOW()", "=[Book.xlsx]S1!A1"]],
      formulas2: [["=not a formula", '=IF(A1="NOW()","[Other.xlsx]Sheet1!A1",10)'], ["=NOW()", "=[Book.xlsx]S1!A1"]],
    }),
  });
  const sDep = makeSheet("LitSheet", {
    usedRange: makeRange({
      address: "LitSheet!A1:A1",
      rowCount: 1,
      columnCount: 1,
      values: [["=Audit!A1"]],
      formulas: [["=Audit!A1"]], // literal text (f === v), NOT a formula!
    }),
  });
  const ad28 = createExcelAdapter({ Excel: makeExcel({ sheets: [makeSheet("Main"), sInsp, sDep] }).Excel });
  await assert.rejects(() => exec(ad28, "excel.inspect_formulas", { address: "A:A" }), /whole column/);
  const insp = await exec(ad28, "excel.inspect_formulas", { address: "Audit!A1:B2" });
  assert.equal(insp.sheet, "Audit");
  assert.equal(insp.formulas, 3, "literal '=not a formula' must not be counted as a formula");
  assert.deepEqual(insp.volatile.map((x) => x.cell), ["A2"], "NOW() inside string literal must not be flagged");
  assert.deepEqual(insp.externalRefs.map((x) => x.cell), ["B2"], "[Other.xlsx] inside string literal must not be flagged");
  const dep = await exec(ad28, "excel.dependency_map");
  assert.equal(dep.formula_totals.LitSheet, 0);
  assert.equal(dep.edges.length, 0);

  // ER2-29: compare_ranges never reports identical: true when truncated at 500x50; formula diff detects f!==v cleanly
  const sBigA = makeSheet("BigA", {
    getRange: () => makeRange({
      address: "BigA!A1:A600",
      rowCount: 600,
      columnCount: 1,
      values: Array.from({ length: 600 }, () => [1]),
      formulas: Array.from({ length: 600 }, () => [1]),
    }),
  });
  const sBigB = makeSheet("BigB", {
    getRange: () => makeRange({
      address: "BigB!A1:A600",
      rowCount: 600,
      columnCount: 1,
      values: Array.from({ length: 600 }, () => [1]),
      formulas: Array.from({ length: 600 }, () => [1]),
    }),
  });
  const ad29 = createExcelAdapter({ Excel: makeExcel({ sheets: [sBigA, sBigB] }).Excel });
  const cmpBig = await exec(ad29, "excel.compare_ranges", { sheet_a: "BigA", address_a: "A1:A600", sheet_b: "BigB", address_b: "A1:A600" });
  assert.equal(cmpBig.truncated, true);
  assert.equal(cmpBig.identical, false);

  const sLitA = makeSheet("LitA", {
    getRange: () => makeRange({
      address: "LitA!A1:A2",
      rowCount: 2,
      columnCount: 1,
      values: [["=foo"], [10]],
      formulas: [["=foo"], ["=5+5"]],
    }),
  });
  const sLitB = makeSheet("LitB", {
    getRange: () => makeRange({
      address: "LitB!A1:A2",
      rowCount: 2,
      columnCount: 1,
      values: [["=bar"], [10]],
      formulas: [["=bar"], [10]],
    }),
  });
  const ad29b = createExcelAdapter({ Excel: makeExcel({ sheets: [sLitA, sLitB] }).Excel });
  const cmpLit = await exec(ad29b, "excel.compare_ranges", { sheet_a: "LitA", address_a: "A1:A2", sheet_b: "LitB", address_b: "A1:A2" });
  assert.equal(cmpLit.diffs[0].formula_a, undefined, "literal '=foo' vs '=bar' is a value diff, not a formula diff");
  assert.equal(cmpLit.diffs[1].formula_a, "=5+5");
  assert.equal(cmpLit.diffs[1].formula_b, 10);

  // ER2-30: clean_range preserves "12,50" (invalid thousands comma), coerces "+$500" / "$+500" / "1,234.50", enforces writeCells & SPILL_CHECK_CELLS
  let cleanedOut = null;
  const sClean = makeSheet("Cln", {
    getRange: () => {
      const r = makeRange({
        address: "Cln!A1:E1",
        rowCount: 1,
        columnCount: 5,
        values: [["12,50", "+$500", "$+250.5", "1,234.50", "Mar-24"]],
        formulas: [["12,50", "+$500", "$+250.5", "1,234.50", "Mar-24"]],
      });
      return new Proxy(r, {
        set(t, p, v) {
          if (p === "formulas" || p === "formulas2") cleanedOut = v;
          t[p] = v;
          return true;
        },
      });
    },
  });
  const ad30 = createExcelAdapter({ Excel: makeExcel({ sheets: [sClean] }).Excel });
  await assert.rejects(() => exec(ad30, "excel.clean_range", { address: "A1:Z300" }), (e) => e.code === CODES.TOO_LARGE);
  await exec(ad30, "excel.clean_range", { sheet: "Cln", address: "A1:E1" });
  assert.deepEqual(cleanedOut, [["'12,50", 500, 250.5, 1234.5, "'Mar-24"]]);
});

// ── ER2-31, ER2-32, ER2-33: DV/CF, image/slicer/link, move/trace/chart_series ─────────────
test("ER2-31, ER2-32, ER2-33: DV quoting & int/nonneg bounds, CF localSeparatorIn & leading-zero, add_image aspect ratio, set_internal_link validation, move_range/trace/configure_chart_series guards", async () => {
  const dvRange = makeRange({ address: "Main!B2:B10" });
  const sMain = makeSheet("Main", { getRange: () => dvRange });
  const sDest = makeSheet("Target Sheet");
  const pieChart = {
    name: "Pie1",
    chartType: "Pie",
    series: { items: [{ name: "S1", format: { fill: {}, line: {} }, dataLabels: {}, load() {} }], load() {} },
    load() {},
  };
  sMain.charts.items.push(pieChart);
  sMain.tables.items.push(makeTable("Sales", "Main"));
  const ad = createExcelAdapter({ Excel: makeExcel({ sheets: [sMain, sDest] }).Excel });

  // ER2-31: data_validation list source quoting + whole_number integer + text_length non-negative integer
  await exec(ad, "excel.data_validation", { address: "B2:B10", type: "list", source: "My Lists!A1:A20" });
  assert.equal(dvRange.dataValidation.rule.list.source, "='My Lists'!A1:A20");
  await exec(ad, "excel.data_validation", { address: "B2:B10", type: "list", source: "='My Lists'!A1:A20" });
  assert.equal(dvRange.dataValidation.rule.list.source, "='My Lists'!A1:A20");
  await exec(ad, "excel.data_validation", { address: "B2:B10", type: "list", source: "A1:A10" });
  assert.equal(dvRange.dataValidation.rule.list.source, "=A1:A10");
  await assert.rejects(() => exec(ad, "excel.data_validation", { address: "B2:B10", type: "whole_number", min: 1.5 }), /must be integers/);
  await assert.rejects(() => exec(ad, "excel.data_validation", { address: "B2:B10", type: "text_length", min: -1 }), /must be non-negative/);

  // ER2-31: conditional_format rejects ";" formulas and preserves leading-zero "02138" as text
  await assert.rejects(() => exec(ad, "excel.conditional_format", { address: "B2:B10", rule: "greater_than", value: "=SUM(A1;B1)" }), /";"/);
  await assert.rejects(() => exec(ad, "excel.conditional_format", { address: "B2:B10", rule: "custom_formula", formula: "=IF(A1>0;1;0)" }), /";"/);
  await exec(ad, "excel.conditional_format", { address: "B2:B10", rule: "equal_to", value: "02138" });
  assert.equal(dvRange.conditionalFormats.items.at(-1).cellValue.rule.formula1, '="02138"');

  // ER2-32: create_slicer & add_image resolveRef(anchor); add_image lockAspectRatio false when both width & height, true when only one
  const sl = await exec(ad, "excel.create_slicer", { source: "Sales", field: "Region", anchor: "'Target Sheet'!H2" });
  assert.equal(sl.sheet, "Target Sheet");
  const imgBoth = await exec(ad, "excel.add_image", { base64: "AAAA", anchor: "'Target Sheet'!C3", width: 200, height: 100 });
  assert.equal(imgBoth.sheet, "Target Sheet");
  assert.equal(imgBoth.anchor, "C3");
  assert.equal(sDest.shapes.items.at(-1).lockAspectRatio, false);
  await exec(ad, "excel.add_image", { sheet: "Main", base64: "AAAA", width: 200 });
  assert.equal(sMain.shapes.items.at(-1).lockAspectRatio, true);
  await exec(ad, "excel.add_image", { sheet: "Main", base64: "AAAA", height: 150 });
  assert.equal(sMain.shapes.items.at(-1).lockAspectRatio, true);

  // ER2-32: set_internal_link validates single-cell source and validates target_sheet & target_cell exist
  await assert.rejects(() => exec(ad, "excel.set_internal_link", { cell: "A1:B2", target_sheet: "Main" }), /must be a single cell/);
  await assert.rejects(() => exec(ad, "excel.set_internal_link", { cell: "A1", target_sheet: "NoSuchSheet" }), /there is no sheet/);
  await assert.rejects(() => exec(ad, "excel.set_internal_link", { cell: "A1", target_sheet: "Main", target_cell: "A:A" }), /whole column/);
  const lnk = await exec(ad, "excel.set_internal_link", { cell: "A1", target_sheet: "Target Sheet", target_cell: "B5" });
  assert.equal(lnk.target, "'Target Sheet'!B5");

  // ER2-33: move_range guards missing args & whole col; trace requires single cell & valid direction; configure_chart_series rejects Primary on Pie & non-int/neg series_index
  await assert.rejects(() => exec(ad, "excel.move_range", { source: "A1" }), /needs both source and dest/);
  await assert.rejects(() => exec(ad, "excel.move_range", { source: "A:A", dest: "B1" }), /whole column/);
  await assert.rejects(() => exec(ad, "excel.trace", { cell: "A1:B2" }), /not a single cell/);
  await assert.rejects(() => exec(ad, "excel.trace", { cell: "A1", direction: "sideways" }), /precedents.*dependents/);
  await assert.rejects(() => exec(ad, "excel.configure_chart_series", { chart: "Pie1", axis_group: "Primary" }), /do not support a Primary axis/);
  await assert.rejects(() => exec(ad, "excel.configure_chart_series", { chart: "Pie1", series_index: "1" }), /non-negative integer/);
  await assert.rejects(() => exec(ad, "excel.configure_chart_series", { chart: "Pie1", series_index: -1 }), /non-negative integer/);
});

// ── ER2-35 & UI-26: verbs.js previews, excel.calculate(sheet), probeAdditive, navigate(!A1) ──
test("ER2-35 & UI-26: verbs previews, excel.calculate without address, probeAdditive sheet-qualified create_table, navigate empty sheet", async () => {
  // ER2-35: verbs.js previews
  assert.equal(VERBS["excel.write_range"].preview({ address: "A1", values: [] }), "Write 0×0 to A1");
  assert.equal(VERBS["excel.write_range"].preview({ address: "A1", values: [["=SUM(A1:A2)"]], as_formulas: "false", as_text: "false" }), "Write 1×1 to A1 (1 of them as formulas)");
  assert.equal(VERBS["excel.write_range"].preview({ address: "A1", values: [["=SUM(A1:A2)"]], as_text: "true" }), "Write 1×1 to A1 (1 starting with “=” kept as text, not formulas)");
  assert.equal(VERBS["excel.format_range"].preview({ address: "A1", bold: "false", italic: "false", wrap_text: "false" }), "Format A1: not bold, not italic, no wrap");
  assert.equal(VERBS["excel.add_table_row"].preview({ table: "T", values: "not-an-array" }), "Add a row to table T: not-an-array");
  assert.equal(VERBS["excel.filter_pivot"].preview({ pivot: "P", field: "Region", items: "North" }), "Show every Region in pivot P");
  assert.equal(VERBS["excel.create_pivot"].preview({ name: "P", dest_sheet: "S", dest: "A1", rows: "bad" }), "Create pivot P at S!A1 (0 row field(s))");
  assert.equal(VERBS["excel.data_validation"].preview({ address: "A1", type: "list", source: "Lists!A1:A5" }), "Drop-down list on A1: Lists!A1:A5");
  assert.equal(VERBS["excel.filter"].preview({ address: "A1:B5", clear: "false", criterion: ">0" }), "Filter A1:B5 where column 1 is >0");
  assert.equal(VERBS["excel.group_rows"].preview({ address: "2:4", ungroup: "false" }), "Group rows 2:4");
  assert.equal(VERBS["excel.group_columns"].preview({ address: "B:C", ungroup: "false" }), "Group columns B:C");
  assert.equal(VERBS["excel.toggle_table_totals"].preview({ table: "T", show: "false" }), "Hide totals row on table T");
  assert.equal(VERBS["excel.update_pivot"].preview({ pivot: "P", refresh: "false" }), "Reshape pivot P");
  assert.equal(VERBS["excel.calculate"].preview({}), "Recalculate the workbook");
  assert.equal(VERBS["excel.calculate"].preview({ sheet: "Summary" }), "Recalculate sheet Summary");
  assert.equal(VERBS["excel.calculate"].preview({ sheet: "Summary", address: "A1:B2" }), "Recalculate and read Summary!A1:B2");

  // ER2-35: excel.calculate({ sheet }) uses ws.calculate(true) when available and falls back to app.calculate("Full")
  let wsCalcCalled = false;
  const sCalc = makeSheet("Calc", { extra: { calculate(recalc) { wsCalcCalled = recalc; } } });
  const sNoCalc = makeSheet("NoCalc");
  const exCalc = makeExcel({ sheets: [sCalc, sNoCalc] });
  const adCalc = createExcelAdapter({ Excel: exCalc.Excel });
  assert.deepEqual(await exec(adCalc, "excel.calculate", { sheet: "Calc" }), { recalculated: true, sheet: "Calc" });
  assert.equal(wsCalcCalled, true);
  assert.deepEqual(await exec(adCalc, "excel.calculate", { sheet: "NoCalc" }), { recalculated: true, sheet: "NoCalc" });
  assert.equal(exCalc.workbook.application._calculated, "Full");

  // ER2-35: probeAdditive create_table resolves sheet-qualified address
  const sMain = makeSheet("Main");
  const sWithTbl = makeSheet("HasTbl", { tables: [makeTable("T1", "HasTbl")] });
  const adProbe = createExcelAdapter({ Excel: makeExcel({ sheets: [sMain, sWithTbl] }).Excel });
  assert.deepEqual(await adProbe.probeAdditive("excel.create_table", { address: "HasTbl!A1:B5" }), { empty: false });
  assert.deepEqual(await adProbe.probeAdditive("excel.create_table", { address: "Main!A1:B5" }), { empty: true });

  // UI-26: navigate("excel:!A1:D10") resolves against active worksheet; navigate("excel:") returns early
  let selectedAddr = null;
  const sAct = makeSheet("Active", {
    getRange(addr) {
      return { select() { selectedAddr = addr; } };
    },
  });
  const adNav = createExcelAdapter({ Excel: makeExcel({ sheets: [sAct] }).Excel });
  await adNav.navigate("excel:");
  assert.equal(selectedAddr, null);
  await adNav.navigate("excel:!A1:D10");
  assert.equal(sAct._activated, true);
  assert.equal(selectedAddr, "A1:D10");
});

// ── Complete coverage for every verb preview, inverse path, and edge branch ───────────────
test("Full coverage sweep: all Excel verb previews, inverse branches, and adapter/extra edge paths", async () => {
  // Exercise every Excel verb preview across empty & rich args
  for (const [name, spec] of Object.entries(VERBS)) {
    if (spec.host !== "excel") continue;
    assert.equal(typeof spec.preview({}), "string", name);
  }
  const p = (verb, args) => VERBS[verb].preview(args);
  assert.match(p("excel.read_range", { sheet: "S", address: "A1" }), /Read A1 on S/);
  assert.match(p("excel.capture_range", { sheet: "S", address: "A1" }), /S!A1/);
  assert.match(p("excel.write_range", { sheet: "S", address: "A1", values: [["=1+1"]], as_formulas: true }), /as formulas/);
  assert.match(p("excel.write_formulas", { sheet: "S", address: "A1", formulas: [["=1"]] }), /S!A1/);
  assert.match(p("excel.append_rows", { sheet: "S", table: "T", values: [[1]] }), /table T/);
  assert.match(p("excel.format_range", { sheet: "S", address: "A1", bold: true, italic: true, font_size: 12, number_format: "0%", fill: "#fff", font_color: "#000", wrap_text: true, horizontal_alignment: "Center" }), /center/);
  assert.match(p("excel.hide_rows", { sheet: "S", address: "1:2", hidden: false }), /Show rows at S!1:2/);
  assert.match(p("excel.hide_columns", { sheet: "S", address: "A:B", hidden: false }), /Show columns at S!A:B/);
  assert.match(p("excel.merge_cells", { sheet: "S", address: "A1:B1" }), /S!A1:B1/);
  assert.match(p("excel.unmerge_cells", { sheet: "S", address: "A1:B1" }), /S!A1:B1/);
  assert.match(p("excel.resize", { address: "A:A", column_width: 20, row_height: 30 }), /20 wide 30 high/);
  assert.match(p("excel.insert_rows", { address: "2:4" }), /Insert 3 row/);
  assert.match(p("excel.insert_rows", { address: "invalid!!!" }), /Insert 1 row/);
  assert.match(p("excel.delete_rows", { address: "2:3" }), /Delete 2 row/);
  assert.match(p("excel.insert_columns", { address: "B:D" }), /Insert 3 column/);
  assert.match(p("excel.delete_columns", { address: "B:C" }), /Delete 2 column/);
  assert.match(p("excel.create_table", { sheet: "S", address: "A1:B2", name: "T" }), /T over S!A1:B2/);
  assert.match(p("excel.sort_range", { sheet: "S", address: "A1:B2", keys: [{ column: 1 }] }), /S!A1:B2 by 1/);
  assert.match(p("excel.freeze_panes", { freeze: false }), /Unfreeze/);
  assert.match(p("excel.protect_sheet", { protect: false }), /Unprotect/);
  assert.match(p("excel.create_chart", { sheet: "S", source: "A1:B2", chart_type: "line" }), /line chart of S!A1:B2/);
  assert.match(p("excel.configure_chart", { chart: "C", title: "T" }), /title “T”/);
  assert.match(p("excel.read_cell", { sheet: "S", cell: "A1" }), /S!A1/);
  assert.match(p("excel.add_table_row", { table: "T", values: ["a", "b"] }), /a \| b/);
  assert.match(p("excel.refresh_pivot", { pivot: "P" }), /Refresh pivot P/);
  assert.match(p("excel.add_image", { attachment: 1 }), /attached picture 1/);
  assert.match(p("excel.list_pivots", { sheet: "S" }), /on S/);
  assert.match(p("excel.update_pivot", { pivot: "P", rows: ["R"], columns: [], filters: ["F"], values: ["V", { field: "W", summarize_by: "average" }] }), /average of W/);
  assert.match(p("excel.update_pivot", { pivot: "P", refresh: true }), /refresh/);
  assert.match(p("excel.update_pivot", { pivot: "P", values: [] }), /values: none/);
  assert.match(p("excel.sort_pivot", { pivot: "P", field: "F", order: "desc", by: "V" }), /largest first/);
  assert.match(p("excel.filter_pivot", { pivot: "P", field: "F", items: ["A"] }), /Show only A/);
  assert.match(p("excel.create_pivot", { name: "P", dest_sheet: "S", dest: "A1", rows: ["R"] }), /1 row/);
  assert.match(p("excel.add_comment", { sheet: "S", cell: "A1", text: "hi" }), /S!A1/);
  assert.match(p("excel.respond_to_comment", { cell: "A1", text: "ok" }), /Reply on A1/);
  assert.match(p("excel.conditional_format", { sheet: "S", address: "A1", rule: "color_scale" }), /Colour scale/);
  assert.match(p("excel.conditional_format", { address: "A1", rule: "data_bar" }), /Data bars/);
  assert.match(p("excel.conditional_format", { address: "A1", rule: "above_average" }), /above average/);
  assert.match(p("excel.conditional_format", { address: "A1", rule: "custom_formula", formula: "=A1>0" }), /matching =A1>0/);
  assert.match(p("excel.conditional_format", { address: "A1", rule: "custom_formula", value: "=A1<0" }), /matching =A1<0/);
  assert.match(p("excel.list_conditional_formats", { sheet: "S" }), /on S/);
  assert.match(p("excel.clear_conditional_formats", { sheet: "S", address: "A1" }), /S!A1/);
  assert.match(p("excel.data_validation", { sheet: "S", address: "A1", type: "clear" }), /Remove data validation/);
  assert.match(p("excel.data_validation", { address: "A1", type: "list", values: ["A", "B"] }), /A, B/);
  assert.match(p("excel.data_validation", { address: "A1", type: "whole_number", min: 1, max: 5 }), /1–5/);
  assert.match(p("excel.data_validation", { address: "A1", type: "whole_number", max: 5 }), /at most 5/);
  assert.match(p("excel.filter", { sheet: "S", clear: true }), /Clear the filter on S/);
  assert.match(p("excel.filter", { sheet: "S", address: "A1:B2", column: 2, values: ["A"] }), /S!A1:B2 where column 2 is A/);
  assert.match(p("excel.find_errors", { sheet: "S" }), /on S/);
  assert.match(p("excel.trace", { sheet: "S", cell: "A1", direction: "dependents" }), /dependents of S!A1/);
  assert.match(p("excel.calculate", { address: "A1" }), /Recalculate and read A1/);
  assert.match(p("excel.set_borders", { sheet: "S", address: "A1", preset: "grid" }), /S!A1/);
  assert.match(p("excel.remove_duplicates", { sheet: "S", address: "A1:B5" }), /S!A1:B5/);
  assert.match(p("excel.set_tab_color", { sheet: "S", color: "#fff" }), /Colour tab S/);
  assert.match(p("excel.group_rows", { address: "2:4", ungroup: true }), /Ungroup rows/);
  assert.match(p("excel.group_columns", { address: "B:C", ungroup: true }), /Ungroup columns/);
  assert.match(p("excel.inspect_formulas", { sheet: "S", address: "A1:B2" }), /S!A1:B2/);
  assert.match(p("excel.summarize_column", { sheet: "S", address: "A1:B2" }), /S!A1:B2/);
  assert.match(p("excel.set_table_style", { table: "T", style: "Light" }), /Light/);
  assert.match(p("excel.compare_ranges", { sheet_a: "A", address_a: "A1", sheet_b: "B", address_b: "B1" }), /A!A1 vs B!B1/);
  assert.match(p("excel.clean_range", { sheet: "S", address: "A1" }), /S!A1/);
  assert.match(p("excel.list_filters", { sheet: "S" }), /on S/);
  assert.match(p("excel.convert_to_values", { sheet: "S", address: "A1" }), /S!A1/);

  // Direct inverseFor coverage for remaining edge branches (frozenRangeToCell fallback, add/delete_table_row legacy, move_sheet, update_pivot, set_named_range fallback, resize, set_tab_color, set_sheet_visibility, goal_seek, etc.)
  const baseHelpers = {
    run: async (fn) => fn({ sync: async () => {} }),
    sheetOf: (_ctx, name) => ({
      name: name ?? "S1",
      position: 2,
      tabColor: "#112233",
      visibility: "Hidden",
      load() {},
      freezePanes: { getLocationOrNullObject: () => ({ isNullObject: false, address: "S1!B2:C3", load() {} }) },
    }),
    tableOf: async () => ({
      rows: 2,
      table: {
        name: "T1",
        showTotals: false,
        load() {},
        rows: { getItemAt: () => ({ values: [["x", 1]], load() {} }) },
      },
    }),
    pivotOf: async () => ({ name: "P1" }),
    describePivot: async () => ({
      name: "P1",
      sheet: "S1",
      rows: ["R"],
      columns: [],
      filters: [],
      values: [{ field: "Rev", summarize_by: "sum" }, { field: "Other", summarize_by: "unknown" }],
    }),
    bareAddress: (a) => String(a).split("!").pop().replace(/\$/g, ""),
    usedRangeOf: async () => "A1:B2",
    describeTarget: async (s, a) => ({ sheet: s ?? "S1", address: a }),
    impl: {
      "excel.list_named_ranges": async () => ({ names: [{ name: "OldN", refers_to: "='S1'!$A$1:$B$2" }, { name: "FmlN", refers_to: "=1+1" }] }),
      "excel.read_range": async () => ({ sheet: "S1", address: "A1", values: [[5]], formulas: [["=1"]] }),
      "excel.read_format": async () => ({ sheet: "S1", address: "A1", format: { bold: true, numberFormat: "0.0%" } }),
    },
    toMatrix: (v) => (Array.isArray(v) ? v : [[v]]),
    widthOf: () => 1,
    CREATED: { "excel.create_chart": { undo: "excel.delete_chart", key: "chart" } },
    AGGREGATIONS: { sum: "Sum" },
  };
  const inv = inverseFor(baseHelpers);
  // frozenRangeToCell non-(1,1) fallback (B2:C3 -> B2:C3)
  assert.equal((await inv({ verb: "excel.freeze_panes", args: { sheet: "S1", freeze: false } })).args.address, "B2:C3");
  // add_table_row & delete_table_row legacy (no row.getRange) & OOB
  assert.equal((await inv({ verb: "excel.add_table_row", args: { table: "T1", index: 1 } })).args.index, 1);
  assert.equal((await inv({ verb: "excel.add_table_row", args: { table: "T1" } })).args.index, 2);
  assert.deepEqual((await inv({ verb: "excel.delete_table_row", args: { table: "T1", index: 0 } })).args.values, ["x", 1]);
  assert.equal(await inv({ verb: "excel.delete_table_row", args: { table: "T1", index: 5 } }), null);
  // delete_table_row missing values
  assert.equal(await inverseFor({ ...baseHelpers, tableOf: async () => ({ rows: 1, table: { rows: { getItemAt: () => ({ load() {} }) } } }) })({ verb: "excel.delete_table_row", args: { table: "T1", index: 0 } }), null);
  // move_sheet
  const invMove = await inverseFor({
    ...baseHelpers,
    run: async (fn) => fn({ workbook: { worksheets: { getItem: () => ({ position: 1, load() {} }) } }, sync: async () => {} }),
  })({ verb: "excel.move_sheet", args: { sheet: "S1", position: 0 } });
  assert.deepEqual(invMove, { verb: "excel.move_sheet", args: { sheet: "S1", position: 1 } });
  // update_pivot
  const invUpdPiv = await inv({ verb: "excel.update_pivot", args: { pivot: "P1" } });
  assert.deepEqual(invUpdPiv.args.values, [{ field: "Rev", summarize_by: "sum" }, { field: "Other" }]);
  // set_named_range fallback via list_named_ranges (range ref, formula ref, new name)
  assert.deepEqual(await inv({ verb: "excel.set_named_range", args: { name: "OldN" } }), { verb: "excel.set_named_range", args: { name: "OldN", sheet: "S1", address: "A1:B2" } });
  assert.equal(await inv({ verb: "excel.set_named_range", args: { name: "FmlN" } }), null);
  assert.deepEqual(await inv({ verb: "excel.set_named_range", args: { name: "BrandNew" } }), { verb: "excel.delete_named_range", args: { name: "BrandNew" } });
  // set_tab_color & set_sheet_visibility & set_number_format & goal_seek
  assert.deepEqual(await inv({ verb: "excel.set_tab_color", args: { sheet: "S1", color: "#000" } }), { verb: "excel.set_tab_color", args: { sheet: "S1", color: "#112233" } });
  assert.deepEqual(await inv({ verb: "excel.set_sheet_visibility", args: { sheet: "S1", visibility: "Visible" } }), { verb: "excel.set_sheet_visibility", args: { sheet: "S1", visibility: "Hidden" } });
  assert.deepEqual(await inv({ verb: "excel.set_number_format", args: { sheet: "S1", address: "A1", format: "0" } }), { verb: "excel.set_number_format", args: { sheet: "S1", address: "A1", format: "0.0%" } });
  assert.deepEqual(await inv({ verb: "excel.goal_seek", args: { sheet: "S1", set_cell: "B1", by_changing: "A1", to_value: 10 } }), { verb: "excel.write_range", args: { sheet: "S1", address: "A1", values: [[5]] } });
  // hide_rows/hide_columns without getRange or address; merge_cells without getRange; filter without getRange; protect_sheet without protection.load; clean_range fallback to read_range
  assert.equal((await inv({ verb: "excel.hide_rows", args: { sheet: "S1", address: "2:3" } })).args.hidden, false);
  assert.equal((await inv({ verb: "excel.merge_cells", args: { sheet: "S1", address: "A1:B1" } })).verb, "excel.unmerge_cells");
  assert.equal((await inv({ verb: "excel.filter", args: { sheet: "S1", address: "A1:B2" } })).verb, "excel.filter");
  assert.equal((await inv({ verb: "excel.protect_sheet", args: { sheet: "S1", protect: true } })).args.protect, false);
  assert.equal((await inv({ verb: "excel.clean_range", args: { sheet: "S1", address: "A1" } })).verb, "excel.write_formulas");
  assert.equal(await inv({ verb: "excel.unknown_verb", args: {} }), null);
  // toggle_table_totals with showTotals: true and 0 columns -> omits totals
  const invZeroCols = await inverseFor({
    ...baseHelpers,
    tableOf: async () => ({
      table: {
        name: "Z",
        showTotals: true,
        columns: { items: [], load() {} },
        getTotalRowRange: () => ({ values: [[]], formulas: [[]], load() {} }),
        load() {},
      },
    }),
  })({ verb: "excel.toggle_table_totals", args: { sheet: "S1", table: "Z", show: false } });
  assert.deepEqual(invZeroCols, { verb: "excel.toggle_table_totals", args: { sheet: "S1", table: "Z", show: true } });

  // Remaining verbs.js preview branches (lines 755, 951, 972, 1083)
  assert.match(p("excel.update_pivot", { pivot: "P", values: [{ field: "Rev" }] }), /sum of Rev/);
  assert.match(p("excel.data_validation", { address: "A1", type: "list", values: "Yes,No" }), /Yes,No/);
  assert.match(p("excel.data_validation", { address: "A1", type: "list" }), /Drop-down list on A1:/);
  assert.match(p("excel.filter", { clear: true }), /Clear the filter$/);
  assert.match(p("excel.set_tab_color", { color: "#fff" }), /active sheet #fff/);

  // Remaining inverse.js branches (lines 149, 335, 380, 405, 415, 466, 468)
  assert.deepEqual(await inv({ verb: "excel.create_chart", args: { sheet: "S1" } }), { verb: "excel.delete_chart", args: { sheet: "S1", chart: null } });
  assert.equal(await inv({ verb: "excel.filter", args: { sheet: "S1", clear: true } }), null);
  assert.equal((await inverseFor({ ...baseHelpers, sheetOf: () => ({ name: "S1", tabColor: undefined, load() {} }) })({ verb: "excel.set_tab_color", args: { sheet: "S1", color: "#fff" } })).args.color, "");
  const invNullTot = await inverseFor({
    ...baseHelpers,
    tableOf: async () => ({
      table: {
        name: "T",
        showTotals: true,
        columns: { items: [{ name: "A" }, { name: "B" }], load() {} },
        getTotalRowRange: () => ({ values: [[null, undefined]], formulas: [[null, undefined]], load() {} }),
        load() {},
      },
    }),
  })({ verb: "excel.toggle_table_totals", args: { sheet: "S1", table: "T", show: false } });
  assert.deepEqual(invNullTot.args.totals, { A: "", B: "" });
  assert.equal((await inv({ verb: "excel.hide_rows", args: { sheet: "S1" } })).args.address, undefined);
  assert.deepEqual(
    await inverseFor({ ...baseHelpers, sheetOf: () => ({ name: "S1", load() {}, freezePanes: { getLocationOrNullObject: () => ({ isNullObject: true, load() {} }) } }) })({ verb: "excel.freeze_panes", args: { sheet: "S1", address: "A2" } }),
    { verb: "excel.freeze_panes", args: { sheet: "S1", freeze: false } },
  );
  assert.deepEqual(
    await inverseFor({ ...baseHelpers, run: async () => { throw new Error("fail"); } })({ verb: "excel.freeze_panes", args: { sheet: "S1", address: "A2" } }),
    { verb: "excel.freeze_panes", args: { sheet: "S1", freeze: false } },
  );

  // Remaining index.js branches & functions
  const sIdx = makeSheet("Idx", {
    usedRange: null,
    tables: [makeTable("IdxTbl", "Idx")],
  });
  const exIdx = makeExcel({ sheets: [sIdx] });
  const adIdx = createExcelAdapter({ Excel: exIdx.Excel });
  // bumpVersion()
  const v0 = adIdx.version();
  assert.equal(adIdx.bumpVersion(), v0 + 1);
  // search on empty sheet
  assert.deepEqual(await exec(adIdx, "excel.search", { sheet: "Idx", query: "hi" }), { query: "hi", hits: [] });
  // append_rows on empty sheet
  const appEmpty = await exec(adIdx, "excel.append_rows", { sheet: "Idx", values: [[1, 2]] });
  assert.equal(appEmpty.anchor_cell, "A1");
  // calculate with non-truncated address & without app.calculate
  const calcSmall = await exec(adIdx, "excel.calculate", { sheet: "Idx", address: "A1:B2" });
  assert.equal(calcSmall.truncated, undefined);
  const exNoCalcApp = makeExcel({ sheets: [makeSheet("S1")], applicationExtra: { calculate: undefined } });
  assert.deepEqual(await exec(createExcelAdapter({ Excel: exNoCalcApp.Excel }), "excel.calculate"), { recalculated: true });
  const exNullApp = makeExcel({ sheets: [makeSheet("S1")], workbookExtra: { application: null } });
  assert.deepEqual(await exec(createExcelAdapter({ Excel: exNullApp.Excel }), "excel.calculate"), { recalculated: true });
  assert.deepEqual(await exec(adIdx, "excel.calculate"), { recalculated: true });
  // format_range italic, fill color, font_color
  const fmtAll = await exec(adIdx, "excel.format_range", { sheet: "Idx", address: "A1", italic: true, fill: "#112233", font_color: "#445566" });
  assert.deepEqual(fmtAll.changed, ["italic", "fill", "font colour"]);
  // add_sheet with activate: true
  const addedAct = await exec(adIdx, "excel.add_sheet", { name: "ActSheet", activate: true });
  assert.equal(addedAct.sheet, "ActSheet");
  // mentionables with a sheet that has tables
  const ment = await adIdx.mentionables();
  assert.equal(ment.tables.length, 1);
  // captureInverse throwing a non-HostError -> asHostError
  await assert.rejects(() => adIdx.captureInverse({ verb: "excel.write_range", args: { sheet: "Idx", address: "not_a_range!!!", values: [[1]] } }), (e) => e.code === CODES.INVALID);
  // describeTarget without address (empty sheet & non-empty sheet) via goal_seek / write_range internal or captureInverse
  const sEmptyTgt = makeSheet("EmptyTgt", { usedRange: null });
  const sUsedTgt = makeSheet("UsedTgt", { usedRange: makeRange({ address: "UsedTgt!B3:C4" }) });
  const adTgt = createExcelAdapter({ Excel: makeExcel({ sheets: [sEmptyTgt, sUsedTgt] }).Excel });
  const invNoAddrEmpty = await adTgt.captureInverse({ verb: "excel.write_range", args: { sheet: "EmptyTgt", values: [[1]] } });
  assert.equal(invNoAddrEmpty.args.address, "A1");
  const invNoAddrUsed = await adTgt.captureInverse({ verb: "excel.write_range", args: { sheet: "UsedTgt", values: [[1]] } });
  assert.equal(invNoAddrUsed.args.address, "B3");
  // narrowColumns outer catch (ws.getRange throws inside narrowColumns, which is call #3 after spillInTheWay + write) + range.columnCount === 0 fallback
  let rangeCallCount = 0;
  const sNarrowErr = makeSheet("NE", {
    getRange(addr) {
      rangeCallCount += 1;
      if (rangeCallCount === 3) throw new Error("read-back failed");
      return makeRange({ address: `NE!${addr}`, rowCount: 1, columnCount: 0, values: [[1]], text: [["1"]] });
    },
  });
  const adNE = createExcelAdapter({ Excel: makeExcel({ sheets: [sNarrowErr] }).Excel });
  const wrNE = await exec(adNE, "excel.write_range", { sheet: "NE", address: "A1", values: [[1]] });
  assert.equal(wrNE.too_narrow, undefined);
  const sNarrowZeroCol = makeSheet("NZ", {
    getRange: (addr) => makeRange({ address: `NZ!${addr}`, rowCount: 1, columnCount: 0, values: [[1]], text: [["1"]] }),
  });
  await exec(createExcelAdapter({ Excel: makeExcel({ sheets: [sNarrowZeroCol] }).Excel }), "excel.write_range", { sheet: "NZ", address: "A1", values: [[1]] });
  // run() async ItemNotFound with undefined err.message
  const exBareErr = {
    async run(fn) {
      return fn({
        workbook: {
          worksheets: {
            items: [],
            getItem() { return { load() {}, getRange() { throw { code: "Other" }; } }; },
            load() {},
          },
        },
        async sync() {},
      });
    },
  };
  await assert.rejects(() => exec(createExcelAdapter({ Excel: exBareErr }), "excel.read_range", { sheet: "X", address: "A1" }));
});

test("Full coverage sweep: remaining extra.js lines, functions, and branches", async () => {
  const emptySheet = makeSheet("Empty", { usedRange: null });
  const activeSheet = makeSheet("Main", {
    tables: [makeTable("Sales", "Main")],
    slicers: [{ name: "Slicer1", delete() { this._deleted = true; }, load() {} }],
    shapes: [{ name: "Pic1", delete() { this._deleted = true; }, load() {} }],
  });
  // Configure table filter with active criteria for list_filters
  activeSheet.tables.items[0].columns.items[0].filter.criteria = { filterOn: "Values", values: ["North"] };
  // Configure a pivot without hierarchies.load so default resolveField = (f) => f runs
  const origPivAdd = activeSheet.pivotTables.add.bind(activeSheet.pivotTables);
  activeSheet.pivotTables.add = (name, src, dst) => {
    const p = origPivAdd(name, src, dst);
    if (name === "NoHierLoad") p.hierarchies.load = undefined;
    return p;
  };
  const ex = makeExcel({ sheets: [activeSheet, emptySheet] });
  const ad = createExcelAdapter({ Excel: ex.Excel });

  // capture_range without address on empty sheet & on non-empty sheet
  await assert.rejects(() => exec(ad, "excel.capture_range", { sheet: "Empty" }), /is empty/);
  activeSheet.usedRange = makeRange({ address: "Main!A1:B2", extra: { getImage: () => ({ value: "IMG" }) } });
  activeSheet.getUsedRangeOrNullObject = () => activeSheet.usedRange;
  assert.equal((await exec(ad, "excel.capture_range", { sheet: "Main" })).base64, "IMG");

  // protect_sheet default protect (omitted)
  assert.equal((await exec(ad, "excel.protect_sheet", { sheet: "Main" })).protected, true);

  // create_pivot default resolveField (no hierarchies.load)
  const pivNoHier = await exec(ad, "excel.create_pivot", { name: "NoHierLoad", source: "Main!A1:B2", dest_sheet: "Main", dest: "F1", rows: ["Region"] });
  assert.equal(pivNoHier.pivot, "NoHierLoad");

  // create_slicer missing source (args.source omitted) & delete_slicer (missing & existing)
  await assert.rejects(() => exec(ad, "excel.create_slicer", { sheet: "Main", field: "Region" }), /no table or pivot/);
  await assert.rejects(() => exec(ad, "excel.delete_slicer", { sheet: "Main", slicer: "NoSlicer" }), /no slicer/);
  assert.deepEqual(await exec(ad, "excel.delete_slicer", { sheet: "Main", slicer: "Slicer1" }), { deleted: "Slicer1" });

  // add_image missing base64 & with alt_text; delete_shape (missing & existing)
  await assert.rejects(() => exec(ad, "excel.add_image", { sheet: "Main" }), /needs a picture/);
  assert.equal((await exec(ad, "excel.add_image", { sheet: "Main", base64: "AAAA", alt_text: "Logo" })).sheet, "Main");
  await assert.rejects(() => exec(ad, "excel.delete_shape", { sheet: "Main", shape: "NoShape" }), /no shape/);
  assert.deepEqual(await exec(ad, "excel.delete_shape", { sheet: "Main", shape: "Pic1" }), { deleted: "Pic1" });

  // filter_pivot with omitted items (clears filters) on a normal pivot
  await exec(ad, "excel.create_pivot", { name: "NormPiv", source: "Main!A1:B2", dest_sheet: "Main", dest: "H1", rows: ["Region"] });
  const fp = await exec(ad, "excel.filter_pivot", { sheet: "Main", pivot: "NormPiv", field: "Region" });
  assert.equal(fp.showing, "all");

  // conditional_format with font_color; list_conditional_formats without address on empty & non-empty sheet
  await exec(ad, "excel.conditional_format", { sheet: "Main", address: "A1:B2", rule: "greater_than", value: 5, font_color: "#FF0000" });
  assert.deepEqual(await exec(ad, "excel.list_conditional_formats", { sheet: "Empty" }), { sheet: "Empty", rules: [] });
  assert.ok(Array.isArray((await exec(ad, "excel.list_conditional_formats", { sheet: "Main" })).rules));

  // data_validation clear & error_message
  await exec(ad, "excel.data_validation", { sheet: "Main", address: "A1", type: "clear" });
  await exec(ad, "excel.data_validation", { sheet: "Main", address: "A1", type: "decimal", min: 0, error_message: "Must be >= 0" });

  // filter missing address when clear is false
  await assert.rejects(() => exec(ad, "excel.filter", { sheet: "Main", values: ["A"] }), /needs the range/);

  // find_errors on empty sheet (used.isNullObject -> fast.empty -> continue)
  assert.deepEqual((await exec(ad, "excel.find_errors", { sheet: "Empty" })).errors, []);

  // goal_seek on cell with no formula
  const sNoFml = makeSheet("NoFml", { getRange: () => makeRange({ address: "NoFml!B1", rowCount: 1, columnCount: 1, values: [[5]], formulas: [[5]] }) });
  await assert.rejects(
    () => exec(createExcelAdapter({ Excel: makeExcel({ sheets: [sNoFml] }).Excel }), "excel.goal_seek", { set_cell: "B1", by_changing: "A1", to_value: 10 }),
    /does not contain a formula/,
  );

  // read_table default max_rows
  assert.equal((await exec(ad, "excel.read_table", { sheet: "Main", table: "Sales" })).table, "Sales");

  // append_columns 2D values, with headers & empty headers [], on empty sheet
  const ac = await exec(ad, "excel.append_columns", { sheet: "Empty", headers: ["H1", "H2"], values: [[1, 2], [3, 4]] });
  assert.equal(ac.first_column, "A");
  assert.equal(ac.rows, 3);
  const acNoHdr = await exec(ad, "excel.append_columns", { sheet: "Empty", headers: [], values: [[1, 2]] });
  assert.equal(acNoHdr.rows, 1);

  // move_range same-sheet without dest_sheet & cross-sheet with dest_sheet
  assert.equal((await exec(ad, "excel.move_range", { source: "A1:B2", dest: "D1" })).sheet, "Main");
  assert.equal((await exec(ad, "excel.move_range", { sheet: "Main", source: "A1:B2", dest_sheet: "Empty", dest: "D1" })).sheet, "Empty");

  // autofit without address on empty & non-empty sheet
  assert.deepEqual(await exec(ad, "excel.autofit", { sheet: "Empty" }), { sheet: "Empty", resized: "columns" });
  assert.deepEqual(await exec(ad, "excel.autofit", { sheet: "Main" }), { sheet: "Main", resized: "columns" });

  // resize column_width out of bounds & valid column_width + row_height
  await assert.rejects(() => exec(ad, "excel.resize", { sheet: "Main", address: "A:A", column_width: 2000 }), /between 1 and 1500/);
  assert.equal((await exec(ad, "excel.resize", { sheet: "Main", address: "A1", column_width: 50, row_height: 20 })).sheet, "Main");

  // sort_range missing address
  await assert.rejects(() => exec(ad, "excel.sort_range", { keys: [{ column: 1 }] }), /needs an address/);

  // delete_comment & respond_to_comment (with text, resolve omitted)
  assert.deepEqual(await exec(ad, "excel.delete_comment", { sheet: "Main", cell: "A1" }), { sheet: "Main", cell: "A1", deleted: true });
  assert.deepEqual(await exec(ad, "excel.respond_to_comment", { sheet: "Main", cell: "A1", text: "Thanks" }), { sheet: "Main", cell: "A1", replied: true, resolved: false });

  // set_borders with color
  assert.equal((await exec(ad, "excel.set_borders", { sheet: "Main", address: "A1:B2", preset: "box", color: "#112233" })).preset, "box");

  // set_page_setup portrait, print_gridlines, print_title_rows (single digit & range), fit_to_pages_wide & fit_to_pages_tall
  await exec(ad, "excel.set_page_setup", { sheet: "Main", orientation: "portrait", print_gridlines: true, print_title_rows: "1", fit_to_pages_wide: 1 });
  await exec(ad, "excel.set_page_setup", { sheet: "Main", print_title_rows: "1:2", fit_to_pages_tall: 2 });

  // find_and_replace empty query & empty sheet (used range isNullObject)
  await assert.rejects(() => exec(ad, "excel.find_and_replace", { sheet: "Main", query: "" }), /non-empty query/);
  assert.deepEqual(await exec(ad, "excel.find_and_replace", { sheet: "Empty", query: "x" }), { sheet: "Empty", replaced: 0 });

  // set_tab_color empty color (reset)
  assert.equal((await exec(ad, "excel.set_tab_color", { sheet: "Main", color: "" })).color, "");

  // group_columns with ungroup: true
  assert.equal((await exec(ad, "excel.group_columns", { sheet: "Main", address: "B:C", ungroup: true })).grouped, false);

  // inspect_formulas on empty sheet & with undefined formulas
  assert.equal((await exec(ad, "excel.inspect_formulas", { sheet: "Empty" })).cells, 0);
  const sNoFmls = makeSheet("NoFmls", {
    getRange: () => ({
      address: "NoFmls!A1",
      isNullObject: false,
      rowCount: 1,
      columnCount: 1,
      getCell: () => ({ getResizedRange: () => ({ address: "NoFmls!A1", values: [[1]], formulas: undefined, load() {} }) }),
      load() {},
    }),
  });
  assert.equal((await exec(createExcelAdapter({ Excel: makeExcel({ sheets: [sNoFmls] }).Excel }), "excel.inspect_formulas", { address: "A1" })).formulas, 0);

  // summarize_column on empty sheet, non-array text/numberFormat, empty cell, blank header, has_header: false
  assert.deepEqual(await exec(ad, "excel.summarize_column", { sheet: "Empty" }), { sheet: "Empty", rows: 0, columns: [] });
  const sSum = makeSheet("Sum", {
    getRange: () => makeRange({
      address: "Sum!A1:B2",
      rowCount: 2,
      columnCount: 2,
      values: [["", "Val"], ["", 10]],
      text: "not-array",
      numberFormat: "not-array",
    }),
  });
  const sumRes = await exec(createExcelAdapter({ Excel: makeExcel({ sheets: [sSum] }).Excel }), "excel.summarize_column", { address: "A1:B2", has_header: true });
  assert.equal(sumRes.columns[0].name, "Column 1");
  const sumNoHdr = await exec(createExcelAdapter({ Excel: makeExcel({ sheets: [sSum] }).Excel }), "excel.summarize_column", { address: "A1:B2", has_header: false });
  assert.equal(sumNoHdr.rows_profiled, 2);

  // set_table_style with banded_rows, banded_columns, filter_button, and omitted style
  const stRes = await exec(ad, "excel.set_table_style", { sheet: "Main", table: "Sales", banded_rows: true, banded_columns: false, filter_button: true });
  assert.equal(stRes.style, null);

  // dependency_map with empty sheet (used.isNullObject)
  const dm = await exec(ad, "excel.dependency_map");
  assert.equal(dm.formula_totals.Empty, 0);

  // compare_ranges missing address_a; clean_range missing address; convert_to_values missing address & formula counting; set_sheet_visibility missing sheet
  await assert.rejects(() => exec(ad, "excel.compare_ranges", {}), /address_a is required/);
  await assert.rejects(() => exec(ad, "excel.clean_range", {}), /address is required/);
  await assert.rejects(() => exec(ad, "excel.convert_to_values", {}), /address is required/);
  await assert.rejects(() => exec(ad, "excel.set_sheet_visibility", { visibility: "Hidden" }), /sheet is required/);
  const sFmlCv = makeSheet("CvFml", {
    getRange: () => makeRange({ address: "CvFml!A1", rowCount: 1, columnCount: 1, values: [[10]], formulas: [["=5+5"]] }),
  });
  assert.equal((await exec(createExcelAdapter({ Excel: makeExcel({ sheets: [sFmlCv] }).Excel }), "excel.convert_to_values", { address: "A1" })).formulas_frozen, 1);

  // list_filters with active table filter criteria (covers col => ({ column, criteria }) & filter(col => col.filter?.criteria))
  const lf = await exec(ad, "excel.list_filters", { sheet: "Main" });
  assert.equal(lf.table_filters.length, 1);
  assert.equal(lf.table_filters[0].active[0].column, "Region");

  // read_workbook_stats with getSpecialCellsOrNullObject returning non-null without cellCount (cellCount ?? 0)
  const sUndefCnt = makeSheet("UC", {
    usedRange: makeRange({
      address: "UC!A1:A2",
      extra: { getSpecialCellsOrNullObject: () => ({ isNullObject: false, load() {} }) },
    }),
  });
  assert.equal((await exec(createExcelAdapter({ Excel: makeExcel({ sheets: [sUndefCnt] }).Excel }), "excel.read_workbook_stats")).formulas, 0);
});
