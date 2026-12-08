// Regression tests for all 50 Excel complex-workflow bug fixes + live macOS Excel catches.

import assert from "node:assert/strict";
import test from "node:test";
import { createExcelAdapter, LIMITS, splitAddress, resolveRef, restoreCell } from "../src/hosts/excel/index.js";
import { CODES } from "../src/core/errors.js";
import { VERBS } from "../src/core/verbs.js";

const preview = (verb, args = {}) => VERBS[verb].preview(args);

const exec = (excel, verb, args = {}) => excel.execute({ verb, args });

function makeRange(opts = {}) {
  const values = opts.values ?? [["Header", "Val"], ["Row1", 10]];
  const formulas = opts.formulas ?? values.map((r) => [...r]);
  const text = opts.text ?? values.map((r) => r.map((v) => String(v ?? "")));
  const rowCount = opts.rowCount ?? values.length;
  const columnCount = opts.columnCount ?? (values[0]?.length ?? 1);
  const r = {
    address: opts.address ?? "Sheet1!A1:B2",
    rowIndex: opts.rowIndex ?? 0,
    columnIndex: opts.columnIndex ?? 0,
    rowCount,
    columnCount,
    isNullObject: opts.isNullObject ?? false,
    values,
    formulas,
    text,
    numberFormat: opts.numberFormat ?? values.map((row) => row.map(() => "General")),
    rowHidden: opts.rowHidden !== undefined ? opts.rowHidden : false,
    columnHidden: opts.columnHidden !== undefined ? opts.columnHidden : false,
    hasSpill: opts.hasSpill ?? false,
    format: {
      font: { bold: false, italic: false, color: "#000000", size: 11, name: "Calibri", load() {} },
      fill: { color: "#FFFFFF", clear() { this.cleared = true; this.color = ""; }, load() {} },
      borders: { getItem: () => ({ style: "None", weight: "Thin", color: "", load() {} }) },
      horizontalAlignment: "General",
      verticalAlignment: "Bottom",
      wrapText: false,
      columnWidth: opts.columnWidth !== undefined ? opts.columnWidth : 64,
      rowHeight: opts.rowHeight !== undefined ? opts.rowHeight : 15,
      autofitColumns() { r._autofitCols = true; },
      autofitRows() { r._autofitRows = true; },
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
      clearAll() { this.items.length = 0; },
      load() {},
    },
    dataValidation: {
      rule: null,
      errorAlert: null,
      clear() { this.rule = null; },
    },
    sort: {
      applied: null,
      apply(fields, matchCase, hasHeaders) { this.applied = { fields, matchCase, hasHeaders }; },
    },
    clear(kind) { r._cleared = kind; },
    merge() { r._merged = true; },
    unmerge() { r._unmerged = true; },
    select() { r._selected = true; },
    insert(dir) { r._inserted = dir; },
    delete(dir) { r._deleted = dir; },
    copyFrom(src, type) { r._copiedFrom = { src, type }; },
    autoFill(dest, type) { r._autoFill = { dest, type }; },
    group(by) { r._grouped = by; },
    ungroup(by) { r._ungrouped = by; },
    replaceAll(q, rep, o) { r._replaced = { q, rep, o }; return { value: 1 }; },
    removeDuplicates(cols, h) { r._dedup = { cols, h }; return { removed: 1, uniqueRemaining: 1, load() {} }; },
    getCell(ri, ci) {
      const cell = makeRange({
        address: r.address,
        rowIndex: r.rowIndex + ri,
        columnIndex: r.columnIndex + ci,
        rowCount: 1,
        columnCount: 1,
        values: [[r.values?.[ri]?.[ci] ?? ""]],
        formulas: [[r.formulas?.[ri]?.[ci] ?? ""]],
      });
      cell.getResizedRange = (dr, dc) => {
        const rc = dr + 1;
        const cc = dc + 1;
        return makeRange({
          address: r.address,
          rowIndex: r.rowIndex + ri,
          columnIndex: r.columnIndex + ci,
          rowCount: rc,
          columnCount: cc,
          values: r.values.slice(ri, ri + rc).map((row) => row.slice(ci, ci + cc)),
          formulas: r.formulas.slice(ri, ri + rc).map((row) => row.slice(ci, ci + cc)),
          text: r.text.slice(ri, ri + rc).map((row) => row.slice(ci, ci + cc)),
          numberFormat: Array.isArray(r.numberFormat) ? r.numberFormat.slice(ri, ri + rc).map((row) => row.slice(ci, ci + cc)) : r.numberFormat,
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
    worksheet: { name: sheetName, load() {} },
    rows: {
      items: rowItems,
      get count() { return rowItems.length; },
      added: [],
      add(idx, vals) {
        this.added.push({ idx, vals });
        for (const r of vals) rowItems.push({ values: [r], formulas: [r], load() {}, delete() { this._deleted = true; } });
      },
      getItemAt(i) {
        const item = rowItems[i];
        return {
          ...item,
          getRange: opts.noRowGetRange ? undefined : () => makeRange({ values: item.values, formulas: item.formulas, formulas2: item.formulas2 }),
          delete() { rowItems.splice(i, 1); },
        };
      },
      load() {},
    },
    columns: {
      items: colItems,
      getItemAt(i) { return colItems[i]; },
      add(idx, _vals, colName) {
        const body = makeRange({
          address: `${sheetName}!C2:C${rowItems.length + 1}`,
          rowCount: rowItems.length,
          columnCount: 1,
          values: Array.from({ length: rowItems.length }, () => [""]),
        });
        const col = { name: colName, getDataBodyRange: () => body, load() {} };
        colItems.push(col);
        table._addedColBody = body;
        return col;
      },
      getItemOrNullObject(n) {
        const hit = colItems.find((c) => c.name === n);
        return hit ? { ...hit, isNullObject: false } : { isNullObject: true, load() {} };
      },
      load() {},
    },
    sort: {
      applied: null,
      apply(fields) { this.applied = fields; },
    },
    clearFilters() { table._clearedFilters = true; },
    convertToRange() { table._convertedToRange = true; },
    delete() { table._deleted = true; },
    getRange: () => makeRange({ address: opts.rangeAddress ?? `${sheetName}!A1:B3`, rowCount: rowItems.length + 1, columnCount: colItems.length }),
    getDataBodyRange: () => makeRange({
      address: opts.bodyAddress ?? `${sheetName}!A2:B3`,
      rowCount: rowItems.length,
      columnCount: colItems.length,
      values: rowItems.map((r) => r.values[0]),
    }),
    getHeaderRowRange: () => makeRange({ address: `${sheetName}!A1:B1`, values: [colItems.map((c) => c.name)] }),
    getTotalRowRange: () => makeRange({
      address: `${sheetName}!A4:B4`,
      values: [opts.totalValues ?? ["Total", 300]],
      formulas: [opts.totalFormulas ?? ["Total", "=SUBTOTAL(109,[Revenue])"]],
    }),
    load() {},
  };
  return table;
}

function makeSheet(name = "Sheet1", opts = {}) {
  const tables = opts.tables ?? [];
  const charts = opts.charts ?? [];
  const pivots = opts.pivots ?? [];
  const ws = {
    name,
    visibility: opts.visibility ?? "Visible",
    position: opts.position ?? 0,
    tabColor: opts.tabColor ?? "",
    usedRange: opts.usedRange ?? makeRange({ address: `${name}!A1:B2` }),
    getRange: opts.getRange ?? ((addr) => makeRange({ address: `${name}!${addr}` })),
    getRangeByIndexes: opts.getRangeByIndexes ?? ((r, c, rc, cc) => makeRange({
      address: `${name}!R${r}C${c}`,
      rowIndex: r,
      columnIndex: c,
      rowCount: rc,
      columnCount: cc,
      values: Array.from({ length: rc }, () => Array(cc).fill(1)),
    })),
    getUsedRangeOrNullObject: opts.getUsedRangeOrNullObject ?? ((valuesOnly) => {
      ws._lastValuesOnly = valuesOnly;
      return ws.usedRange;
    }),
    tables: {
      items: tables,
      add(range, hasHeaders) {
        const t = makeTable(`Table${tables.length + 1}`, name);
        t._addedRange = range;
        t._hasHeaders = hasHeaders;
        tables.push(t);
        return t;
      },
      getItem: (n) => tables.find((t) => t.name === n),
      getItemOrNullObject: (n) => tables.find((t) => t.name === n) ?? { isNullObject: true, load() {} },
      load() {},
    },
    charts: {
      items: charts,
      getItem: (n) => charts.find((c) => c.name === n),
      getItemOrNullObject: (n) => charts.find((c) => c.name === n) ?? { isNullObject: true, load() {} },
      load() {},
    },
    pivotTables: {
      items: pivots,
      add(pName, src, dest) {
        const p = {
          name: pName,
          worksheet: { name, load() {} },
          _src: src,
          _dest: dest,
          hierarchies: {
            items: (opts.pivotFields ?? ["Region", "Sales", "Quarter"]).map((f) => ({ name: f, load() {} })),
            getItem(f) { return { name: f }; },
            load() {},
          },
          rowHierarchies: { added: [], add(h) { this.added.push(h.name); } },
          columnHierarchies: { added: [], add(h) { this.added.push(h.name); } },
          dataHierarchies: { added: [], add(h) { const d = { name: h.name }; this.added.push(d); return d; } },
          delete() { p._deleted = true; },
          load() {},
        };
        pivots.push(p);
        ws._lastPivot = p;
        return p;
      },
      load() {},
    },
    names: opts.names ?? { items: [], load() {} },
    comments: { items: opts.comments ?? [], load() {} },
    autoFilter: {
      enabled: false,
      isDataFiltered: false,
      criteria: [],
      apply(r, col, crit) { this._applied = { r, col, crit }; this.enabled = true; this.isDataFiltered = true; },
      remove() { this._removed = true; this.enabled = false; },
      getRange() { return makeRange({ address: `${name}!A1:B10` }); },
      load() {},
    },
    freezePanes: {
      freezeRows(n) { ws._freeze = ["rows", n]; },
      freezeColumns(n) { ws._freeze = ["cols", n]; },
      freezeAt(r) { ws._freeze = ["at", r]; },
      unfreeze() { ws._freeze = ["unfreeze"]; },
      getLocationOrNullObject() { return opts.frozenLoc ?? { isNullObject: true, load() {} }; },
    },
    protection: {
      protected: opts.protected ?? false,
      protect() { this._protectCalled = (this._protectCalled ?? 0) + 1; this.protected = true; },
      unprotect() { this._unprotectCalled = (this._unprotectCalled ?? 0) + 1; this.protected = false; },
      load() {},
    },
    activate() { ws._activated = true; },
    delete() { ws._deleted = true; },
    copy() {
      const cp = makeSheet(`${name} (2)`);
      ws._copied = cp;
      return cp;
    },
    load() {},
  };
  return ws;
}

function makeExcel(opts = {}) {
  const sheets = opts.sheets ?? [makeSheet("Sheet1")];
  const names = opts.names ?? [];
  const workbook = {
    application: {
      calculationMode: "Automatic",
      calculate() {},
      cultureInfo: { name: "en-US", numberFormat: { numberDecimalSeparator: ".", numberGroupSeparator: ",", load() {} }, load() {} },
      load() {},
    },
    worksheets: {
      items: sheets,
      getActiveWorksheet: () => sheets[0],
      getItem: (name) => {
        const hit = sheets.find((s) => s.name.toLowerCase() === String(name).toLowerCase());
        if (!hit) throw Object.assign(new Error(`ItemNotFound: ${name}`), { code: "ItemNotFound" });
        return hit;
      },
      getItemOrNullObject: (name) => {
        const hit = sheets.find((s) => s.name.toLowerCase() === String(name).toLowerCase());
        return hit ? Object.assign(hit, { isNullObject: false }) : { isNullObject: true, load() {} };
      },
      add(name) {
        const ws = makeSheet(name ?? `Sheet${sheets.length + 1}`);
        ws.delete = () => {
          ws._deleted = true;
          const i = sheets.indexOf(ws);
          if (i >= 0) sheets.splice(i, 1);
        };
        sheets.push(ws);
        return ws;
      },
      load() {},
    },
    tables: {
      get items() { return sheets.flatMap((s) => s.tables.items); },
      getItemOrNullObject(name) {
        for (const s of sheets) {
          const hit = s.tables.items.find((t) => t.name === name);
          if (hit) return hit;
        }
        return { isNullObject: true, load() {} };
      },
      load() {},
    },
    names: {
      items: names,
      add(name, range) {
        const item = { name, formula: `=${range.address}`, visible: true, isNullObject: false, getRange: () => range, delete() { this._deleted = true; }, load() {} };
        names.push(item);
        return item;
      },
      getItem: (name) => names.find((n) => n.name.toLowerCase() === name.toLowerCase()),
      getItemOrNullObject: (name) => names.find((n) => n.name.toLowerCase() === name.toLowerCase()) ?? { isNullObject: true, load() {} },
      load() {},
    },
    comments: {
      add(range, text) { return { content: text, range, load() {} }; },
      getItemByCell() { return { id: "c1", replies: { add(t) { this._replied = t; } }, resolved: false, delete() { this._deleted = true; }, load() {} }; },
    },
    getSelectedRange: opts.getSelectedRange ?? (() => makeRange()),
    ...(opts.getSelectedRanges ? { getSelectedRanges: opts.getSelectedRanges } : {}),
  };
  const Excel = {
    run: async (fn) => fn({ workbook, sync: async () => {} }),
  };
  return { Excel, workbook, sheets, names };
}

// ── Bugs 1 & 2: delete_table convertToRange + unnamed add_sheet/duplicate_sheet Undo & delete_sheet guard
test("Bugs 1 & 2: delete_table uses convertToRange + tableOf; unnamed sheet creation Undo & delete_sheet guard", async () => {
  const tbl = makeTable("RevenueTbl", "Data");
  const s1 = makeSheet("Main");
  const s2 = makeSheet("Data", { tables: [tbl] });
  const { Excel } = makeExcel({ sheets: [s1, s2] });
  const excel = createExcelAdapter({ Excel });

  // Bug 1: delete_table resolves workbook-unique table without `sheet` and calls convertToRange()
  await exec(excel, "excel.delete_table", { table: "RevenueTbl" });
  assert.equal(tbl._convertedToRange, true);
  assert.equal(tbl._deleted, undefined);

  // Fallback when convertToRange is absent on legacy mock
  const legacyTbl = makeTable("Legacy", "Data");
  delete legacyTbl.convertToRange;
  s2.tables.items.push(legacyTbl);
  await exec(excel, "excel.delete_table", { table: "Legacy" });
  assert.equal(legacyTbl._deleted, true);

  // Bug 2: unnamed add_sheet & duplicate_sheet capture null sheet and completeInverse fills real name
  const invAdd = await excel.captureInverse({ verb: "excel.add_sheet", args: {} });
  assert.deepEqual(invAdd, { verb: "excel.delete_sheet", args: { sheet: null } });
  const addRes = await exec(excel, "excel.add_sheet", {});
  assert.deepEqual(excel.completeInverse({ verb: "excel.add_sheet", args: {}, result: addRes }), {
    verb: "excel.delete_sheet",
    args: { sheet: addRes.sheet },
  });
  const invDup = await excel.captureInverse({ verb: "excel.duplicate_sheet", args: { sheet: "Main" } });
  assert.deepEqual(invDup, { verb: "excel.delete_sheet", args: { sheet: null } });
  const dupRes = await exec(excel, "excel.duplicate_sheet", { sheet: "Main" });
  assert.deepEqual(excel.completeInverse({ verb: "excel.duplicate_sheet", args: { sheet: "Main" }, result: dupRes }), {
    verb: "excel.delete_sheet",
    args: { sheet: dupRes.to },
  });
  // Empty result returns null in completeInverse
  assert.equal(excel.completeInverse({ verb: "excel.add_sheet", args: {}, result: {} }), null);
  // delete_sheet refuses empty/missing sheet so Undo never deletes active sheet
  await assert.rejects(() => exec(excel, "excel.delete_sheet", {}), (e) => e.code === CODES.INVALID);
  await assert.rejects(() => exec(excel, "excel.delete_sheet", { sheet: "   " }), (e) => e.code === CODES.INVALID);
});

// ── Bugs 3, 4, 5: 1D normalization, null/jagged clearing, asLiteral phone/forceText/leading-apostrophe
test("Bugs 3, 4, 5: 1D arrays, null/jagged clearing to '', and asLiteral escaping", async () => {
  const writes = [];
  const s1 = makeSheet("Sheet1", {
    getRange: (addr) => {
      const r = makeRange({ address: `Sheet1!${addr}` });
      return new Proxy(r, {
        set(t, p, v) { if (p === "values") writes.push({ addr, v }); t[p] = v; return true; },
      });
    },
  });
  const { Excel } = makeExcel({ sheets: [s1] });
  const excel = createExcelAdapter({ Excel });

  // Bug 3: 1D array ["A", "B", "C"] becomes 1x3 row, not 3x1 dropping B and C
  const res1D = await exec(excel, "excel.write_range", { address: "A1", values: ["A", "B", "C"] });
  assert.equal(res1D.address, "A1:C1");
  assert.deepEqual(writes.at(-1).v, [["A", "B", "C"]]);

  // Mixed row + scalar in 2D array
  const resMixed = await exec(excel, "excel.write_range", { address: "A1", values: [["A", "B"], "C"] });
  assert.equal(resMixed.address, "A1:B2");
  assert.deepEqual(writes.at(-1).v, [["A", "B"], ["C", ""]]);

  // Bug 4: null and jagged padding map to "" so Excel clears cells
  await exec(excel, "excel.write_range", { address: "A1", values: [[null, "X"], ["Y"]] });
  assert.deepEqual(writes.at(-1).v, [["", "X"], ["Y", ""]]);

  // Bug 5: asLiteral escapes phone numbers, doubles leading ', quotes non-null scalars under forceText
  await exec(excel, "excel.write_range", { address: "A1", values: [["+44 131 650 1000", "'quoted", "-$450.00"]] });
  assert.deepEqual(writes.at(-1).v, [["'+44 131 650 1000", "''quoted", "-$450.00"]]);

  await exec(excel, "excel.write_range", { address: "A1", values: [[42, true, "", null]], as_text: true });
  assert.deepEqual(writes.at(-1).v, [["'42", "'true", "", ""]]);
});

// ── Bugs 6, 7, 8, 9, 10: run() sheet tracking, tableOf two-sync, valuesOnly, read_range clamp/include_formulas, describeTarget
test("Bugs 6, 7, 8, 9, 10: ItemNotFound accuracy, tableOf sync order, valuesOnly, read_range clamp, describeTarget shape check", async () => {
  // Bug 6: ItemNotFound when tracked sheet DOES exist is NOT misreported as "there is no sheet"
  const sReal = makeSheet("Data", {
    getRange: () => { throw Object.assign(new Error("ItemNotFound: Chart99"), { code: "ItemNotFound" }); },
  });
  const { Excel: ex6 } = makeExcel({ sheets: [sReal] });
  const ad6 = createExcelAdapter({ Excel: ex6 });
  await assert.rejects(
    () => exec(ad6, "excel.read_range", { sheet: "data", address: "A1" }),
    (e) => !/there is no sheet/.test(e.message),
  );

  // Bug 7: tableOf syncs isNullObject BEFORE loading rows.count
  let rowsLoadedOnMissing = false;
  const { Excel: ex7, workbook: wb7 } = makeExcel();
  wb7.tables.getItemOrNullObject = () => ({
    isNullObject: true,
    load() {},
    rows: { load() { rowsLoadedOnMissing = true; throw new Error("ItemNotFound"); } },
  });
  await assert.rejects(() => exec(createExcelAdapter({ Excel: ex7 }), "excel.read_table", { table: "NoSuch" }), /there is no table “NoSuch”/);
  assert.equal(rowsLoadedOnMissing, false);

  // Bug 8: usedRangeOf & read_range pass valuesOnly=true
  const s8 = makeSheet("S8");
  const ad8 = createExcelAdapter({ Excel: makeExcel({ sheets: [s8] }).Excel });
  await exec(ad8, "excel.read_range", { sheet: "S8" });
  assert.equal(s8._lastValuesOnly, true);

  // Bug 9: read_range clamps readRows <= rowCount on wide ranges & skips loading formulas when include_formulas: "false"
  let requestedHeight = 0;
  let loadedProps = null;
  const wideSheet = makeSheet("Wide", {
    getRange: () => makeRange({ address: "Wide!A1:KJ10", rowCount: 10, columnCount: 300 }),
    getRangeByIndexes: (_r, _c, rc, cc) => {
      requestedHeight = rc;
      const tile = makeRange({
        address: `Wide!A1:AR${rc}`,
        rowCount: rc,
        columnCount: cc,
        values: Array.from({ length: rc }, () => Array(cc).fill(1)),
      });
      tile.load = (props) => { loadedProps = props; };
      return tile;
    },
  });
  const ad9 = createExcelAdapter({ Excel: makeExcel({ sheets: [wideSheet] }).Excel });
  const wideRes = await exec(ad9, "excel.read_range", { sheet: "Wide", address: "A1:KJ10", include_formulas: "false" });
  assert.equal(requestedHeight, 10);
  assert.equal(wideRes.truncated, true);
  assert.deepEqual(loadedProps, ["address", "values"]);

  // Bug 10: write_range requires address & rejects multi-cell shape mismatch
  await assert.rejects(() => exec(ad8, "excel.write_range", { values: [[1]] }), /address is required/);
  await assert.rejects(
    () => exec(ad8, "excel.write_range", { address: "A1:C3", values: [[1, 2]] }),
    (e) => e.code === CODES.INVALID && /3×3/.test(e.message),
  );
  // Multi-cell exact match succeeds
  const okExact = await exec(ad8, "excel.write_range", { address: "A1:B1", values: [[1, 2]] });
  assert.equal(okExact.address, "A1:B1");
});

// ── Bugs 11, 12, 13, 14, 15: formulas2, literal-text Undo, format_range Undo, copy_range tiling, resize/autofit
test("Bugs 11-15: formulas2 reads, literal-text Undo, format_range fill:none/mixed Undo, copy_range tiling, resize/autofit", async () => {
  // Bug 11 & 12: formulas2 read in read_range, read_cell, selection, and literal text survives Undo
  const f2Range = makeRange({
    address: "Sheet1!A1:D1",
    rowCount: 1,
    columnCount: 4,
    values: [["=note; ok", "02138", "+44 131 650 1000", "North"]],
    formulas: [["=note; ok", "02138", "+44 131 650 1000", "=@UNIQUE(Z1:Z9)"]],
    formulas2: [["=note; ok", "02138", "+44 131 650 1000", "=UNIQUE(Z1:Z9)"]],
  });
  const singleF2 = makeRange({
    address: "Sheet1!D1",
    rowCount: 1,
    columnCount: 1,
    values: [["North"]],
    formulas: [["=@UNIQUE(Z1:Z9)"]],
    formulas2: [["=UNIQUE(Z1:Z9)"]],
  });
  const s1 = makeSheet("Sheet1", {
    getRange: (addr) => (addr === "D1" ? singleF2 : f2Range),
  });
  const { Excel } = makeExcel({ sheets: [s1], getSelectedRange: () => singleF2 });
  const excel = createExcelAdapter({ Excel });

  const rr = await exec(excel, "excel.read_range", { address: "A1:D1" });
  assert.deepEqual(rr.formulas, [{ cell: "D1", formula: "=UNIQUE(Z1:Z9)" }]);
  const rc = await exec(excel, "excel.read_cell", { cell: "D1" });
  assert.equal(rc.formula, "=UNIQUE(Z1:Z9)");
  const sel = await excel.selection();
  assert.equal(sel.formula, "=UNIQUE(Z1:Z9)");

  const invWrite = await excel.captureInverse({ verb: "excel.write_range", args: { address: "A1:D1", values: [[1, 2, 3, 4]] } });
  assert.deepEqual(invWrite.args.formulas, [["'=note; ok", "'02138", "'+44 131 650 1000", "=UNIQUE(Z1:Z9)"]]);
  // Executing the inverse must NOT fail localSeparatorIn on '=note; ok
  await exec(excel, invWrite.verb, invWrite.args);

  // Bug 13: format_range fill:"none" clears fill; Undo emits only changed props & returns null on mixed
  const fmtRange = makeRange({ address: "Sheet1!A1:B2" });
  fmtRange.format.fill.color = "";
  fmtRange.format.font.bold = null; // mixed!
  const sFmt = makeSheet("Sheet1", { getRange: () => fmtRange });
  const exFmt = createExcelAdapter({ Excel: makeExcel({ sheets: [sFmt] }).Excel });

  const invFill = await exFmt.captureInverse({ verb: "excel.format_range", args: { address: "A1:B2", fill: "#FFF2CC" } });
  assert.deepEqual(invFill, { verb: "excel.format_range", args: { sheet: "Sheet1", address: "A1:B2", fill: "none" } });
  await exec(exFmt, "excel.format_range", invFill.args);
  assert.equal(fmtRange.format.fill.cleared, true);

  // Mixed bold -> null (irreversible)
  assert.equal(await exFmt.captureInverse({ verb: "excel.format_range", args: { address: "A1:B2", bold: true } }), null);

  // Bug 14: copy_range guards whole cols/rows, tiles 1x1 into 3x2, rejects bad shapes, and captures tiled Undo
  const copyLog = [];
  const sCopy = makeSheet("Sheet1", {
    getRange: (addr) => {
      if (addr === "A1") return makeRange({ address: "Sheet1!A1", rowCount: 1, columnCount: 1, values: [[9]] });
      return makeRange({ address: `Sheet1!${addr}`, rowCount: 3, columnCount: 2, values: [[1, 2], [3, 4], [5, 6]] });
    },
    getRangeByIndexes: (r, c, rc, cc) => {
      copyLog.push({ r, c, rc, cc });
      return makeRange({ address: `Sheet1!C1:D3`, rowCount: rc, columnCount: cc });
    },
  });
  const exCopy = createExcelAdapter({ Excel: makeExcel({ sheets: [sCopy] }).Excel });
  await assert.rejects(() => exec(exCopy, "excel.copy_range", { source: "A:A", dest: "C1" }), /whole column/);
  await assert.rejects(() => exec(exCopy, "excel.copy_range", { source: "A1:B2", dest: "C1:E3" }), /exact multiple/);
  await exec(exCopy, "excel.copy_range", { source: "A1", dest: "C1:D3" });
  assert.deepEqual(copyLog.at(-1), { r: 0, c: 2, rc: 3, cc: 2 });
  const invTile = await exCopy.captureInverse({ verb: "excel.copy_range", args: { source: "A1", dest: "C1:D3" } });
  assert.equal(invTile.args.address, "C1:D3");
  // Huge copy_range returns null inverse
  assert.equal(await exCopy.captureInverse({ verb: "excel.copy_range", args: { source: "A1", dest: "A1:Z300" } }), null);

  // Bug 15: autofit validates dimension (columns/rows/both), returns ws.name; resize validates bounds & captures mixed per-col/per-row Undo
  const mixedResizeRange = makeRange({
    address: "Sales!A1:B2",
    rowCount: 2,
    columnCount: 2,
    columnWidth: null,
    rowHeight: null,
    columns: [makeRange({ columnWidth: 50 }), makeRange({ columnWidth: 80 })],
    rows: [makeRange({ rowHeight: 18 }), makeRange({ rowHeight: 24 })],
  });
  const sResize = makeSheet("Sales", { getRange: () => mixedResizeRange });
  const exRes = createExcelAdapter({ Excel: makeExcel({ sheets: [sResize] }).Excel });

  const afBoth = await exec(exRes, "excel.autofit", { address: "Sales!A1:B2", dimension: "BOTH" });
  assert.deepEqual(afBoth, { sheet: "Sales", resized: "both" });
  assert.equal(mixedResizeRange._autofitCols, true);
  assert.equal(mixedResizeRange._autofitRows, true);
  await assert.rejects(() => exec(exRes, "excel.autofit", { dimension: "diagonal" }), /columns, rows, or both/);

  await assert.rejects(() => exec(exRes, "excel.resize", {}), /needs an address/);
  await assert.rejects(() => exec(exRes, "excel.resize", { address: "A1", column_width: -5 }), /between 1 and 1500/);
  await assert.rejects(() => exec(exRes, "excel.resize", { address: "A1", row_height: 500 }), /between 1 and 409/);
  const invMixedResize = await exRes.captureInverse({ verb: "excel.resize", args: { address: "Sales!A1:B2", column_width: 100, row_height: 30 } });
  assert.deepEqual(invMixedResize, {
    verb: "excel.resize",
    args: { sheet: "Sales", address: "A1:B2", column_widths: [50, 80], row_heights: [18, 24] },
  });
  const resDone = await exec(exRes, invMixedResize.verb, invMixedResize.args);
  assert.deepEqual(resDone, { sheet: "Sales", address: "A1:B2" });
});

// ── Bugs 16, 17, 18, 19, 20, 21, 22, 23, 24: Undo fixes across verbs
test("Bugs 16-24: clean/convert cap, merge data loss, hide/protect prior state, filter scope, freeze off-by-one, table row formulas, goal_seek cross-sheet, append_rows(table) & totals Undo", async () => {
  // Bug 16: clean_range / convert_to_values returns null above LIMITS.writeCells (never truncates silently at 2000)
  const hugeRange = makeRange({ address: "Sheet1!A1:B3000", rowCount: 3000, columnCount: 2 });
  const medRange = makeRange({ address: "Sheet1!A1:A2500", rowCount: 2500, columnCount: 1, values: Array(2500).fill(["x"]), formulas: Array(2500).fill(["x"]) });
  const s16 = makeSheet("Sheet1", {
    getRange: (addr) => (addr === "A1:B3000" ? hugeRange : medRange),
  });
  const ex16 = createExcelAdapter({ Excel: makeExcel({ sheets: [s16] }).Excel });
  assert.equal(await ex16.captureInverse({ verb: "excel.clean_range", args: { address: "A1:B3000" } }), null);
  const inv2500 = await ex16.captureInverse({ verb: "excel.convert_to_values", args: { address: "A1:A2500" } });
  assert.equal(inv2500.args.formulas.length, 2500);

  // Bug 17: merge_cells / unmerge_cells guards & non-top-left data loss -> null inverse
  const dataMerge = makeRange({ address: "Sheet2!A1:B1", values: [["Keep", "LostData"]] });
  const cleanMerge = makeRange({ address: "Sheet2!C1:D1", values: [["Keep", ""]] });
  const s17 = makeSheet("Sheet2", { getRange: (a) => (a === "A1:B1" ? dataMerge : cleanMerge) });
  const ex17 = createExcelAdapter({ Excel: makeExcel({ sheets: [makeSheet("Sheet1"), s17] }).Excel });
  assert.equal(await ex17.captureInverse({ verb: "excel.merge_cells", args: { address: "Sheet2!A1:B1" } }), null);
  assert.deepEqual(await ex17.captureInverse({ verb: "excel.merge_cells", args: { address: "Sheet2!C1:D1" } }), {
    verb: "excel.unmerge_cells",
    args: { sheet: "Sheet2", address: "C1:D1" },
  });
  await assert.rejects(() => exec(ex17, "excel.merge_cells", {}), /needs an address/);
  await assert.rejects(() => exec(ex17, "excel.merge_cells", { address: "A:A" }), /whole column/);
  await assert.rejects(() => exec(ex17, "excel.unmerge_cells", {}), /needs an address/);
  const unm = await exec(ex17, "excel.unmerge_cells", { address: "Sheet2!C1:D1" });
  assert.deepEqual(unm, { sheet: "Sheet2", address: "C1:D1", merged: false });

  // Bug 18: hide_rows / hide_columns / protect_sheet read actual prior state (and null on mixed)
  const mixedHide = makeRange({ rowHidden: null, columnHidden: true });
  const s18 = makeSheet("Sheet1", { getRange: () => mixedHide, protected: true });
  const ex18 = createExcelAdapter({ Excel: makeExcel({ sheets: [s18] }).Excel });
  assert.equal(await ex18.captureInverse({ verb: "excel.hide_rows", args: { address: "2:4", hidden: true } }), null);
  const invHideCol = await ex18.captureInverse({ verb: "excel.hide_columns", args: { address: "B:C", hidden: true } });
  assert.equal(invHideCol.args.hidden, true); // was already hidden!
  const invProt = await ex18.captureInverse({ verb: "excel.protect_sheet", args: { sheet: "Sheet1", protect: true } });
  assert.equal(invProt.args.protect, true); // was already protected!

  // Bug 19: filter Undo resolves sheet from address and scopes clear to table vs sheet autoFilter
  const tbl19 = makeTable("Sales", "Data", { rangeAddress: "Data!A1:B5" });
  const otherTbl = makeTable("Other", "Data", { rangeAddress: "Data!E1:F5" });
  const sData = makeSheet("Data", { tables: [tbl19, otherTbl] });
  const ex19 = createExcelAdapter({ Excel: makeExcel({ sheets: [makeSheet("Main"), sData] }).Excel });
  const invTblFilter = await ex19.captureInverse({ verb: "excel.filter", args: { address: "Data!A1:B5", values: ["North"] } });
  assert.deepEqual(invTblFilter, { verb: "excel.filter", args: { sheet: "Data", table: "Sales", clear: true } });
  await exec(ex19, invTblFilter.verb, invTblFilter.args);
  assert.equal(tbl19._clearedFilters, true);
  assert.equal(otherTbl._clearedFilters, undefined);
  const invSheetFilter = await ex19.captureInverse({ verb: "excel.filter", args: { address: "Data!H1:I5", values: ["X"] } });
  assert.deepEqual(invSheetFilter, { verb: "excel.filter", args: { sheet: "Data", scope: "sheet", clear: true } });
  await exec(ex19, invSheetFilter.verb, invSheetFilter.args);
  assert.equal(sData.autoFilter._removed, true);
  assert.equal(otherTbl._clearedFilters, undefined);

  // Bug 20: freeze_panes A1 unfreezes, B2 freezes A1:A1, inverse maps 1:1->A2, A:A->B1, A1:B2->C3, catch without sheet->null
  const sRowFrozen = makeSheet("F1", { frozenLoc: { isNullObject: false, address: "F1!1:1", load() {} } });
  const sColFrozen = makeSheet("F2", { frozenLoc: { isNullObject: false, address: "F2!A:B", load() {} } });
  const sBothFrozen = makeSheet("F3", { frozenLoc: { isNullObject: false, address: "F3!A1:B2", load() {} } });
  const ex20 = createExcelAdapter({ Excel: makeExcel({ sheets: [sRowFrozen, sColFrozen, sBothFrozen] }).Excel });
  assert.deepEqual(await ex20.captureInverse({ verb: "excel.freeze_panes", args: { address: "F1!A3" } }), {
    verb: "excel.freeze_panes",
    args: { sheet: "F1", address: "A2", freeze: true },
  });
  assert.deepEqual(await ex20.captureInverse({ verb: "excel.freeze_panes", args: { sheet: "F2", freeze: false } }), {
    verb: "excel.freeze_panes",
    args: { sheet: "F2", address: "C1", freeze: true },
  });
  assert.deepEqual(await ex20.captureInverse({ verb: "excel.freeze_panes", args: { sheet: "F3", freeze: false } }), {
    verb: "excel.freeze_panes",
    args: { sheet: "F3", address: "C3", freeze: true },
  });
  const a1Res = await exec(ex20, "excel.freeze_panes", { address: "F1!A1", freeze: true });
  assert.deepEqual(a1Res, { sheet: "F1", frozen: false, at: null });
  const failExcel = { run: async () => { throw new Error("boom"); } };
  assert.equal(await createExcelAdapter({ Excel: failExcel }).captureInverse({ verb: "excel.freeze_panes", args: { address: "A2" } }), null);

  // Bug 21: delete_table_row Undo captures formulas via row.getRange()
  const invDelRow = await ex19.captureInverse({ verb: "excel.delete_table_row", args: { sheet: "Data", table: "Sales", index: 0 } });
  assert.deepEqual(invDelRow.args.values, ["North", "=B2*1"]);

  // Bug 22: cross-sheet goal_seek Undo resolves by_changing relative to set_cell's sheet
  const sSummary = makeSheet("Summary");
  const sInputs = makeSheet("Inputs", { getRange: () => makeRange({ address: "Inputs!B4", rowCount: 1, columnCount: 1, values: [[42]], formulas: [[42]] }) });
  const ex22 = createExcelAdapter({ Excel: makeExcel({ sheets: [sSummary, sInputs] }).Excel });
  const invGs = await ex22.captureInverse({ verb: "excel.goal_seek", args: { set_cell: "Inputs!C10", by_changing: "B4", to_value: 100 } });
  assert.deepEqual(invGs, { verb: "excel.write_range", args: { sheet: "Inputs", address: "B4", values: [[42]] } });

  // Bug 23: rename_sheet active sheet resolution & resolveRef in add_comment/insert_rows/insert_columns
  assert.deepEqual(await ex22.captureInverse({ verb: "excel.rename_sheet", args: { new_name: "Exec" } }), {
    verb: "excel.rename_sheet",
    args: { sheet: "Exec", new_name: "Summary" },
  });
  assert.deepEqual(await ex22.captureInverse({ verb: "excel.add_comment", args: { cell: "Inputs!B2", text: "hi" } }), {
    verb: "excel.delete_comment",
    args: { sheet: "Inputs", cell: "B2" },
  });
  assert.deepEqual(await ex22.captureInverse({ verb: "excel.insert_rows", args: { address: "Inputs!3:4" } }), {
    verb: "excel.delete_rows",
    args: { sheet: "Inputs", address: "3:4" },
  });
  assert.deepEqual(await ex22.captureInverse({ verb: "excel.insert_columns", args: { address: "Inputs!C:D", count: 2 } }), {
    verb: "excel.delete_columns",
    args: { sheet: "Inputs", address: "C:D", count: 2 },
  });

  // Bug 24: append_rows(table) Undo (1 row & multi-row), set_named_range whole-col Undo, toggle_table_totals formula snapshot
  const invApp1 = await ex19.captureInverse({ verb: "excel.append_rows", args: { table: "Sales", values: [["East", 300]] } });
  assert.deepEqual(invApp1, { verb: "excel.delete_table_row", args: { sheet: "Data", table: "Sales", index: 2 } });
  const invApp2 = await ex19.captureInverse({ verb: "excel.append_rows", args: { table: "Sales", values: [["East", 300], ["West", 400]] } });
  assert.deepEqual(invApp2, { verb: "excel.delete_table_row", args: { sheet: "Data", table: "Sales", index: 2, count: 2 } });
  await exec(ex19, "excel.append_rows", { table: "Sales", values: [["East", 300], ["West", 400]] });
  assert.equal(tbl19.rows.count, 4);
  await exec(ex19, invApp2.verb, invApp2.args);
  assert.equal(tbl19.rows.count, 2);
  await assert.rejects(() => exec(ex19, "excel.delete_table_row", { table: "Sales", index: 0, count: 0 }), /positive integer/);

  const { Excel: ex24, names } = makeExcel({
    names: [{ name: "ColRef", formula: "=Sheet1!$B:$D", visible: false, isNullObject: false, load() {}, delete() {} }],
  });
  const ad24 = createExcelAdapter({ Excel: ex24 });
  const invNr = await ad24.captureInverse({ verb: "excel.set_named_range", args: { name: "ColRef", address: "A1:A5" } });
  assert.deepEqual(invNr, { verb: "excel.set_named_range", args: { name: "ColRef", sheet: "Sheet1", address: "B:D" } });

  const totTbl = makeTable("TotalsT", "Sheet1", { showTotals: true });
  const sTot = makeSheet("Sheet1", { tables: [totTbl] });
  const adTot = createExcelAdapter({ Excel: makeExcel({ sheets: [sTot] }).Excel });
  const invTot = await adTot.captureInverse({ verb: "excel.toggle_table_totals", args: { table: "TotalsT", show: false } });
  assert.deepEqual(invTot, {
    verb: "excel.toggle_table_totals",
    args: { sheet: "Sheet1", table: "TotalsT", show: true, totals: { Region: "Total", Revenue: "=SUBTOTAL(109,[Revenue])" } },
  });
  await exec(adTot, invTot.verb, invTot.args);
});

// ── Bugs 25-32: append_rows, search, read_cell, clear/format/number_format, stats/snapshot/list_sheets, guardSheetName/splitAddress, selection/calc/navigate, narrowColumns/wholeRows/list_named_ranges
test("Bugs 25-32: append_rows offset/batch, search text+banding, read_cell single, clear_type, offset list_sheets, splitAddress, multi-selection, navigate hidden, scoped names", async () => {
  // Bug 25: append_rows anchors at used.start.col & batches table.rows.add + checks writeCells & localSeparatorIn
  const tbl25 = makeTable("Sales", "Sheet1");
  const s25 = makeSheet("Sheet1", {
    usedRange: makeRange({ address: "Sheet1!C5:E8" }),
    tables: [tbl25],
  });
  const ex25 = createExcelAdapter({ Excel: makeExcel({ sheets: [s25] }).Excel });
  const appSheet = await exec(ex25, "excel.append_rows", { sheet: "Sheet1", values: [["a", "b", "c"]] });
  assert.equal(appSheet.anchor_cell, "C9");
  await exec(ex25, "excel.append_rows", { table: "Sales", values: [["+44 131 650 1000", 10], ["=SUM(A1,B1)", 20]] });
  assert.equal(tbl25.rows.added.length, 1); // single batched call!
  assert.deepEqual(tbl25.rows.added[0].vals, [["'+44 131 650 1000", 10], ["=SUM(A1,B1)", 20]]);
  await assert.rejects(() => exec(ex25, "excel.append_rows", { table: "Sales", values: [["=SUM(A1;B1)"]] }), /";"/);
  await assert.rejects(() => exec(ex25, "excel.append_rows", { sheet: "Sheet1", values: Array(LIMITS.writeCells + 1).fill([1]) }), (e) => e.code === CODES.TOO_LARGE);

  // Bug 26: search rejects empty query, invalid max, matches formatted text (dates/currency), bands wide sheets
  const sSearch = makeSheet("Sheet1", {
    usedRange: makeRange({ address: "Sheet1!A1:AZ2" }),
    getRange: (addr) => makeRange({
      address: `Sheet1!${addr}`,
      values: [[45678, 1250]],
      text: [["2025-01-21", "$1,250.00"]],
      formulas: [[45678, 1250]],
    }),
  });
  const ex26 = createExcelAdapter({ Excel: makeExcel({ sheets: [sSearch] }).Excel });
  await assert.rejects(() => exec(ex26, "excel.search", { query: "" }), /non-empty query/);
  await assert.rejects(() => exec(ex26, "excel.search", { query: "x", max: 0 }), /positive integer/);
  const hitDate = await exec(ex26, "excel.search", { query: "2025-01-21" });
  assert.ok(hitDate.hits.length >= 1);

  // Truncated search over >25,000 cells
  const hugeSearch = makeSheet("Huge", {
    usedRange: makeRange({ address: "Huge!A1:A28000" }),
    getRange: (addr) => makeRange({ address: `Huge!${addr}`, values: [["nope"]], text: [["nope"]] }),
  });
  const truncSearch = await exec(createExcelAdapter({ Excel: makeExcel({ sheets: [hugeSearch] }).Excel }), "excel.search", { query: "zzz" });
  assert.equal(truncSearch.truncated, true);

  // Bug 27: read_cell rejects multi-cell / whole-col / empty and hides literal '=text' formula
  const litCell = makeRange({ address: "Sheet1!A1", rowCount: 1, columnCount: 1, values: [["=note"]], formulas: [["=note"]] });
  const ex27 = createExcelAdapter({ Excel: makeExcel({ sheets: [makeSheet("Sheet1", { getRange: () => litCell })] }).Excel });
  await assert.rejects(() => exec(ex27, "excel.read_cell", {}), /cell is required/);
  await assert.rejects(() => exec(ex27, "excel.read_cell", { cell: "A1:B2" }), /not a single cell/);
  await assert.rejects(() => exec(ex27, "excel.read_cell", { cell: "A:A" }), /not a single cell/);
  assert.equal((await exec(ex27, "excel.read_cell", { cell: "A1" })).formula, null);

  // Bug 28: clear_range strict clear_type + clear("All"), validateNumberFormat empty/ragged/null-cell, font_size < 1
  const clrRange = makeRange({ address: "Sheet1!A1:B2" });
  const ex28 = createExcelAdapter({ Excel: makeExcel({ sheets: [makeSheet("Sheet1", { getRange: () => clrRange })] }).Excel });
  await assert.rejects(() => exec(ex28, "excel.clear_range", {}), /address is required/);
  await assert.rejects(() => exec(ex28, "excel.clear_range", { address: "A1", clear_type: "bogus" }), /clear_type must be/);
  await exec(ex28, "excel.clear_range", { address: "A1", clear_type: "all" });
  assert.equal(clrRange._cleared, "All");
  await exec(ex28, "excel.clear_range", { address: "A1", clear_type: "formats" });
  assert.equal(clrRange._cleared, "Formats");
  await assert.rejects(() => exec(ex28, "excel.format_range", {}), /address is required/);
  await assert.rejects(() => exec(ex28, "excel.format_range", { address: "A1", font_size: 0.5 }), /between 1 and 96/);
  await assert.rejects(() => exec(ex28, "excel.format_range", { address: "A1", number_format: "   " }), /cannot be empty/);
  await assert.rejects(() => exec(ex28, "excel.format_range", { address: "A1:B2", number_format: [["0%"], ["0%", "General"]] }), /must be a format string/);
  // Null cells allowed in 2D number_format Undo matrix
  await exec(ex28, "excel.format_range", { address: "A1:B1", number_format: [["0.0%", null]] });
  await assert.rejects(() => exec(ex28, "excel.set_number_format", { format: "0%" }), /address is required/);

  // Bug 29: offset list_sheets + visibility + excel.snapshot truncated & bad budget + read_workbook_stats formulas
  const sOff = makeSheet("Offset", {
    visibility: "Hidden",
    usedRange: makeRange({
      address: "Offset!Z100:AA101",
      rowCount: 2,
      columnCount: 2,
      values: [[1, 2], [3, 4]],
      formulas: [["=A1+1", 2], [3, "=A2*2"]],
    }),
  });
  const ex29 = createExcelAdapter({ Excel: makeExcel({ sheets: [sOff] }).Excel });
  const ls = await exec(ex29, "excel.list_sheets");
  assert.deepEqual(ls.sheets, [{ name: "Offset", used_range: "Z100:AA101", rows: 2, cols: 2, visibility: "Hidden" }]);
  const stats = await exec(ex29, "excel.read_workbook_stats");
  assert.equal(stats.formulas, 2);
  // Special cells path for read_workbook_stats
  sOff.usedRange.getSpecialCellsOrNullObject = () => ({ isNullObject: false, cellCount: 7, load() {} });
  assert.equal((await exec(ex29, "excel.read_workbook_stats")).formulas, 7);
  sOff.usedRange.getSpecialCellsOrNullObject = () => ({ isNullObject: true, cellCount: 0, load() {} });
  assert.equal((await exec(ex29, "excel.read_workbook_stats")).formulas, 0);
  // Budget guard & real truncated flag on excel.snapshot
  const manySheets = Array.from({ length: 45 }, (_, i) => makeSheet(`LongWorksheetName_${i + 1}`, { usedRange: makeRange({ address: `LongWorksheetName_${i + 1}!A1:B2` }) }));
  const exSnap = createExcelAdapter({ Excel: makeExcel({ sheets: manySheets }).Excel });
  const snapSmall = await exec(exSnap, "excel.snapshot", { budget: 200 });
  assert.equal(snapSmall.truncated, true);
  const snapBadBudget = await exec(ex29, "excel.snapshot", { budget: "notanumber" });
  assert.equal(snapBadBudget.truncated, false);

  // Bug 30: guardSheetName trims, probeAdditive case-insensitive, splitAddress unquoted '' preserved
  assert.deepEqual(splitAddress("O''Brien!A1"), { sheet: "O''Brien", address: "A1" });
  assert.deepEqual(splitAddress("'O''Brien'!A1"), { sheet: "O'Brien", address: "A1" });
  assert.deepEqual(resolveRef("Fallback", "!B2"), { sheet: "Fallback", address: "B2" });
  const addTrim = await exec(ex29, "excel.add_sheet", { name: "  Trimmed  " });
  assert.equal(addTrim.sheet, "Trimmed");
  assert.deepEqual(await ex29.probeAdditive("excel.add_sheet", { name: "trimmed" }), { empty: false });
  assert.deepEqual(await ex29.probeAdditive("excel.duplicate_sheet", { new_name: "OFFSET" }), { empty: false });

  // Bug 31: multi-area selection, full-sheet selection intersection, calculate guard+cap, navigate hidden & %XX
  const sMulti = makeSheet("Sheet1", { usedRange: makeRange({ address: "Sheet1!A1:B3" }) });
  const exMulti = createExcelAdapter({
    Excel: makeExcel({
      sheets: [sMulti],
      getSelectedRange: () => { throw new Error("multi-area"); },
      getSelectedRanges: () => ({ address: "Sheet1!A1:A2, Sheet1!C1:C2", load() {} }),
    }).Excel,
  });
  const selMulti = await exec(exMulti, "excel.get_selection");
  assert.deepEqual(selMulti.areas, ["A1:A2", "C1:C2"]);

  // Full-sheet selection (rowCount >= 1048576) intersects usedRange
  const fullSel = makeRange({ address: "Sheet1!A1:XFD1048576", rowCount: 1048576, columnCount: 16384 });
  fullSel.getIntersectionOrNullObject = undefined;
  const exFull = createExcelAdapter({ Excel: makeExcel({ sheets: [sMulti], getSelectedRange: () => fullSel }).Excel });
  const fullRes = await exec(exFull, "excel.get_selection");
  assert.equal(fullRes.address, "A1:B3");

  // calculate guards whole column & caps large ranges
  const bigCalcSheet = makeSheet("Calc", {
    getRange: () => makeRange({ address: "Calc!A1:Z200", rowCount: 200, columnCount: 26 }),
  });
  const exCalc = createExcelAdapter({ Excel: makeExcel({ sheets: [bigCalcSheet] }).Excel });
  await assert.rejects(() => exec(exCalc, "excel.calculate", { address: "A:A" }), /whole column/);
  const calcTrunc = await exec(exCalc, "excel.calculate", { address: "Calc!A1:Z200" });
  assert.equal(calcTrunc.truncated, true);

  // navigate skips hidden sheets & falls back to raw undecoded %20 sheet name
  const sHidden = makeSheet("Secret", { visibility: "Hidden" });
  const sPct = makeSheet("50%20Off");
  const exNav = createExcelAdapter({ Excel: makeExcel({ sheets: [sHidden, sPct] }).Excel });
  await exNav.navigate("excel:Secret!A1");
  assert.equal(sHidden._activated, undefined);
  await exNav.navigate("excel:50%20Off!A1");
  assert.equal(sPct._activated, true);
  await exNav.navigate("excel:DoesNotExist!A1");

  // Bug 32: narrowColumns skips literal string "####", wholeRows/wholeColumns reject bad count, list_named_ranges includes worksheet-scoped names, verbs previews
  const hashSheet = makeSheet("Sheet1", {
    getRange: () => makeRange({
      address: "Sheet1!A1:B1",
      rowCount: 1,
      columnCount: 2,
      values: [["####", 12345678]],
      text: [["####", "####"]],
    }),
  });
  const exHash = createExcelAdapter({ Excel: makeExcel({ sheets: [hashSheet] }).Excel });
  const hashWrite = await exec(exHash, "excel.write_range", { address: "A1", values: [["####", 12345678]] });
  assert.deepEqual(hashWrite.too_narrow.columns, ["B"]); // NOT A!

  await assert.rejects(() => exec(exHash, "excel.insert_rows", { address: "2:2", count: 0 }), /positive integer/);
  await assert.rejects(() => exec(exHash, "excel.insert_columns", { address: "B:B", count: -1 }), /positive integer/);

  const sScoped = makeSheet("Scoped", {
    names: { items: [{ name: "LocalRate", formula: "=Scoped!$A$1", visible: true }, { name: "HiddenLocal", formula: "=1", visible: false }], load() {} },
  });
  const exScoped = createExcelAdapter({ Excel: makeExcel({ sheets: [sScoped] }).Excel });
  const listedNames = await exec(exScoped, "excel.list_named_ranges");
  assert.deepEqual(listedNames.names, [{ name: "LocalRate", refers_to: "=Scoped!$A$1", scope: "Scoped" }]);

  // verbs.js previews (Bugs 18, 28, 32)
  assert.equal(preview("excel.hide_rows", { address: "2:4", hidden: "false" }), "Show rows at 2:4");
  assert.equal(preview("excel.protect_sheet", { protect: "false" }), "Unprotect sheet");
  assert.equal(preview("excel.delete_rows", { address: "2:5" }), "Delete 4 row(s) at 2:5");
  assert.equal(preview("excel.delete_columns", { address: "B:D" }), "Delete 3 column(s) at B:D");
  assert.equal(preview("excel.delete_rows", { address: "bad::addr" }), "Delete 1 row(s) at bad::addr");
  assert.equal(preview("excel.format_range", { address: "A1", italic: false, font_size: 14 }), "Format A1: not italic, 14pt");
});

// ── Bugs 33-42: tableOverlapping, evaluate spill, fill_down, hide axis, protect idempotent, charts + live macOS catch, pivot + live macOS catch, row/col guards
test("Bugs 33-42: tableOverlapping whole-axis, evaluate spill, fill_down guard, hide/insert/delete axis guards, protect idempotent, chart & pivot fixes", async () => {
  // Bug 33: tableOverlapping normalizes entireColumn & entireRow
  const tbl33 = makeTable("T1", "Sheet1", { rangeAddress: "Sheet1!C5:D10" });
  const s33 = makeSheet("Sheet1", { tables: [tbl33] });
  s33.autoFilter.apply = () => { throw new Error("table overlap"); };
  const ex33 = createExcelAdapter({ Excel: makeExcel({ sheets: [s33] }).Excel });
  const filtWholeCol = await exec(ex33, "excel.filter", { address: "C:D", column: 1, values: ["x"] });
  assert.equal(filtWholeCol.table, "T1");

  // Bug 34: evaluate rejects empty formula, localSeparatorIn, and reads dynamic array spills
  const spillRange = makeRange({ address: "_llm_office_scratch!A1:B3", rowCount: 3, columnCount: 2, values: [[1, 2], [3, 4], [5, 6]] });
  const { Excel: ex34, workbook: wb34 } = makeExcel();
  const origAdd = wb34.worksheets.add.bind(wb34.worksheets);
  wb34.worksheets.add = (name) => {
    const ws = origAdd(name);
    ws.getRange = () => makeRange({
      address: `${name}!A1`,
      values: [[1]],
      extra: { getSpillingToRangeOrNullObject: () => spillRange },
    });
    return ws;
  };
  const ad34 = createExcelAdapter({ Excel: ex34 });
  await assert.rejects(() => exec(ad34, "excel.evaluate", { formula: "  " }), /non-empty formula/);
  await assert.rejects(() => exec(ad34, "excel.evaluate", { formula: "=SUM(A1;B1)" }), /";"/);
  const evalSpill = await exec(ad34, "excel.evaluate", { formula: "=SEQUENCE(3,2)" });
  assert.equal(evalSpill.spilled, true);
  assert.deepEqual(evalSpill.values, [[1, 2], [3, 4], [5, 6]]);

  // Huge spill is capped at LIMITS.readCells
  const bigSpill = makeRange({ address: "_llm_office_scratch!A1:Z200", rowCount: 200, columnCount: 26 });
  wb34.worksheets.add = (name) => {
    const ws = origAdd(name);
    ws.getRange = () => makeRange({ address: `${name}!A1`, extra: { getSpillingToRangeOrNullObject: () => bigSpill } });
    return ws;
  };
  const evalBig = await exec(ad34, "excel.evaluate", { formula: "=SEQUENCE(200,26)" });
  assert.equal(evalBig.truncated, true);

  // Bug 35: fill_down rejects whole column/row
  await assert.rejects(() => exec(ad34, "excel.fill_down", { address: "A:A" }), /whole column/);

  // Bug 36: hide_rows / hide_columns require address, resolveRef, reject wrong axis, normalize "5" -> "5:5"
  const s36 = makeSheet("Data");
  const ad36 = createExcelAdapter({ Excel: makeExcel({ sheets: [makeSheet("Main"), s36] }).Excel });
  await assert.rejects(() => exec(ad36, "excel.hide_rows", {}), /needs an address/);
  await assert.rejects(() => exec(ad36, "excel.hide_rows", { address: "B:C" }), /column range/);
  await assert.rejects(() => exec(ad36, "excel.hide_columns", {}), /needs an address/);
  await assert.rejects(() => exec(ad36, "excel.hide_columns", { address: "2:4" }), /row range/);
  assert.deepEqual(await exec(ad36, "excel.hide_rows", { address: "Data!5" }), { sheet: "Data", address: "5:5", hidden: true, dimension: "rows" });
  assert.deepEqual(await exec(ad36, "excel.hide_columns", { address: "Data!B" }), { sheet: "Data", address: "B:B", hidden: true, dimension: "columns" });

  // Bug 37: protect_sheet short-circuits idempotently when already in target state
  const s37 = makeSheet("Sheet1", { protected: true });
  const ad37 = createExcelAdapter({ Excel: makeExcel({ sheets: [s37] }).Excel });
  await exec(ad37, "excel.protect_sheet", { protect: true });
  assert.equal(s37.protection._protectCalled, undefined);
  await exec(ad37, "excel.protect_sheet", { protect: false });
  assert.equal(s37.protection._unprotectCalled, 1);

  // Bug 38 & 39 (+ live macOS catch): Radar/Treemap in NO_AXES_CHARTS, chart missing error, sync after chartType, configure_chart_series guards & trendline replacement
  const radarChart = {
    name: "Radar1",
    chartType: "Radar",
    isNullObject: false,
    title: {},
    legend: {},
    axes: { categoryAxis: { title: {} }, valueAxis: { title: {} } },
    dataLabels: {},
    series: { items: [{ name: "S1", format: { fill: {}, line: {} }, dataLabels: {}, trendlines: { items: [{ delete() { this._del = true; } }], add(t) { this._added = t; }, load() {} }, load() {} }], load() {} },
    delete() { this._deleted = true; },
    load() {},
  };
  const colChart = {
    name: "Col1",
    chartType: "ColumnClustered",
    isNullObject: false,
    title: {},
    legend: {},
    axes: { categoryAxis: { title: {} }, valueAxis: { title: {} } },
    dataLabels: {},
    series: { items: [{ name: "Rev", format: { fill: {}, line: {} }, dataLabels: {}, trendlines: { items: [{ delete() { colChart._oldTlDeleted = true; } }], add(t) { colChart._newTl = t; }, load() {} }, load() {} }], load() {} },
    delete() { this._deleted = true; },
    load() {},
  };
  const s38 = makeSheet("Sheet1", { charts: [radarChart, colChart] });
  const ad38 = createExcelAdapter({ Excel: makeExcel({ sheets: [s38] }).Excel });
  await assert.rejects(() => exec(ad38, "excel.configure_chart", { chart: "Missing" }), /there is no chart “Missing”/);
  await assert.rejects(() => exec(ad38, "excel.delete_chart", { chart: "Missing" }), /there is no chart “Missing”/);
  await assert.rejects(() => exec(ad38, "excel.configure_chart", { chart: "Radar1", x_axis_title: "X" }), /Radar charts do not have/);
  await exec(ad38, "excel.configure_chart", { chart: "Radar1", chart_type: "column", x_axis_title: "Month" });
  assert.equal(radarChart.axes.categoryAxis.title.text, "Month");

  await assert.rejects(() => exec(ad38, "excel.configure_chart_series", { chart: "" }), /needs a chart name/);
  await assert.rejects(() => exec(ad38, "excel.configure_chart_series", { chart: "Col1", axis_group: "Third" }), /Primary or Secondary/);
  await assert.rejects(() => exec(ad38, "excel.configure_chart_series", { chart: "Col1", show_percentage: true }), /Pie and Doughnut/);
  radarChart.chartType = "Pie";
  await assert.rejects(() => exec(ad38, "excel.configure_chart_series", { chart: "Radar1", axis_group: "Secondary" }), /do not support a Secondary axis/);
  await assert.rejects(() => exec(ad38, "excel.configure_chart_series", { chart: "Radar1", trendline: "Linear" }), /do not support trendlines/);
  await exec(ad38, "excel.configure_chart_series", { chart: "Col1", trendline: "Exponential", number_format: "$#,##0" });
  assert.equal(colChart._oldTlDeleted, true);
  assert.equal(colChart._newTl, "Exponential");
  assert.equal(colChart.series.items[0].dataLabels.linkNumberFormat, false);

  // Bug 40 (+ live macOS catch): create_pivot passes tbl directly, supports Named Range, auto-creates missing dest_sheet, case-insensitive fields, cleans orphan pivot on error
  const pTbl = makeTable("SalesTbl", "Data");
  const sData40 = makeSheet("Data", { tables: [pTbl] });
  const { Excel: ex40, sheets: sheets40, names: names40 } = makeExcel({ sheets: [sData40] });
  names40.push({ name: "SalesRange", formula: "=Data!$A$1:$C$20", isNullObject: false, getRange: () => makeRange({ address: "Data!A1:C20" }), load() {} });
  const ad40 = createExcelAdapter({ Excel: ex40 });
  await assert.rejects(() => exec(ad40, "excel.create_pivot", { name: "P", dest_sheet: "Out", dest: "A1" }), /needs a source/);
  await assert.rejects(() => exec(ad40, "excel.create_pivot", { name: "P", source: "SalesTbl", dest_sheet: "Out" }), /needs a dest/);
  // Auto-creates "PivotOut", passes Table directly, matches "region" case-insensitively!
  const pRes = await exec(ad40, "excel.create_pivot", { name: "P1", source: "SalesTbl", dest_sheet: "PivotOut", dest: "A3", rows: ["region"], values: [{ field: "sales", summarize_by: "sum" }] });
  assert.equal(pRes.sheet, "PivotOut");
  const pivotOutSheet = sheets40.find((s) => s.name === "PivotOut");
  assert.equal(pivotOutSheet._lastPivot._src, pTbl); // passed Table directly, NOT getRange()!
  assert.deepEqual(pivotOutSheet._lastPivot.rowHierarchies.added, ["Region"]);

  // Named range source + orphan cleanup on invalid field
  await assert.rejects(
    () => exec(ad40, "excel.create_pivot", { name: "P2", source: "SalesRange", dest_sheet: "PivotOut", dest: "F3", rows: ["NoSuchField"] }),
    /is not a field/,
  );
  assert.equal(pivotOutSheet._lastPivot._deleted, true);

  // Bug 41: update_pivot removes moved field from other axis before adding to new axis
  const removedFrom = [];
  const fakePivot = {
    name: "P1",
    isNullObject: false,
    worksheet: { name: "Sheet1", load() {} },
    layout: { getRange: () => makeRange({ address: "Sheet1!A1:C5" }) },
    hierarchies: { items: [{ name: "Region" }, { name: "Sales" }], getItem: (n) => ({ name: n }), load() {} },
    rowHierarchies: { items: [{ name: "Region" }], remove(i) { removedFrom.push(["rows", i.name]); }, add() {}, load() {} },
    columnHierarchies: { items: [], remove() {}, add(h) { removedFrom.push(["add-cols", h.name]); }, load() {} },
    filterHierarchies: { items: [], remove() {}, add() {}, load() {} },
    dataHierarchies: { items: [], remove() {}, add() {}, load() {} },
    load() {},
  };
  const { Excel: ex41, workbook: wb41 } = makeExcel();
  wb41.pivotTables = { items: [fakePivot], getItemOrNullObject: () => fakePivot, load() {} };
  await exec(createExcelAdapter({ Excel: ex41 }), "excel.update_pivot", { pivot: "P1", columns: ["Region"] });
  assert.deepEqual(removedFrom, [["rows", "Region"], ["add-cols", "Region"]]);

  // Bug 42: insert/delete rows & cols require address, resolveRef, reject wrong axis
  await assert.rejects(() => exec(ad36, "excel.insert_rows", {}), /needs a row address/);
  await assert.rejects(() => exec(ad36, "excel.delete_rows", {}), /needs a row address/);
  await assert.rejects(() => exec(ad36, "excel.delete_rows", { address: "B:B" }), /column range/);
  await assert.rejects(() => exec(ad36, "excel.insert_columns", {}), /needs a column address/);
  await assert.rejects(() => exec(ad36, "excel.delete_columns", {}), /needs a column address/);
  await assert.rejects(() => exec(ad36, "excel.delete_columns", { address: "2:2" }), /row range/);
  assert.equal((await exec(ad36, "excel.insert_rows", { address: "Data!5" })).address, "5:5");
  assert.equal((await exec(ad36, "excel.delete_rows", { address: "Data!5" })).address, "5:5");
  assert.equal((await exec(ad36, "excel.insert_columns", { address: "Data!C" })).address, "C:C");
  assert.equal((await exec(ad36, "excel.delete_columns", { address: "Data!C" })).address, "C:C");
});

// ── Bugs 43-50: conditional_format/data_validation, filter/list_filters, find_errors/trace, goal_seek/read_table/insert_table_column, append_columns/create_table, sort_range/named_ranges, comments/group/summarize, dependency_map/compare_ranges/clean_range/convert_to_values/resolveRef
test("Bugs 43-50: CF TopPercent, DV range/255/min<=max, list_filters criteria, find_errors specialCells, trace 3D/external, non-monotonic goal_seek, empty/large read_table, autoFill col, 1D append_columns, table sort, comments reopen, date summarize, 3-node cycles, clean_range spill, convert_to_values copyFrom", async () => {
  // Bug 43 (+ live macOS catch): CF TopPercent/BottomPercent, currency/comma operand, DV range source, 255-char limit, min<=max
  const cfRange = makeRange({ address: "Data!B2:B20" });
  const s43 = makeSheet("Data", { getRange: () => cfRange });
  const ad43 = createExcelAdapter({ Excel: makeExcel({ sheets: [makeSheet("Main"), s43] }).Excel });

  await assert.rejects(() => exec(ad43, "excel.conditional_format", { rule: "top" }), /needs an address/);
  await assert.rejects(() => exec(ad43, "excel.conditional_format", { address: "Data!B2:B20", rule: "top", value: "0%" }), /between 1% and 100%/);
  await assert.rejects(() => exec(ad43, "excel.conditional_format", { address: "Data!B2:B20", rule: "top", value: "abc" }), /positive count or percentage/);
  await exec(ad43, "excel.conditional_format", { address: "Data!B2:B20", rule: "top", value: "10%" });
  assert.deepEqual(cfRange.conditionalFormats.items.at(-1).topBottom.rule, { rank: 10, type: "TopPercent" });
  await exec(ad43, "excel.conditional_format", { address: "Data!B2:B20", rule: "bottom", value: "25%" });
  assert.deepEqual(cfRange.conditionalFormats.items.at(-1).topBottom.rule, { rank: 25, type: "BottomPercent" });
  await exec(ad43, "excel.conditional_format", { address: "Data!B2:B20", rule: "greater_than", value: "$1,250.50" });
  assert.equal(cfRange.conditionalFormats.items.at(-1).cellValue.rule.formula1, "=1250.5");
  await assert.rejects(() => exec(ad43, "excel.clear_conditional_formats", {}), /needs an address/);
  await exec(ad43, "excel.list_conditional_formats", { address: "Data!B2:B20" });
  await exec(ad43, "excel.clear_conditional_formats", { address: "Data!B2:B20" });

  await assert.rejects(() => exec(ad43, "excel.data_validation", { type: "clear" }), /needs an address/);
  await assert.rejects(() => exec(ad43, "excel.data_validation", { address: "A1", type: "whole_number", min: 10, max: 5 }), /cannot be greater than max/);
  await assert.rejects(() => exec(ad43, "excel.data_validation", { address: "A1", type: "decimal", min: "nope" }), /finite numbers/);
  await assert.rejects(() => exec(ad43, "excel.data_validation", { address: "A1", type: "list", values: Array.from({ length: 40 }, (_, i) => `Option_${i}_LongName`) }), /limit is 255/);
  await exec(ad43, "excel.data_validation", { address: "Data!B2:B20", type: "list", source: "Lists!A1:A20" });
  assert.equal(cfRange.dataValidation.rule.list.source, "=Lists!A1:A20");
  await exec(ad43, "excel.data_validation", { address: "Data!B2:B20", type: "list", values: ["=Lists!$A$1:$A$20"] });
  assert.equal(cfRange.dataValidation.rule.list.source, "=Lists!$A$1:$A$20");

  // Bug 44: filter validates integer column & asBoolean(clear); list_filters reads real `af.criteria`
  await assert.rejects(() => exec(ad43, "excel.filter", { address: "A1:B5", column: 0, values: ["x"] }), /positive integer/);
  s43.autoFilter.enabled = true;
  s43.autoFilter.isDataFiltered = true;
  s43.autoFilter.criteria = [{ filterOn: "Values", values: ["North"] }];
  const lf = await exec(ad43, "excel.list_filters", { sheet: "Data" });
  assert.deepEqual(lf.sheet_filter.criteria, [{ filterOn: "Values", values: ["North"] }]);

  // Bug 45: find_errors uses getSpecialCellsOrNullObject; trace guards 3D/external refs & only swallows ItemNotFound
  const sErr = makeSheet("Errs", {
    usedRange: makeRange({
      address: "Errs!A1:B50000",
      extra: {
        getSpecialCellsOrNullObject: (cellType) => (
          cellType === "Formulas"
            ? {
                isNullObject: false,
                areas: {
                  items: [
                    { address: "Errs!B45000", rowIndex: 44999, columnIndex: 1, values: [["#DIV/0!"]], formulas: [["=A45000/0"]] },
                    { address: "Errs!B45000", rowIndex: 44999, columnIndex: 1, values: [["#DIV/0!", 1]], formulas: [["=A45000/0", 1]] },
                  ],
                },
                load() {},
              }
            : { isNullObject: true, load() {} }
        ),
      },
    }),
  });
  const adErr = createExcelAdapter({ Excel: makeExcel({ sheets: [sErr] }).Excel });
  const foundFast = await exec(adErr, "excel.find_errors", { sheet: "Errs" });
  assert.deepEqual(foundFast.errors.map((e) => [e.cell, e.error, e.formula]), [["B45000", "#DIV/0!", "=A45000/0"]]);

  const sTrace = makeSheet("Trace", {
    getRange: () => makeRange({
      address: "Trace!B2",
      rowCount: 1,
      columnCount: 1,
      values: [[10]],
      formulas: [["=SUM(MissingSheet!A1:A5)"]],
      extra: {
        getDirectPrecedents: () => ({ addresses: ["'Sheet1:Sheet3'!A1"], load() {} }),
        getDirectDependents: () => { throw new Error("AccessDenied"); },
      },
    }),
  });
  const adTrace = createExcelAdapter({ Excel: makeExcel({ sheets: [sTrace] }).Excel });
  await assert.rejects(() => exec(adTrace, "excel.trace", {}), /needs a cell/);
  const trExt = await exec(adTrace, "excel.trace", { cell: "Trace!B2" });
  assert.deepEqual(trExt.cells, [{ ref: "Sheet1:Sheet3!A1", external: true }]);
  await assert.rejects(() => exec(adTrace, "excel.trace", { cell: "B2", direction: "dependents" }), (e) => e.code === CODES.UNSUPPORTED);

  // Bug 46: goal_seek non-monotonic bracketing & raw restore; read_table empty & pre-resize; insert_table_column empty & A1 autoFill
  let xVal = "";
  const sGs = makeSheet("GS", {
    getRange: (addr) => {
      if (addr === "B1") {
        // Non-monotonic parabola: y = -(x - 3)^2 + 10; target 9 has roots at x=2 and x=4!
        const xNum = Number(xVal || 0);
        const y = -((xNum - 3) ** 2) + 10;
        return makeRange({ address: "GS!B1", rowCount: 1, columnCount: 1, values: [[y]], formulas: [["=-(A1-3)^2+10"]] });
      }
      const r = makeRange({ address: "GS!A1", rowCount: 1, columnCount: 1, values: [[xVal]], formulas: [[xVal]] });
      return new Proxy(r, { set(t, p, v) { if (p === "values") xVal = v[0][0]; t[p] = v; return true; } });
    },
  });
  const adGs = createExcelAdapter({ Excel: makeExcel({ sheets: [sGs] }).Excel });
  // Unsolvable target 50 restores blank "" (NOT 0!)
  await assert.rejects(() => exec(adGs, "excel.goal_seek", { set_cell: "B1", by_changing: "A1", to_value: 50 }), /could not bracket/);
  assert.equal(xVal, "");
  // Solvable non-monotonic target 9 converges cleanly!
  const gsOk = await exec(adGs, "excel.goal_seek", { set_cell: "B1", by_changing: "A1", to_value: 9 });
  assert.ok(Math.abs(gsOk.achieved - 9) < 1e-4);

  // read_table empty table + resized large table
  const emptyTbl = makeTable("EmptyT", "Sheet1", { rowItems: [] });
  emptyTbl.getDataBodyRange = () => { throw new Error("ItemNotFound on empty table"); };
  const bigRows = Array.from({ length: 15 }, (_, i) => ({ values: [[`R${i}`, i]], load() {} }));
  const bigTbl = makeTable("BigT", "Sheet1", { rowItems: bigRows });
  let resizedTo = null;
  bigTbl.getDataBodyRange = () => {
    const b = makeRange({ address: "Sheet1!A2:B16", rowCount: 15, columnCount: 2, values: bigRows.map((r) => r.values[0]) });
    b.getCell = () => ({
      getResizedRange: (dr, dc) => {
        resizedTo = { rows: dr + 1, cols: dc + 1 };
        return makeRange({ address: "Sheet1!A2:B6", rowCount: dr + 1, columnCount: dc + 1, values: bigRows.slice(0, dr + 1).map((r) => r.values[0]) });
      },
    });
    return b;
  };
  const adTbl = createExcelAdapter({ Excel: makeExcel({ sheets: [makeSheet("Sheet1", { tables: [emptyTbl, bigTbl] })] }).Excel });
  const rtEmpty = await exec(adTbl, "excel.read_table", { table: "EmptyT" });
  assert.deepEqual(rtEmpty, { table: "EmptyT", sheet: "Sheet1", address: null, headers: ["Region", "Revenue"], rows: 0, values: [], truncated: false });
  const rtBig = await exec(adTbl, "excel.read_table", { table: "BigT", max_rows: 5 });
  assert.deepEqual(resizedTo, { rows: 5, cols: 2 });
  assert.equal(rtBig.values.length, 5);
  assert.equal(rtBig.truncated, true);

  // insert_table_column: empty table, localSeparatorIn, relative A1 autoFill
  await assert.rejects(() => exec(adTbl, "excel.insert_table_column", { table: "BigT", name: "Bad", formula: "=SUM(A2;B2)" }), /";"/);
  const insEmpty = await exec(adTbl, "excel.insert_table_column", { table: "EmptyT", name: "Note", formula: "=A2*2" });
  assert.equal(insEmpty.rows, 0);
  await exec(adTbl, "excel.insert_table_column", { table: "BigT", name: "Calc", formula: "=A2*2" });
  assert.equal(bigTbl._addedColBody._autoFill === undefined, true); // autoFill called on getCell(0,0)!

  // Bug 47: append_columns transposes 1D & anchors at used.start.row; create_table validates name BEFORE add()
  const s47 = makeSheet("Sheet1", { usedRange: makeRange({ address: "Sheet1!B3:C5" }) });
  const ad47 = createExcelAdapter({ Excel: makeExcel({ sheets: [s47] }).Excel });
  const appCol = await exec(ad47, "excel.append_columns", { sheet: "Sheet1", values: [10, 20], headers: ["Margin"] });
  assert.equal(appCol.address, "D3:D5");
  const invAppCol = await ad47.captureInverse({ verb: "excel.append_columns", args: { sheet: "Sheet1", values: [10, 20], headers: ["Margin"] } });
  assert.equal(invAppCol.args.address, "D3:D5");
  await assert.rejects(() => exec(ad47, "excel.create_table", {}), /needs an address/);
  await assert.rejects(() => exec(ad47, "excel.create_table", { address: "A1:B5", name: "Bad Name" }), /not a valid Excel defined name/);
  assert.equal(s47.tables.items.length, 0); // no orphan table created!

  // Bug 48: sort_range validates column bounds & delegates to table.sort.apply; delete_named_range missing error
  const sortTbl = makeTable("SortT", "Data", { rangeAddress: "Data!B2:D6" });
  const s48 = makeSheet("Data", { tables: [sortTbl], getRange: () => makeRange({ address: "Data!B2:D6", rowCount: 5, columnCount: 3 }) });
  const ad48 = createExcelAdapter({ Excel: makeExcel({ sheets: [makeSheet("Main"), s48] }).Excel });
  await assert.rejects(() => exec(ad48, "excel.sort_range", { address: "Data!B2:D6", keys: [{ column: 0 }] }), /positive integer/);
  await assert.rejects(() => exec(ad48, "excel.sort_range", { address: "Data!B2:D6", keys: [{ column: 5 }] }), /out of range/);
  const sorted = await exec(ad48, "excel.sort_range", { address: "Data!B2:D6", keys: [{ column: 2, ascending: false }] });
  assert.equal(sorted.table, "SortT");
  assert.deepEqual(sortTbl.sort.applied, [{ key: 1, ascending: false }]);
  await assert.rejects(() => exec(ad48, "excel.set_named_range", { name: "GoodName" }), /needs an address/);
  await assert.rejects(() => exec(ad48, "excel.delete_named_range", { name: "NoSuchName" }), /there is no named range/);

  // Bug 49: comments resolveRef & respond_to_comment resolve:false; list_comments resolved fallback; group_rows/cols resolveRef & asBoolean; summarize_column date + mixed
  const commentObj = { id: "c1", replies: { add() {} }, resolved: true, delete() {}, load() {} };
  const { Excel: ex49, workbook: wb49, sheets: sheets49 } = makeExcel({
    sheets: [
      makeSheet("Main"),
      makeSheet("Rev", {
        getRange: () => makeRange({
          address: "Rev!A1:C5",
          rowCount: 5,
          columnCount: 3,
          values: [
            ["Date", "Mixed", "Score"],
            [45300, 10, 100],
            [45301, "N/A", 200],
            [45302, 20, 300],
            [45303, "N/A", 400],
          ],
          text: [
            ["Date", "Mixed", "Score"],
            ["2024-01-09", "10", "100"],
            ["2024-01-10", "N/A", "200"],
            ["2024-01-11", "20", "300"],
            ["2024-01-12", "N/A", "400"],
          ],
          numberFormat: [
            ["General", "General", "General"],
            ["yyyy-mm-dd", "General", "#,##0"],
            ["yyyy-mm-dd", "General", "#,##0"],
            ["yyyy-mm-dd", "General", "#,##0"],
            ["yyyy-mm-dd", "General", "#,##0"],
          ],
        }),
      }),
    ],
  });
  wb49.comments.getItemByCell = () => commentObj;
  let loadCalls = 0;
  sheets49[1].comments = {
    items: [{ content: "hi", authorName: "A", getLocation: () => ({ address: "Rev!A1", load() {} }) }],
    load(props) {
      loadCalls += 1;
      if (props.includes("resolved")) throw new Error("1.10 unsupported");
    },
  };
  const ad49 = createExcelAdapter({ Excel: ex49 });
  await assert.rejects(() => exec(ad49, "excel.add_comment", { text: "x" }), /needs a cell/);
  await assert.rejects(() => exec(ad49, "excel.delete_comment", {}), /needs a cell/);
  await assert.rejects(() => exec(ad49, "excel.respond_to_comment", {}), /needs a cell/);
  const reopened = await exec(ad49, "excel.respond_to_comment", { cell: "Rev!B2", resolve: "false" });
  assert.equal(commentObj.resolved, false);
  assert.equal(reopened.resolved, false);
  const lcFallback = await exec(ad49, "excel.list_comments", { sheet: "Rev" });
  assert.equal(lcFallback.comments.length, 1);
  assert.equal(loadCalls, 2);

  await assert.rejects(() => exec(ad49, "excel.group_rows", {}), /needs a row range/);
  await assert.rejects(() => exec(ad49, "excel.group_columns", {}), /needs a column range/);
  assert.deepEqual(await exec(ad49, "excel.group_rows", { address: "Rev!2", ungroup: "true" }), { sheet: "Rev", address: "2:2", grouped: false });
  assert.deepEqual(await exec(ad49, "excel.group_columns", { address: "Rev!B", ungroup: "false" }), { sheet: "Rev", address: "B:B", grouped: true });

  const prof = await exec(ad49, "excel.summarize_column", { address: "Rev!A1:C5" });
  assert.equal(prof.columns[0].numeric, undefined); // dates are NOT averaged!
  assert.deepEqual(prof.columns[0].date, { count: 4, min: "2024-01-09", max: "2024-01-12" });
  assert.ok(prof.columns[1].numeric && prof.columns[1].top_values); // mixed column gets BOTH!

  // Bug 50: dependency_map 3-node cycles + case-insensitive + truncated; compare_ranges resolveRef + resize + tolerance; clean_range spill + forceText; convert_to_values copyFrom + fallback; remaining resolveRef
  const sA = makeSheet("Alpha", {
    usedRange: makeRange({ address: "Alpha!A1:A1", rowCount: 600, columnCount: 1, formulas: [["=beta!A1"]] }),
    getRange: () => makeRange({ address: "Alpha!A1", rowCount: 1, columnCount: 1, values: [[1]], formulas: [["=beta!A1"]] }),
  });
  const sB = makeSheet("Beta", {
    usedRange: makeRange({ address: "Beta!A1:A1", rowCount: 1, columnCount: 1, formulas: [["=Gamma!A1"]] }),
    getRange: () => makeRange({ address: "Beta!A1", rowCount: 1, columnCount: 1, values: [[1]], formulas: [["=Gamma!A1"]] }),
  });
  const sG = makeSheet("Gamma", { usedRange: makeRange({ address: "Gamma!A1:A1", rowCount: 1, columnCount: 1, formulas: [["=ALPHA!A1"]] }) });
  const ad50 = createExcelAdapter({ Excel: makeExcel({ sheets: [sA, sB, sG] }).Excel });
  const dep = await exec(ad50, "excel.dependency_map");
  assert.equal(dep.truncated, true);
  assert.deepEqual(dep.orphan_sheets, []);
  assert.deepEqual(dep.potential_cycles, [["Alpha", "Beta", "Gamma"]]);

  await assert.rejects(() => exec(ad50, "excel.compare_ranges", { address_a: "A1:B2", tolerance: -1 }), /non-negative/);
  const cmp = await exec(ad50, "excel.compare_ranges", { address_a: "Alpha!A1:A1", address_b: "Beta!A1:A1", tolerance: "" });
  assert.equal(cmp.cells_compared, 1);

  // clean_range preserves internal dynamic array spill (writes "" for spill child) & refuses external spill & forceText when coerce_numbers: false
  let cleanedF2 = null;
  const spillClean = makeRange({
    address: "Sheet1!A1:A3",
    rowCount: 3,
    columnCount: 1,
    values: [["Apple"], ["Banana"], ["02138"]],
    formulas: [["=UNIQUE(Z1:Z9)"], [""], ["02138"]],
    formulas2: [["=UNIQUE(Z1:Z9)"], [""], ["02138"]],
    hasSpill: true,
    extra: {
      getCell: (ri) => ({
        getSpillParentOrNullObject: () =>
          ri === 1
            ? { isNullObject: false, rowIndex: 0, columnIndex: 0, address: "Sheet1!A1", load() {} }
            : { isNullObject: true, load() {} },
      }),
    },
  });
  const extSpillClean = makeRange({
    address: "Sheet1!B2:B2",
    rowIndex: 1,
    columnIndex: 1,
    rowCount: 1,
    columnCount: 1,
    values: [["Spilled"]],
    formulas: [[""]],
    hasSpill: true,
    extra: {
      getCell: () => ({
        getSpillParentOrNullObject: () => ({ isNullObject: false, rowIndex: 0, columnIndex: 1, address: "Sheet1!B1", load() {} }),
      }),
    },
  });
  const sClean = makeSheet("Sheet1", {
    getRange: (addr) => {
      const target = addr === "B2:B2" ? extSpillClean : spillClean;
      return new Proxy(target, { set(t, p, v) { if (p === "formulas2") cleanedF2 = v; t[p] = v; return true; } });
    },
  });
  const adClean = createExcelAdapter({ Excel: makeExcel({ sheets: [sClean] }).Excel });
  await exec(adClean, "excel.clean_range", { address: "A1:A3", coerce_numbers: false });
  assert.deepEqual(cleanedF2, [["=UNIQUE(Z1:Z9)"], [""], ["'02138"]]);
  await assert.rejects(() => exec(adClean, "excel.clean_range", { address: "B2:B2" }), /filled by the array formula/);

  // convert_to_values uses copyFrom("Values") when present and safe text escaping fallback otherwise
  const cvRange = makeRange({ address: "Sheet1!A1:B1", values: [["=note", "02138"]], formulas: [["=note", "02138"]] });
  const adCv = createExcelAdapter({ Excel: makeExcel({ sheets: [makeSheet("Sheet1", { getRange: () => cvRange })] }).Excel });
  await exec(adCv, "excel.convert_to_values", { address: "Sheet1!A1:B1" });
  assert.deepEqual(cvRange._copiedFrom, { src: cvRange, type: "Values" });
  delete cvRange.copyFrom;
  await exec(adCv, "excel.convert_to_values", { address: "Sheet1!A1:B1" });
  assert.deepEqual(cvRange.values, [["'=note", "'02138"]]);

  // Remaining resolveRef verbs: set_borders, find_and_replace, remove_duplicates, set_internal_link, capture_range
  const sRef = makeSheet("Target");
  sRef.getRange = (a) => makeRange({ address: `Target!${a}`, extra: { getImage: () => ({ value: "PNG" }) } });
  const adRef = createExcelAdapter({ Excel: makeExcel({ sheets: [makeSheet("Main"), sRef] }).Excel });
  await assert.rejects(() => exec(adRef, "excel.set_borders", { preset: "box" }), /needs an address/);
  assert.equal((await exec(adRef, "excel.set_borders", { address: "Target!A1:B2", preset: "box" })).sheet, "Target");
  assert.equal((await exec(adRef, "excel.find_and_replace", { address: "Target!A1:B2", query: "a", replace: "b" })).sheet, "Target");
  assert.equal((await exec(adRef, "excel.remove_duplicates", { address: "Target!A1:B2" })).sheet, "Target");
  assert.equal((await exec(adRef, "excel.set_internal_link", { cell: "Target!A1", target_sheet: "Main" })).sheet, "Target");
  assert.equal((await exec(adRef, "excel.capture_range", { address: "Target!A1:B2" })).label, "Target!A1:B2");

  // Helper direct edge test
  assert.equal(restoreCell(42, undefined), 42);
});

test("Edge branches across index.js, inverse.js, and extra.js for 100% coverage", async () => {
  // inverse.js edges: values-only encodeMatrix, table without worksheet, non-existent named range via getItemOrNullObject, empty totals row, truncated clean_range fallback
  const sInv = makeSheet("S1", {
    getRange: (addr) =>
      addr === "A1"
        ? { address: "S1!A1", rowCount: 1, columnCount: 1, values: [["only"]], load() {} }
        : makeRange({ address: `S1!${addr}` }),
  });
  const noWsTbl = makeTable("NoWsT", "S1", { showTotals: true, totalValues: ["", ""], totalFormulas: ["", ""] });
  noWsTbl.worksheet = null;
  sInv.tables.items.push(noWsTbl);
  const { Excel: exInv } = makeExcel({ sheets: [sInv] });
  const adInv = createExcelAdapter({ Excel: exInv });
  // scalar formula -> normaliseRows(!Array.isArray) + values-only encodeMatrix
  const invScalar = await adInv.captureInverse({ verb: "excel.write_formulas", args: { sheet: "S1", address: "A1", formulas: "=1+1" } });
  assert.deepEqual(invScalar.args.formulas, [["only"]]);
  // append_rows(table) with null worksheet
  const invNoWs = await adInv.captureInverse({ verb: "excel.append_rows", args: { sheet: "S1", table: "NoWsT", values: [["a", 1]] } });
  assert.equal(invNoWs.args.sheet, "S1");
  // set_named_range Undo for brand-new name via workbook.names.getItemOrNullObject
  const invNewNr = await adInv.captureInverse({ verb: "excel.set_named_range", args: { name: "BrandNew", address: "A1" } });
  assert.deepEqual(invNewNr, { verb: "excel.delete_named_range", args: { name: "BrandNew" } });
  // toggle_table_totals Undo when showTotals:true captures originally blank columns as "" too (ER2-15)
  const invEmptyTot = await adInv.captureInverse({ verb: "excel.toggle_table_totals", args: { sheet: "S1", table: "NoWsT", show: false } });
  assert.deepEqual(invEmptyTot, { verb: "excel.toggle_table_totals", args: { sheet: "S1", table: "NoWsT", show: true, totals: { Region: "", Revenue: "" } } });
  // append_columns captureInverse with mixed row + scalar triggers widthOf non-array branch
  const invMixCol = await adInv.captureInverse({ verb: "excel.append_columns", args: { sheet: "S1", values: [["a"], "b"] } });
  assert.equal(invMixCol.verb, "excel.clear_range");
  // inverseFor unit stub truncated clean_range -> null
  const { inverseFor } = await import("../src/hosts/excel/inverse.js");
  const truncInv = await inverseFor({
    run: async (fn) => fn({}),
    sheetOf: () => ({}),
    bareAddress: (a) => a,
    impl: { "excel.read_range": async () => ({ sheet: "S", address: "A1", truncated: true }) },
    CREATED: {},
    AGGREGATIONS: {},
  })({ verb: "excel.clean_range", args: { sheet: "S", address: "A1" } });
  assert.equal(truncInv, null);

  // index.js edges: undefined visibility, empty tile values in search, append_rows(table) with no worksheet & no sheet, read_cell with undefined values/text, probeAdditive({}), snapshot with failing tables & sheet lacking charts.load
  const sIdx = makeSheet("Plain");
  sIdx.visibility = undefined;
  sIdx.charts = {}; // no load()
  sIdx.getRange = () => makeRange({ address: "Plain!A1", rowCount: 1, columnCount: 1, values: [], text: [], formulas: [] });
  const noWsTbl2 = makeTable("NoWs2", "Plain");
  noWsTbl2.worksheet = null;
  sIdx.tables.items.push(noWsTbl2);
  const { Excel: exIdx, workbook: wbIdx } = makeExcel({ sheets: [sIdx] });
  const adIdx = createExcelAdapter({ Excel: exIdx });
  assert.equal((await exec(adIdx, "excel.list_sheets")).sheets[0].visibility, "Visible");
  assert.equal((await exec(adIdx, "excel.search", { query: "z" })).scanned, "0×0");
  const appNoWs = await exec(adIdx, "excel.append_rows", { table: "NoWs2", values: [["a", 1]] });
  assert.equal(appNoWs.appended, 1);
  sIdx.getRange = () => ({ address: "Plain!A1", load() {} });
  const rcUndef = await exec(adIdx, "excel.read_cell", { cell: "A1" });
  assert.equal(rcUndef.value, null);
  assert.equal(rcUndef.text, "");
  assert.deepEqual(await adIdx.probeAdditive("excel.add_sheet", {}), { empty: true });
  // snapshot when list_tables throws & sheet has no charts.load
  const origTables = wbIdx.tables;
  wbIdx.tables = { load() { throw new Error("no tables"); } };
  const snapRes = await adIdx.snapshot({ includeSelection: false });
  assert.equal(snapRes.data.outline[0].charts, 0);
  wbIdx.tables = origTables;

  // extra.js edges:
  // 1. tableOverlapping entireRow
  const tRow = makeTable("TR", "Sheet1", { rangeAddress: "Sheet1!B4:D8" });
  const sExtra = makeSheet("Sheet1", { tables: [tRow] });
  sExtra.autoFilter.apply = () => { throw new Error("overlap"); };
  const { Excel: exExt, workbook: wbExt } = makeExcel({ sheets: [sExtra] });
  const adExt = createExcelAdapter({ Excel: exExt });
  const filtRow = await exec(adExt, "excel.filter", { address: "5:6", column: 2, values: ["x"] });
  assert.equal(filtRow.table, "TR");

  // 2. evaluate with spill.isNullObject: true and 1x2 horizontal spill
  const origAddExt = wbExt.worksheets.add.bind(wbExt.worksheets);
  wbExt.worksheets.add = (name) => {
    const ws = origAddExt(name);
    ws.getRange = () => makeRange({
      address: `${name}!A1`,
      values: [[99]],
      extra: { getSpillingToRangeOrNullObject: () => ({ isNullObject: true, load() {} }) },
    });
    return ws;
  };
  assert.equal((await exec(adExt, "excel.evaluate", { formula: "=99" })).value, 99);
  wbExt.worksheets.add = (name) => {
    const ws = origAddExt(name);
    ws.getRange = () => makeRange({
      address: `${name}!A1`,
      values: [[1]],
      extra: {
        getSpillingToRangeOrNullObject: () => makeRange({ address: `${name}!A1:B1`, rowCount: 1, columnCount: 2, values: [[1, 2]] }),
      },
    });
    return ws;
  };
  assert.deepEqual((await exec(adExt, "excel.evaluate", { formula: "=HSTACK(1,2)" })).values, [[1, 2]]);
  wbExt.worksheets.add = origAddExt;

  // 3. create_pivot orphan cleanup catch when pivot.delete throws
  const origAddPivot = sExtra.pivotTables.add.bind(sExtra.pivotTables);
  sExtra.pivotTables.add = (n, s, d) => {
    const p = origAddPivot(n, s, d);
    p.delete = () => { throw new Error("delete failed"); };
    return p;
  };
  await assert.rejects(
    () => exec(adExt, "excel.create_pivot", { name: "PBad", source: "A1:B5", dest_sheet: "Sheet1", dest: "F1", rows: ["Bogus"] }),
    /is not a field/,
  );

  // 4. insert_columns entireRow & insert_rows entireColumn
  await assert.rejects(() => exec(adExt, "excel.insert_columns", { address: "2:3" }), /row range/);
  await assert.rejects(() => exec(adExt, "excel.insert_rows", { address: "B:C" }), /column range/);

  // 5. find_errors max:0 fallback & Constants error (formula: null)
  const sFE = makeSheet("FE", {
    usedRange: makeRange({
      address: "FE!A1:B2",
      extra: {
        getSpecialCellsOrNullObject: (cellType) => (
          cellType === "Constants"
            ? { isNullObject: false, areas: { items: [{ address: "FE!A1", rowIndex: 0, columnIndex: 0, values: [["#N/A"]], formulas: [["#N/A"]] }] }, load() {} }
            : { isNullObject: true, load() {} }
        ),
      },
    }),
  });
  const feRes = await exec(createExcelAdapter({ Excel: makeExcel({ sheets: [sFE] }).Excel }), "excel.find_errors", { sheet: "FE", max: 0 });
  assert.equal(feRes.errors[0].formula, null);

  // 6. goal_seek already at goal (f0 within tolerance) & unsolvable with null raw input
  const sGsExact = makeSheet("GS", {
    getRange: (addr) =>
      addr === "B1"
        ? makeRange({ address: "GS!B1", rowCount: 1, columnCount: 1, values: [[10]], formulas: [["=A1*2"]] })
        : makeRange({ address: "GS!A1", rowCount: 1, columnCount: 1, values: [[5]], formulas: [[5]] }),
  });
  const gsExact = await exec(createExcelAdapter({ Excel: makeExcel({ sheets: [sGsExact] }).Excel }), "excel.goal_seek", { set_cell: "B1", by_changing: "A1", to_value: 10 });
  assert.equal(gsExact.solution, 5);
  const sGsNull = makeSheet("GS2", {
    getRange: (addr) =>
      addr === "B1"
        ? makeRange({ address: "GS2!B1", rowCount: 1, columnCount: 1, values: [[5]], formulas: [["=5"]] })
        : makeRange({ address: "GS2!A1", rowCount: 1, columnCount: 1, values: [[null]], formulas: [[null]] }),
  });
  await assert.rejects(
    () => exec(createExcelAdapter({ Excel: makeExcel({ sheets: [sGsNull] }).Excel }), "excel.goal_seek", { set_cell: "B1", by_changing: "A1", to_value: 99 }),
    /could not bracket/,
  );

  // 7. read_table max_rows:0 & showHeaders:false
  const noHdrTbl = makeTable("NoHdr", "Sheet1", { showHeaders: false });
  sExtra.tables.items.push(noHdrTbl);
  const rtNoHdr = await exec(adExt, "excel.read_table", { table: "NoHdr", max_rows: 0 });
  assert.equal("headers" in rtNoHdr, false);

  // 8. read_workbook_stats used.isNullObject true & formula catch
  let usedCall = 0;
  const sStatsNull = makeSheet("SN", {
    getUsedRangeOrNullObject: () => {
      usedCall += 1;
      return usedCall === 1 ? makeRange({ address: "SN!A1:A2" }) : { isNullObject: true, load() {} };
    },
  });
  assert.equal((await exec(createExcelAdapter({ Excel: makeExcel({ sheets: [sStatsNull] }).Excel }), "excel.read_workbook_stats")).formulas, 0);
  const sStatsErr = makeSheet("SE", {
    getUsedRangeOrNullObject: () => {
      usedCall += 1;
      if (usedCall === 3) return makeRange({ address: "SE!A1:A2" });
      throw new Error("formula read failed");
    },
  });
  assert.equal((await exec(createExcelAdapter({ Excel: makeExcel({ sheets: [sStatsErr] }).Excel }), "excel.read_workbook_stats")).formulas, 0);

  // 9. sort_range: non-table range sort & partially overlapping table BOUNDS error
  const sSort = makeSheet("SortS", {
    tables: [makeTable("T", "SortS", { rangeAddress: "SortS!B2:C5" })],
    getRange: (addr) => makeRange({ address: `SortS!${addr}`, rowCount: 4, columnCount: 3 }),
  });
  const adSort = createExcelAdapter({ Excel: makeExcel({ sheets: [sSort] }).Excel });
  await assert.rejects(() => exec(adSort, "excel.sort_range", { address: "A2:C5", keys: [{ column: 1 }] }), (e) => e.code === CODES.BOUNDS);
  const sPlainSort = makeSheet("PlainSort", { getRange: () => makeRange({ address: "PlainSort!A1:C5", rowCount: 5, columnCount: 3 }) });
  assert.equal((await exec(createExcelAdapter({ Excel: makeExcel({ sheets: [sPlainSort] }).Excel }), "excel.sort_range", { address: "A1:C5", keys: [{ column: 1 }] })).sorted_by, 1);

  // 10. delete_named_range & delete_chart without getItemOrNullObject (legacy path)
  const sLeg = makeSheet("Leg", { charts: [{ name: "C1", delete() {}, load() {} }] });
  sLeg.charts.getItemOrNullObject = undefined;
  const { Excel: exLeg, workbook: wbLeg } = makeExcel({ sheets: [sLeg], names: [{ name: "OldN", delete() {}, load() {} }] });
  wbLeg.names.getItemOrNullObject = undefined;
  const adLeg = createExcelAdapter({ Excel: exLeg });
  assert.deepEqual(await exec(adLeg, "excel.delete_named_range", { name: "OldN" }), { deleted: "OldN" });
  assert.deepEqual(await exec(adLeg, "excel.delete_chart", { chart: "C1" }), { deleted: "C1" });

  // 11. set_borders missing preset, summarize_column has_header:false + non-array text/numberFormat
  await assert.rejects(() => exec(adLeg, "excel.set_borders", { address: "A1" }), /unknown border preset/);
  const sSum = makeSheet("Sum", {
    getRange: () => makeRange({ address: "Sum!A1:A2", rowCount: 2, columnCount: 1, values: [[10], [20]], text: null, numberFormat: null }),
  });
  assert.equal((await exec(createExcelAdapter({ Excel: makeExcel({ sheets: [sSum] }).Excel }), "excel.summarize_column", { address: "A1:A2", has_header: false })).rows_profiled, 2);
  const sSumArr = makeSheet("Sum2", {
    getRange: () => makeRange({ address: "Sum2!A1:A2", rowCount: 2, columnCount: 1, values: [[45300], [45301]], text: [["2024-01-09"], ["2024-01-10"]], numberFormat: [["yyyy-mm-dd"], ["yyyy-mm-dd"]] }),
  });
  assert.equal((await exec(createExcelAdapter({ Excel: makeExcel({ sheets: [sSumArr] }).Excel }), "excel.summarize_column", { address: "A1:A2", has_header: false })).columns[0].date.count, 2);

  // 12. insert_table_column relative A1 formula when first.autoFill is missing
  const noAfTbl = makeTable("NoAf", "Sheet1");
  const origColAdd = noAfTbl.columns.add.bind(noAfTbl.columns);
  noAfTbl.columns.add = (idx, v, n) => {
    const col = origColAdd(idx, v, n);
    const body = col.getDataBodyRange();
    body.getCell = () => ({ load() {} }); // no autoFill
    col.getDataBodyRange = () => body;
    return col;
  };
  sExtra.tables.items.push(noAfTbl);
  await exec(adExt, "excel.insert_table_column", { table: "NoAf", name: "Tot", formula: "=A2+B2" });

  // 13. dependency_map undefined formulas + unmapped external sheet ref
  const sDep1 = makeSheet("D1", { usedRange: makeRange({ address: "D1!A1:A1", rowCount: 1, columnCount: 1, formulas: [["=ExternalSheet!A1"]] }) });
  const sDep2 = makeSheet("D2", { usedRange: { address: "D2!A1:A1", isNullObject: false, rowCount: 1, columnCount: 1, getCell: () => ({ getResizedRange: () => ({ load() {} }) }), load() {} } });
  const dep2 = await exec(createExcelAdapter({ Excel: makeExcel({ sheets: [sDep1, sDep2] }).Excel }), "excel.dependency_map");
  assert.equal(dep2.edges[0].to, "ExternalSheet");

  // 14. compare_ranges pre-load resize when rA > rB and rB > rA
  const sCmpA = makeSheet("CA", { getRange: () => makeRange({ address: "CA!A1:B3", rowCount: 3, columnCount: 2, values: [[1, 2], [3, 4], [5, 6]] }) });
  const sCmpB = makeSheet("CB", { getRange: () => makeRange({ address: "CB!A1:C2", rowCount: 2, columnCount: 3, values: [[1, 2, 9], [3, 4, 9]] }) });
  const cmpResize = await exec(createExcelAdapter({ Excel: makeExcel({ sheets: [sCmpA, sCmpB] }).Excel }), "excel.compare_ranges", { sheet_a: "CA", address_a: "A1:B3", sheet_b: "CB", address_b: "A1:C2" });
  assert.equal(cmpResize.cells_compared, 4);

  // 15. clean_range hasSpill with missing getSpillParentOrNullObject, isParentItself, trim:false, lower/title/upper case; convert_to_values fallback with number
  const sCln = makeSheet("Cln", {
    getRange: (addr) => {
      if (addr === "A1:A1") {
        return makeRange({ address: "Cln!A1:A1", rowCount: 1, columnCount: 1, values: [["  HELLO  "]], formulas: [["  HELLO  "]], hasSpill: true, extra: { getCell: () => ({}) } });
      }
      if (addr === "B1:B1") {
        return makeRange({
          address: "Cln!B1:B1",
          rowCount: 1,
          columnCount: 1,
          values: [["hello world"]],
          formulas: [["hello world"]],
          hasSpill: true,
          extra: { getCell: () => ({ getSpillParentOrNullObject: () => ({ isNullObject: false, rowIndex: 0, columnIndex: 0, address: "Cln!B1", load() {} }) }) },
        });
      }
      const r = makeRange({ address: "Cln!C1:D1", rowCount: 1, columnCount: 2, values: [[42, "ok"]], formulas: [[42, "ok"]] });
      delete r.copyFrom;
      return r;
    },
  });
  const adCln = createExcelAdapter({ Excel: makeExcel({ sheets: [sCln] }).Excel });
  await exec(adCln, "excel.clean_range", { address: "A1:A1", trim: false, text_case: "lower" });
  await exec(adCln, "excel.clean_range", { address: "B1:B1", text_case: "title" });
  await exec(adCln, "excel.clean_range", { address: "B1:B1", text_case: "upper" });
  await exec(adCln, "excel.convert_to_values", { address: "C1:D1" });

  // 16. configure_chart chart_type + y_axis_title only; trace dependents throw without message; dependency_map self-sheet ref
  const cY = { name: "CY", chartType: "Line", isNullObject: false, title: {}, legend: {}, axes: { categoryAxis: { title: {} }, valueAxis: { title: {} } }, dataLabels: {}, load() {} };
  const sExtra2 = makeSheet("SelfS", {
    charts: [cY],
    usedRange: makeRange({ address: "SelfS!A1:A1", rowCount: 1, columnCount: 1, formulas: [["=SelfS!B1"]] }),
    getRange: () => makeRange({
      address: "SelfS!A1",
      rowCount: 1,
      columnCount: 1,
      values: [[1]],
      formulas: [[1]],
      extra: { getDirectDependents: () => { throw {}; } },
    }),
  });
  const adExtra2 = createExcelAdapter({ Excel: makeExcel({ sheets: [sExtra2] }).Excel });
  await exec(adExtra2, "excel.configure_chart", { chart: "CY", chart_type: "bar", y_axis_title: "Amt" });
  await assert.rejects(() => exec(adExtra2, "excel.trace", { cell: "A1", direction: "dependents" }), (e) => e.code === CODES.UNSUPPORTED);
  const depSelf = await exec(adExtra2, "excel.dependency_map");
  assert.deepEqual(depSelf.edges, []);
});
