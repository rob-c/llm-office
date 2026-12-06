// Comprehensive behavioural & edge-case coverage for src/hosts/excel/index.js and extra.js.
//
// Drives the Excel adapter through its public surface (execute, captureInverse, completeInverse,
// probeAdditive, navigate, selection, mentionables, facts, capabilities, snapshot, preview,
// withLock) against stateful Excel doubles that model real Office.js shapes and failure modes.

import assert from "node:assert/strict";
import test from "node:test";
import "../src/core/catalogue.js";
import { CODES, HostError } from "../src/core/errors.js";
import { createExcelAdapter, localSeparatorIn } from "../src/hosts/excel/index.js";

const run = (excel, verb, args = {}) => excel.execute({ verb, args });

/** Build a configurable Excel global for testing specific host behaviours. */
function makeExcel(overrides = {}) {
  const sheets = overrides.sheets ?? [];
  if (!sheets.length) {
    sheets.push(makeSheet("Sheet1"));
  }
  const workbook = {
    worksheets: {
      get items() {
        return sheets;
      },
      load() {},
      getItem(name) {
        if (overrides.lazyGetItem) {
          const hit = sheets.find((s) => s.name === name);
          if (hit) return hit;
          const missing = { name, __missing: true, load() {}, getRange: () => makeRange() };
          workbook.__pendingError = Object.assign(new Error(`ItemNotFound: ${name}`), { code: "ItemNotFound" });
          return missing;
        }
        const hit = sheets.find((s) => s.name === name);
        if (!hit) throw new Error(`ItemNotFound: ${name}`);
        return hit;
      },
      getActiveWorksheet: () => sheets[0],
      add(name) {
        const ws = makeSheet(name ?? `Sheet${sheets.length + 1}`);
        sheets.push(ws);
        return ws;
      },
    },
    tables: {
      get items() {
        return sheets.flatMap((s) => s.tables?.items ?? []);
      },
      load() {},
      getItemOrNullObject(name) {
        return workbook.tables.items.find((t) => t.name === name) ?? { isNullObject: true, load() {}, rows: { load() {}, count: 0 } };
      },
    },
    pivotTables: {
      get items() {
        return sheets.flatMap((s) => s.pivotTables?.items ?? []);
      },
      load() {},
      getItemOrNullObject(name) {
        return workbook.pivotTables.items.find((p) => p.name === name) ?? { isNullObject: true, load() {} };
      },
      refreshAll() {
        workbook.__refreshedAll = true;
      },
    },
    names: {
      items: [],
      load() {},
      add(name, range) {
        const item = { name, formula: `=${range.address}`, visible: true, load() {}, delete() {} };
        workbook.names.items.push(item);
        return item;
      },
      getItem(name) {
        return workbook.names.items.find((n) => n.name === name) ?? { name, delete() {} };
      },
      getItemOrNullObject(name) {
        return workbook.names.items.find((n) => n.name === name) ?? { isNullObject: true, load() {} };
      },
    },
    comments: {
      items: [],
      load() {},
      add: (_range, text) => ({ id: "c1", content: text, load() {}, delete() {}, replies: { add() {} } }),
      getItemByCell: () => ({ id: "c1", content: "hi", load() {}, delete() {}, replies: { add() {} } }),
    },
    application: {
      calculationMode: "Automatic",
      load() {},
      calculate() {},
      cultureInfo: {
        name: "en-US",
        load() {},
        numberFormat: { numberDecimalSeparator: ".", numberGroupSeparator: ",", load() {} },
      },
    },
    getSelectedRange: () => sheets[0].getRange("A1:B2"),
    ...overrides.workbook,
  };

  const Excel = {
    run: async (fn) => {
      if (overrides.onRun) return overrides.onRun(fn, workbook);
      return fn({
        workbook,
        sync: async () => {
          if (workbook.__pendingError) {
            const e = workbook.__pendingError;
            workbook.__pendingError = null;
            throw e;
          }
          if (overrides.onSync) await overrides.onSync(workbook);
        },
      });
    },
  };
  return { Excel, workbook, sheets };
}

function makeRange(opts = {}) {
  const values = opts.values ?? [["Region", "Sales"], ["North", 100]];
  const formulas = opts.formulas ?? values;
  const text = opts.text ?? values;
  const rows = opts.rowCount ?? values.length;
  const cols = opts.columnCount ?? (values[0]?.length ?? 1);
  const range = {
    address: opts.address ?? "Sheet1!A1:B2",
    rowIndex: opts.rowIndex ?? 0,
    columnIndex: opts.columnIndex ?? 0,
    rowCount: rows,
    columnCount: cols,
    isNullObject: opts.isNullObject ?? false,
    hasSpill: opts.hasSpill ?? false,
    values,
    formulas,
    text,
    numberFormat: opts.numberFormat ?? "General",
    left: 10,
    top: 20,
    format: {
      font: { size: 11, bold: false, italic: false, color: "#000000", name: "Calibri", load() {} },
      fill: { color: "#FFFFFF", load() {} },
      borders: { getItem: () => ({ load() {} }), load() {} },
      columnWidth: opts.columnWidth ?? 64,
      rowHeight: 15,
      horizontalAlignment: null,
      verticalAlignment: null,
      wrapText: false,
      autofitColumns() {},
      autofitRows() {},
      load() {},
    },
    conditionalFormats: {
      items: [],
      load() {},
      add(type) {
        const part = () => ({ format: { fill: {}, font: {} }, rule: {} });
        const cf = { type, priority: 1, cellValue: part(), textComparison: part(), topBottom: part(), preset: part(), colorScale: {} };
        range.conditionalFormats.items.push(cf);
        return cf;
      },
      clearAll() {
        range.conditionalFormats.items.length = 0;
      },
    },
    dataValidation: { rule: null, errorAlert: null, clear() { this.rule = null; } },
    sort: { apply() {} },
    load() {},
    clear() {},
    select() { range.__selected = true; },
    merge() {},
    unmerge() {},
    insert() {},
    delete() {},
    autoFill() {},
    copyFrom() {},
    group() {},
    ungroup() {},
    replaceAll: (_q, _r) => ({ value: 0 }),
    removeDuplicates: () => ({ load() {}, removed: 0, uniqueRemaining: rows }),
    getCell: (r, c) => makeRange({
      address: `${range.address.split("!")[0]}!${String.fromCharCode(65 + (range.columnIndex + c))}${range.rowIndex + r + 1}`,
      rowIndex: range.rowIndex + r,
      columnIndex: range.columnIndex + c,
      rowCount: 1,
      columnCount: 1,
      values: [[values[r]?.[c] ?? null]],
      formulas: [[formulas[r]?.[c] ?? null]],
      text: [[text[r]?.[c] ?? ""]],
    }),
    getResizedRange: (dr, dc) => makeRange({
      ...opts,
      rowCount: dr + 1,
      columnCount: dc + 1,
      values,
      formulas,
      text,
    }),
    getColumn: () => range,
    getEntireRow: () => range,
    getEntireColumn: () => range,
    getIntersectionOrNullObject: () => range,
    ...opts.extra,
  };
  return range;
}

function makeSheet(name = "Sheet1", opts = {}) {
  const sheet = {
    name,
    position: opts.position ?? 0,
    visibility: opts.visibility ?? "Visible",
    tabColor: opts.tabColor ?? "",
    load() {},
    activate() { sheet.__activated = true; },
    delete() { sheet.__deleted = true; },
    copy() { return makeSheet(`${name} (2)`); },
    getRange: (address) => makeRange({ address: `${name}!${address ?? "A1:B2"}` }),
    getRangeByIndexes: (_r, _c, rows, cols) => makeRange({
      address: `${name}!A1:${String.fromCharCode(64 + Math.min(cols, 26))}${rows}`,
      rowCount: rows,
      columnCount: cols,
    }),
    getUsedRangeOrNullObject: () => opts.empty ? { isNullObject: true, load() {} } : makeRange({ address: `${name}!A1:B2` }),
    tables: {
      items: [],
      load() {},
      add: (_r, hasHeaders) => {
        const t = makeTable("Table1", name, { showHeaders: hasHeaders });
        sheet.tables.items.push(t);
        return t;
      },
      getItem(tName) { return sheet.tables.items.find((t) => t.name === tName); },
      getItemOrNullObject(tName) {
        return sheet.tables.items.find((t) => t.name === tName) ?? { isNullObject: true, load() {}, rows: { load() {}, count: 0 } };
      },
    },
    pivotTables: {
      items: [],
      load() {},
      add(pName) {
        const p = makePivot(pName, name);
        sheet.pivotTables.items.push(p);
        return p;
      },
      getItemOrNullObject(pName) {
        return sheet.pivotTables.items.find((p) => p.name === pName) ?? { isNullObject: true, load() {} };
      },
    },
    charts: {
      items: [],
      load() {},
      getItem(cName) { return sheet.charts.items.find((c) => c.name === cName); },
      add: (type) => {
        const c = makeChart("Chart1", type);
        sheet.charts.items.push(c);
        return c;
      },
    },
    slicers: {
      items: [],
      load() {},
      add(source, field) {
        const s = { name: `${source}_${field}`, left: 0, top: 0, load() {}, delete() {} };
        sheet.slicers.items.push(s);
        return s;
      },
      getItemOrNullObject(sName) {
        return sheet.slicers.items.find((s) => s.name === sName) ?? { isNullObject: true, load() {} };
      },
    },
    shapes: {
      items: [],
      load() {},
      addImage() {
        const sh = { name: "Picture 1", left: 0, top: 0, width: 100, height: 100, altTextDescription: "", load() {}, delete() {} };
        sheet.shapes.items.push(sh);
        return sh;
      },
      getItemOrNullObject(shName) {
        return sheet.shapes.items.find((s) => s.name === shName) ?? { isNullObject: true, load() {} };
      },
    },
    comments: { items: [], load() {} },
    autoFilter: {
      enabled: false,
      isDataFiltered: false,
      filterCriteria: [],
      load() {},
      apply() { this.enabled = true; this.isDataFiltered = true; },
      remove() { this.enabled = false; this.isDataFiltered = false; },
      getRange: () => makeRange({ address: `${name}!A1:B2` }),
    },
    pageLayout: { load() {}, setPrintTitleRows() {} },
    freezePanes: { freezeAt() {}, unfreeze() {} },
    protection: { protect() {}, unprotect() {} },
    ...opts.extra,
  };
  return sheet;
}

function makeTable(name = "Sales", sheetName = "Sheet1", opts = {}) {
  const dataRows = opts.rows ?? [["North", 100]];
  const colNames = opts.columns ?? ["Region", "Sales"];
  const makeCol = (colName) => ({
    name: colName,
    filter: { criteria: null },
    load() {},
    getDataBodyRange: () => makeRange({ rowCount: opts.bodyRowCount ?? dataRows.length, columnCount: 1, values: dataRows.map(() => [null]) }),
    getTotalRowRange: () => makeRange({ rowCount: 1, columnCount: 1, values: [[null]] }),
  });
  const cols = colNames.map(makeCol);
  const table = {
    name,
    isNullObject: false,
    showHeaders: opts.showHeaders ?? true,
    showTotals: false,
    style: "TableStyleMedium2",
    worksheet: opts.noWorksheet ? null : { name: sheetName, load() {} },
    load() {},
    delete() {},
    getDataBodyRange: () => makeRange({ address: `${sheetName}!A2:B${dataRows.length + 1}`, values: dataRows, rowCount: dataRows.length, columnCount: colNames.length }),
    getHeaderRowRange: () => makeRange({ address: `${sheetName}!A1:B1`, values: [colNames], rowCount: 1, columnCount: colNames.length }),
    columns: {
      items: cols,
      load() {},
      add(_idx, _vals, colName) {
        const c = makeCol(colName);
        cols.push(c);
        return c;
      },
      getItem: (colName) => cols.find((c) => c.name === colName),
      getItemOrNullObject: (colName) => cols.find((c) => c.name === colName) ?? { isNullObject: true, load() {} },
    },
    rows: {
      get count() { return dataRows.length; },
      load() {},
      add(at, rowsToAdd) {
        if (at === null) dataRows.push(...rowsToAdd);
        else dataRows.splice(at, 0, ...rowsToAdd);
      },
      getItemAt(idx) {
        return {
          values: opts.missingRowValues ? undefined : [dataRows[idx]],
          load() {},
          delete() { dataRows.splice(idx, 1); },
        };
      },
    },
    ...opts.extra,
  };
  return table;
}

function makePivot(name = "Pivot1", sheetName = "Sheet1", opts = {}) {
  const fieldNames = opts.fields ?? ["Region", "Quarter", "Sales", "Units"];
  const hierarchyObj = (fName) => ({
    name: fName,
    load() {},
    fields: {
      getItem: () => ({
        sortByValues(order, dataH) { pivot.__sorted = { field: fName, order, by: dataH.name }; },
        sortByLabels(order) { pivot.__sorted = { field: fName, order, by: "labels" }; },
        applyFilter(spec) { pivot.__filtered = { field: fName, spec }; },
        clearAllFilters() { pivot.__filtered = { field: fName, cleared: true }; },
      }),
    },
  });
  const makeAxis = (initial = []) => {
    const items = initial.map((n) => ({ name: n }));
    return {
      items,
      load() {},
      add(h) { items.push({ name: h.name }); },
      remove(item) {
        const idx = items.indexOf(item);
        if (idx >= 0) items.splice(idx, 1);
      },
    };
  };
  const dataItems = (opts.values ?? []).map((v) => ({ ...v }));
  const pivot = {
    name,
    isNullObject: false,
    worksheet: { name: sheetName, load() {} },
    layout: { getRange: () => ({ address: `${sheetName}!E1:G6`, load() {} }) },
    hierarchies: {
      items: fieldNames.map((n) => ({ name: n })),
      load() {},
      getItem: (n) => hierarchyObj(n),
    },
    rowHierarchies: makeAxis(opts.rows ?? ["Region"]),
    columnHierarchies: makeAxis(opts.columns ?? []),
    filterHierarchies: makeAxis(opts.filters ?? []),
    dataHierarchies: {
      items: dataItems,
      load() {},
      add(h) {
        const item = { name: `Sum of ${h.name}`, field: { name: h.name }, summarizeBy: "Sum" };
        dataItems.push(item);
        return item;
      },
      remove(item) {
        const idx = dataItems.indexOf(item);
        if (idx >= 0) dataItems.splice(idx, 1);
      },
      getItem(dName) {
        return dataItems.find((d) => d.name === dName);
      },
    },
    load() {},
    refresh() { pivot.__refreshed = true; },
    delete() { pivot.__deleted = true; },
  };
  return pivot;
}

function makeChart(name = "Chart1", chartType = "ColumnClustered", opts = {}) {
  const trendlineItems = opts.trendlines ?? [{ delete() {} }];
  const seriesItems = opts.series ?? [
    {
      name: "Revenue",
      format: { fill: { setSolidColor(c) { this.color = c; } }, line: { color: null } },
      hasDataLabels: false,
      dataLabels: { showPercentage: false, showCategoryName: false, numberFormat: "" },
      axisGroup: "Primary",
      trendlines: {
        items: trendlineItems,
        load() {},
        add(type) { trendlineItems.push({ type, delete() {} }); },
      },
      load() {},
    },
  ];
  return {
    name,
    chartType,
    title: { text: "", load() {} },
    legend: { visible: true, load() {} },
    axes: {
      categoryAxis: { title: { visible: false, text: "" } },
      valueAxis: { title: { visible: false, text: "" } },
    },
    dataLabels: { showValue: false },
    series: { items: seriesItems, load() {} },
    load() {},
    delete() {},
  };
}

// ═══════════════════════════════════════════════════════════════ index.js

test("createExcelAdapter refuses when no Excel global is present", () => {
  assert.throws(() => createExcelAdapter({ Excel: null }), /Office\.js is not loaded/);
});

test("localSeparatorIn distinguishes argument semicolons from quotes and array constants", () => {
  assert.equal(localSeparatorIn(123), false);
  assert.equal(localSeparatorIn("A1;B1"), false);
  assert.equal(localSeparatorIn('=IF(A1="a;b", "c""d;e", 1)'), false);
  assert.equal(localSeparatorIn("='Sheet;1'!A1 + SUM({1;2;3})"), false);
  assert.equal(localSeparatorIn("=SUM(A1;B1)"), true);
  assert.equal(localSeparatorIn("=SUM({1;2};B1)"), true);
  assert.equal(localSeparatorIn("=}A1;B1"), true);
});

test("run recovers sheet names on async ItemNotFound and tolerates a failed sheet-list retry", async () => {
  const { Excel } = makeExcel({ lazyGetItem: true, sheets: [makeSheet("Data"), makeSheet("Summary")] });
  const excel = createExcelAdapter({ Excel });
  await assert.rejects(
    () => run(excel, "excel.read_range", { sheet: "Missing", address: "A1" }),
    (err) => err.code === CODES.INVALID && /there is no sheet “Missing”; this workbook has: Data, Summary/.test(err.message),
  );

  let calls = 0;
  const { Excel: failingFallback } = makeExcel({
    lazyGetItem: true,
    onRun: async (fn, wb) => {
      calls += 1;
      if (calls === 2) throw new Error("offline");
      return fn({
        workbook: wb,
        sync: async () => {
          if (wb.__pendingError) {
            const e = wb.__pendingError;
            wb.__pendingError = null;
            throw e;
          }
        },
      });
    },
  });
  const excel2 = createExcelAdapter({ Excel: failingFallback });
  await assert.rejects(
    () => run(excel2, "excel.read_range", { sheet: "Missing", address: "A1" }),
    (err) => err.code === CODES.INVALID && err.message === "there is no sheet “Missing”",
  );

  // Fallback sheet list where worksheets.items is undefined
  let calls3 = 0;
  const { Excel: noItemsFallback } = makeExcel({
    lazyGetItem: true,
    onRun: async (fn, wb) => {
      calls3 += 1;
      if (calls3 === 2) {
        return fn({
          workbook: { worksheets: { items: undefined, load() {} } },
          sync: async () => {},
        });
      }
      return fn({
        workbook: wb,
        sync: async () => {
          if (wb.__pendingError) {
            const e = wb.__pendingError;
            wb.__pendingError = null;
            throw e;
          }
        },
      });
    },
  });
  await assert.rejects(
    () => run(createExcelAdapter({ Excel: noItemsFallback }), "excel.read_range", { sheet: "Missing", address: "A1" }),
    (err) => err.code === CODES.INVALID && err.message === "there is no sheet “Missing”",
  );
});

test("settle reports manual calculation, clears automatic mode, times out cleanly, and softens non-timeout errors", async () => {
  const { Excel, workbook } = makeExcel();
  workbook.application.calculationMode = "Manual";
  const excel = createExcelAdapter({ Excel });
  await run(excel, "excel.write_range", { address: "A1", values: [[1]] });
  const afterManual = await run(excel, "excel.list_sheets");
  assert.match(afterManual.calculation, /calculates manually/);

  workbook.application.calculationMode = "Automatic";
  await run(excel, "excel.write_range", { address: "A1", values: [[2]] });
  const afterAuto = await run(excel, "excel.list_sheets");
  assert.equal(afterAuto.calculation, undefined);

  // Non-timeout HostError inside settle() softens to the out-of-date notice
  workbook.application.calculate = () => { throw new HostError(CODES.INVALID, "busy"); };
  await run(excel, "excel.write_range", { address: "A1", values: [[3]] });
  const afterSoft = await run(excel, "excel.list_sheets");
  assert.match(afterSoft.calculation, /could not recalculate/);

  // Timeout inside settle() rejects with CODES.TIMEOUT
  let stallNext = false;
  const { Excel: slowExcel } = makeExcel({
    onRun: async (fn, wb) => {
      if (stallNext) return new Promise(() => {});
      return fn({ workbook: wb, sync: async () => {} });
    },
  });
  const slow = createExcelAdapter({ Excel: slowExcel, recalcTimeoutMs: 15 });
  await run(slow, "excel.write_range", { address: "A1", values: [[1]] });
  stallNext = true;
  await assert.rejects(
    () => run(slow, "excel.list_sheets"),
    (err) => err instanceof HostError && err.code === CODES.TIMEOUT && err.retryable === true,
  );
});

test("snapshot covers non-English locale, English locale, sheetUrl, manual calc, and selection/names failures", async () => {
  const { Excel, workbook } = makeExcel();
  workbook.application.calculationMode = "Manual";
  workbook.application.cultureInfo = {
    name: "de-DE",
    load() {},
    numberFormat: { numberDecimalSeparator: ",", numberGroupSeparator: ".", load() {} },
  };
  workbook.getSelectedRange = () => { throw new Error("chart selected"); };
  workbook.names.load = () => { throw new Error("names unavailable"); };

  const excel = createExcelAdapter({ Excel, sheetUrl: "https://example.test/files/Budget.xlsx" });
  const snap1 = await excel.snapshot();
  assert.match(snap1.text, /Budget\.xlsx/);
  assert.match(snap1.text, /manual/i);
  // Second call reuses cached locale
  const snap2 = await excel.snapshot({ includeSelection: false });
  assert.ok(snap2.text.length > 0);

  // English locale (decimal ".") suppresses locale notice
  const { Excel: enExcel } = makeExcel();
  const en = createExcelAdapter({ Excel: enExcel });
  const enSnap = await en.snapshot();
  assert.match(enSnap.text, /^# workbook \(Excel\)/);
});

test("guards reject undefined rows, apostrophe-bounded sheet names, and reserved/long/R1C1 defined names", async () => {
  const { Excel } = makeExcel();
  const excel = createExcelAdapter({ Excel });

  await assert.rejects(() => run(excel, "excel.write_range", { address: "A1", values: [undefined] }), /non-empty 2D array/);
  // 1D array of primitives is accepted and normalised by toMatrix
  const flat = await run(excel, "excel.write_range", { address: "A1", values: ["a", "b"] });
  assert.equal(flat.cells, 2);

  await assert.rejects(() => run(excel, "excel.add_sheet", { name: "'Bad" }), /apostrophe/);
  await assert.rejects(() => run(excel, "excel.add_sheet", { name: "Bad'" }), /apostrophe/);

  await assert.rejects(() => run(excel, "excel.set_named_range", { name: "a".repeat(256), address: "A1" }), /limit is 255/);
  for (const reserved of ["TRUE", "FALSE", "C", "R"]) {
    await assert.rejects(() => run(excel, "excel.set_named_range", { name: reserved, address: "A1" }), /reserved by Excel/);
  }
  await assert.rejects(() => run(excel, "excel.set_named_range", { name: "R1C1", address: "A1" }), /R1C1/);
});

test("excel.read_range truncates wide, tall, and 2D oversized ranges with continuation hints", async () => {
  const makeBig = (rowCount, columnCount) => {
    const { Excel, sheets } = makeExcel();
    sheets[0].getRange = (address) => makeRange({ address: `Sheet1!${address}`, rowCount, columnCount });
    sheets[0].getRangeByIndexes = (_r, _c, r, c) => makeRange({
      address: `Sheet1!A1:B2`,
      rowCount: r,
      columnCount: c,
      values: [[1]],
      formulas: [[1]],
    });
    return createExcelAdapter({ Excel });
  };

  const both = await run(makeBig(100, 50), "excel.read_range", { address: "A1:AX100" });
  assert.equal(both.truncated, true);
  assert.match(both.note, /continue at Sheet1!.+ or Sheet1!/);

  const tall = await run(makeBig(2500, 1), "excel.read_range", { address: "A1:A2500" });
  assert.equal(tall.truncated, true);
  assert.match(tall.note, /continue at Sheet1!A2001\./);

  const wide = await run(makeBig(1, 2500), "excel.read_range", { address: "A1:CRK1" });
  assert.equal(wide.truncated, true);
  assert.match(wide.note, /continue at Sheet1!.+1\./);
});

test("excel.get_selection clips whole-row and whole-column selections via intersection or manual fallback", async () => {
  // 1. Empty sheet with whole row selection
  const empty = makeExcel({ sheets: [makeSheet("Sheet1", { empty: true })] });
  empty.workbook.getSelectedRange = () => makeRange({ address: "Sheet1!1:2" });
  assert.equal((await run(createExcelAdapter({ Excel: empty.Excel }), "excel.get_selection")).empty, true);

  // 2. Intersection returns null object
  const miss = makeExcel();
  miss.workbook.getSelectedRange = () => makeRange({
    address: "Sheet1!C:C",
    extra: { getIntersectionOrNullObject: () => ({ isNullObject: true, load() {} }) },
  });
  assert.equal((await run(createExcelAdapter({ Excel: miss.Excel }), "excel.get_selection")).empty, true);

  // 3. Intersection returns non-null range
  const hit = makeExcel();
  hit.workbook.getSelectedRange = () => makeRange({
    address: "Sheet1!A:B",
    extra: { getIntersectionOrNullObject: () => makeRange({ address: "Sheet1!A1:B2" }) },
  });
  assert.equal((await run(createExcelAdapter({ Excel: hit.Excel }), "excel.get_selection")).address, "A1:B2");

  // 4. Fallback without getIntersectionOrNullObject for both entireColumn and entireRow
  const noIntersect = makeExcel();
  noIntersect.workbook.getSelectedRange = () => makeRange({
    address: "Sheet1!B:B",
    extra: { getIntersectionOrNullObject: undefined },
  });
  const colRes = await run(createExcelAdapter({ Excel: noIntersect.Excel }), "excel.get_selection");
  assert.equal(colRes.address, "B1:B2");

  noIntersect.workbook.getSelectedRange = () => makeRange({
    address: "Sheet1!2:2",
    extra: { getIntersectionOrNullObject: undefined },
  });
  const rowRes = await run(createExcelAdapter({ Excel: noIntersect.Excel }), "excel.get_selection");
  assert.equal(rowRes.address, "A2:B2");
});

test("excel.list_tables handles tables with no worksheet property and excel.search finds formulas and empty sheets", async () => {
  const { Excel, sheets } = makeExcel();
  sheets[0].tables.items.push(makeTable("Orphan", "Sheet1", { noWorksheet: true }));
  const excel = createExcelAdapter({ Excel });
  const listed = await run(excel, "excel.list_tables");
  assert.equal(listed.tables[0].sheet, null);

  // Search matches formula text, value text, and includes formula field when present
  sheets[0].getRange = () => makeRange({
    address: "Sheet1!A1:B2",
    values: [["Header", 30], ["Plain", 10]],
    formulas: [["Header", "=SUM(A1:A2)"], ["Plain", 10]],
  });
  const byFormula = await run(excel, "excel.search", { query: "sum" });
  assert.equal(byFormula.hits.length, 1);
  assert.equal(byFormula.hits[0].cell, "B1");
  assert.equal(byFormula.hits[0].formula, "=SUM(A1:A2)");

  const byVal = await run(excel, "excel.search", { query: "plain" });
  assert.equal(byVal.hits.length, 1);
  assert.equal("formula" in byVal.hits[0], false);

  // Empty values from read_range after usedRangeOf returned an address
  sheets[0].getRange = () => ({ isNullObject: true, load() {} });
  const emptyScan = await run(excel, "excel.search", { query: "x" });
  assert.equal(emptyScan.scanned, "0×0");
});

test("write_range handles literals, formula promotion, text notes (1, 2, >20), local separators, spills, and narrow columns", async () => {
  const written = [];
  const { Excel, sheets } = makeExcel();
  const baseRange = (addr) => {
    const r = makeRange({ address: `Sheet1!${addr}` });
    return new Proxy(r, {
      set(target, prop, val) {
        if (prop === "values" || prop === "formulas") written.push({ prop, val });
        target[prop] = val;
        return true;
      },
    });
  };
  sheets[0].getRange = baseRange;
  const excel = createExcelAdapter({ Excel });

  // Mixed formula + non-formula "=" + phone/handle/signed-number literals
  const mix = await run(excel, "excel.write_range", {
    address: "A1",
    values: [
      ["=SUM(A2:A3)", "=see note", "+44 131 650 1000"],
      ["- N/A", "@handle", "+123.45"],
      ["", 42, null],
    ],
  });
  assert.deepEqual(mix.formula_cells, ["A1"]);
  assert.deepEqual(mix.text_cells, ["B1"]);
  assert.match(mix.note, /^1 cell starts with =/);
  const valWrite = written.find((w) => w.prop === "values").val;
  assert.equal(valWrite[0][1], "'=see note");
  assert.equal(valWrite[0][2], "+44 131 650 1000");
  assert.equal(valWrite[1][0], "'- N/A");
  assert.equal(valWrite[1][1], "'@handle");
  assert.equal(valWrite[1][2], "+123.45");

  // 2 text cells with as_text: true (plural note)
  const two = await run(excel, "excel.write_range", {
    address: "A1",
    values: [["=SUM(A1:A2)", "=SUM(B1:B2)"]],
    as_text: true,
  });
  assert.match(two.note, /^2 cells start with =/);

  // 22 text cells (>20 truncation in textNotFormulas)
  const many = await run(excel, "excel.write_range", {
    address: "A1",
    values: Array.from({ length: 22 }, (_, i) => [`=note ${i}`]),
  });
  assert.match(many.note, /and 2 more\./);

  // Local separator refusal
  await assert.rejects(
    () => run(excel, "excel.write_range", { address: "A1", values: [["=SUM(A1;B1)"]] }),
    /has ";" between arguments/,
  );

  // Spill protection: parent outside target with extent, parent outside without extent, parent inside, no parent
  const makeSpillExcel = (parentSpec, extentSpec = { isNullObject: false, address: "Sheet1!A1:A5" }) => {
    const m = makeExcel();
    m.sheets[0].getRange = (addr) => makeRange({
      address: `Sheet1!${addr}`,
      hasSpill: true,
      rowIndex: 2,
      columnIndex: 0,
      rowCount: 1,
      columnCount: 1,
      extra: {
        getCell: () => ({
          address: "Sheet1!A3",
          load() {},
          getSpillParentOrNullObject: () => ({
            ...parentSpec,
            load() {},
            getSpillingToRangeOrNullObject: () => ({ ...extentSpec, load() {} }),
          }),
        }),
      },
    });
    return createExcelAdapter({ Excel: m.Excel });
  };

  await assert.rejects(
    () => run(makeSpillExcel({ isNullObject: false, address: "Sheet1!A1", rowIndex: 0, columnIndex: 0 }), "excel.write_range", { address: "A3", values: [[1]] }),
    /filled by the array formula in A1, which fills A1:A5/,
  );
  await assert.rejects(
    () => run(
      makeSpillExcel({ isNullObject: false, address: "Sheet1!A1", rowIndex: 0, columnIndex: 0 }, { isNullObject: true }),
      "excel.write_range",
      { address: "A3", values: [[1]] },
    ),
    /write outside its results/,
  );
  // Parent inside target range -> allowed
  const insideOk = await run(makeSpillExcel({ isNullObject: false, address: "Sheet1!A3", rowIndex: 2, columnIndex: 0 }), "excel.write_range", { address: "A3", values: [[1]] });
  assert.equal(insideOk.cells, 1);
  // All cells have isNullObject: true -> allowed
  const noneOk = await run(makeSpillExcel({ isNullObject: true }), "excel.write_range", { address: "A3", values: [[1]] });
  assert.equal(noneOk.cells, 1);
});

test("narrowColumns flags single and multiple narrow columns, handles width-read failure, and surfaces via append_rows and set_number_format", async () => {
  // Single narrow column via ####
  const one = makeExcel();
  one.sheets[0].getRange = (addr) => makeRange({
    address: `Sheet1!${addr}`,
    text: [["####"], ["####"]],
    values: [[999999], [888888]],
    columnCount: 1,
  });
  const resOne = await run(createExcelAdapter({ Excel: one.Excel }), "excel.write_range", { address: "A1:A2", values: [[999999], [888888]] });
  assert.deepEqual(resOne.too_narrow.columns, ["A"]);
  assert.match(resOne.too_narrow.hint, /^Column A is too narrow/);

  // Multiple narrow columns (out of order: C via width < needed, A via ####; plus empty/null/duplicate cells)
  const multi = makeExcel();
  multi.sheets[0].getRange = (addr) => makeRange({
    address: `Sheet1!${addr}`,
    text: [null, [null, "", "123456789012"], ["####", "ok", "123456789012"]],
    values: [null, [null, "", 123456789012], [999, "ok", 123456789012]],
    columnCount: 3,
    columnWidth: 10,
  });
  const resMulti = await run(createExcelAdapter({ Excel: multi.Excel }), "excel.write_range", {
    address: "A1:C3",
    values: [[1, 2, 3], [4, 5, 6], [7, 8, 9]],
  });
  assert.deepEqual(resMulti.too_narrow.columns, ["A", "C"]);
  assert.match(resMulti.too_narrow.hint, /^Columns A, C are too narrow/);

  // Also test append_rows (table) and set_number_format surfacing too_narrow
  multi.sheets[0].tables.items.push(makeTable("Sales"));
  const appended = await run(createExcelAdapter({ Excel: multi.Excel }), "excel.append_rows", { table: "Sales", values: [["South", 50]] });
  assert.ok(appended.too_narrow);
  const formatted = await run(createExcelAdapter({ Excel: multi.Excel }), "excel.set_number_format", { address: "A1:C3", format: "#,##0" });
  assert.ok(formatted.too_narrow);

  // columnWidth sync throws -> falls back to displayed-text check only
  let syncCalls = 0;
  const colFail = makeExcel({
    onSync: async () => {
      syncCalls += 1;
      if (syncCalls === 5) throw new Error("no columnWidth");
    },
  });
  colFail.sheets[0].getRange = (addr) => makeRange({
    address: `Sheet1!${addr}`,
    columnCount: 1,
    extra: { text: undefined, values: undefined },
  });
  const colFailRes = await run(createExcelAdapter({ Excel: colFail.Excel }), "excel.write_range", { address: "A1", values: [[1]] });
  assert.equal(colFailRes.too_narrow, undefined);
});

test("format_range validates non-string number_format and horizontal_alignment, and read_cell reads array and scalar numberFormat", async () => {
  const { Excel, sheets } = makeExcel();
  const excel = createExcelAdapter({ Excel });
  await assert.rejects(() => run(excel, "excel.format_range", { address: "A1", number_format: 123 }), /must be a format string/);
  await assert.rejects(() => run(excel, "excel.format_range", { address: "A1", horizontal_alignment: 123 }), /must be Left, Center, or Right/);

  sheets[0].getRange = () => makeRange({ address: "Sheet1!A1", numberFormat: [["0.00%"]], values: [[0.5]], formulas: [["=1/2"]], text: [["50.00%"]] });
  assert.equal((await run(excel, "excel.read_cell", { cell: "A1" })).number_format, "0.00%");

  sheets[0].getRange = () => makeRange({ address: "Sheet1!A1", numberFormat: "General", values: [[5]], formulas: [[5]], text: [["5"]] });
  assert.equal((await run(excel, "excel.read_cell", { cell: "A1" })).number_format, "General");
});

test("adapter surface: completeInverse, probeAdditive, navigate, selection, mentionables, facts, preview, withLock", async () => {
  const { Excel, workbook, sheets } = makeExcel({
    sheets: [makeSheet("Sheet1"), makeSheet("Blank", { empty: true })],
  });
  const excel = createExcelAdapter({ Excel });

  // completeInverse
  assert.equal(excel.completeInverse({ verb: "excel.write_range", result: {} }), undefined);
  assert.deepEqual(
    excel.completeInverse({ verb: "excel.create_chart", args: { sheet: "ArgSheet" }, result: { chart: "Chart 1", sheet: "Sheet1" } }),
    { verb: "excel.delete_chart", args: { sheet: "Sheet1", chart: "Chart 1" } },
  );
  assert.deepEqual(
    excel.completeInverse({ verb: "excel.create_chart", args: { sheet: "ArgSheet" }, result: { chart: "Chart 1" } }),
    { verb: "excel.delete_chart", args: { sheet: "ArgSheet", chart: "Chart 1" } },
  );
  assert.equal(excel.completeInverse({ verb: "excel.create_chart", args: {}, result: {} }), null);

  // probeAdditive
  assert.deepEqual(await excel.probeAdditive("excel.add_sheet", { name: "Sheet1" }), { empty: false });
  assert.deepEqual(await excel.probeAdditive("excel.add_sheet", { name: "NewSheet" }), { empty: true });
  assert.deepEqual(await excel.probeAdditive("excel.duplicate_sheet", { new_name: "Blank" }), { empty: false });
  assert.deepEqual(await excel.probeAdditive("excel.create_table", { sheet: "Sheet1" }), { empty: true });
  assert.deepEqual(await excel.probeAdditive("excel.write_range", {}), { empty: true });

  // navigate
  await excel.navigate("not-an-anchor");
  await excel.navigate("word:p1");
  await excel.navigate("excel:Sheet1");
  assert.equal(sheets[0].__activated, true);
  let selectedAddr = null;
  sheets[0].getRange = (a) => {
    const r = makeRange({ address: `Sheet1!${a}` });
    r.select = () => { selectedAddr = a; };
    return r;
  };
  await excel.navigate("excel:Sheet1!B2:C3");
  assert.equal(selectedAddr, "B2:C3");

  // selection: single formula, single value, multi-cell, error -> null
  workbook.getSelectedRange = () => makeRange({ address: "Sheet1!A1", rowCount: 1, columnCount: 1, formulas: [["=SUM(B1:B5)"]] });
  assert.equal((await excel.selection()).detail, "formula");

  workbook.getSelectedRange = () => makeRange({ address: "Sheet1!A1", rowCount: 1, columnCount: 1, formulas: [[42]] });
  assert.equal((await excel.selection()).detail, "1 cell");

  workbook.getSelectedRange = () => makeRange({ address: "Sheet1!A1:B3", rowCount: 3, columnCount: 2 });
  assert.equal((await excel.selection()).detail, "3×2");

  workbook.getSelectedRange = () => { throw new Error("no range"); };
  assert.equal(await excel.selection(), null);

  // mentionables when tables & names throw
  sheets[0].tables.load = () => { throw new Error("no tables"); };
  workbook.names.load = () => { throw new Error("no names"); };
  const m = await excel.mentionables();
  assert.deepEqual(m.tables, []);
  assert.deepEqual(m.names, []);

  // facts with empty sheet
  const f = await excel.facts();
  assert.deepEqual(f.sheetShapes, [{ name: "Sheet1", used: "A1:B2" }, { name: "Blank", used: null }]);

  // preview
  assert.equal(excel.preview({ preview: "write A1" }), "write A1");

  // withLock recovers after rejection
  await assert.rejects(() => excel.withLock(async () => { throw new Error("boom"); }), /boom/);
  assert.equal(await excel.withLock(async () => "ok"), "ok");
});

// ═══════════════════════════════════════════════════════════════ extra.js

test("capture_range refuses without getImage; evaluate reuses existing scratch sheet and tolerates cleanup failure", async () => {
  const { Excel, sheets } = makeExcel();
  const excel = createExcelAdapter({ Excel });
  await assert.rejects(() => run(excel, "excel.capture_range", { address: "A1:B2" }), (e) => e.code === CODES.UNSUPPORTED);

  // Existing scratch sheet is reused and cleared rather than deleted
  const scratch = makeSheet("_llm_office_scratch");
  let cleared = false;
  scratch.getRange = () => makeRange({
    address: "_llm_office_scratch!A1",
    values: [[42]],
    extra: { clear() { cleared = true; } },
  });
  sheets.push(scratch);
  const eval1 = await run(excel, "excel.evaluate", { formula: "=21*2" });
  assert.equal(eval1.value, 42);
  assert.equal(cleared, true);

  // Finally cleanup throwing does not mask the result
  scratch.getRange = () => makeRange({
    address: "_llm_office_scratch!A1",
    values: [[7]],
    extra: { clear() { throw new Error("gone"); } },
  });
  const eval2 = await run(excel, "excel.evaluate", { formula: "=3+4", sheet: "Sheet1" });
  assert.equal(eval2.value, 7);
});

test("fill_down rejects single-row ranges and configure_chart sets legend, axes, data labels, and type", async () => {
  const { Excel, sheets } = makeExcel();
  const chart = makeChart("Chart1");
  sheets[0].charts.items.push(chart);
  const excel = createExcelAdapter({ Excel });

  await assert.rejects(() => run(excel, "excel.fill_down", { address: "A1:C1" }), /is one row; fill_down needs at least two/);

  const res1 = await run(excel, "excel.configure_chart", {
    chart: "Chart1",
    chart_type: "line",
    title: "Trend",
    show_legend: false,
    x_axis_title: "Month",
    y_axis_title: "Revenue",
    data_labels: true,
  });
  assert.equal(res1.chart_type, "Line");
  assert.equal(chart.legend.visible, false);
  assert.equal(chart.axes.categoryAxis.title.text, "Month");
  assert.equal(chart.axes.valueAxis.title.text, "Revenue");
  assert.equal(chart.dataLabels.showValue, true);

  // Clearing axis title (empty string) and omitting title / chart_type
  const res2 = await run(excel, "excel.configure_chart", { chart: "Chart1", x_axis_title: "" });
  assert.equal(res2.title, null);
  assert.equal("chart_type" in res2, false);
  assert.equal(chart.axes.categoryAxis.title.visible, false);
});

test("pivot verbs cover create, list, update, sort, filter, refresh, delete, and all validation paths", async () => {
  const { Excel, sheets } = makeExcel();
  const excel = createExcelAdapter({ Excel });

  // Missing pivot when workbook has none
  await assert.rejects(() => run(excel, "excel.delete_pivot", {}), /which pivot table/);
  await assert.rejects(() => run(excel, "excel.delete_pivot", { pivot: "Nope" }), /the workbook has none/);

  // create_pivot with "!A1:B5" (empty srcSheet fallback), columns, string + object values + summarize_by
  const created = await run(excel, "excel.create_pivot", {
    name: "SalesPivot",
    source: "!A1:D10",
    dest_sheet: "Sheet1",
    dest: "F1",
    columns: ["Quarter"],
    values: ["Sales", { field: "Units", summarize_by: "average" }, { field: "Region" }],
  });
  assert.equal(created.pivot, "SalesPivot");

  // Bad aggregation in create_pivot
  await assert.rejects(
    () => run(excel, "excel.create_pivot", {
      name: "BadPivot",
      source: "Sheet1!A1:D10",
      dest_sheet: "Sheet1",
      dest: "F10",
      values: [{ field: "Sales", summarize_by: "median" }],
    }),
    /is not a way to summarise a pivot value/,
  );

  // Missing pivot when workbook DOES have pivots (lists their names)
  await assert.rejects(() => run(excel, "excel.delete_pivot", { pivot: "Missing", sheet: "Sheet1" }), /the workbook has SalesPivot/);

  // list_pivots with null field & unknown/null summarizeBy (covers summaryName & describePivot)
  const pivot = sheets[0].pivotTables.items[0];
  pivot.columnHierarchies.items.push({ name: "Values" }); // Excel's pseudo-hierarchy
  pivot.dataHierarchies.items.push({ name: "Custom", field: null, summarizeBy: "StdDev" });
  pivot.dataHierarchies.items.push({ name: "Auto", field: { name: "Units" }, summarizeBy: null });
  const listed = await run(excel, "excel.list_pivots", { sheet: "Sheet1" });
  assert.equal(listed.pivots[0].values.some((v) => v.summarize_by === "stddev"), true);
  assert.equal(listed.pivots[0].values.some((v) => v.summarize_by === "automatic"), true);

  // update_pivot: conflict across axes, empty update, bad summarize_by, unknown/undefined field
  await assert.rejects(
    () => run(excel, "excel.update_pivot", { pivot: "SalesPivot", rows: ["Region"], columns: ["Region"] }),
    /cannot be in both rows and columns/,
  );
  await assert.rejects(() => run(excel, "excel.update_pivot", { pivot: "SalesPivot" }), /needs something to change/);
  await assert.rejects(
    () => run(excel, "excel.update_pivot", { pivot: "SalesPivot", values: [{ field: "Sales", summarize_by: "bogus" }] }),
    /not a way to summarise/,
  );
  await assert.rejects(() => run(excel, "excel.update_pivot", { pivot: "SalesPivot", rows: [undefined] }), /is not a field/);

  // update_pivot: full update with rows, columns, filters, values (string & object), refresh: true
  const updated = await run(excel, "excel.update_pivot", {
    pivot: "SalesPivot",
    rows: ["Region"],
    columns: ["Quarter"],
    filters: ["Units"],
    values: ["Sales", { field: "Units", summarize_by: "max" }, { field: "Region" }],
    refresh: true,
  });
  assert.equal(updated.refreshed, true);
  assert.deepEqual(updated.rows, ["Region"]);
  assert.deepEqual(updated.columns, ["Quarter"]);
  assert.deepEqual(updated.filters, ["Units"]);

  // update_pivot: clearing an axis (placed.length === 0, Object.keys(wanted).length > 0), refresh: false
  const clearedAxis = await run(excel, "excel.update_pivot", { pivot: "SalesPivot", columns: [] });
  assert.deepEqual(clearedAxis.columns, []);

  // sort_pivot: by label asc & desc, by value name, by value field, bad value, field not on rows/columns
  assert.equal((await run(excel, "excel.sort_pivot", { pivot: "SalesPivot", field: "Region", order: "desc" })).order, "desc");
  assert.equal((await run(excel, "excel.sort_pivot", { pivot: "SalesPivot", field: "Region", by: "Sum of Sales" })).by, "Sum of Sales");
  assert.equal((await run(excel, "excel.sort_pivot", { pivot: "SalesPivot", field: "Region", by: "Units" })).by, "Sum of Units");
  await assert.rejects(() => run(excel, "excel.sort_pivot", { pivot: "SalesPivot", field: "Region", by: "Nope" }), /has no value “Nope”/);
  await assert.rejects(() => run(excel, "excel.sort_pivot", { pivot: "SalesPivot", field: "Units" }), /not in the rows or columns/);

  // Empty values/rows/columns in sort_pivot refusal messages
  const emptyPivot = makePivot("EmptyPivot", "Sheet1", { rows: [], columns: [], values: [] });
  sheets[0].pivotTables.items.push(emptyPivot);
  await assert.rejects(() => run(excel, "excel.sort_pivot", { pivot: "EmptyPivot", field: "Region" }), /rows: none; columns: none/);
  emptyPivot.rowHierarchies.items.push({ name: "Region" });
  await assert.rejects(() => run(excel, "excel.sort_pivot", { pivot: "EmptyPivot", field: "Region", by: "Sales" }), /its values are none/);

  // filter_pivot: apply items, clear items, field not placed
  assert.deepEqual((await run(excel, "excel.filter_pivot", { pivot: "SalesPivot", field: "Region", items: ["North"] })).showing, ["North"]);
  assert.equal((await run(excel, "excel.filter_pivot", { pivot: "SalesPivot", field: "Region", items: [] })).showing, "all");
  await assert.rejects(() => run(excel, "excel.filter_pivot", { pivot: "SalesPivot", field: "Quarter", items: ["Q1"] }), /add it with update_pivot first/);

  // refresh_pivot & delete_pivot
  assert.equal((await run(excel, "excel.refresh_pivot", { pivot: "SalesPivot" })).refreshed, "SalesPivot");
  assert.equal((await run(excel, "excel.refresh_pivot", {})).refreshed, "all");
  assert.equal((await run(excel, "excel.delete_pivot", { pivot: "SalesPivot" })).deleted, "SalesPivot");
});

test("table verbs cover insert/delete rows, missing headers, worksheet fallbacks, columns, totals, and style", async () => {
  const { Excel, sheets } = makeExcel();
  const t1 = makeTable("Sales", "Sheet1", { rows: [["North", 100], ["South", 200]] });
  const tNoWs = makeTable("NoWs", "Sheet1", { noWorksheet: true, bodyRowCount: 0, missingRowValues: true });
  sheets[0].tables.items.push(t1, tNoWs);
  const excel = createExcelAdapter({ Excel });

  // add_table_row at valid index & scalar values
  const added = await run(excel, "excel.add_table_row", { table: "Sales", index: 0, values: ["East", 50] });
  assert.equal(added.index, 0);
  const addedScalar = await run(excel, "excel.add_table_row", { table: "Sales", values: "West" });
  assert.equal(addedScalar.rows, 4);

  // delete_table_row valid, out of bounds, and missing row.values
  const delOk = await run(excel, "excel.delete_table_row", { table: "Sales", index: 0 });
  assert.deepEqual(delOk.deleted, ["East", 50]);
  await assert.rejects(() => run(excel, "excel.delete_table_row", { table: "Sales", index: 99 }), (e) => e.code === CODES.BOUNDS);
  const delNoVals = await run(excel, "excel.delete_table_row", { table: "NoWs", index: 0 });
  assert.deepEqual(delNoVals.deleted, []);

  // read_table: empty headers, throwing headers, null worksheet with & without sheet arg
  tNoWs.getHeaderRowRange = () => makeRange({ values: [] });
  const rtEmptyHdr = await run(excel, "excel.read_table", { table: "NoWs", sheet: "Sheet1" });
  assert.equal("headers" in rtEmptyHdr, false);
  assert.equal(rtEmptyHdr.sheet, "Sheet1");

  tNoWs.getHeaderRowRange = () => { throw new Error("no header"); };
  const rtErrHdr = await run(excel, "excel.read_table", { table: "NoWs" });
  assert.equal(rtErrHdr.sheet, null);

  // insert_table_column with values shorter than rows, with 0 body rows, and null worksheet
  const colVals = await run(excel, "excel.insert_table_column", { table: "Sales", name: "Note", values: ["ok"] });
  assert.equal(colVals.column, "Note");
  const colZero = await run(excel, "excel.insert_table_column", { table: "NoWs", sheet: "Sheet1", name: "Empty", values: [1] });
  assert.equal(colZero.rows, 0);
  assert.equal(colZero.sheet, "Sheet1");
  const colNoSheet = await run(excel, "excel.insert_table_column", { table: "NoWs", name: "Empty2" });
  assert.equal(colNoSheet.sheet, null);

  // toggle_table_totals: SUBTOTAL formula with special chars + literal label, missing column, and no getItemOrNullObject
  t1.columns.items.push({
    name: "Net [USD]",
    load() {},
    getTotalRowRange: () => makeRange({ rowCount: 1, columnCount: 1 }),
  });
  const tot1 = await run(excel, "excel.toggle_table_totals", {
    table: "Sales",
    show: true,
    totals: { "Net [USD]": "sum", Region: "Total" },
  });
  assert.equal(tot1.show_totals, true);

  await assert.rejects(
    () => run(excel, "excel.toggle_table_totals", { table: "Sales", show: true, totals: { Missing: "sum" } }),
    /has no column “Missing”/,
  );

  // Table without getItemOrNullObject uses getItem; also covers worksheet fallback
  tNoWs.columns.getItemOrNullObject = undefined;
  assert.equal((await run(excel, "excel.toggle_table_totals", { table: "NoWs", sheet: "Sheet1", show: true, totals: { Sales: "count" } })).sheet, "Sheet1");
  assert.equal((await run(excel, "excel.toggle_table_totals", { table: "NoWs", show: false })).sheet, null);

  // set_table_style worksheet fallbacks
  assert.equal((await run(excel, "excel.set_table_style", { table: "NoWs", sheet: "Sheet1", style: "TableStyleLight1" })).sheet, "Sheet1");
  assert.equal((await run(excel, "excel.set_table_style", { table: "NoWs" })).sheet, null);
});

test("move_sheet, create_slicer, add_image, commentOn error, and set_named_range update", async () => {
  const { Excel, sheets, workbook } = makeExcel({ sheets: [makeSheet("Sheet1", { position: 0 }), makeSheet("Sheet2", { position: 1 })] });
  const excel = createExcelAdapter({ Excel });

  // move_sheet valid and out-of-bounds
  const moved = await run(excel, "excel.move_sheet", { sheet: "Sheet1", position: 1 });
  assert.deepEqual(moved, { sheet: "Sheet1", position: 1, before: 0 });
  await assert.rejects(() => run(excel, "excel.move_sheet", { sheet: "Sheet1", position: 5 }), (e) => e.code === CODES.BOUNDS);

  // create_slicer when workbook has NO tables or pivots
  await assert.rejects(() => run(excel, "excel.create_slicer", { source: "Sales", field: "Region" }), /the workbook has none/);

  // create_slicer with table (case-insensitive), with and without name/anchor
  sheets[0].tables.items.push(makeTable("Sales"));
  const sl1 = await run(excel, "excel.create_slicer", { source: "sales", field: "Region", name: "RegSlice", anchor: "E2" });
  assert.equal(sl1.slicer, "RegSlice");
  const sl2 = await run(excel, "excel.create_slicer", { source: "Sales", field: "Region" });
  assert.equal(sl2.source, "Sales");

  // add_image with default anchor ("A1")
  const img = await run(excel, "excel.add_image", { base64: "data:image/png;base64,AAAA" });
  assert.equal(img.anchor, "A1");

  // commentOn throwing -> HostError INVALID
  workbook.comments.getItemByCell = () => ({ load() {} });
  const errExcel = makeExcel({
    onSync: async () => { throw new Error("not found"); },
  });
  await assert.rejects(() => run(createExcelAdapter({ Excel: errExcel.Excel }), "excel.delete_comment", { cell: "Z9" }), /there is no comment on Z9/);

  // set_named_range updating an existing name
  workbook.names.items.push({ name: "TaxRate", formula: "=Sheet1!A1", isNullObject: false, load() {} });
  const updatedName = await run(excel, "excel.set_named_range", { name: "TaxRate", address: "B2" });
  assert.equal(updatedName.updated, true);
});

test("conditional_format, data_validation, filter, set_borders, set_page_setup, find_and_replace, and group guards", async () => {
  const { Excel } = makeExcel();
  const excel = createExcelAdapter({ Excel });

  // conditional_format string operand with embedded quotes
  assert.equal((await run(excel, "excel.conditional_format", { address: "A1:A5", rule: "equal_to", value: 'A"B' })).rule, "equal_to");

  // data_validation min+max, min-only, max-only
  assert.equal((await run(excel, "excel.data_validation", { address: "A1", type: "whole_number", min: 1, max: 10 })).validation, "whole_number");
  assert.equal((await run(excel, "excel.data_validation", { address: "A1", type: "decimal", min: 0 })).validation, "decimal");
  assert.equal((await run(excel, "excel.data_validation", { address: "A1", type: "text_length", max: 50 })).validation, "text_length");

  // filter with values (default column) and criterion (explicit column)
  const f1 = await run(excel, "excel.filter", { address: "A1:B5", values: ["North"] });
  assert.equal(f1.column, 1);
  assert.deepEqual(f1.showing, ["North"]);
  const f2 = await run(excel, "excel.filter", { address: "A1:B5", column: 2, criterion: ">100" });
  assert.equal(f2.showing, ">100");

  // set_borders invalid weight, set_page_setup invalid orientation, find_and_replace default replace, group guards
  await assert.rejects(() => run(excel, "excel.set_borders", { address: "A1", preset: "box", weight: "Mega" }), /unknown border weight/);
  await assert.rejects(() => run(excel, "excel.set_page_setup", { orientation: "diagonal" }), /landscape or portrait/);
  assert.equal((await run(excel, "excel.find_and_replace", { address: "A1:B2", query: "North" })).replaced, 0);
  await assert.rejects(() => run(excel, "excel.group_rows", { address: "A:B" }), /column range/);
  await assert.rejects(() => run(excel, "excel.group_columns", { address: "2:4" }), /row range/);
});

test("find_errors finds errors, caps at max across sheets, and flags truncated sheets", async () => {
  const s1 = makeSheet("Sheet1");
  s1.getRange = () => makeRange({
    address: "Sheet1!A1:B2",
    values: [["#DIV/0!", 1], ["#N/A", 2]],
    formulas: [["=1/0", 1], ["#N/A", 2]],
  });
  const s2 = makeSheet("Sheet2");
  s2.getRange = () => makeRange({ address: "Sheet2!A1:A1", values: [["#REF!"]], formulas: [["#REF!"]] });
  const { Excel } = makeExcel({ sheets: [s1, s2] });
  const excel = createExcelAdapter({ Excel });

  const capped = await run(excel, "excel.find_errors", { max: 2 });
  assert.equal(capped.errors.length, 2);
  assert.equal(capped.errors[0].formula, "=1/0");
  assert.equal(capped.errors[1].formula, null);

  // Truncated sheet note
  const big = makeSheet("Big");
  big.getRange = () => makeRange({ address: "Big!A1:A2500", rowCount: 2500, columnCount: 1 });
  big.getRangeByIndexes = () => makeRange({ address: "Big!A1:A2", values: [["#VALUE!"]], formulas: [["#VALUE!"]], rowCount: 1, columnCount: 1 });
  const bigRes = await run(createExcelAdapter({ Excel: makeExcel({ sheets: [big] }).Excel }), "excel.find_errors", { sheet: "Big" });
  assert.match(bigRes.note, /too large to read whole/);
});

test("trace covers direct precedents (>12, multi-cell, formula, empty addresses), catch fallback, and dependents unsupported/empty", async () => {
  const { Excel, sheets } = makeExcel();
  const addrs = Array.from({ length: 14 }, (_, i) => `Sheet1!A${i + 1}`);
  const cellMap = {
    "A1": makeRange({ address: "Sheet1!A1", rowCount: 1, columnCount: 1, values: [[10]], formulas: [["=B1*2"]] }),
    "A2": makeRange({ address: "Sheet1!A2", rowCount: 1, columnCount: 1, values: [[5]], formulas: [[5]] }),
    "A3:B4": makeRange({ address: "Sheet1!A3:B4", rowCount: 2, columnCount: 2, values: [[1, 2], [3, 4]], formulas: [[1, 2], [3, 4]] }),
  };

  sheets[0].getRange = (addr) => {
    if (addr === "Z1") {
      return makeRange({
        address: "Sheet1!Z1",
        rowCount: 1,
        columnCount: 1,
        values: [[100]],
        formulas: [["=SUM(A1:A14)"]],
        extra: {
          getDirectPrecedents: () => ({ addresses: ["Sheet1!A1,Sheet1!A2", "Sheet1!A3:B4", ...addrs.slice(3)], load() {} }),
        },
      });
    }
    return cellMap[addr] ?? makeRange({ address: `Sheet1!${addr}`, rowCount: 1, columnCount: 1, values: [[1]], formulas: [[1]] });
  };
  const excel = createExcelAdapter({ Excel });
  const tr = await run(excel, "excel.trace", { cell: "Z1" });
  assert.equal(tr.cells.length, 12);
  assert.equal(tr.cells[0].formula, "=B1*2");
  assert.equal("formula" in tr.cells[1], false);
  assert.equal(tr.cells[2].cells, 4);
  assert.match(tr.note, /2 more not shown/);

  // addresses undefined
  sheets[0].getRange = () => makeRange({
    address: "Sheet1!Z1",
    rowCount: 1,
    columnCount: 1,
    values: [[1]],
    formulas: [["=A1"]],
    extra: { getDirectPrecedents: () => ({ addresses: undefined, load() {} }) },
  });
  assert.deepEqual((await run(excel, "excel.trace", { cell: "Z1" })).cells, []);

  // getDirectPrecedents throws -> falls back to formulaReferences (formula and non-formula)
  sheets[0].getRange = (addr) => makeRange({
    address: `Sheet1!${addr}`,
    rowCount: 1,
    columnCount: 1,
    values: [[10]],
    formulas: addr === "Z1" ? [["=A1+1"]] : [[10]],
    extra: { getDirectPrecedents: () => { throw new Error("none"); } },
  });
  assert.equal((await run(excel, "excel.trace", { cell: "Z1" })).cells.length, 1);
  assert.equal((await run(excel, "excel.trace", { cell: "A1" })).cells.length, 0);

  // getDirectDependents throws -> returns empty cells; missing method -> UNSUPPORTED
  sheets[0].getRange = () => makeRange({
    address: "Sheet1!A1",
    rowCount: 1,
    columnCount: 1,
    values: [[10]],
    formulas: [[10]],
    extra: { getDirectDependents: () => { throw new Error("none"); } },
  });
  assert.deepEqual((await run(excel, "excel.trace", { cell: "A1", direction: "dependents" })).cells, []);

  sheets[0].getRange = () => makeRange({ address: "Sheet1!A1", rowCount: 1, columnCount: 1, values: [[10]], formulas: [[10]] });
  await assert.rejects(() => run(excel, "excel.trace", { cell: "A1", direction: "dependents" }), (e) => e.code === CODES.UNSUPPORTED);
});

test("goal_seek solves a monotonic formula, rejects unbracketable targets, and restores input on non-convergence", async () => {
  const makeGoalExcel = (initialInput, fn) => {
    let x = initialInput;
    const { Excel, sheets } = makeExcel();
    sheets[0].getRange = (addr) => {
      if (addr === "A1") {
        return {
          address: "Sheet1!A1",
          rowCount: 1,
          columnCount: 1,
          rowIndex: 0,
          columnIndex: 0,
          isNullObject: false,
          get values() { return [[x]]; },
          set values(v) { x = v[0][0]; },
          formulas: [[x]],
          load() {},
        };
      }
      return {
        address: "Sheet1!B1",
        rowCount: 1,
        columnCount: 1,
        rowIndex: 0,
        columnIndex: 1,
        isNullObject: false,
        get values() { return [[fn(Number(x ?? 0))]]; },
        formulas: [["=2*A1+10"]],
        load() {},
      };
    };
    return { excel: createExcelAdapter({ Excel }), getX: () => x };
  };

  // Exact upper bracket hit: x*100 = 7500 from x=50 hits b=75 on first bracket step (0 bisections)
  const exactUpper = makeGoalExcel(50, (x) => x * 100);
  const solvedUpper = await run(exactUpper.excel, "excel.goal_seek", { set_cell: "B1", by_changing: "A1", to_value: 7500 });
  assert.equal(solvedUpper.solution, 75);
  assert.equal(solvedUpper.achieved, 7500);

  // Exact lower bracket hit: x*100 = 2500 from x=50 hits a=25 on first bracket step
  const exactLower = makeGoalExcel(50, (x) => x * 100);
  const solvedLower = await run(exactLower.excel, "excel.goal_seek", { set_cell: "B1", by_changing: "A1", to_value: 2500 });
  assert.equal(solvedLower.solution, 25);
  assert.equal(solvedLower.achieved, 2500);

  // Solvable: 2*x + 10 = 17 => x = 3.5 (also covers null input -> ?? 0 and both bisection branches)
  const linear = makeGoalExcel(null, (x) => 2 * x + 10);
  const solved = await run(linear.excel, "excel.goal_seek", { set_cell: "B1", by_changing: "A1", to_value: 17 });
  assert.ok(Math.abs(solved.solution - 3.5) < 1e-5);
  assert.ok(Math.abs(linear.getX() - 3.5) < 1e-5);

  // Unbracketable: x^2 + 10 = 0
  const unbracket = makeGoalExcel(0, (x) => x * x + 10);
  await assert.rejects(() => run(unbracket.excel, "excel.goal_seek", { set_cell: "B1", by_changing: "A1", to_value: 0 }), /could not bracket/);
  assert.equal(unbracket.getX(), 0);

  // Discontinuous step: brackets [-0.5, 0.5] around 0, never gets within tolerance of 0
  const step = makeGoalExcel(0, (x) => (x < 0.123 ? -10 : 10));
  await assert.rejects(() => run(step.excel, "excel.goal_seek", { set_cell: "B1", by_changing: "A1", to_value: 0 }), /did not converge/);
  assert.equal(step.getX(), 0);
});

test("read_workbook_stats catches table/chart errors; inspect_formulas, dependency_map, compare_ranges, clean_range, list_filters, convert_to_values", async () => {
  // read_workbook_stats catch branches
  const { Excel: statsExcel, sheets: statsSheets } = makeExcel();
  statsSheets[0].tables.load = () => { throw new Error("no tables"); };
  statsSheets[0].charts.load = () => { throw new Error("no charts"); };
  const stats = await run(createExcelAdapter({ Excel: statsExcel }), "excel.read_workbook_stats");
  assert.deepEqual(stats, { sheets: 1, cells: 4, tables: 0, charts: 0 });

  // inspect_formulas: undefined rowIndex/columnIndex, errors (formula & value), hardcoded in formula cols (all 3 conditions)
  const { Excel: inspExcel, sheets: inspSheets } = makeExcel();
  inspSheets[0].getRange = () => makeRange({
    address: "Sheet1!A1:C5",
    rowCount: 5,
    columnCount: 3,
    extra: {
      getCell: () => ({
        getResizedRange: () => ({
          address: "Sheet1!A1:C5",
          rowIndex: undefined,
          columnIndex: undefined,
          values: [
            ["H1", "H2", "H3"],
            ["#DIV/0!", 10, 1],
            [20, 20, 2],
            [30, 30, 3],
            [999, "#N/A", 4],
          ],
          formulas: [
            ["H1", "H2", "H3"],
            ["=1/0", "=A2*2", "=A2+1"],
            ["=A1*2", "=A3*2", "=A3+1"],
            ["=A2*2", "=A4*2", "=A4+1"],
            [999, "#N/A", 4],
          ],
          load() {},
        }),
      }),
    },
  });
  const insp = await run(createExcelAdapter({ Excel: inspExcel }), "excel.inspect_formulas", { address: "A1:C5" });
  assert.equal(insp.errors.length, 2);
  assert.equal(insp.hardcodedInFormulaCols.length, 2); // col A (999) and col C (4)

  // Also test column with >=3 formulas and TOO MANY hardcoded numbers (> ceil(3/2) = 2)
  inspSheets[0].getRange = () => makeRange({
    address: "Sheet1!A1:A7",
    rowCount: 7,
    columnCount: 1,
    extra: {
      getCell: () => ({
        getResizedRange: () => ({
          address: "Sheet1!A1:A7",
          rowIndex: 0,
          columnIndex: 0,
          values: [["H"], [1], [2], [3], [4], [5], [6]],
          formulas: [["H"], ["=1"], ["=2"], ["=3"], [4], [5], [6]],
          load() {},
        }),
      }),
    },
  });
  const inspMany = await run(createExcelAdapter({ Excel: inspExcel }), "excel.inspect_formulas", { address: "A1:A7" });
  assert.equal(inspMany.hardcodedInFormulaCols.length, 0);

  // dependency_map: undefined formulas, 2+ edges sorted, and mutual cycle
  const dmA = makeSheet("Alpha");
  dmA.getUsedRangeOrNullObject = () => makeRange({
    address: "Alpha!A1:A3",
    rowCount: 3,
    columnCount: 1,
    extra: {
      getCell: () => ({
        getResizedRange: () => ({ formulas: [["=Beta!A1"], ["=Gamma!A1"], ["=Gamma!A2"]], load() {} }),
      }),
    },
  });
  const dmB = makeSheet("Beta");
  dmB.getUsedRangeOrNullObject = () => makeRange({
    address: "Beta!A1:A1",
    rowCount: 1,
    columnCount: 1,
    formulas: [["=Alpha!A1"]],
  });
  const dmG = makeSheet("Gamma");
  dmG.getUsedRangeOrNullObject = () => makeRange({
    address: "Gamma!A1:A1",
    rowCount: 1,
    columnCount: 1,
    extra: { getCell: () => ({ getResizedRange: () => ({ formulas: undefined, load() {} }) }) },
  });
  const dm = await run(createExcelAdapter({ Excel: makeExcel({ sheets: [dmA, dmB, dmG] }).Excel }), "excel.dependency_map");
  assert.equal(dm.edges[0].to, "Gamma"); // sorted descending by references (2 vs 1)
  assert.deepEqual(dm.potential_cycles, [["Alpha", "Beta"]]);

  // compare_ranges: numeric diffs (va=0, smaller delta), string diff, formula-only diff, >50 diffs
  const cmp = makeExcel();
  const rowsA = Array.from({ length: 55 }, (_, i) => [i === 0 ? 0 : i === 1 ? 10 : i === 2 ? "foo" : i === 3 ? 5 : i]);
  const rowsB = Array.from({ length: 55 }, (_, i) => [i === 0 ? 10 : i === 1 ? 12 : i === 2 ? "bar" : i === 3 ? 5 : i + 1]);
  const formA = rowsA.map((r, i) => [i === 3 ? "=A1" : i === 4 ? undefined : r[0]]);
  const formB = rowsB.map((r, i) => [i === 3 ? "=A2" : i === 4 ? "=A5" : i === 5 ? undefined : r[0]]);
  cmp.sheets[0].getRange = (addr) => addr === "A1:A55"
    ? makeRange({ address: "Sheet1!A1:A55", rowCount: 55, columnCount: 1, values: rowsA, formulas: formA })
    : makeRange({ address: "Sheet1!B1:B55", rowCount: 55, columnCount: 1, values: rowsB, formulas: formB });
  const cmpRes = await run(createExcelAdapter({ Excel: cmp.Excel }), "excel.compare_ranges", { address_a: "A1:A55", address_b: "B1:B55" });
  assert.equal(cmpRes.diffs.length, 50);
  assert.equal(cmpRes.diffs[0].pct_delta, null);
  assert.equal(cmpRes.diffs[3].formula_a, "=A1");
  assert.equal(cmpRes.diffs[3].formula_b, "=A2");

  // clean_range: invalid text_case, whitespace-only string, and infinite number string
  const cl = makeExcel();
  const huge = "9".repeat(310);
  cl.sheets[0].getRange = () => makeRange({
    address: "Sheet1!A1:B1",
    rowCount: 1,
    columnCount: 2,
    values: [["   ", huge]],
    formulas: [["   ", huge]],
  });
  const clExcel = createExcelAdapter({ Excel: cl.Excel });
  await assert.rejects(() => run(clExcel, "excel.clean_range", { address: "A1:B1", text_case: "camel" }), /must be none, title, upper, or lower/);
  const cleaned = await run(clExcel, "excel.clean_range", { address: "A1:B1" });
  assert.equal(cleaned.numbers_coerced, 0);

  // list_filters: enabled with failing getRange & undefined filterCriteria, failing table columns, and undefined tables
  const lf = makeExcel();
  lf.sheets[0].autoFilter = {
    enabled: true,
    isDataFiltered: true,
    filterCriteria: undefined,
    load() {},
    getRange() { throw new Error("no range"); },
  };
  const badTable = makeTable("Bad");
  badTable.columns.load = () => { throw new Error("old excel"); };
  lf.sheets[0].tables.items.push(badTable);
  const lfRes = await run(createExcelAdapter({ Excel: lf.Excel }), "excel.list_filters");
  assert.deepEqual(lfRes.sheet_filter, { enabled: true, filtered: true, address: null, criteria: [] });
  assert.deepEqual(lfRes.table_filters, []);

  lf.sheets[0].tables = undefined;
  assert.deepEqual((await run(createExcelAdapter({ Excel: lf.Excel }), "excel.list_filters")).table_filters, []);

  // convert_to_values with undefined formulas
  const cv = makeExcel();
  cv.sheets[0].getRange = () => makeRange({ address: "Sheet1!A1", values: [[1]], extra: { formulas: undefined } });
  assert.equal((await run(createExcelAdapter({ Excel: cv.Excel }), "excel.convert_to_values", { address: "A1" })).formulas_frozen, 0);
});

test("configure_chart_series covers numeric/name lookup, colours, labels, axis groups, trendlines, and errors", async () => {
  const { Excel, sheets } = makeExcel();
  const chart = makeChart("Chart1");
  sheets[0].charts.items.push(chart);
  const excel = createExcelAdapter({ Excel });

  // Missing chart & out-of-bounds series
  await assert.rejects(() => run(excel, "excel.configure_chart_series", { chart: "Ghost" }), /no chart “Ghost”/);
  await assert.rejects(() => run(excel, "excel.configure_chart_series", { chart: 0, series_index: 5 }), /no series at index 5/);

  // Full configuration via numeric chart index + explicit series_index
  const r1 = await run(excel, "excel.configure_chart_series", {
    chart: 0,
    series_index: 0,
    color: "#1B5E20",
    show_data_labels: true,
    show_percentage: true,
    show_category: true,
    number_format: "0.0%",
    axis_group: "Secondary",
    trendline: "Linear",
  });
  assert.equal(r1.series_name, "Revenue");
  assert.equal(chart.series.items[0].axisGroup, "Secondary");
  assert.equal(chart.series.items[0].dataLabels.showPercentage, true);

  // Lookup by numeric string "0", Primary axis, trendline "none" (deletes items)
  const r2 = await run(excel, "excel.configure_chart_series", {
    chart: "0",
    axis_group: "Primary",
    trendline: "none",
  });
  assert.equal(r2.series_index, 0);

  // Unknown trendline refused
  await assert.rejects(() => run(excel, "excel.configure_chart_series", { chart: "Chart1", trendline: "Cubic" }), /unknown trendline/);

  // Series with no format.line, no dataLabels, and trendlines.items undefined
  const bareChart = makeChart("Bare", "Line", {
    series: [{ name: "S1", format: { fill: {} }, dataLabels: null, trendlines: { items: undefined, load() {} }, load() {} }],
  });
  sheets[0].charts.items.push(bareChart);
  const r3 = await run(excel, "excel.configure_chart_series", { chart: "Bare", color: "#000000", trendline: "none" });
  assert.equal(r3.chart, "Bare");
});

test("Excel freeze_panes axis methods, new conditional_format rules, chart bounds, pivot table source, and large-sheet search", async () => {
  const { Excel, sheets, workbook } = makeExcel();
  const freezeCalls = [];
  sheets[0].freezePanes = {
    freezeRows(n) { freezeCalls.push(["rows", n]); },
    freezeColumns(n) { freezeCalls.push(["cols", n]); },
    freezeAt(r) { freezeCalls.push(["at", r.address]); },
    unfreeze() { freezeCalls.push(["unfreeze"]); },
  };
  const cfAdded = [];
  const origGetRange = sheets[0].getRange.bind(sheets[0]);
  sheets[0].getRange = (addr) => {
    const r = origGetRange(addr);
    r.conditionalFormats = {
      add(type) {
        const cf = { type, preset: { format: { fill: {}, font: {} }, rule: null }, custom: { format: { fill: {}, font: {} }, rule: {} } };
        cfAdded.push(cf);
        return cf;
      },
    };
    return r;
  };
  const salesTbl = makeTable("SalesTable");
  salesTbl.isNullObject = false;
  salesTbl.getRange = () => origGetRange("A1:B5");
  workbook.tables = {
    getItemOrNullObject(name) {
      if (name === "SalesTable") return salesTbl;
      return { isNullObject: true, load() {} };
    },
  };
  const excel = createExcelAdapter({ Excel });

  // freeze_panes: A2 -> freezeRows(1), B1 -> freezeColumns(1), B2 -> freezeAt("B2")
  await run(excel, "excel.freeze_panes", { address: "A2" });
  await run(excel, "excel.freeze_panes", { address: "B1" });
  await run(excel, "excel.freeze_panes", { address: "B2" });
  assert.deepEqual(freezeCalls, [["rows", 1], ["cols", 1], ["at", "Sheet1!B2"]]);

  // conditional_format: above_average, below_average, custom_formula (with/without =, and missing)
  await run(excel, "excel.conditional_format", { address: "C2:C10", rule: "above_average" });
  await run(excel, "excel.conditional_format", { address: "C2:C10", rule: "below_average" });
  await run(excel, "excel.conditional_format", { address: "C2:C10", rule: "custom_formula", formula: "=C2>10" });
  await run(excel, "excel.conditional_format", { address: "C2:C10", rule: "custom_formula", value: "C2<5" });
  await assert.rejects(() => run(excel, "excel.conditional_format", { address: "C2:C10", rule: "custom_formula" }), /needs a formula/);
  assert.equal(cfAdded[0].preset.rule.criterion, "AboveAverage");
  assert.equal(cfAdded[1].preset.rule.criterion, "BelowAverage");
  assert.equal(cfAdded[2].custom.rule.formula, "=C2>10");
  assert.equal(cfAdded[3].custom.rule.formula, "=C2<5");

  // create_chart with explicit left/top/width/height
  const createdChart = await run(excel, "excel.create_chart", { source: "A1:B5", left: 10, top: 20, width: 300, height: 200 });
  assert.ok(createdChart.chart);

  // create_pivot with Excel table name (found) and non-table name (fallback)
  const p1 = await run(excel, "excel.create_pivot", { name: "P1", source: "SalesTable", dest_sheet: "Sheet1", dest: "E1", rows: ["Region"] });
  assert.equal(p1.pivot, "P1");
  const p2 = await run(excel, "excel.create_pivot", { name: "P2", source: "A1", dest_sheet: "Sheet1", dest: "E10", rows: ["Region"] });
  assert.equal(p2.pivot, "P2");

  // excel.search spanning >25,000 cells sets truncated: true
  const big = makeExcel();
  big.sheets[0].getUsedRangeOrNullObject = () => ({ isNullObject: false, address: "Sheet1!A1:E6000", load() {} });
  big.sheets[0].getRange = (addr) => makeRange({ address: `Sheet1!${addr}`, values: [["miss"]], formulas: [["miss"]], rowCount: 1, columnCount: 1 });
  const bigSearch = await run(createExcelAdapter({ Excel: big.Excel }), "excel.search", { query: "neverfound" });
  assert.equal(bigSearch.truncated, true);
});
