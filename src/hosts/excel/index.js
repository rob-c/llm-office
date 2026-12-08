// Excel host adapter.
//
// One `execute({verb, args})` per catalogue verb, all of them batched through
// `Excel.run`. Nothing here decides *whether* a change is allowed — that is
// core/policy — and nothing renders UI.

import { HostError, CODES, asHostError } from "../../core/errors.js";
import { normaliseColour } from "../../core/colour.js";
import { VERBS, asBoolean } from "../../core/verbs.js";
import { refuseExternalWrite } from "../../core/external.js";
import "./verbs.js"; // this host's part of the catalogue
import { parseRange, formatRange, formatCell, columnToNumber, numberToColumn, qualifyFormula, quoteSheet, formulaReferences, looksLikeFormula } from "../../core/a1.js";
import { excelAnchor, parseAnchor } from "../../core/citations.js";
import { fitToBudget, snapshotText, clip } from "../../core/snapshot.js";

// Implemented in extra.js, loaded on first use (see execute).
const EXTRA_VERBS = new Set([
  // the less-used half of the everyday verbs: tables, charts, comments, structure
  "excel.read_format", "excel.read_table", "excel.list_comments", "excel.list_charts", "excel.read_workbook_stats", "excel.append_columns", "excel.move_range", "excel.copy_range", "excel.autofit", "excel.resize", "excel.rename_sheet", "excel.delete_sheet", "excel.insert_rows", "excel.delete_rows", "excel.create_table", "excel.delete_table", "excel.sort_range", "excel.freeze_panes", "excel.set_named_range", "excel.delete_named_range", "excel.create_chart", "excel.delete_chart", "excel.delete_comment", "excel.add_comment", "excel.respond_to_comment",
  "excel.conditional_format", "excel.list_conditional_formats", "excel.clear_conditional_formats", "excel.data_validation",
  "excel.filter", "excel.find_errors", "excel.trace", "excel.goal_seek",
  "excel.evaluate", "excel.capture_range", "excel.create_pivot", "excel.list_pivots",
  "excel.update_pivot", "excel.sort_pivot", "excel.filter_pivot", "excel.refresh_pivot",
  "excel.delete_pivot", "excel.create_slicer", "excel.delete_slicer", "excel.add_image",
  "excel.delete_shape", "excel.add_table_row", "excel.delete_table_row", "excel.move_sheet",
  "excel.configure_chart", "excel.protect_sheet", "excel.insert_columns", "excel.delete_columns",
  "excel.duplicate_sheet", "excel.fill_down", "excel.merge_cells", "excel.unmerge_cells",
  "excel.hide_rows", "excel.hide_columns",
  // power-user & auditing verbs
  "excel.set_borders", "excel.set_page_setup", "excel.find_and_replace", "excel.remove_duplicates",
  "excel.set_tab_color", "excel.set_internal_link", "excel.group_rows", "excel.group_columns",
  "excel.inspect_formulas", "excel.summarize_column", "excel.insert_table_column",
  "excel.toggle_table_totals", "excel.set_table_style",
  "excel.dependency_map", "excel.compare_ranges", "excel.clean_range",
  "excel.list_filters", "excel.convert_to_values", "excel.set_sheet_visibility",
  "excel.configure_chart_series",
]);

// What a cell shows when its formula cannot be computed.
// Verbs that create something Excel names: what deletes it, and the result field holding the name.
const CREATED = {
  "excel.create_chart": { undo: "excel.delete_chart", key: "chart" },
  "excel.create_table": { undo: "excel.delete_table", key: "table" },
  "excel.create_slicer": { undo: "excel.delete_slicer", key: "slicer" },
  "excel.add_image": { undo: "excel.delete_shape", key: "shape" },
  "excel.add_sheet": { undo: "excel.delete_sheet", key: "sheet", argKey: "sheet" },
  "excel.duplicate_sheet": { undo: "excel.delete_sheet", key: "to", argKey: "sheet" },
};

// The catalogue's summaries ↔ Excel.AggregationFunction.
const AGGREGATIONS = { sum: "Sum", count: "Count", average: "Average", max: "Max", min: "Min", product: "Product", count_numbers: "CountNumbers" };
function aggregation(name) {
  const hit = AGGREGATIONS[String(name).toLowerCase()];
  if (!hit) throw new HostError(CODES.INVALID, `“${name}” is not a way to summarise a pivot value; use one of ${Object.keys(AGGREGATIONS).join(", ")}`);
  return hit;
}
const summaryName = (fn) => Object.keys(AGGREGATIONS).find((k) => AGGREGATIONS[k] === fn) ?? String(fn ?? "automatic").toLowerCase();

const ERROR_VALUE = /^#(DIV\/0!|N\/A|NAME\?|NULL!|NUM!|REF!|VALUE!|SPILL!|CALC!|GETTING_DATA|FIELD!|BLOCKED!|CONNECT!|BUSY!|UNKNOWN!)/;

const CHART_TYPES = [
  "ColumnClustered", "ColumnStacked", "BarClustered", "Line", "LineMarkers",
  "Pie", "Doughnut", "XYScatter", "Area", "Radar",
];

// Excel.ChartType is one exact PascalCase name per type, and a model does not write those: it
// sent "column", "pie" and "columnClustered", and every one was refused (seen live,
// 2026-12-01). The friendly names below are what the catalogue advertises; the rest are looked
// up in any case, with spaces, dashes or underscores in the way.
export const CHART_FRIENDLY = {
  column: "ColumnClustered",
  stacked_column: "ColumnStacked",
  bar: "BarClustered",
  line: "Line",
  line_markers: "LineMarkers",
  pie: "Pie",
  doughnut: "Doughnut",
  donut: "Doughnut",
  scatter: "XYScatter",
  area: "Area",
  radar: "Radar",
};

/** A chart type as the model wrote it → the Excel.ChartType name. Refuses with the friendly names. */
export function chartType(name) {
  const raw = String(name ?? "").trim();
  if (!raw) return "ColumnClustered";
  const squashed = raw.toLowerCase().replace(/[\s_-]+/g, "");
  const excelName = CHART_TYPES.find((type) => type.toLowerCase() === squashed);
  if (excelName) return excelName;
  const friendly = CHART_FRIENDLY[raw.toLowerCase().replace(/[\s-]+/g, "_")];
  if (friendly) return friendly;
  throw new HostError(CODES.INVALID, `“${name}” is not one of the chart types: ${Object.keys(CHART_FRIENDLY).join(", ")}`);
}

export const LIMITS = { readCells: 2000, writeCells: 5000, searchHits: 50, tableRows: 200 };

function normaliseRows(values) {
  if (!Array.isArray(values)) return [[values]];
  if (values.length && !values.some(Array.isArray)) return [values];
  return values.map((r) => (Array.isArray(r) ? r : [r]));
}

function toMatrix(values, rows, cols) {
  const m = normaliseRows(values);
  const rCount = rows ?? m.length;
  const cCount = cols ?? widthOf(m);
  const out = [];
  for (let r = 0; r < rCount; r++) {
    const row = [];
    for (let c = 0; c < cCount; c++) {
      const v = m[r]?.[c];
      row.push(v === null || v === undefined ? "" : v);
    }
    out.push(row);
  }
  return out;
}

/** A value that must not be read as a formula: text starting with "=" gets Excel's text marker. */
function asLiteral(value, { forceText = false } = {}) {
  if (forceText) {
    if (value === null || value === undefined || value === "") return value;
    return `'${value}`;
  }
  if (typeof value !== "string" || !value) return value;
  if (value.startsWith("'") || value.startsWith("=")) return `'${value}`;
  // "+44 131 650 1000", "- not applicable", "@handle": Excel tries these as formulas
  // too. A signed number or signed currency value ("-$450.00") is still a number.
  if (/^[+\-@]/.test(value) && !/^[+-]?(?:[£$€¥]\s*)?[\d.,]*\d[\d.,]*%?$/.test(value)) return `'${value}`;
  return value;
}

const MONTH_NAME = "(?:jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|jul(?:y)?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)";
/** Strings Excel would silently coerce into numbers, booleans, dates, or times when written via formulas/values. */
const NEEDS_TEXT_ESCAPE = new RegExp(
  `^(?:0\\d+|[+-]?(?:[£$€¥]\\s*)?[\\d.,]*\\d[\\d.,]*(?:e[+-]?\\d+)?%?|[£$€¥]\\s*[+-]\\s*[\\d.,]*\\d[\\d.,]*%?|\\(\\s*(?:[£$€¥]\\s*)?[\\d.,]*\\d[\\d.,]*%?\\s*\\)|true|false|\\d{1,4}[/-]\\d{1,2}(?:[/-]\\d{1,4})?|${MONTH_NAME}[\\s/-]+\\d{1,4}(?:[\\s,/-]+\\d{1,4})?|\\d{1,4}[\\s/-]+${MONTH_NAME}(?:[\\s,/-]+\\d{1,4})?|\\d{1,2}:\\d{2}(?::\\d{2}(?:\\.\\d+)?)?(?:\\s*[ap]m)?)$`,
  "i",
);

/** "'Q1 Sales'!B2:B9" → { sheet: "Q1 Sales", address: "B2:B9" }; "B2:B9" → { sheet: "", address: "B2:B9" } */
export function splitAddress(text) {
  const raw = String(text).trim();
  const at = raw.lastIndexOf("!");
  if (at === -1) return { sheet: "", address: raw.replace(/\$/g, "") };
  const rawSheet = raw.slice(0, at).trim();
  const sheet =
    rawSheet.startsWith("'") && rawSheet.endsWith("'")
      ? rawSheet.slice(1, -1).replace(/''/g, "'")
      : rawSheet;
  return { sheet, address: raw.slice(at + 1).trim().replace(/\$/g, "") };
}

/** Split an optional sheet-qualified address into { sheet, address } with a local range address. */
export function resolveRef(sheet, address) {
  if (!address) return { sheet: sheet ?? null, address };
  const raw = String(address).trim();
  if (!raw.includes("!")) return { sheet: sheet ?? null, address: raw };
  const parsed = splitAddress(raw);
  return { sheet: parsed.sheet || sheet || null, address: parsed.address };
}

/** Property name holding formulas on an Office.js Range (prefers ExcelApi 1.9 formulas2). */
export function formulaProp(range) {
  return "formulas2" in range ? "formulas2" : "formulas";
}

/** Read formulas from a loaded Range, falling back to `formulas` if `formulas2` is absent or not an array. */
export function readFormulas(range) {
  return "formulas2" in range && Array.isArray(range.formulas2) ? range.formulas2 : range.formulas;
}

/** Encode a captured (value, formula) cell pair so formulas and literal text survive write_formulas Undo. */
export function restoreCell(v, f) {
  if (typeof f === "string" && f.startsWith("=") && f !== v) return f;
  if (f === v && typeof v === "string") {
    return asLiteral(v, { forceText: NEEDS_TEXT_ESCAPE.test(v.trim()) });
  }
  return f !== undefined ? f : v;
}

/** Write formulas via ExcelApi 1.9 `formulas2` when available so dynamic arrays (FILTER/UNIQUE/SORT) do not get `@` implicit intersection. */
function setFormulas(range, matrix) {
  range[formulaProp(range)] = matrix;
}

/** Validate a number format string or rectangular 2D (string|null)[][] matrix (from read_format / Undo). */
function validateNumberFormat(value, label = "number_format") {
  if (typeof value === "string") {
    if (!value.trim()) throw new HostError(CODES.INVALID, `${label} cannot be empty; use a format string like "#,##0.00" or "General"`);
    return value;
  }
  if (
    Array.isArray(value) &&
    value.length > 0 &&
    Array.isArray(value[0]) &&
    value[0].length > 0 &&
    value.every(
      (r) =>
        Array.isArray(r) &&
        r.length === value[0].length &&
        r.every((c) => c === null || typeof c === "string"),
    )
  ) {
    return value.map((r) => r.map((c) => (typeof c === "string" && !c.trim() ? "General" : c)));
  }
  throw new HostError(CODES.INVALID, `${label} must be a format string like "#,##0.00" or "0.0%", not ${typeof value}`);
}

/** Expand a scalar number format string to a 2D rowCount×columnCount matrix for Office.js Range.numberFormat. */
function toNumberFormatMatrix(fmt, rows, cols) {
  if (Array.isArray(fmt)) return fmt;
  return Array.from({ length: Math.max(1, rows) }, () => Array(Math.max(1, cols)).fill(fmt));
}

/**
 * What a write says when it kept a "=" string as text instead of writing a formula.
 *
 * Live, 2026-12-01: in four of four workbooks the model wrote its totals and its SUMIF
 * summaries with write_range, the sheet showed the literal "=SUM(C4:C9)" in the cell, the
 * model went on to describe numbers that were never calculated, and the warning the result
 * carried changed nothing. A "=" string that reads as a formula is now written as one
 * (core/a1.js `looksLikeFormula`); what is left here is "=see the note" and anything under
 * as_text. The cells are still named one by one, because "2 cells" says something went
 * wrong and "B4 and C9" says where.
 */
function textNotFormulas(count, cells) {
  const shown = cells.length > 20 ? `${cells.slice(0, 20).join(", ")} and ${cells.length - 20} more` : cells.join(", ");
  if (count === 1) {
    return `1 cell starts with = and was written as text rather than a formula; write it with excel.write_formulas (or write_range with as_formulas: true) if it should calculate. It is ${shown}.`;
  }
  return `${count} cells start with = and were written as text rather than formulas; write them with excel.write_formulas (or write_range with as_formulas: true) if they should calculate. They are ${shown}.`;
}

/** What Excel shows in a cell that is too narrow for its number. */
const ONLY_HASHES = /^#{2,}$/;

/**
 * Whether a formula is written the way a non-English Excel *shows* it — ";" between
 * arguments — rather than the way the API takes it (docs/07 §8). Formulas go through
 * `range.formulas`, which is English syntax in every locale; there ";" only ever
 * separates the rows of an array constant, {1;2;3}. Text in quotes and quoted sheet
 * names are skipped.
 */
export function localSeparatorIn(formula) {
  if (typeof formula !== "string" || !formula.startsWith("=")) return false;
  let quote = null;
  let braces = 0;
  for (const ch of formula) {
    if (quote) {
      if (ch === quote) quote = null; // a doubled quote reopens on the next character
    } else if (ch === '"' || ch === "'") quote = ch;
    else if (ch === "{") braces += 1;
    else if (ch === "}") braces = Math.max(0, braces - 1);
    else if (ch === ";" && braces === 0) return true;
  }
  return false;
}

/** How many cells of a write are checked, one by one, for being filled by an array formula. */
const SPILL_CHECK_CELLS = 1500;

function widthOf(matrix) {
  return Math.max(...matrix.map((r) => (Array.isArray(r) ? r.length : 1)), 1);
}

export function createExcelAdapter({ Excel = globalThis.Excel, sheetUrl = null, recalcTimeoutMs = 90_000 } = {}) {
  if (!Excel) throw new Error("Office.js is not loaded (Excel global is missing)");

  let version = 1;
  let queue = Promise.resolve();
  // Set by every change this adapter makes, cleared by the recalculation before the
  // next read (docs/07 §4.3).
  let unsettled = false;
  // The number format of this Excel, asked once: undefined = not asked, null = not available.
  let locale;

  const run = async (fn) => {
    const requestedSheets = new Set();
    try {
      return await Excel.run(async (ctx) => {
        ctx.__trackSheet = (name) => { requestedSheets.add(name); };
        return await fn(ctx);
      });
    } catch (err) {
      if (requestedSheets.size && (err?.code === "ItemNotFound" || /ItemNotFound/i.test(String(err?.message ?? "")))) {
        let sheets = null;
        try {
          sheets = await Excel.run(async (ctx) => {
            ctx.workbook.worksheets.load("items/name");
            await ctx.sync();
            return (ctx.workbook.worksheets.items ?? []).map((s) => s.name);
          });
        } catch { /* best-effort sheet list */ }
        if (sheets) {
          const missing = [...requestedSheets].find(
            (name) => !sheets.some((s) => s.toLowerCase() === String(name).toLowerCase()),
          );
          if (missing) {
            const list = sheets.length ? `; this workbook has: ${sheets.join(", ")}` : "";
            throw new HostError(CODES.INVALID, `there is no sheet “${missing}”${list}`);
          }
        } else {
          throw new HostError(CODES.INVALID, `there is no sheet “${[...requestedSheets][0]}”`);
        }
      }
      throw asHostError(err);
    }
  };

  // Every caller reports the sheet's name, and Office.js only hands back what was loaded:
  // reading `ws.name` without this throws *after* the change has already been made, so
  // the pane would call an applied change a failure.
  const sheetOf = (ctx, name) => {
    if (name) {
      ctx.__trackSheet?.(name);
      try {
        const ws = ctx.workbook.worksheets.getItem(name);
        ws.load("name");
        return ws;
      } catch {
        const sheets = (ctx.workbook.worksheets.items ?? []).map((s) => s.name);
        const list = sheets.length ? `; this workbook has: ${sheets.join(", ")}` : "";
        throw new HostError(CODES.INVALID, `there is no sheet “${name}”${list}`);
      }
    }
    const ws = ctx.workbook.worksheets.getActiveWorksheet();
    ws.load("name");
    return ws;
  };

  /**
   * A cell of the target that an array formula elsewhere is filling, or null (docs/07 §8).
   *
   * A dynamic array's results belong to the one cell that holds the formula. Excel lets
   * a value be written into the middle of them — and the formula then shows #SPILL! and
   * every result disappears. Overwriting the formula cell itself is an ordinary edit,
   * so a target that includes it is not refused.
   */
  async function spillInTheWay(sheet, address) {
    try {
      return await Excel.run(async (ctx) => {
        const range = ctx.workbook.worksheets.getItem(sheet).getRange(address);
        range.load(["hasSpill", "rowIndex", "columnIndex", "rowCount", "columnCount"]);
        await ctx.sync();
        if (range.hasSpill === false) return null;
        const cells = [];
        for (let r = 0; r < range.rowCount && cells.length < SPILL_CHECK_CELLS; r++) {
          for (let c = 0; c < range.columnCount && cells.length < SPILL_CHECK_CELLS; c++) {
            const parent = range.getCell(r, c).getSpillParentOrNullObject();
            parent.load(["isNullObject", "address", "rowIndex", "columnIndex"]);
            cells.push({ r, c, parent });
          }
        }
        await ctx.sync();
        const within = (p) =>
          p.rowIndex >= range.rowIndex && p.rowIndex < range.rowIndex + range.rowCount &&
          p.columnIndex >= range.columnIndex && p.columnIndex < range.columnIndex + range.columnCount;
        const hit = cells.find(({ parent }) => !parent.isNullObject && !within(parent));
        if (!hit) return null;
        const cell = range.getCell(hit.r, hit.c);
        cell.load("address");
        const extent = hit.parent.getSpillingToRangeOrNullObject();
        extent.load(["isNullObject", "address"]);
        await ctx.sync();
        return { cell: bareAddress(cell.address), anchor: bareAddress(hit.parent.address), extent: extent.isNullObject ? null : bareAddress(extent.address) };
      });
    } catch {
      // An Excel without dynamic arrays has no spill API and nothing to protect; any
      // other failure will be reported by the write itself.
      return null;
    }
  }

  /**
   * Which of a written range's columns are too narrow for what is in them.
   *
   * A number that does not fit its column is displayed as #### and a header that does not
   * fit is clipped — and the model, which never sees the sheet, cannot tell (live,
   * 2026-12-01: two of five workbooks were left with ### and cut-off headers). The
   * *displayed* text is read back after the write, because the values always fit the cell
   * model; each column whose cells show only #s is named with the call that fixes it.
   */
  async function narrowColumns(sheet, address) {
    const start = parseRange(address).start;
    try {
      return await run(async (ctx) => {
        const ws = ctx.workbook.worksheets.getItem(sheet);
        ws.load("name");
        const range = ws.getRange(address);
        range.load(["text", "values", "columnCount", "format/font/size"]);
        await ctx.sync();
        const colCount = Math.min(Number(range.columnCount) || (range.text?.[0]?.length ?? 0), 100);
        const colWidths = [];
        if (colCount > 0 && typeof range.getColumn === "function") {
          const cols = [];
          for (let c = 0; c < colCount; c += 1) {
            const col = range.getColumn(c);
            col.format.load("columnWidth");
            cols.push(col);
          }
          try {
            await ctx.sync();
            for (const col of cols) colWidths.push(Number(col.format?.columnWidth));
          } catch {
            /* fall back to displayed-text check only */
          }
        }
        const fontSize = Number(range.format?.font?.size) || 11;
        const columns = [];
        const rows = range.text ?? [];
        const vals = range.values ?? [];
        rows.forEach((row, r) =>
          (row ?? []).forEach((shown, c) => {
            const text = String(shown ?? "").trim();
            if (!text) return;
            const col = start.col + c;
            if (columns.includes(col)) return;
            if (ONLY_HASHES.test(text) && typeof vals[r]?.[c] !== "string") {
              columns.push(col);
              return;
            }
            // Excel for Mac returns the formatted number in range.text rather than "####",
            // so also compare the actual column width (points) against the width a numeric
            // value needs to render without overflowing into ####.
            const width = colWidths[c];
            if (typeof vals[r]?.[c] === "number" && Number.isFinite(width) && width > 0) {
              const needed = text.length * (fontSize * 0.45) + 3;
              if (width < needed) columns.push(col);
            }
          }),
        );
        if (!columns.length) return null;
        columns.sort((a, b) => a - b);
        const letters = columns.map((col) => numberToColumn(col));
        const one = letters.length === 1;
        return {
          columns: letters,
          hint: `${one ? "Column" : "Columns"} ${letters.join(", ")} ${one ? "is" : "are"} too narrow for what ${ws.name}!${address} now holds: ${one ? "a cell" : "cells"} in ${letters.join(", ")} show only #### because the number does not fit, and a header there is clipped. Call excel.autofit with sheet "${ws.name}", address "${address}" and dimension "columns" to fit ${one ? "it" : "them"}.`,
        };
      });
    } catch {
      // A read-back that fails costs the feedback, never the write that succeeded.
      return null;
    }
  }

  /**
   * Bring the workbook up to date before reading from it, once after each run of changes
   * (docs/07 §4.3). "Recalculate" is F9: only what Excel has marked as out of date, so
   * it costs nearly nothing when calculation is automatic and does the necessary when
   * it is manual. Returns what the read should be told, if anything.
   */
  async function settle() {
    unsettled = false;
    let manual = false;
    let timer;
    const work = Excel.run(async (ctx) => {
      const app = ctx.workbook.application;
      try {
        app.load("calculationMode");
        await ctx.sync();
        manual = app.calculationMode === "Manual";
      } catch { /* ExcelApi < 1.9 has no calculationMode */ }
      app.calculate("Recalculate");
      await ctx.sync();
    });
    const late = new Promise((_, reject) => {
      timer = setTimeout(() => reject(new HostError(CODES.TIMEOUT, `Excel was still recalculating after ${Math.round(recalcTimeoutMs / 1000)} s; it may still be running. Read again when it has finished.`, { retryable: true })), recalcTimeoutMs);
    });
    try {
      await Promise.race([work, late]);
    } catch (err) {
      unsettled = true; // not up to date yet: the next read tries again
      work.catch(() => {});
      if (err instanceof HostError && err.code === CODES.TIMEOUT) throw err;
      return "Excel could not recalculate before this read, so values that depend on the last change may be out of date.";
    } finally {
      clearTimeout(timer);
    }
    return manual ? "This workbook calculates manually. It was recalculated (as F9 does) before this read, because the assistant had just changed it." : null;
  }

  /** How this Excel writes numbers, or null where it cannot say (before ExcelApi 1.11). */
  async function localeOf() {
    if (locale !== undefined) return locale;
    try {
      locale = await Excel.run(async (ctx) => {
        const culture = ctx.workbook.application.cultureInfo;
        culture.load("name");
        culture.numberFormat.load(["numberDecimalSeparator", "numberGroupSeparator"]);
        await ctx.sync();
        return { name: culture.name, decimal: culture.numberFormat.numberDecimalSeparator, group: culture.numberFormat.numberGroupSeparator };
      });
    } catch {
      locale = null;
    }
    return locale;
  }

  /** A table by name, with how many data rows it has. */
  async function tableOf(ctx, args = {}) {
    const table = (args.sheet ? sheetOf(ctx, args.sheet).tables : ctx.workbook.tables).getItemOrNullObject(args.table);
    table.load("isNullObject");
    await ctx.sync();
    if (table.isNullObject) throw new HostError(CODES.INVALID, `there is no table “${args.table}”${args.sheet ? ` on ${args.sheet}` : ""}; see excel.list_tables`);
    table.rows.load("count");
    await ctx.sync();
    return { table, rows: table.rows.count };
  }

  /** A pivot table by name: on the sheet given, or anywhere in the workbook. */
  async function pivotOf(ctx, args = {}) {
    if (!args.pivot) throw new HostError(CODES.INVALID, "which pivot table? Give its name (see excel.list_pivots)");
    const all = ctx.workbook.pivotTables;
    const pivot = (args.sheet ? sheetOf(ctx, args.sheet).pivotTables : all).getItemOrNullObject(args.pivot);
    pivot.load("isNullObject");
    all.load("items/name");
    await ctx.sync();
    if (pivot.isNullObject) {
      const names = all.items.map((p) => p.name);
      throw new HostError(CODES.INVALID, `there is no pivot table “${args.pivot}”${args.sheet ? ` on ${args.sheet}` : ""}; ${names.length ? `the workbook has ${names.join(", ")}` : "the workbook has none"}`);
    }
    return pivot;
  }

  /** Where a pivot table is and what is in each of its areas. */
  async function describePivot(ctx, pivot) {
    pivot.load("name");
    pivot.worksheet.load("name");
    const range = pivot.layout.getRange();
    range.load("address");
    pivot.hierarchies.load("items/name");
    pivot.rowHierarchies.load("items/name");
    pivot.columnHierarchies.load("items/name");
    pivot.filterHierarchies.load("items/name");
    pivot.dataHierarchies.load("items/name,items/summarizeBy,items/field/name");
    await ctx.sync();
    const names = (collection) => collection.items.map((item) => item.name);
    const fields = names(pivot.hierarchies);
    // Excel puts its own "Values" hierarchy (Σ Values, named in the user's language) among
    // the column hierarchies once there is a data field. It is not a field: leave it out.
    const placed = (collection) => names(collection).filter((n) => fields.includes(n));
    return {
      name: pivot.name,
      sheet: pivot.worksheet.name,
      address: bareAddress(range.address),
      fields,
      rows: placed(pivot.rowHierarchies),
      columns: placed(pivot.columnHierarchies),
      filters: placed(pivot.filterHierarchies),
      values: pivot.dataHierarchies.items.map((d) => ({ name: d.name, field: d.field?.name ?? null, summarize_by: summaryName(d.summarizeBy) })),
    };
  }

  /** A field as the pivot spells it, whatever case the model used; or a refusal listing the fields. */
  const fieldNamer = (shape) => (name) => {
    const hit = shape.fields.find((f) => f.toLowerCase() === String(name ?? "").toLowerCase());
    if (!hit) throw new HostError(CODES.INVALID, `“${name}” is not a field of ${shape.name}; its fields are ${shape.fields.join(", ")}`);
    return hit;
  };

  const bareAddress = (address) => String(address).split("!").pop().replace(/\$/g, "");

  async function usedRangeOf(name) {
    return run(async (ctx) => {
      const ws = sheetOf(ctx, name);
      ws.load("name");
      const used = ws.getUsedRangeOrNullObject(true);
      used.load(["address", "isNullObject"]);
      await ctx.sync();
      return used.isNullObject ? null : bareAddress(used.address);
    });
  }

  /** Resolve "put this block at B2" into a concrete address. */
  async function describeTarget(sheet, address, matrix, { resize = true } = {}) {
    const ref = resolveRef(sheet, address);
    return run(async (ctx) => {
      const ws = sheetOf(ctx, ref.sheet);
      ws.load("name");
      await ctx.sync();
      let anchor;
      let parsed = null;
      if (ref.address) {
        parsed = parseRange(ref.address);
        anchor = parsed.start;
      } else {
        const used = ws.getUsedRangeOrNullObject(true);
        used.load(["address", "isNullObject"]);
        await ctx.sync();
        anchor = used.isNullObject ? { row: 1, col: 1 } : parseRange(used.address).start;
      }
      if (!resize) {
        const target = parsed ?? { start: anchor, end: anchor };
        const rows = target.end.row - target.start.row + 1;
        const cols = target.end.col - target.start.col + 1;
        return { sheet: ws.name, address: formatRange(target), rows, cols };
      }
      const rows = Math.max(matrix.length, 1);
      const cols = Math.max(widthOf(matrix), 1);
      if (parsed && (parsed.end.row > parsed.start.row || parsed.end.col > parsed.start.col)) {
        const addrRows = parsed.end.row - parsed.start.row + 1;
        const addrCols = parsed.end.col - parsed.start.col + 1;
        if (addrRows !== rows || addrCols !== cols) {
          throw new HostError(
            CODES.INVALID,
            `address ${ref.address} is ${addrRows}×${addrCols}, which does not match the ${rows}×${cols} block; pass top-left cell ${formatCell(parsed.start)} or match the range shape`,
          );
        }
      }
      const target = { start: anchor, end: { row: anchor.row + rows - 1, col: anchor.col + cols - 1 } };
      return { sheet: ws.name, address: formatRange(target), rows, cols };
    });
  }

  /** As wholeRows, for columns. */
  async function wholeColumns(ctx, ws, address, count) {
    if (count !== undefined && count !== null && (!Number.isInteger(count) || count <= 0)) {
      throw new HostError(CODES.INVALID, `count must be a positive integer, got ${count}`);
    }
    const at = ws.getRange(address);
    at.load(["columnIndex", "columnCount"]);
    await ctx.sync();
    const n = count ?? at.columnCount;
    return { range: ws.getRangeByIndexes(0, at.columnIndex, 1, n).getEntireColumn(), count: n };
  }

  /**
   * Split Office.js RangeAreas.addresses entries (e.g. ["'Sales, Q1'!A1:B5, C1:C5"]) into
   * { sheet, address } pairs without splitting inside single-quoted sheet names, carrying
   * the preceding area's sheet name forward to subsequent bare areas.
   */
  function parseAreaAddresses(addresses, defaultSheet) {
    const refs = [];
    for (const entry of addresses ?? []) {
      const text = String(entry);
      const parts = [];
      let start = 0;
      let inQuote = false;
      for (let i = 0; i < text.length; i++) {
        const ch = text[i];
        if (ch === "'") inQuote = !inQuote;
        else if (ch === "," && !inQuote) {
          parts.push(text.slice(start, i));
          start = i + 1;
        }
      }
      parts.push(text.slice(start));
      let currentSheet = defaultSheet;
      for (const raw of parts) {
        const trimmed = raw.trim();
        if (!trimmed) continue;
        const parsed = splitAddress(trimmed);
        if (parsed.sheet) currentSheet = parsed.sheet;
        refs.push({ sheet: parsed.sheet || currentSheet, address: parsed.address });
      }
    }
    return refs;
  }

  /** The comment on a cell, or a message the model can act on when there is none. */
  async function commentOn(ctx, ws, cell) {
    const comment = ctx.workbook.comments.getItemByCell(ws.getRange(cell));
    comment.load("id");
    try {
      await ctx.sync();
    } catch {
      throw new HostError(CODES.INVALID, `there is no comment on ${cell}`);
    }
    return comment;
  }

  /**
   * The whole rows an insert or delete is about: those the address covers, or `count`
   * rows starting at its first row when a count is given.
   */
  async function wholeRows(ctx, ws, address, count) {
    if (count !== undefined && count !== null && (!Number.isInteger(count) || count <= 0)) {
      throw new HostError(CODES.INVALID, `count must be a positive integer, got ${count}`);
    }
    const at = ws.getRange(address);
    at.load(["rowIndex", "rowCount"]);
    await ctx.sync();
    const n = count ?? at.rowCount;
    return { range: ws.getRangeByIndexes(at.rowIndex, 0, n, 1).getEntireRow(), count: n };
  }

  /** Whole-column/row ranges are refused: they are 1 048 576 cells of regret. */
  function guardAddress(address) {
    if (!address) return;
    const parsed = parseRange(address);
    if (parsed.entireColumn || parsed.entireRow) {
      throw new HostError(CODES.INVALID, `${address} is a whole ${parsed.entireColumn ? "column" : "row"}; name the used part instead (e.g. A1:A200)`);
    }
  }

  /** Every write/append requires a non-empty 2D array of rows so an omitted values arg never blanks a cell. */
  function guardValues(values, name = "values") {
    if (!Array.isArray(values) || !values.length) {
      throw new HostError(CODES.INVALID, `${name} must be a non-empty 2D array of rows, e.g. [["Region", "Sales"], ["North", 100]]`);
    }
    const rows = normaliseRows(values);
    const hasCell = rows.some((r) => r.length > 0 && r.some((c) => c !== undefined));
    if (!hasCell) {
      throw new HostError(CODES.INVALID, `${name} must be a non-empty 2D array of rows, e.g. [["Region", "Sales"], ["North", 100]]`);
    }
  }

  /** Excel sheet-name rules: 1–31 chars, none of : \ / ? * [ ], not starting/ending with ', not "History". Returns trimmed name. */
  function guardSheetName(name, { required = false } = {}) {
    if (name === undefined || name === null) {
      if (required) throw new HostError(CODES.INVALID, "sheet name is required (1–31 characters, none of : \\ / ? * [ ])");
      return undefined;
    }
    const s = String(name).trim();
    if (!s) throw new HostError(CODES.INVALID, "sheet name cannot be empty (use 1–31 characters, none of : \\ / ? * [ ])");
    if (s.length > 31) throw new HostError(CODES.INVALID, `sheet name “${clip(s, 36)}” is ${s.length} characters; Excel's limit is 31`);
    if (/[:\\/?*[\]]/.test(s)) throw new HostError(CODES.INVALID, `sheet name “${s}” contains a character Excel refuses (none of : \\ / ? * [ ] are allowed)`);
    if (s.startsWith("'") || s.endsWith("'")) throw new HostError(CODES.INVALID, `sheet name “${s}” cannot start or end with an apostrophe`);
    if (s.toLowerCase() === "history") throw new HostError(CODES.INVALID, 'sheet name “History” is reserved by Excel');
    return s;
  }

  /** Excel defined-name rules: 1–255 chars, starts with letter/_/\\, no spaces or illegal chars, not A1/R1C1/TRUE/FALSE. */
  function guardDefinedName(name) {
    if (typeof name !== "string" || !name.trim()) {
      throw new HostError(CODES.INVALID, "name must be a non-empty Excel defined name (e.g. TaxRate or Q1_Sales)");
    }
    const s = name.trim();
    if (s.length > 255) throw new HostError(CODES.INVALID, `defined name is ${s.length} characters; Excel's limit is 255`);
    if (!/^[A-Za-z_\\][A-Za-z0-9_.\\?]*$/.test(s)) {
      throw new HostError(CODES.INVALID, `“${clip(s, 30)}” is not a valid Excel defined name: start with a letter or underscore and use only letters, digits, underscores, or dots (no spaces or : / * [ ])`);
    }
    const upper = s.toUpperCase();
    if (upper === "TRUE" || upper === "FALSE" || upper === "C" || upper === "R") {
      throw new HostError(CODES.INVALID, `“${s}” is reserved by Excel and cannot be used as a defined name`);
    }
    const cellRef = /^([A-Za-z]{1,3})(\d{1,7})$/.exec(s);
    if (cellRef) {
      const col = columnToNumber(cellRef[1]);
      const row = Number(cellRef[2]);
      if (col >= 1 && col <= 16384 && row >= 1 && row <= 1048576) {
        throw new HostError(CODES.INVALID, `“${s}” looks like a cell reference; Excel defined names cannot match an A1 cell address`);
      }
    }
    if (/^R\d*C\d*$/i.test(s)) {
      throw new HostError(CODES.INVALID, `“${s}” looks like an R1C1 reference; choose a descriptive name like TaxRate`);
    }
  }

  const impl = {
    // ─────────────────────────────────────────────────────────────── reads
    async "excel.list_sheets"() {
      const list = await run(async (ctx) => {
        const sheets = ctx.workbook.worksheets;
        sheets.load("items/name,items/visibility");
        await ctx.sync();
        return sheets.items.map((s) => ({ name: s.name, visibility: s.visibility ?? "Visible" }));
      });
      const out = [];
      for (const s of list) {
        const used = await usedRangeOf(s.name);
        let rows = 0;
        let cols = 0;
        if (used) {
          const r = parseRange(used);
          rows = r.end.row - r.start.row + 1;
          cols = r.end.col - r.start.col + 1;
        }
        out.push({ name: s.name, used_range: used, rows, cols, visibility: s.visibility });
      }
      return { sheets: out.slice(0, 50) };
    },

    async "excel.read_range"(args = {}) {
      const { sheet, address } = args;
      const includeFormulas = asBoolean(args.include_formulas, "include_formulas") ?? true;
      guardAddress(address);
      const ref = resolveRef(sheet, address);
      return run(async (ctx) => {
        const ws = sheetOf(ctx, ref.sheet);
        ws.load("name");
        const range = ref.address ? ws.getRange(ref.address) : ws.getUsedRangeOrNullObject(true);
        range.load(["address", "rowCount", "columnCount", "rowIndex", "columnIndex", "isNullObject"]);
        await ctx.sync();
        if (range.isNullObject) return { sheet: ws.name, address: null, empty: true, values: [] };

        const rowCount = range.rowCount;
        const columnCount = range.columnCount;
        const truncated = rowCount * columnCount > LIMITS.readCells;
        let readRows = rowCount;
        let readCols = columnCount;
        if (truncated) {
          readCols = Math.min(columnCount, Math.max(1, Math.floor(Math.sqrt(LIMITS.readCells))));
          readRows = Math.min(rowCount, Math.max(1, Math.floor(LIMITS.readCells / readCols)));
        }
        const target = truncated ? ws.getRangeByIndexes(range.rowIndex, range.columnIndex, readRows, readCols) : range;
        const fProp = formulaProp(target);
        target.load(includeFormulas ? ["address", "values", fProp] : ["address", "values"]);
        await ctx.sync();

        const values = target.values;
        const different = [];
        if (includeFormulas) {
          const formulas = readFormulas(target);
          for (let r = 0; r < values.length; r++) {
            for (let c = 0; c < values[r].length; c++) {
              const f = formulas?.[r]?.[c];
              if (typeof f === "string" && f.startsWith("=") && f !== values[r][c]) {
                different.push({ cell: formatCell({ row: range.rowIndex + r + 1, col: range.columnIndex + c + 1 }), formula: f });
              }
            }
          }
        }
        const result = {
          sheet: ws.name,
          address: bareAddress(target.address),
          values,
          anchor: excelAnchor(ws.name, bareAddress(target.address)),
        };
        if (includeFormulas && different.length) result.formulas = different;
        if (truncated) {
          result.truncated = true;
          // Where the rest is: to the right only if columns were left out, below only if
          // rows were — and below starts at the range's own first column, not column A.
          const firstCol = numberToColumn(range.columnIndex + 1);
          const next = [];
          if (readCols < columnCount) next.push(`${ws.name}!${numberToColumn(range.columnIndex + readCols + 1)}${range.rowIndex + 1}`);
          if (readRows < rowCount) next.push(`${ws.name}!${firstCol}${range.rowIndex + readRows + 1}`);
          result.note = `${ws.name}!${bareAddress(target.address)} read, of a range that is ${rowCount}×${columnCount}; continue at ${next.join(" or ")}.`;
        }
        return result;
      });
    },

    async "excel.get_selection"() {
      const where = await run(async (ctx) => {
        const ws = ctx.workbook.worksheets.getActiveWorksheet();
        ws.load("name");
        let range = null;
        let areas = null;
        try {
          range = ctx.workbook.getSelectedRange();
          range.load(["address", "rowCount", "columnCount"]);
          await ctx.sync();
        } catch (err) {
          if (typeof ctx.workbook.getSelectedRanges !== "function") throw err;
          const multi = ctx.workbook.getSelectedRanges();
          ws.load("name");
          multi.load("address");
          await ctx.sync();
          const parsedAreas = parseAreaAddresses([multi.address], ws.name);
          if (!parsedAreas.length) return { sheet: ws.name, address: null };
          areas = parsedAreas.map((a) => a.address);
          range = ws.getRange(parsedAreas[0].address);
          range.load(["address", "rowCount", "columnCount"]);
          await ctx.sync();
        }
        let addr = bareAddress(range.address);
        const parsed = parseRange(addr);
        const fullSheet = range.rowCount >= 1048576 || range.columnCount >= 16384;
        if (parsed.entireRow || parsed.entireColumn || fullSheet) {
          const used = ws.getUsedRangeOrNullObject(true);
          used.load(["isNullObject", "address"]);
          await ctx.sync();
          if (used.isNullObject) return { sheet: ws.name, address: null };
          const hit = range.getIntersectionOrNullObject?.(used);
          if (hit) {
            hit.load(["isNullObject", "address"]);
            await ctx.sync();
            addr = hit.isNullObject ? null : bareAddress(hit.address);
          } else {
            const u = parseRange(bareAddress(used.address));
            addr = formatRange({
              start: {
                row: parsed.entireColumn || fullSheet ? u.start.row : parsed.start.row,
                col: parsed.entireRow || fullSheet ? u.start.col : parsed.start.col,
              },
              end: {
                row: parsed.entireColumn || fullSheet ? u.end.row : parsed.end.row,
                col: parsed.entireRow || fullSheet ? u.end.col : parsed.end.col,
              },
            });
          }
        }
        return { sheet: ws.name, address: addr, ...(areas ? { areas } : {}) };
      });
      if (!where.address) return { sheet: where.sheet, address: "", values: [], empty: true };
      const res = await impl["excel.read_range"]({ sheet: where.sheet, address: where.address, include_formulas: true });
      const topLeft = res.address ? formatCell(parseRange(res.address).start) : null;
      const topFormula = topLeft ? (res.formulas?.find((f) => f.cell === topLeft)?.formula ?? null) : null;
      return {
        ...res,
        ...(topFormula ? { formula: topFormula } : {}),
        ...(where.areas ? { areas: where.areas } : {}),
      };
    },

    async "excel.list_tables"(args = {}) {
      return run(async (ctx) => {
        if (args.sheet) {
          const ws = sheetOf(ctx, args.sheet);
          const tables = ws.tables;
          tables.load("items/name,items/showHeaders");
          await ctx.sync();
          return { sheet: ws.name, tables: tables.items.map((t) => ({ name: t.name, sheet: ws.name, has_headers: t.showHeaders })) };
        }
        const tables = ctx.workbook.tables;
        tables.load("items/name,items/showHeaders,items/worksheet/name");
        await ctx.sync();
        return {
          tables: tables.items.map((t) => ({ name: t.name, sheet: t.worksheet?.name ?? null, has_headers: t.showHeaders })),
        };
      });
    },

    async "excel.list_named_ranges"() {
      return run(async (ctx) => {
        const names = ctx.workbook.names;
        const own = (n) => n.visible === false || /^_xl(fn|pm|ws)\./i.test(n.name);
        try {
          names.load("items/name,items/formula,items/visible");
          await ctx.sync();
        } catch {
          names.load("items/name,items/formula");
          await ctx.sync();
        }
        const sheets = ctx.workbook.worksheets;
        sheets.load("items/name");
        await ctx.sync();
        // Excel keeps hidden names of its own — _xlfn.SEQUENCE once a sheet has used
        // SEQUENCE (=#NAME?, seen live 2026-12-01). Nobody made them; nobody sees them.
        const out = names.items
          .filter((n) => !own(n))
          .map((n) => ({ name: n.name, refers_to: n.formula }));
        const scoped = [];
        for (const ws of sheets.items) {
          if (ws.names?.load) {
            scoped.push(ws);
          }
        }
        if (scoped.length) {
          try {
            for (const ws of scoped) ws.names.load("items/name,items/formula,items/visible");
            await ctx.sync();
          } catch {
            for (const ws of scoped) ws.names.load("items/name,items/formula");
            await ctx.sync();
          }
          for (const ws of scoped) {
            for (const n of ws.names.items) {
              if (!own(n)) out.push({ name: n.name, refers_to: n.formula, scope: ws.name });
            }
          }
        }
        return { names: out };
      });
    },

    async "excel.search"(args = {}) {
      if (typeof args.query !== "string" || !args.query.length) {
        throw new HostError(CODES.INVALID, "search requires a non-empty query string");
      }
      const query = args.query.toLowerCase();
      const rawMax = args.max === undefined ? LIMITS.searchHits : Number(args.max);
      if (!Number.isFinite(rawMax) || rawMax < 1) {
        throw new HostError(CODES.INVALID, "max must be a positive integer");
      }
      const max = Math.min(Math.floor(rawMax), LIMITS.searchHits);
      const used = await usedRangeOf(args.sheet);
      if (!used) return { query: args.query, hits: [] };
      const parsed = parseRange(used);
      const cols = Math.max(1, parsed.end.col - parsed.start.col + 1);
      const totalRows = parsed.end.row - parsed.start.row + 1;
      const bandCols = Math.min(cols, 40);
      const bandRows = Math.max(1, Math.floor(LIMITS.readCells / bandCols));
      const maxCells = 25000;
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        const hits = [];
        let cellsScanned = 0;
        let maxRowReached = 0;
        let maxColReached = 0;
        let truncated = false;
        for (let rowOff = 0; rowOff < totalRows && hits.length < max; rowOff += bandRows) {
          const rLen = Math.min(bandRows, totalRows - rowOff);
          for (let colOff = 0; colOff < cols && hits.length < max; colOff += bandCols) {
            if (cellsScanned >= maxCells) {
              truncated = true;
              break;
            }
            const cLen = Math.min(bandCols, cols - colOff);
            const bandAddr = formatRange({
              start: { row: parsed.start.row + rowOff, col: parsed.start.col + colOff },
              end: { row: parsed.start.row + rowOff + rLen - 1, col: parsed.start.col + colOff + cLen - 1 },
            });
            const tile = ws.getRange(bandAddr);
            const fProp = formulaProp(tile);
            tile.load(["values", "text", fProp, "isNullObject"]);
            await ctx.sync();
            if (tile.isNullObject) continue;
            const vals = tile.values;
            const texts = tile.text;
            const fmls = readFormulas(tile);
            cellsScanned += rLen * cLen;
            maxRowReached = Math.max(maxRowReached, rowOff + vals.length);
            maxColReached = Math.max(maxColReached, colOff + (vals[0]?.length ?? 0));
            for (let r = 0; r < vals.length && hits.length < max; r++) {
              for (let c = 0; c < vals[r].length && hits.length < max; c++) {
                const v = vals[r][c];
                const t = texts?.[r]?.[c];
                const f = fmls?.[r]?.[c];
                const isFormula = typeof f === "string" && f.startsWith("=") && f !== v;
                const matchVal = v != null && String(v).toLowerCase().includes(query);
                const matchText = t != null && String(t).toLowerCase().includes(query);
                const matchFormula = isFormula && f.toLowerCase().includes(query);
                if (matchVal || matchText || matchFormula) {
                  const cell = formatCell({ row: parsed.start.row + rowOff + r, col: parsed.start.col + colOff + c });
                  hits.push({
                    cell,
                    value: v,
                    ...(isFormula ? { formula: f } : {}),
                  });
                }
              }
            }
          }
          if (truncated) break;
        }
        return {
          query: args.query,
          sheet: ws.name,
          hits,
          scanned: `${maxRowReached}×${maxColReached}`,
          ...(truncated ? { truncated: true } : {}),
        };
      });
    },

    async "excel.calculate"(args = {}) {
      if (args.address) guardAddress(args.address);
      const ref = resolveRef(args.sheet, args.address);
      return run(async (ctx) => {
        const app = ctx.workbook.application;
        if (!ref.address) {
          if (ref.sheet) {
            const ws = sheetOf(ctx, ref.sheet);
            if (typeof ws.calculate === "function") ws.calculate(true);
            else if (app?.calculate) app.calculate("Full");
            await ctx.sync();
            return { recalculated: true, sheet: ws.name };
          }
          if (app?.calculate) app.calculate("Full");
          await ctx.sync();
          return { recalculated: true };
        }
        if (app?.calculate) app.calculate("Full");
        await ctx.sync();
        const ws = sheetOf(ctx, ref.sheet);
        const range = ws.getRange(ref.address);
        range.load(["address", "rowCount", "columnCount", "rowIndex", "columnIndex"]);
        await ctx.sync();
        const truncated = range.rowCount * range.columnCount > LIMITS.readCells;
        const target = truncated
          ? (() => {
              const readCols = Math.min(range.columnCount, Math.max(1, Math.floor(Math.sqrt(LIMITS.readCells))));
              const readRows = Math.min(range.rowCount, Math.max(1, Math.floor(LIMITS.readCells / readCols)));
              return ws.getRangeByIndexes(range.rowIndex, range.columnIndex, readRows, readCols);
            })()
          : range;
        target.load(["address", "values"]);
        await ctx.sync();
        return {
          recalculated: true,
          sheet: ws.name,
          address: bareAddress(target.address),
          values: target.values,
          ...(truncated ? { truncated: true } : {}),
        };
      });
    },

    // ────────────────────────────────────────────────────────────── writes
    async "excel.write_range"(args = {}) {
      if (!args.address || !String(args.address).trim()) {
        throw new HostError(CODES.INVALID, "address is required (e.g. B2 or A1:C5)");
      }
      guardAddress(args.address);
      guardValues(args.values, args._valuesLabel ?? "values");
      const asText = asBoolean(args.as_text, "as_text") === true;
      const asFormulas = asBoolean(args.as_formulas, "as_formulas") === true;
      const matrix = toMatrix(args.values);
      if (matrix.length * widthOf(matrix) > LIMITS.writeCells) {
        throw new HostError(CODES.TOO_LARGE, `that is ${matrix.length * widthOf(matrix)} cells; the limit for one write is ${LIMITS.writeCells}`);
      }
      const where = await describeTarget(args.sheet, args.address, matrix);
      const start = parseRange(where.address).start;
      // Which "=" strings are formulas and which are text (docs/07 §4.2). A string that
      // reads as a formula is written as one; "=see the note" stays text, and as_text puts
      // everything into a cell as text, for a value copied out of a document that must not
      // start calculating.
      const formulas = []; // {r, c, formula}
      const textCells = [];
      if (!asFormulas) {
        matrix.forEach((row, r) =>
          row.forEach((value, c) => {
            if (typeof value !== "string" || !value.startsWith("=")) return;
            if (!asText && looksLikeFormula(value)) formulas.push({ r, c, formula: value });
            else textCells.push(formatCell({ row: start.row + r, col: start.col + c }));
          }),
        );
      }
      const local = (asFormulas ? matrix.flat() : formulas.map((f) => f.formula)).find(localSeparatorIn);
      if (local) {
        throw new HostError(CODES.INVALID, `${clip(local, 80)} has ";" between arguments, which is how a non-English Excel displays a formula. Write formulas in English syntax — commas between arguments and English function names, e.g. =SUM(A1,B1) — and Excel shows them in the user's own language.`);
      }
      const spill = await spillInTheWay(where.sheet, where.address);
      if (spill) {
        const over = spill.extent ? `, which fills ${spill.extent}` : "";
        throw new HostError(CODES.INVALID, `${where.sheet}!${spill.cell} is filled by the array formula in ${spill.anchor}${over}. Writing there would break that formula (#SPILL!). Change the formula in ${spill.anchor} instead, or write outside ${spill.extent ?? "its results"}.`);
      }
      await run(async (ctx) => {
        const ws = ctx.workbook.worksheets.getItem(where.sheet);
        const range = ws.getRange(where.address);
        if (asFormulas) {
          setFormulas(range, matrix);
        } else {
          // Excel reads any string that starts with "=" as a formula, whichever property it
          // is assigned to, so text — copied from a document, a name, a note — is marked
          // with the apostrophe, Excel's own way of saying "this is text". Mixed formula
          // cells are queued in the same ctx.sync() batch so the write is atomic.
          const over = new Set(formulas.map((f) => `${f.r},${f.c}`));
          range.values = matrix.map((row, r) => row.map((value, c) => (over.has(`${r},${c}`) ? null : asLiteral(value, { forceText: asText }))));
          for (const f of formulas) setFormulas(range.getCell(f.r, f.c), [[f.formula]]);
        }
        await ctx.sync();
      });
      const tooNarrow = await narrowColumns(where.sheet, where.address);
      return {
        sheet: where.sheet,
        address: where.address,
        cells: matrix.length * widthOf(matrix),
        anchor: excelAnchor(where.sheet, where.address),
        // The cells that became formulas, named: the model cannot see the sheet, and a
        // total that stayed text is the failure this answers (live, 2026-12-01).
        ...(formulas.length ? { formula_cells: formulas.map((f) => formatCell({ row: start.row + f.r, col: start.col + f.c })) } : {}),
        ...(textCells.length ? { text_cells: textCells.slice(0, 20), note: textNotFormulas(textCells.length, textCells) } : {}),
        ...(tooNarrow ? { too_narrow: tooNarrow } : {}),
      };
    },

    async "excel.write_formulas"(args = {}) {
      return impl["excel.write_range"]({ ...args, values: args.formulas, _valuesLabel: "formulas", as_formulas: true });
    },

    async "excel.append_rows"(args = {}) {
      guardValues(args.values, "values");
      const matrix = toMatrix(args.values);
      if (matrix.length * widthOf(matrix) > LIMITS.writeCells) {
        throw new HostError(CODES.TOO_LARGE, `that is ${matrix.length * widthOf(matrix)} cells; the limit for one write is ${LIMITS.writeCells}`);
      }
      if (args.table) {
        const local = matrix.flat().find((v) => typeof v === "string" && looksLikeFormula(v) && localSeparatorIn(v));
        if (local) {
          throw new HostError(CODES.INVALID, `${clip(local, 80)} has ";" between arguments, which is how a non-English Excel displays a formula. Write formulas in English syntax — commas between arguments and English function names, e.g. =SUM(A1,B1) — and Excel shows them in the user's own language.`);
        }
        const safeMatrix = matrix.map((row) =>
          row.map((v) => (typeof v === "string" && looksLikeFormula(v) ? v : asLiteral(v))),
        );
        const info = await run(async (ctx) => {
          const { table } = await tableOf(ctx, args);
          table.load(["name", "worksheet/name"]);
          table.rows.add(null, safeMatrix);
          await ctx.sync();
          // The rows are in; a number too wide for its column shows as #### from here on.
          const body = table.getDataBodyRange();
          body.load("address");
          await ctx.sync();
          return { table: table.name, wsName: table.worksheet?.name ?? args.sheet, bodyAddr: bareAddress(body.address) };
        });
        const tooNarrow = info.wsName ? await narrowColumns(info.wsName, info.bodyAddr) : null;
        return { table: info.table, appended: matrix.length, ...(tooNarrow ? { too_narrow: tooNarrow, address: info.bodyAddr } : {}) };
      }
      const used = await usedRangeOf(args.sheet);
      const parsed = used ? parseRange(used) : null;
      const startRow = parsed ? parsed.end.row + 1 : 1;
      const startCol = parsed ? parsed.start.col : 1;
      const anchor = formatCell({ row: startRow, col: startCol });
      const res = await impl["excel.write_range"]({ sheet: args.sheet, address: anchor, values: matrix });
      return { ...res, appended: matrix.length, anchor_cell: anchor };
    },

    async "excel.clear_range"(args = {}) {
      if (!args.address || !String(args.address).trim()) {
        throw new HostError(CODES.INVALID, "address is required (e.g. A1:C10)");
      }
      guardAddress(args.address);
      const type = String(args.clear_type ?? "contents").toLowerCase();
      const CLEAR_MAP = { contents: "Contents", formats: "Formats", all: "All" };
      const applyTo = CLEAR_MAP[type];
      if (!applyTo) {
        throw new HostError(CODES.INVALID, `clear_type must be contents, formats, or all; got “${args.clear_type}”`);
      }
      const ref = resolveRef(args.sheet, args.address);
      return run(async (ctx) => {
        const ws = sheetOf(ctx, ref.sheet);
        const range = ws.getRange(ref.address);
        range.clear(applyTo);
        range.load("address");
        await ctx.sync();
        return { sheet: ws.name, address: bareAddress(range.address), cleared: type };
      });
    },

    async "excel.format_range"(args = {}) {
      if (!args.address || !String(args.address).trim()) {
        throw new HostError(CODES.INVALID, "address is required (e.g. A1:D1)");
      }
      guardAddress(args.address);
      const ref = resolveRef(args.sheet, args.address);
      // Every formatting argument is validated before anything is written so a refusal
      // never leaves the range half-formatted and mis-typed arguments are never silently dropped.
      const bold = asBoolean(args.bold, "bold");
      const italic = asBoolean(args.italic, "italic");
      const wrapText = asBoolean(args.wrap_text, "wrap_text");
      const fill = normaliseColour(args.fill, "fill", { none: true });
      const fontColour = normaliseColour(args.font_color, "font_color");
      let fontSize;
      if (args.font_size !== undefined && args.font_size !== null && args.font_size !== "") {
        fontSize = typeof args.font_size === "string" ? Number(args.font_size.trim()) : args.font_size;
        if (typeof fontSize !== "number" || !Number.isFinite(fontSize) || fontSize < 1 || fontSize > 96) {
          throw new HostError(CODES.INVALID, `font_size is a number of points between 1 and 96, and “${clip(args.font_size, 20)}” is not`);
        }
      }
      let numberFormat;
      if (args.number_format !== undefined && args.number_format !== null) {
        numberFormat = validateNumberFormat(args.number_format, "number_format");
      }
      let alignment;
      if (args.horizontal_alignment !== undefined && args.horizontal_alignment !== null && args.horizontal_alignment !== "") {
        const ALIGN = {
          general: "General",
          left: "Left",
          center: "Center",
          centre: "Center",
          right: "Right",
          fill: "Fill",
          justify: "Justify",
          centeracrossselection: "CenterAcrossSelection",
          distributed: "Distributed",
        };
        alignment = typeof args.horizontal_alignment === "string" ? ALIGN[args.horizontal_alignment.trim().toLowerCase()] : null;
        if (!alignment) {
          throw new HostError(CODES.INVALID, `horizontal_alignment must be Left, Center, or Right, and “${clip(args.horizontal_alignment, 20)}” is not`);
        }
      }
      const changed = [];
      let resolvedSheet = ref.sheet;
      await run(async (ctx) => {
        const ws = sheetOf(ctx, ref.sheet);
        const range = ws.getRange(ref.address);
        if (numberFormat !== undefined && !Array.isArray(numberFormat)) {
          range.load(["rowCount", "columnCount"]);
          await ctx.sync();
        }
        if (bold !== undefined) { range.format.font.bold = bold; changed.push("bold"); }
        if (italic !== undefined) { range.format.font.italic = italic; changed.push("italic"); }
        if (fontSize !== undefined) { range.format.font.size = fontSize; changed.push("font size"); }
        if (numberFormat !== undefined) {
          range.numberFormat = toNumberFormatMatrix(numberFormat, range.rowCount, range.columnCount);
          changed.push("number format");
        }
        if (fill === "none") { range.format.fill.clear(); changed.push("fill"); }
        else if (fill) { range.format.fill.color = fill; changed.push("fill"); }
        if (fontColour) { range.format.font.color = fontColour; changed.push("font colour"); }
        if (wrapText !== undefined) { range.format.wrapText = wrapText; changed.push("wrap"); }
        if (alignment) { range.format.horizontalAlignment = alignment; changed.push("alignment"); }
        await ctx.sync();
        resolvedSheet = ws.name;
      });
      return { sheet: resolvedSheet, address: bareAddress(ref.address), changed };
    },

    async "excel.set_number_format"(args = {}) {
      if (!args.address || !String(args.address).trim()) {
        throw new HostError(CODES.INVALID, "address is required (e.g. B2:B20)");
      }
      guardAddress(args.address);
      const fmt = validateNumberFormat(args.format, "format");
      const ref = resolveRef(args.sheet, args.address);
      const info = await run(async (ctx) => {
        const ws = sheetOf(ctx, ref.sheet);
        const range = ws.getRange(ref.address);
        range.load(["address", "rowCount", "columnCount"]);
        await ctx.sync();
        range.numberFormat = toNumberFormatMatrix(fmt, range.rowCount, range.columnCount);
        await ctx.sync();
        return { sheet: ws.name, address: bareAddress(range.address) };
      });
      // A format that needs more room than the column has shows ####, not a number.
      const tooNarrow = await narrowColumns(info.sheet, info.address);
      return { sheet: info.sheet, address: info.address, format: args.format, ...(tooNarrow ? { too_narrow: tooNarrow } : {}) };
    },

    // ─────────────────────────────────────────────────────────── structure
    async "excel.add_sheet"(args = {}) {
      const sheetName = guardSheetName(args.name, { required: false });
      const activate = asBoolean(args.activate, "activate") === true;
      return run(async (ctx) => {
        const ws = ctx.workbook.worksheets.add(sheetName);
        ws.load("name");
        await ctx.sync();
        if (activate) { ws.activate(); await ctx.sync(); }
        return { sheet: ws.name };
      });
    },

    async "excel.read_cell"(args = {}) {
      if (!args.cell || !String(args.cell).trim()) {
        throw new HostError(CODES.INVALID, "cell is required (e.g. C7)");
      }
      const ref = resolveRef(args.sheet, args.cell);
      const parsed = parseRange(ref.address);
      if (parsed.entireRow || parsed.entireColumn || parsed.start.row !== parsed.end.row || parsed.start.col !== parsed.end.col) {
        throw new HostError(CODES.INVALID, `${args.cell} is not a single cell; use excel.read_range for multi-cell ranges`);
      }
      return run(async (ctx) => {
        const ws = sheetOf(ctx, ref.sheet);
        const range = ws.getRange(ref.address);
        const fProp = formulaProp(range);
        range.load(["address", "values", fProp, "text", "numberFormat"]);
        await ctx.sync();
        const value = range.values?.[0]?.[0] ?? null;
        const formula = readFormulas(range)?.[0]?.[0];
        const format = range.numberFormat;
        return {
          sheet: ws.name,
          cell: bareAddress(range.address),
          value,
          text: range.text?.[0]?.[0] ?? "",
          formula: typeof formula === "string" && formula.startsWith("=") && formula !== value ? formula : null,
          number_format: Array.isArray(format) ? format[0]?.[0] : format,
        };
      });
    },

    async "excel.snapshot"(args = {}) {
      const rawBudget = args.budget === undefined ? 1200 : Number(args.budget);
      const budgetTokens = Number.isFinite(rawBudget) ? Math.max(200, Math.min(rawBudget, 4000)) : 1200;
      const snap = await snapshot({ budgetTokens });
      return { snapshot: snap.text, truncated: Boolean(snap.data?.trimmed) };
    },
  };

  // The verbs used less often — pivots, slicers, rules, goal seek and the like — are in
  // extra.js and arrive the first time one of them is called: they are a third of this
  // adapter, and a pane that only reads and writes cells never needs them.
  let extra = null;
  // One verb calling another does not care which file it is in.
  const every = new Proxy(impl, { get: (base, name) => base[name] ?? extra?.[name] });
  const loadExtra = async () => (extra ??= (await import("./extra.js")).extraVerbs(helpers()));
  const helpers = () => ({ Excel, run, sheetOf, tableOf, pivotOf, describePivot, fieldNamer, bareAddress, usedRangeOf, describeTarget, wholeColumns, splitAddress, resolveRef, parseAreaAddresses, commentOn, wholeRows, guardAddress, guardValues, guardSheetName, guardDefinedName, impl: every, aggregation, summaryName, ERROR_VALUE, CHART_TYPES, chartType, LIMITS, SPILL_CHECK_CELLS, normaliseRows, toMatrix, widthOf, asLiteral, NEEDS_TEXT_ESCAPE, formulaProp, readFormulas, restoreCell, setFormulas, localSeparatorIn, spillInTheWay });

  async function execute({ verb, args = {} }) {
    let fn = impl[verb];
    if (!fn && EXTRA_VERBS.has(verb)) {
      fn = (await loadExtra())[verb];
    }
    if (!fn) throw new HostError(CODES.UNSUPPORTED, `${verb} is not implemented for Excel in this build`);
    const reads = VERBS[verb]?.risk === "read";
    // Nothing written into a workbook may make Excel fetch something from outside it
    // (core/external.js): excel.evaluate writes its formula to a scratch sheet and
    // recalculates, so it MUST pass the same fence even in read-only mode.
    if (!reads || verb === "excel.evaluate") refuseExternalWrite({ host: "excel", verb, args });
    // A read that follows a change must see what the change did to the formulas that
    // depend on it, or the model reasons from yesterday's numbers.
    const calculation = reads && unsettled && verb !== "excel.calculate" ? await settle() : null;
    if (verb === "excel.calculate") unsettled = false;
    let result;
    try {
      result = await fn(args);
    } catch (error) {
      // Anything that reaches here is a HostError: an argument that would not parse, a range
      // that is not there, or a host that refused. A bare Error would give the model no code to
      // repair against and the pane no sentence to show.
      throw asHostError(error);
    } finally {
      // Even a change that failed half-way may have written something.
      if (!reads) unsettled = true;
    }
    // The adapter owns its version counter: every mutating execute moves it, once.
    // Doing this at the call sites meant the auto-apply path forgot, and a document
    // that had just been written to looked unchanged to the drift detector.
    if (VERBS[verb] && !reads) version += 1;
    if (calculation && result && typeof result === "object" && !Array.isArray(result)) return { ...result, calculation };
    return result;
  }

  /** Before-state for the inverse operation. */
  /** The undo of a creation, now that the result says what was created; undefined otherwise. */
  function completeInverse(change) {
    const made = CREATED[change.verb];
    if (!made) return undefined;
    const name = change.result?.[made.key];
    if (!name) return null;
    if (made.argKey) return { verb: made.undo, args: { [made.argKey]: name } };
    return { verb: made.undo, args: { sheet: change.result.sheet ?? change.args?.sheet, [made.key]: name } };
  }

  // The before-state for undo is read by inverse.js, which arrives with the first change.
  let inverse = null;
  async function captureInverse(change) {
    await loadExtra(); // what was there before is read with the verbs themselves
    inverse ??= (await import("./inverse.js")).inverseFor({ ...helpers(), CREATED, AGGREGATIONS });
    // asHostError: reading the before-state parses the same arguments the verb did, so an
    // argument that would not parse is a coded HostError here too — a bare Error out of the
    // undo path is what the pane shows when it has no idea what to say.
    try {
      return await inverse(change);
    } catch (error) {
      throw asHostError(error);
    }
  }

  /** Is an "additive" verb really additive here? */
  async function probeAdditive(verb, args) {
    const existing = await run(async (ctx) => {
      const sheets = ctx.workbook.worksheets;
      sheets.load("items/name");
      await ctx.sync();
      return sheets.items.map((s) => s.name);
    });
    const hasSheet = (n) => existing.some((s) => s.toLowerCase() === String(n ?? "").trim().toLowerCase());
    if (verb === "excel.add_sheet") return { empty: !hasSheet(args.name) };
    if (verb === "excel.duplicate_sheet") return { empty: !hasSheet(args.new_name) };
    if (verb === "excel.create_table") {
      const ref = resolveRef(args.sheet, args.address);
      const tables = await impl["excel.list_tables"]({ sheet: ref.sheet });
      return { empty: tables.tables.length === 0 };
    }
    return { empty: true };
  }

  async function navigate(anchor) {
    const parsed = parseAnchor(anchor);
    if (!parsed || parsed.kind !== "excel" || (!parsed.sheet && !parsed.address)) return;
    const rawRest = String(anchor).slice("excel:".length);
    const rawBang = rawRest.lastIndexOf("!");
    const rawSheet = (rawBang === -1 ? rawRest : rawRest.slice(0, rawBang)).replace(/^'(.*)'$/, "$1").replace(/''/g, "'");
    await run(async (ctx) => {
      let ws;
      if (!parsed.sheet) {
        ws = ctx.workbook.worksheets.getActiveWorksheet();
        ws.load("visibility");
        await ctx.sync();
      } else if (typeof ctx.workbook.worksheets.getItemOrNullObject === "function") {
        ws = ctx.workbook.worksheets.getItemOrNullObject(parsed.sheet);
        ws.load(["isNullObject", "visibility"]);
        await ctx.sync();
        if (ws.isNullObject && rawSheet !== parsed.sheet) {
          ws = ctx.workbook.worksheets.getItemOrNullObject(rawSheet);
          ws.load(["isNullObject", "visibility"]);
          await ctx.sync();
        }
        if (ws.isNullObject) return;
      } else {
        ws = ctx.workbook.worksheets.getItem(parsed.sheet);
        ws.load("visibility");
        await ctx.sync();
      }
      if (ws.visibility && ws.visibility !== "Visible") return;
      ws.activate();
      if (parsed.address) ws.getRange(parsed.address).select(); // a citation of a whole sheet just goes there
      await ctx.sync();
    });
  }

  /**
   * What is selected right now, for the chip in the composer: cheap, and null when the
   * selection is not a range (a chart, a shape).
   */
  async function selection() {
    try {
      return await run(async (ctx) => {
        const range = ctx.workbook.getSelectedRange();
        const ws = ctx.workbook.worksheets.getActiveWorksheet();
        range.load(["address", "rowCount", "columnCount"]);
        ws.load("name");
        await ctx.sync();
        const cells = range.rowCount * range.columnCount;
        const address = bareAddress(range.address);
        let formula = null;
        if (cells === 1) {
          const fProp = formulaProp(range);
          range.load([fProp, "values"]);
          await ctx.sync();
          const f = readFormulas(range)?.[0]?.[0];
          const v = range.values?.[0]?.[0];
          if (typeof f === "string" && f.startsWith("=") && f !== v) formula = f;
        }
        return { label: `${ws.name}!${address}`, sheet: ws.name, address, cells, formula, detail: cells === 1 ? (formula ? "formula" : "1 cell") : `${range.rowCount}×${range.columnCount}` };
      });
    } catch {
      return null;
    }
  }

  /** The parts of the workbook a person can name with @ (core/context-hints.js). */
  async function mentionables() {
    const sheets = (await impl["excel.list_sheets"]()).sheets;
    const tables = [];
    for (const sheet of sheets.slice(0, 20)) {
      try {
        for (const t of (await impl["excel.list_tables"]({ sheet: sheet.name })).tables) tables.push({ name: t.name, sheet: sheet.name });
      } catch { /* tables are not available in this build */ }
    }
    const names = await impl["excel.list_named_ranges"]().then((r) => r.names).catch(() => []);
    return { sheets, tables, names };
  }

  /** The little bit of the document preflight needs (docs/12 §5). */
  async function facts() {
    const sheets = await impl["excel.list_sheets"]();
    return {
      // `sheets` stays a list of names: preflight depends on it. The shapes are what the
      // fingerprint needs, so the two live side by side rather than in two reads.
      sheets: sheets.sheets.map((s) => s.name),
      sheetShapes: sheets.sheets.map((s) => ({ name: s.name, used: s.used_range ?? null })),
    };
  }

  async function capabilities() {
    const sheets = await impl["excel.list_sheets"]();
    const cells = sheets.sheets.reduce((n, s) => n + s.rows * s.cols, 0);
    return {
      kind: "excel",
      requirements: { ExcelApi: "1.1" },
      documentId: docIdFrom(sheetUrl),
      url: sheetUrl,
      readOnly: false,
      size: { unit: "cells", value: cells },
      limits: { maxRead: LIMITS.readCells, maxWrite: LIMITS.writeCells },
      sheets: sheets.sheets.map((s) => s.name),
    };
  }

  async function snapshot({ budgetTokens = 1200, includeSelection = true } = {}) {
    const sheets = await impl["excel.list_sheets"]();
    let manual = false;
    const active = await run(async (ctx) => {
      const ws = ctx.workbook.worksheets.getActiveWorksheet();
      ws.load("name");
      await ctx.sync();
      const app = ctx.workbook.application;
      if (app?.load) {
        try {
          app.load("calculationMode");
          await ctx.sync();
          manual = app.calculationMode === "Manual";
        } catch { /* ExcelApi < 1.9 */ }
      }
      return ws.name;
    });
    const culture = await localeOf();
    let selection = null;
    if (includeSelection) {
      try {
        const sel = await impl["excel.get_selection"]();
        selection = { sheet: sel.sheet, address: sel.address, values: sel.values.slice(0, 30).map((r) => r.slice(0, 12)) };
      } catch { /* no selection */ }
    }
    const names = await impl["excel.list_named_ranges"]().catch(() => ({ names: [] }));
    const allTables = await impl["excel.list_tables"]().then((r) => r.tables).catch(() => []);
    const chartsBySheet = await run(async (ctx) => {
      const wsList = ctx.workbook.worksheets;
      wsList.load("items/name");
      await ctx.sync();
      const loaded = [];
      for (const w of wsList.items) {
        if (w.charts?.load) {
          w.charts.load("items/name");
          loaded.push(w);
        }
      }
      if (loaded.length) await ctx.sync();
      const map = new Map();
      for (const w of loaded) map.set(w.name, w.charts.items.length);
      return map;
    }).catch(() => new Map());
    const data = {
      title: sheetUrl ? sheetUrl.split("/").pop() : "workbook",
      sheetNames: sheets.sheets.map((s) => s.name),
      outline: sheets.sheets.map((s) => ({
        name: s.name,
        used: s.used_range,
        tables: allTables.filter((t) => t.sheet === s.name).map((t) => t.name),
        charts: chartsBySheet.get(s.name) ?? 0,
        active: s.name === active,
      })),
      namedRanges: names.names.map((n) => n.name),
      selection,
      calculation: manual ? "manual" : "automatic",
      // Only worth the model's attention when it differs from how the tools speak.
      locale: culture && culture.decimal && culture.decimal !== "." ? culture : null,
      size: { unit: "cells", value: sheets.sheets.reduce((n, s) => n + s.rows * s.cols, 0) },
    };
    const fitted = fitToBudget(data, { budgetTokens, render: (d) => snapshotText("excel", d) });
    return fitted;
  }

  return {
    kind: "excel",
    sheetUrl,
    capabilities,
    facts,
    snapshot,
    selection,
    mentionables,
    execute,
    captureInverse,
    completeInverse,
    probeAdditive,
    navigate,
    preview: (change) => change.preview,
    version: () => version,
    bumpVersion: () => (version += 1),
    withLock(fn) {
      const next = queue.then(fn, fn);
      queue = next.catch(() => {});
      return next;
    },
    /** test hook */
    __impl: impl,
    // The verbs in extra.js, and the names execute() expects to find there: a test
    // compares the two, so a verb cannot be moved without being declared.
    __extra: loadExtra,
    __extraNames: EXTRA_VERBS,
  };
}

function docIdFrom(url) {
  const base = String(url ?? "untitled");
  let h = 0x811c9dc5;
  for (let i = 0; i < base.length; i++) {
    h ^= base.charCodeAt(i);
    h = Math.imul(h, 0x01000193) >>> 0;
  }
  return `doc_${h.toString(36)}`;
}

export { parseRange, formatRange, formatCell, columnToNumber, numberToColumn };
