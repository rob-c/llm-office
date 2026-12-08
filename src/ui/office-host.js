// The document side, kept behind one object so nothing else in the pane has to know
// whether Office is there or which host app is open.
//
// At runtime, Office.js exposes host-specific APIs (`Excel.run`, `Word.run`) inside those
// desktop and web apps without requiring host-specific <Requirements> in the manifest, so
// the single unified manifest keeps working across Excel, Word and PowerPoint while Excel
// gets real range/formula/table/formatting operations instead of single-cell plain text.

const TIMEOUT_MS = 12000;
const MAX_READ_ROWS = 100;
const MAX_READ_COLS = 30;
const MAX_FORMAT_CELLS = 5000;
const MAX_WORD_CHARS = 8000;

/** Race an Office host `run()` promise against a timeout so modal/formula-edit states never hang a turn. */
function withRunTimeout(promise) {
  let timer;
  return Promise.race([
    promise,
    new Promise((_, reject) => {
      timer = setTimeout(() => reject(new Error("the document did not answer in time")), TIMEOUT_MS);
    }),
  ]).finally(() => clearTimeout(timer));
}

/** Promise wrapper for Office's callback style, with a timeout so a stuck host cannot hang a turn. */
function call(fn) {
  return new Promise((resolve, reject) => {
    let done = false;
    // The timer is cleared on every settle below, so it cannot fire after an answer has arrived.
    const timer = setTimeout(() => {
      done = true;
      reject(new Error("the document did not answer in time"));
    }, TIMEOUT_MS);
    try {
      fn((result) => {
        if (done) return;
        done = true;
        clearTimeout(timer);
        if (result?.status === "succeeded") resolve(result);
        else reject(new Error(result?.error?.message || "the document refused the request"));
      });
    } catch (error) {
      if (done) return;
      done = true;
      clearTimeout(timer);
      reject(error);
    }
  });
}

/** Normalize a scalar, 1D array or jagged 2D array into a strict rectangular 2D array for Excel. */
export function normalizeMatrix(input) {
  let rawRows;
  if (Array.isArray(input)) {
    if (!input.length) throw new Error("values must be a non-empty 2D array of rows");
    rawRows = Array.isArray(input[0]) ? input : [input];
  } else if (input != null) {
    rawRows = [[input]];
  } else {
    throw new Error("values must be a non-empty 2D array of rows");
  }

  let cols = 0;
  for (const row of rawRows) {
    const len = Array.isArray(row) ? row.length : 1;
    if (len > cols) cols = len;
  }
  if (cols === 0) throw new Error("values must contain at least one cell");

  const matrix = rawRows.map((row) => {
    const cells = Array.isArray(row) ? row : [row];
    const out = [];
    for (let c = 0; c < cols; c += 1) {
      const value = c < cells.length ? cells[c] : "";
      if (value == null) out.push("");
      else if (typeof value === "number" || typeof value === "boolean" || typeof value === "string") out.push(value);
      else out.push(JSON.stringify(value));
    }
    return out;
  });
  return { matrix, rows: matrix.length, cols };
}

/** Coerce plain finite numeric strings (not formulas, leading-zero codes, or 16+ digit IDs) to numbers. */
function maybeNumber(cell) {
  const trimmed = cell.trim();
  if (!trimmed || trimmed.startsWith("=")) return cell;
  if (/^-?(?:0|[1-9]\d*)(?:\.\d+)?$/.test(trimmed)) {
    if (trimmed.replace(/[-.]/g, "").length > 15) return cell;
    return Number(trimmed);
  }
  return cell;
}

/** Escape decorative `=` strings (e.g. "=== Notes ===") so Excel `target.formulas` writes literal text. */
function sanitizeFormulaCell(cell) {
  if (typeof cell !== "string" || !cell.startsWith("=")) return cell;
  const body = cell.slice(1).trim();
  if (!body || body.startsWith("=")) return `'${cell}`;
  return cell;
}

/**
 * Parse text passed to `insert_text` when running in Excel. Tab- or newline-separated rows
 * become a 2D cell matrix so tables never collapse into a single cell.
 */
export function parseTextForExcel(text) {
  const normalized = String(text ?? "").replace(/\r\n/g, "\n").replace(/\r/g, "\n");
  const lines = normalized.split("\n");
  while (lines.length > 1 && lines[lines.length - 1] === "") lines.pop();
  const hasTabs = lines.some((line) => line.includes("\t"));
  if (lines.length === 1 && !hasTabs) {
    return { isTable: false, matrix: [[maybeNumber(lines[0])]], rows: 1, cols: 1 };
  }
  const rawRows = lines.map((line) => (hasTabs ? line.split("\t").map(maybeNumber) : [maybeNumber(line)]));
  const { matrix, rows, cols } = normalizeMatrix(rawRows);
  return { isTable: true, matrix, rows, cols };
}

/** Format a 2D array of Excel cell values as clean tab-separated plain text. */
export function formatMatrixAsTsv(values) {
  if (!Array.isArray(values)) return String(values ?? "");
  return values
    .map((row) => (Array.isArray(row) ? row.map((cell) => (cell == null ? "" : String(cell))).join("\t") : String(row ?? "")))
    .join("\n");
}

/** Split `"Sheet Name!A1:B10"` into `{ sheet, range }`, preferring `explicitSheet` if given. */
export function splitSheetRange(rangeAddress, explicitSheet = "") {
  const rawRange = String(rangeAddress ?? "").trim();
  const sheet = String(explicitSheet ?? "").trim();
  if (!rawRange || !rawRange.includes("!")) return { sheet, range: rawRange };
  const bang = rawRange.lastIndexOf("!");
  let parsedSheet = rawRange.slice(0, bang).trim();
  if (parsedSheet.startsWith("'") && parsedSheet.endsWith("'") && parsedSheet.length >= 2) {
    parsedSheet = parsedSheet.slice(1, -1).replaceAll("''", "'");
  }
  return { sheet: sheet || parsedSheet, range: rawRange.slice(bang + 1).trim() };
}

function detectHostKind(office, hostInfo, globals) {
  const raw = String(hostInfo?.host ?? office?.context?.host ?? "").toLowerCase();
  if (raw === "excel" || (!raw && typeof globals.Excel?.run === "function")) return "excel";
  if (raw === "word" || (!raw && typeof globals.Word?.run === "function")) return "word";
  if (raw === "powerpoint" || (!raw && typeof globals.PowerPoint?.run === "function")) return "powerpoint";
  return office?.context?.document ? "generic" : "none";
}

/**
 * The name of the sheet a range is on, as a person would read it: the host's own answer, or the
 * sheet the caller asked for when the host did not say (a range in a workbook with no worksheet
 * name is a host quirk, not a reason to fail).
 */
function sheetNameOf(range, asked = "") {
  return range.worksheet?.name || asked;
}

function worksheetFor(workbook, sheetName) {
  return sheetName ? workbook.worksheets.getItem(sheetName) : workbook.worksheets.getActiveWorksheet();
}

const BORDER_EDGES = ["EdgeTop", "EdgeBottom", "EdgeLeft", "EdgeRight", "InsideHorizontal", "InsideVertical"];

/**
 * @param {object} [office] the Office global (injected in tests)
 * @param {object} [options]
 * @param {object} [options.hostInfo] result of Office.onReady()
 * @param {object} [options.Excel]    Excel global (injected in tests)
 * @param {object} [options.Word]     Word global (injected in tests)
 */
export function createOfficeHost(office = globalThis.Office, options = {}) {
  const document = office?.context?.document;
  const Common = office?.CoercionType?.Text ? office.CoercionType : null;
  const ExcelApi = options.Excel ?? globalThis.Excel ?? null;
  const WordApi = options.Word ?? globalThis.Word ?? null;
  // PowerPoint's API is only used to recognise the host: there are no slide tools here, but a
  // pane that says "none" because it is in PowerPoint would be wrong about where it is.
  const PowerPointApi = options.PowerPoint ?? globalThis.PowerPoint ?? null;
  const kind = detectHostKind(office, options.hostInfo, { Excel: ExcelApi, Word: WordApi, PowerPoint: PowerPointApi });
  const hasExcel = kind === "excel" && typeof ExcelApi?.run === "function";
  const hasWord = kind === "word" && typeof WordApi?.run === "function";
  const hasPowerPoint = kind === "powerpoint" && typeof PowerPointApi?.run === "function";
  const available = Boolean((document && Common) || hasExcel || hasWord || hasPowerPoint);
  const runExcel = (callback) => withRunTimeout(ExcelApi.run(callback));
  const runWord = (callback) => withRunTimeout(WordApi.run(callback));

  async function readSelectionCommon() {
    if (!document || !Common) return { text: "", available: false };
    const result = await call((done) => document.getSelectedDataAsync(Common.Text, { valueFormat: "unformatted" }, done));
    return { text: String(result.value ?? ""), available: true };
  }

  async function insertTextCommon(text) {
    if (!document || !Common) throw new Error("no Office document is open: there is nowhere to write");
    await call((done) => document.setSelectedDataAsync(String(text), { coercionType: Common.Text }, done));
    return { ok: true };
  }

  // ───────────────────────────────────────────────────────────────────────── Excel

  async function excelGetWorkbookInfo() {
    if (!hasExcel) throw new Error("Excel host API is not available");
    return runExcel(async (context) => {
      const wb = context.workbook;
      const sheets = wb.worksheets;
      sheets.load("items/name,items/position,items/visibility");
      const active = sheets.getActiveWorksheet();
      active.load("name");
      const used = active.getUsedRangeOrNullObject(true);
      used.load("isNullObject,address,rowCount,columnCount");
      const tables = active.tables;
      tables.load("items/name");
      await context.sync();

      const tableRanges = tables.items.map((table) => {
        const range = table.getRange();
        range.load("address");
        return { name: table.name, range };
      });
      if (tableRanges.length) await context.sync();

      let selection = null;
      try {
        const sel = wb.getSelectedRange();
        sel.load("address,rowCount,columnCount");
        await context.sync();
        selection = { address: sel.address, rowCount: sel.rowCount, columnCount: sel.columnCount };
      } catch {
        selection = null;
      }

      return {
        activeSheet: active.name,
        sheets: sheets.items.map((ws) => ({ name: ws.name, position: ws.position, visibility: ws.visibility })),
        usedRange: used.isNullObject
          ? null
          : { address: used.address, rowCount: used.rowCount, columnCount: used.columnCount },
        selection,
        tables: tableRanges.map((entry) => ({ name: entry.name, address: entry.range.address })),
      };
    });
  }

  async function excelReadRange({ range = "", sheet = "", maxRows = MAX_READ_ROWS, maxCols = MAX_READ_COLS } = {}) {
    if (!hasExcel) throw new Error("Excel host API is not available");
    const parsed = splitSheetRange(range, sheet);
    return runExcel(async (context) => {
      const wb = context.workbook;
      const target = parsed.range
        ? worksheetFor(wb, parsed.sheet).getRange(parsed.range)
        : parsed.sheet
          ? worksheetFor(wb, parsed.sheet).getUsedRangeOrNullObject(true)
          : wb.getSelectedRange();
      target.load("isNullObject,address,rowCount,columnCount");
      target.worksheet.load("name");
      await context.sync();
      if (target.isNullObject) {
        return {
          sheet: sheetNameOf(target, parsed.sheet),
          address: "",
          fullAddress: "",
          rowCount: 0,
          columnCount: 0,
          returnedRows: 0,
          returnedCols: 0,
          truncated: false,
          values: [],
          formulas: [],
        };
      }

      const readRows = Math.max(1, Math.min(target.rowCount, maxRows));
      const readCols = Math.max(1, Math.min(target.columnCount, maxCols));
      const truncated = readRows < target.rowCount || readCols < target.columnCount;
      const slice = truncated ? target.getCell(0, 0).getResizedRange(readRows - 1, readCols - 1) : target;
      slice.load("address,values,formulas");
      await context.sync();

      return {
        sheet: sheetNameOf(target, parsed.sheet),
        address: slice.address,
        fullAddress: target.address,
        rowCount: target.rowCount,
        columnCount: target.columnCount,
        returnedRows: readRows,
        returnedCols: readCols,
        truncated,
        values: slice.values,
        formulas: slice.formulas,
      };
    });
  }

  async function excelWriteRange({ range = "", values, sheet = "", autoFit = true } = {}) {
    if (!hasExcel) throw new Error("Excel host API is not available");
    const { matrix, rows, cols } = normalizeMatrix(values);
    const safeMatrix = matrix.map((row) => row.map(sanitizeFormulaCell));
    const parsed = splitSheetRange(range, sheet);
    return runExcel(async (context) => {
      const wb = context.workbook;
      const anchor = parsed.range ? worksheetFor(wb, parsed.sheet).getRange(parsed.range) : wb.getSelectedRange();
      const target = anchor.getCell(0, 0).getResizedRange(rows - 1, cols - 1);
      // Writing via `formulas` accepts strings, numbers, booleans AND formula strings starting
      // with `=` in invariant English syntax regardless of the user's locale.
      target.formulas = safeMatrix;
      if (autoFit !== false && target.format?.autofitColumns) target.format.autofitColumns();
      target.load("address,values,formulas");
      target.worksheet.load("name");
      await context.sync();

      const previewLimit = 30;
      return {
        ok: true,
        sheet: sheetNameOf(target, parsed.sheet),
        address: target.address,
        rows,
        cols,
        values: Array.isArray(target.values) ? target.values.slice(0, previewLimit) : target.values,
        formulas: Array.isArray(target.formulas) ? target.formulas.slice(0, previewLimit) : target.formulas,
        previewTruncated: rows > previewLimit,
      };
    });
  }

  async function excelFormatRange({
    range = "",
    sheet = "",
    bold,
    italic,
    fontSize,
    fontColor,
    fillColor,
    numberFormat,
    horizontalAlignment,
    verticalAlignment,
    wrapText,
    borders,
    autoFit,
  } = {}) {
    if (!hasExcel) throw new Error("Excel host API is not available");
    const parsed = splitSheetRange(range, sheet);
    return runExcel(async (context) => {
      const wb = context.workbook;
      const target = parsed.range ? worksheetFor(wb, parsed.sheet).getRange(parsed.range) : wb.getSelectedRange();
      target.load("address,rowCount,columnCount");
      target.worksheet.load("name");
      await context.sync();

      if (typeof bold === "boolean") target.format.font.bold = bold;
      if (typeof italic === "boolean") target.format.font.italic = italic;
      if (typeof fontSize === "number" && Number.isFinite(fontSize)) target.format.font.size = fontSize;
      if (typeof fontColor === "string" && fontColor) target.format.font.color = fontColor;
      if (typeof fillColor === "string" && fillColor) target.format.fill.color = fillColor;
      if (typeof horizontalAlignment === "string" && horizontalAlignment) target.format.horizontalAlignment = horizontalAlignment;
      if (typeof verticalAlignment === "string" && verticalAlignment) target.format.verticalAlignment = verticalAlignment;
      if (typeof wrapText === "boolean") target.format.wrapText = wrapText;

      if (typeof numberFormat === "string" && numberFormat) {
        let fmtTarget = target;
        let fmtRows = target.rowCount;
        let fmtCols = target.columnCount;
        if (fmtRows * fmtCols > MAX_FORMAT_CELLS) {
          if (typeof target.getIntersectionOrNullObject === "function" && typeof target.worksheet?.getUsedRangeOrNullObject === "function") {
            const inter = target.getIntersectionOrNullObject(target.worksheet.getUsedRangeOrNullObject(true));
            inter.load("isNullObject,rowCount,columnCount");
            await context.sync();
            if (!inter.isNullObject) {
              fmtTarget = inter;
              fmtRows = inter.rowCount;
              fmtCols = inter.columnCount;
            }
          }
          if (fmtRows * fmtCols > MAX_FORMAT_CELLS) {
            fmtRows = Math.min(fmtRows, MAX_READ_ROWS);
            fmtCols = Math.min(fmtCols, MAX_READ_COLS);
            fmtTarget = fmtTarget.getCell(0, 0).getResizedRange(fmtRows - 1, fmtCols - 1);
          }
        }
        fmtTarget.numberFormat = Array.from({ length: fmtRows }, () => Array(fmtCols).fill(numberFormat));
      }

      if (borders && target.format?.borders?.getItem) {
        const style = borders === "none" ? "None" : "Continuous";
        for (const edge of BORDER_EDGES) {
          if (edge === "InsideHorizontal" && target.rowCount <= 1) continue;
          if (edge === "InsideVertical" && target.columnCount <= 1) continue;
          const border = target.format.borders.getItem(edge);
          border.style = style;
          if (style !== "None") border.weight = "Thin";
        }
      }

      if (autoFit) {
        target.format.autofitColumns?.();
        target.format.autofitRows?.();
      }

      await context.sync();
      return { ok: true, sheet: sheetNameOf(target, parsed.sheet), address: target.address };
    });
  }

  async function excelCreateTable({ range, sheet = "", name = "", hasHeaders = true, style = "" } = {}) {
    if (!hasExcel) throw new Error("Excel host API is not available");
    if (!range || !String(range).trim()) throw new Error("range is required (e.g. A1:B22)");
    const parsed = splitSheetRange(range, sheet);
    return runExcel(async (context) => {
      const wb = context.workbook;
      const ws = worksheetFor(wb, parsed.sheet);
      const target = ws.getRange(parsed.range);
      const table = ws.tables.add(target, Boolean(hasHeaders));
      if (name && String(name).trim()) table.name = String(name).trim();
      if (style && String(style).trim()) table.style = String(style).trim();
      target.format?.autofitColumns?.();
      table.load("name");
      target.load("address");
      ws.load("name");
      await context.sync();
      return { ok: true, sheet: ws.name, name: table.name, address: target.address };
    });
  }

  async function excelClearRange({ range = "", sheet = "", applyTo = "Contents" } = {}) {
    if (!hasExcel) throw new Error("Excel host API is not available");
    const parsed = splitSheetRange(range, sheet);
    const mode = ["Contents", "Formats", "All"].includes(applyTo) ? applyTo : "Contents";
    return runExcel(async (context) => {
      const wb = context.workbook;
      const target = parsed.range ? worksheetFor(wb, parsed.sheet).getRange(parsed.range) : wb.getSelectedRange();
      target.clear(mode);
      target.load("address");
      target.worksheet.load("name");
      await context.sync();
      return { ok: true, sheet: sheetNameOf(target, parsed.sheet), address: target.address, applyTo: mode };
    });
  }

  async function excelManageSheet({ action, name = "", newName = "" } = {}) {
    if (!hasExcel) throw new Error("Excel host API is not available");
    return runExcel(async (context) => {
      const sheets = context.workbook.worksheets;
      if (action === "add") {
        const ws = sheets.add(name ? String(name).trim() : undefined);
        ws.activate();
        ws.load("name");
        await context.sync();
        return { ok: true, action, name: ws.name };
      }
      if (action === "activate") {
        if (!name) throw new Error("name is required to activate a sheet");
        const ws = sheets.getItem(String(name).trim());
        ws.activate();
        ws.load("name");
        await context.sync();
        return { ok: true, action, name: ws.name };
      }
      if (action === "rename") {
        if (!newName) throw new Error("newName is required to rename a sheet");
        const ws = name ? sheets.getItem(String(name).trim()) : sheets.getActiveWorksheet();
        ws.name = String(newName).trim();
        ws.load("name");
        await context.sync();
        return { ok: true, action, name: ws.name };
      }
      if (action === "delete") {
        if (!name) throw new Error("name is required to delete a sheet");
        const ws = sheets.getItem(String(name).trim());
        ws.delete();
        await context.sync();
        return { ok: true, action, name: String(name).trim() };
      }
      throw new Error(`unknown sheet action: ${action}`);
    });
  }

  // ────────────────────────────────────────────────────────────────────────── Word

  async function wordReadDocument() {
    if (!hasWord) throw new Error("Word host API is not available");
    return runWord(async (context) => {
      const body = context.document.body;
      body.load("text");
      const paragraphs = body.paragraphs;
      paragraphs.load("items/isNullObject");
      await context.sync();
      let tableCount = 0;
      try {
        const tables = body.tables;
        const countResult = typeof tables.getCount === "function" ? tables.getCount() : null;
        if (!countResult) tables.load("items/isNullObject");
        await context.sync();
        tableCount = countResult ? countResult.value : tables.items.length;
      } catch {
        tableCount = 0;
      }
      const raw = String(body.text ?? "");
      const truncated = raw.length > MAX_WORD_CHARS;
      return {
        text: truncated ? `${raw.slice(0, MAX_WORD_CHARS)}\n…(truncated)` : raw,
        truncated,
        paragraphCount: paragraphs.items.length,
        tableCount,
      };
    });
  }

  async function wordInsertTable({ rows, location = "Selection" } = {}) {
    if (!hasWord) throw new Error("Word host API is not available");
    const { matrix, rows: rowCount, cols: colCount } = normalizeMatrix(rows);
    const strMatrix = matrix.map((row) => row.map((cell) => String(cell)));
    const lower = String(location ?? "Selection").trim().toLowerCase();
    const normalized = lower === "start" ? "Start" : lower === "end" ? "End" : "Selection";
    return runWord(async (context) => {
      if (normalized === "Start" || normalized === "End") {
        context.document.body.insertTable(rowCount, colCount, normalized, strMatrix);
      } else {
        context.document.getSelection().insertTable(rowCount, colCount, "After", strMatrix);
      }
      await context.sync();
      return { ok: true, rows: rowCount, cols: colCount, location: normalized };
    });
  }

  return {
    available,
    kind,

    /** What the user has selected, as plain text (plus cell address/values/formulas in Excel). */
    async readSelection() {
      if (hasExcel) {
        const range = await excelReadRange();
        return {
          text: formatMatrixAsTsv(range.values),
          available: true,
          sheet: range.sheet,
          address: range.address,
          values: range.values,
          formulas: range.formulas,
          truncated: range.truncated,
        };
      }
      if (hasWord) {
        const text = await runWord(async (context) => {
          const sel = context.document.getSelection();
          sel.load("text");
          await context.sync();
          return String(sel.text ?? "");
        });
        return { text, available: true };
      }
      return readSelectionCommon();
    },

    /** Replace the selection with text; in Excel, writes tabular text or formulas across real cells. */
    async insertText(text) {
      if (hasExcel) {
        const parsed = parseTextForExcel(text);
        return excelWriteRange({ values: parsed.matrix });
      }
      if (hasWord) {
        await runWord(async (context) => {
          context.document.getSelection().insertText(String(text), "Replace");
          await context.sync();
        });
        return { ok: true };
      }
      return insertTextCommon(text);
    },

    // Excel capabilities
    excelGetWorkbookInfo,
    excelReadRange,
    excelWriteRange,
    excelFormatRange,
    excelCreateTable,
    excelClearRange,
    excelManageSheet,

    // Word capabilities
    wordReadDocument,
    wordInsertTable,
  };
}
