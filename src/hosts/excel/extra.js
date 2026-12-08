// The Excel verbs used less often: pivots, slicers, pictures, conditional formats,
// validation, filters, tracing, goal seek and a few structural ones.
//
// They are part of the same adapter (index.js) and use its helpers, handed over in `h`;
// they live here so that they are downloaded the first time one is called rather than
// every time the pane opens.

import { HostError, CODES, asHostError } from "../../core/errors.js";
import { normaliseColour } from "../../core/colour.js";
import { asBoolean } from "../../core/verbs.js";
import { parseRange, formatRange, formatCell, columnToNumber, numberToColumn, qualifyFormula, quoteSheet, formulaReferences, looksLikeFormula } from "../../core/a1.js";
import { excelAnchor, parseAnchor } from "../../core/citations.js";

const NO_AXES_CHARTS = new Set([
  "Pie", "Doughnut", "PieExploded", "PieOfPie", "BarOfPie", "DoughnutExploded",
  "Radar", "RadarMarkers", "RadarFilled", "Treemap", "Sunburst", "Funnel",
]);

const PIE_OR_DOUGHNUT = /Pie|Doughnut/i;

/** Detect whether an Excel number format string represents a date/time rather than a plain number. */
function isDateFormat(fmt) {
  if (typeof fmt !== "string" || !fmt) return false;
  const cleaned = fmt
    .replace(/"[^"]*"/g, "")
    .replace(/\[[^\]]*\]/g, "")
    .replace(/\\./g, "");
  return /[yd]/i.test(cleaned) || /m/i.test(cleaned);
}

/** Find all elementary directed cycles (length >= 2) in a directed sheet graph via DFS. */
function findCycles(nodes, adj) {
  const cycles = [];
  const visit = (start, curr, path, inPath) => {
    for (const next of adj.get(curr) ?? []) {
      if (next === start && path.length >= 2) {
        cycles.push([...path]);
      } else if (!inPath.has(next) && next > start && path.length < 10) {
        inPath.add(next);
        path.push(next);
        visit(start, next, path, inPath);
        path.pop();
        inPath.delete(next);
      }
    }
  };
  for (const start of [...nodes].sort()) {
    visit(start, start, [start], new Set([start]));
  }
  return cycles;
}

export function extraVerbs(h) {
  const { Excel, run, sheetOf, tableOf, pivotOf, describePivot, fieldNamer, bareAddress, usedRangeOf, describeTarget, wholeColumns, splitAddress, resolveRef, parseAreaAddresses, commentOn, wholeRows, guardAddress, guardValues, guardSheetName, guardDefinedName, impl, aggregation, summaryName, ERROR_VALUE, chartType, LIMITS, SPILL_CHECK_CELLS = 1500, toMatrix, widthOf, asLiteral, NEEDS_TEXT_ESCAPE, formulaProp, readFormulas, setFormulas, localSeparatorIn, spillInTheWay } = h;

  async function guardSpill(sheet, address) {
    const spill = await spillInTheWay(sheet, address);
    if (!spill) return;
    const over = spill.extent ? `, which fills ${spill.extent}` : "";
    throw new HostError(
      CODES.INVALID,
      `${sheet}!${spill.cell} is filled by the array formula in ${spill.anchor}${over}. Writing there would break that formula (#SPILL!). Change the formula in ${spill.anchor} instead, or write outside ${spill.extent ?? "its results"}.`,
    );
  }

  /** Find the first Excel Table on `ws` whose range overlaps `address`, or null. */
  async function tableOverlapping(ctx, ws, address) {
    ws.load("name");
    ws.tables.load("items/name");
    await ctx.sync();
    if (!ws.tables.items.length) return null;
    const norm = (r) => ({
      start: { row: r.entireColumn ? 1 : r.start.row, col: r.entireRow ? 1 : r.start.col },
      end: { row: r.entireColumn ? Infinity : r.end.row, col: r.entireRow ? Infinity : r.end.col },
    });
    const target = norm(parseRange(bareAddress(address)));
    const entries = ws.tables.items.map((table) => {
      const range = table.getRange();
      range.load("address");
      return { table, range };
    });
    await ctx.sync();
    for (const entry of entries) {
      const bounds = norm(parseRange(bareAddress(entry.range.address)));
      const overlaps =
        target.start.row <= bounds.end.row && bounds.start.row <= target.end.row &&
        target.start.col <= bounds.end.col && bounds.start.col <= target.end.col;
      if (overlaps) return { table: entry.table, address: bareAddress(entry.range.address), bounds };
    }
    return null;
  }

  return {
    /** Render a range as an image, so a model that can see is shown the formatting. */
    async "excel.capture_range"(args = {}) {
      const ref = resolveRef(args.sheet, args.address);
      if (ref.address) guardAddress(ref.address);
      return run(async (ctx) => {
        const ws = sheetOf(ctx, ref.sheet);
        const range = ref.address ? ws.getRange(ref.address) : ws.getUsedRangeOrNullObject(true);
        range.load(["address", "isNullObject"]);
        await ctx.sync();
        if (range.isNullObject) throw new HostError(CODES.INVALID, `${ws.name} is empty, so there is nothing to render`);
        if (typeof range.getImage !== "function") {
          throw new HostError(CODES.UNSUPPORTED, "this version of Excel cannot render a range as an image (it needs ExcelApi 1.7); read the formats instead");
        }
        const image = range.getImage(); // base64 PNG, at the range's own size
        await ctx.sync();
        return { label: `${ws.name}!${bareAddress(range.address)}`, base64: image.value, mime: "image/png" };
      });
    },

    async "excel.evaluate"(args = {}) {
      if (typeof args.formula !== "string" || !args.formula.trim()) {
        throw new HostError(CODES.INVALID, "evaluate requires a non-empty formula string starting with '='");
      }
      const trimmedFormula = args.formula.trim();
      if (!trimmedFormula.startsWith("=")) {
        throw new HostError(CODES.INVALID, "evaluate requires a formula starting with '=' (e.g. =SUM(A1:A10))");
      }
      if (localSeparatorIn(trimmedFormula)) {
        throw new HostError(CODES.INVALID, `formula has ";" between arguments; write formulas in English syntax using commas, e.g. =SUM(A1,B1)`);
      }
      // Computed on a scratch sheet, then removed: the user's cells are never
      // written to just to answer a question.
      const scratch = "_llm_office_scratch";
      return run(async (ctx) => {
        const sheets = ctx.workbook.worksheets;
        sheets.load("items/name");
        await ctx.sync();
        const sheetNames = sheets.items.map((s) => s.name);
        const had = sheetNames.includes(scratch);
        // The formula runs on the scratch sheet, where "B2:B33" would mean the scratch
        // sheet's own empty cells and every total would come back as 0. Point sheet-less
        // references at the sheet the user means before moving the formula.
        let home = args.sheet ?? null;
        if (home) {
          const match = sheetNames.find((n) => n.toLowerCase() === String(home).toLowerCase());
          if (!match) {
            const list = sheetNames.length ? `; this workbook has: ${sheetNames.join(", ")}` : "";
            throw new HostError(CODES.INVALID, `there is no sheet “${home}”${list}`);
          }
          home = match;
        } else {
          const active = sheets.getActiveWorksheet();
          active.load("name");
          await ctx.sync();
          home = active.name;
        }
        const formula = qualifyFormula(trimmedFormula, home);
        const ws = had ? sheets.getItem(scratch) : sheets.add(scratch);
        // Hidden from the start: the user should never see a tab appear and vanish.
        if (!had) ws.visibility = "Hidden";
        const cell = ws.getRange("A1");
        try {
          setFormulas(cell, [[formula]]);
          ctx.workbook.application?.calculate?.("Full");
          await ctx.sync();
          const spill = cell.getSpillingToRangeOrNullObject?.();
          if (spill) {
            spill.load(["isNullObject", "rowCount", "columnCount"]);
            await ctx.sync();
            if (!spill.isNullObject && (spill.rowCount > 1 || spill.columnCount > 1)) {
              const truncated = spill.rowCount * spill.columnCount > LIMITS.readCells;
              const readCols = truncated ? Math.min(spill.columnCount, Math.max(1, Math.floor(Math.sqrt(LIMITS.readCells)))) : spill.columnCount;
              const readRows = truncated ? Math.min(spill.rowCount, Math.max(1, Math.floor(LIMITS.readCells / readCols))) : spill.rowCount;
              const slice = truncated ? ws.getRangeByIndexes(0, 0, readRows, readCols) : spill;
              slice.load("values");
              await ctx.sync();
              return {
                formula: args.formula,
                evaluated: formula,
                sheet: home,
                values: slice.values,
                spilled: true,
                ...(truncated ? { truncated: true } : {}),
              };
            }
          }
          cell.load("values");
          await ctx.sync();
          return { formula: args.formula, evaluated: formula, sheet: home, value: cell.values?.[0]?.[0] };
        } finally {
          // Whatever happened — a formula Excel rejects, a sync that failed — the scratch
          // sheet does not stay in the user's workbook.
          try {
            if (!had) ws.delete();
            else cell.clear("Contents");
            await ctx.sync();
          } catch { /* the workbook is unreachable; there is nothing more to tidy */ }
        }
      });
    },

    async "excel.fill_down"(args = {}) {
      if (!args.address) throw new HostError(CODES.INVALID, "fill_down needs an address covering at least two rows, e.g. B2:B20");
      const ref = resolveRef(args.sheet, args.address);
      guardAddress(ref.address);
      const parsed = parseRange(ref.address);
      if (parsed.end.row <= parsed.start.row) {
        throw new HostError(CODES.INVALID, `${args.address} is one row; fill_down needs at least two`);
      }
      const target = await describeTarget(ref.sheet, ref.address, null, { resize: false });
      await guardSpill(target.sheet, target.address);
      return run(async (ctx) => {
        const ws = sheetOf(ctx, target.sheet);
        // What a person means by "copy this formula down": the first row of the range is
        // the pattern, the rest receives it, references shifting row by row — the fill
        // handle with "Copy Cells".
        const cols = parsed.end.col - parsed.start.col + 1;
        const first = ws.getRangeByIndexes(parsed.start.row - 1, parsed.start.col - 1, 1, cols);
        first.autoFill(ws.getRange(ref.address), "FillCopy");
        await ctx.sync();
        return { sheet: ws.name, address: ref.address, filled_rows: parsed.end.row - parsed.start.row };
      });
    },

    async "excel.hide_rows"(args = {}) {
      if (!args.address) throw new HostError(CODES.INVALID, "hide_rows needs an address covering the rows to hide or show, e.g. 2:5");
      const ref = resolveRef(args.sheet, args.address);
      const parsed = parseRange(ref.address);
      if (parsed.entireColumn) throw new HostError(CODES.INVALID, `${args.address} is a column range; pass rows like "2:5" to hide_rows`);
      const addr = formatRange(parsed);
      const hidden = asBoolean(args.hidden, "hidden") ?? true;
      return run(async (ctx) => {
        const ws = sheetOf(ctx, ref.sheet);
        const range = ws.getRange(addr);
        range.rowHidden = hidden;
        await ctx.sync();
        return { sheet: ws.name, address: addr, hidden, dimension: "rows" };
      });
    },

    async "excel.hide_columns"(args = {}) {
      if (!args.address) throw new HostError(CODES.INVALID, "hide_columns needs an address covering the columns to hide or show, e.g. B:D");
      const ref = resolveRef(args.sheet, args.address);
      const parsed = parseRange(ref.address);
      if (parsed.entireRow) throw new HostError(CODES.INVALID, `${args.address} is a row range; pass columns like "B:D" to hide_columns`);
      const addr = formatRange(parsed);
      const hidden = asBoolean(args.hidden, "hidden") ?? true;
      return run(async (ctx) => {
        const ws = sheetOf(ctx, ref.sheet);
        const range = ws.getRange(addr);
        range.columnHidden = hidden;
        await ctx.sync();
        return { sheet: ws.name, address: addr, hidden, dimension: "columns" };
      });
    },

    async "excel.merge_cells"(args = {}) {
      if (!args.address) throw new HostError(CODES.INVALID, "merge_cells needs an address to merge, e.g. A1:C1");
      const ref = resolveRef(args.sheet, args.address);
      guardAddress(ref.address);
      return run(async (ctx) => {
        const ws = sheetOf(ctx, ref.sheet);
        const range = ws.getRange(ref.address);
        try {
          range.merge();
          await ctx.sync();
        } catch (err) {
          const hit = await tableOverlapping(ctx, ws, ref.address);
          if (hit) {
            throw new HostError(
              CODES.INVALID,
              `cannot merge ${ref.address} because it overlaps Excel Table “${hit.table.name}” (${hit.address}); move the merged cells outside the table (writing adjacent to a table can auto-expand it) or delete the table first`,
            );
          }
          throw err;
        }
        return { sheet: ws.name, address: ref.address, merged: true };
      });
    },

    async "excel.unmerge_cells"(args = {}) {
      if (!args.address) throw new HostError(CODES.INVALID, "unmerge_cells needs an address to unmerge, e.g. A1:C1");
      const ref = resolveRef(args.sheet, args.address);
      guardAddress(ref.address);
      return run(async (ctx) => {
        const ws = sheetOf(ctx, ref.sheet);
        const range = ws.getRange(ref.address);
        range.unmerge();
        await ctx.sync();
        return { sheet: ws.name, address: ref.address, merged: false };
      });
    },

    async "excel.duplicate_sheet"(args = {}) {
      const newName = guardSheetName(args.new_name, { required: false });
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        // copy() takes where to put the copy, not what to call it: the name is set after.
        const copy = ws.copy("End");
        try {
          if (newName) copy.name = newName;
          copy.load("name");
          await ctx.sync();
        } catch (err) {
          try {
            copy.delete?.();
            await ctx.sync();
          } catch { /* best-effort cleanup */ }
          throw err;
        }
        return { from: ws.name, to: copy.name };
      });
    },

    async "excel.protect_sheet"(args = {}) {
      const protect = asBoolean(args.protect, "protect") ?? true;
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        if (typeof ws.protection.load === "function") {
          ws.protection.load("protected");
          await ctx.sync();
          if (typeof ws.protection.protected === "boolean" && ws.protection.protected === protect) {
            return { sheet: ws.name, protected: protect };
          }
        }
        if (!protect) ws.protection.unprotect();
        else ws.protection.protect();
        await ctx.sync();
        return { sheet: ws.name, protected: protect };
      });
    },

    async "excel.configure_chart"(args = {}) {
      // The type takes the same names as create_chart, since a model changing a chart's type
      // writes the same thing it wrote when making one.
      const type = args.chart_type === undefined ? null : chartType(args.chart_type);
      const showLegend = asBoolean(args.show_legend, "show_legend");
      const dataLabels = asBoolean(args.data_labels, "data_labels");
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        if (typeof ws.charts.getItemOrNullObject === "function") {
          const probe = ws.charts.getItemOrNullObject(args.chart);
          probe.load("isNullObject");
          await ctx.sync();
          if (probe.isNullObject) throw new HostError(CODES.INVALID, `there is no chart “${args.chart}” on ${ws.name}; see excel.list_charts`);
        }
        const chart = ws.charts.getItem(args.chart);
        if (args.x_axis_title !== undefined || args.y_axis_title !== undefined) {
          chart.load("chartType");
          await ctx.sync();
          const effectiveType = type ?? chart.chartType;
          if (NO_AXES_CHARTS.has(effectiveType)) {
            throw new HostError(CODES.INVALID, `${effectiveType} charts do not have category or value axes, so axis titles cannot be set`);
          }
        }
        if (type) {
          chart.chartType = type;
          if (args.x_axis_title !== undefined || args.y_axis_title !== undefined) await ctx.sync();
        }
        if (args.title !== undefined) {
          chart.title.visible = Boolean(args.title);
          if (args.title) chart.title.text = args.title;
        }
        if (showLegend !== undefined) chart.legend.visible = showLegend;
        const axisTitle = (axis, text) => {
          axis.title.visible = Boolean(text);
          if (text) axis.title.text = text;
        };
        if (args.x_axis_title !== undefined) axisTitle(chart.axes.categoryAxis, args.x_axis_title);
        if (args.y_axis_title !== undefined) axisTitle(chart.axes.valueAxis, args.y_axis_title);
        if (dataLabels !== undefined) chart.dataLabels.showValue = dataLabels;
        await ctx.sync();
        return { chart: args.chart, title: args.title || null, ...(type ? { chart_type: type } : {}) };
      });
    },

    async "excel.create_pivot"(args = {}) {
      if (!args.source || !String(args.source).trim()) {
        throw new HostError(CODES.INVALID, "create_pivot needs a source range or table name, e.g. Data!A1:D100");
      }
      if (!args.dest || !String(args.dest).trim()) {
        throw new HostError(CODES.INVALID, "create_pivot needs a dest cell, e.g. A3");
      }
      const dstRef = resolveRef(args.dest_sheet, args.dest);
      const destSheetName = guardSheetName(dstRef.sheet, { required: true });
      return run(async (ctx) => {
        let sourceObj = null;
        if (!args.source.includes("!") && !args.source.includes(":")) {
          if (typeof ctx.workbook.tables?.getItemOrNullObject === "function") {
            const tbl = ctx.workbook.tables.getItemOrNullObject(args.source);
            tbl.load("isNullObject");
            await ctx.sync();
            if (!tbl.isNullObject) sourceObj = tbl;
          }
          if (!sourceObj && typeof ctx.workbook.names?.getItemOrNullObject === "function") {
            const named = ctx.workbook.names.getItemOrNullObject(args.source);
            named.load("isNullObject");
            await ctx.sync();
            if (!named.isNullObject) sourceObj = named.getRange();
          }
        }
        if (!sourceObj) {
          const { sheet: srcSheet, address: srcAddr } = splitAddress(args.source);
          sourceObj = sheetOf(ctx, srcSheet || args.sheet || null).getRange(srcAddr);
        }
        let destWs;
        let createdDestWs = false;
        if (typeof ctx.workbook.worksheets.getItemOrNullObject === "function") {
          const existing = ctx.workbook.worksheets.getItemOrNullObject(destSheetName);
          existing.load(["isNullObject", "name"]);
          await ctx.sync();
          if (existing.isNullObject) {
            destWs = ctx.workbook.worksheets.add(destSheetName);
            createdDestWs = true;
          } else {
            destWs = existing;
          }
          destWs.load("name");
        } else {
          destWs = sheetOf(ctx, destSheetName);
        }
        let pivot = null;
        try {
          const dest = destWs.getRange(dstRef.address);
          pivot = destWs.pivotTables.add(args.name, sourceObj, dest);
          let resolveField = (f) => f;
          if (typeof pivot.hierarchies?.load === "function") {
            pivot.hierarchies.load("items/name");
            await ctx.sync();
            const fields = pivot.hierarchies.items.map((h) => h.name);
            if (fields.length) {
              resolveField = fieldNamer({ name: args.name, fields });
            }
          }
          for (const field of args.rows ?? []) pivot.rowHierarchies.add(pivot.hierarchies.getItem(resolveField(field)));
          for (const field of args.columns ?? []) pivot.columnHierarchies.add(pivot.hierarchies.getItem(resolveField(field)));
          for (const v of args.values ?? []) {
            const fName = resolveField(typeof v === "string" ? v : v.field);
            const data = pivot.dataHierarchies.add(pivot.hierarchies.getItem(fName));
            // "summarize_by" was accepted and ignored: every value came out as Excel's default.
            if (v?.summarize_by) data.summarizeBy = aggregation(v.summarize_by);
          }
          pivot.load("name");
          await ctx.sync();
        } catch (err) {
          try {
            pivot?.delete?.();
            if (createdDestWs) destWs.delete?.();
            await ctx.sync();
          } catch { /* best-effort cleanup */ }
          throw err;
        }
        return { pivot: pivot.name, sheet: destWs.name, at: dstRef.address };
      });
    },

    async "excel.delete_pivot"(args = {}) {
      return run(async (ctx) => {
        const pivot = await pivotOf(ctx, args);
        pivot.delete();
        await ctx.sync();
        return { deleted: args.pivot };
      });
    },

    async "excel.add_table_row"(args = {}) {
      if (!Array.isArray(args.values) || !args.values.length) {
        throw new HostError(CODES.INVALID, "add_table_row requires a non-empty values array of cell values, e.g. [\"North\", 100]");
      }
      const row = args.values.map((v) => (v === null || v === undefined ? "" : v));
      const local = row.find((v) => typeof v === "string" && looksLikeFormula(v) && localSeparatorIn(v));
      if (local) {
        throw new HostError(CODES.INVALID, `formula has ";" between arguments; write formulas in English syntax using commas, e.g. =SUM(A1,B1)`);
      }
      const safeRow = row.map((v) => (typeof v === "string" && looksLikeFormula(v) ? v : asLiteral(v)));
      return run(async (ctx) => {
        const { table, rows } = await tableOf(ctx, args);
        const at = Number.isInteger(args.index) && args.index >= 0 && args.index < rows ? args.index : null;
        table.rows.add(at, [safeRow]);
        await ctx.sync();
        return { table: args.table, index: at ?? rows, rows: rows + 1 };
      });
    },

    async "excel.delete_table_row"(args = {}) {
      const count = args.count === undefined ? 1 : Number(args.count);
      if (!Number.isInteger(count) || count < 1) {
        throw new HostError(CODES.INVALID, `count must be a positive integer, got ${args.count}`);
      }
      return run(async (ctx) => {
        const { table, rows } = await tableOf(ctx, args);
        if (!Number.isInteger(args.index) || args.index < 0 || args.index + count > rows) {
          throw new HostError(CODES.BOUNDS, `table ${args.table} has ${rows} data rows; cannot delete ${count} row(s) starting at row ${Number(args.index) + 1}`);
        }
        const first = table.rows.getItemAt(args.index);
        first.load("values");
        await ctx.sync();
        const values = first.values?.[0] ?? [];
        for (let i = args.index + count - 1; i >= args.index; i--) {
          table.rows.getItemAt(i).delete();
        }
        await ctx.sync();
        return { table: args.table, index: args.index, rows: rows - count, deleted: values };
      });
    },

    async "excel.move_sheet"(args = {}) {
      return run(async (ctx) => {
        const sheets = ctx.workbook.worksheets;
        sheets.load("items/name");
        const ws = sheets.getItem(args.sheet);
        ws.load("name,position");
        await ctx.sync();
        const last = sheets.items.length - 1;
        if (!(args.position >= 0 && args.position <= last)) throw new HostError(CODES.BOUNDS, `position ${args.position} is out of range: the workbook has ${last + 1} sheets, so 0 to ${last}`);
        const before = ws.position;
        ws.position = args.position;
        await ctx.sync();
        return { sheet: ws.name, position: args.position, before };
      });
    },

    async "excel.refresh_pivot"(args = {}) {
      return run(async (ctx) => {
        if (args.pivot) (await pivotOf(ctx, args)).refresh();
        else ctx.workbook.pivotTables.refreshAll();
        await ctx.sync();
        return { refreshed: args.pivot ?? "all" };
      });
    },

    async "excel.create_slicer"(args = {}) {
      const anchorRef = args.anchor ? resolveRef(args.sheet, args.anchor) : { sheet: args.sheet ?? null, address: null };
      if (anchorRef.address) guardAddress(anchorRef.address);
      return run(async (ctx) => {
        const ws = sheetOf(ctx, anchorRef.sheet);
        // Checked here, by name, so that a wrong one is refused with the names there
        // are rather than as Excel's "ItemNotFound" after the fact.
        const tables = ctx.workbook.tables;
        const pivots = ctx.workbook.pivotTables;
        tables.load("items/name");
        pivots.load("items/name");
        await ctx.sync();
        const sources = [...tables.items, ...pivots.items].map((s) => s.name);
        const source = sources.find((n) => n.toLowerCase() === String(args.source ?? "").toLowerCase());
        if (!source) throw new HostError(CODES.INVALID, `there is no table or pivot table “${args.source}” to slice; ${sources.length ? `the workbook has ${sources.join(", ")}` : "the workbook has none"}`);
        const slicer = ws.slicers.add(source, args.field);
        try {
          if (args.name) slicer.name = args.name;
          if (anchorRef.address) {
            const at = ws.getRange(anchorRef.address);
            at.load("left,top");
            await ctx.sync();
            slicer.left = at.left;
            slicer.top = at.top;
          }
          slicer.load("name");
          await ctx.sync();
        } catch (err) {
          try {
            slicer.delete?.();
            await ctx.sync();
          } catch { /* best-effort cleanup */ }
          throw err;
        }
        return { sheet: ws.name, slicer: slicer.name, source, field: args.field };
      });
    },

    async "excel.delete_slicer"(args = {}) {
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        const slicer = ws.slicers.getItemOrNullObject(args.slicer);
        slicer.load("isNullObject");
        await ctx.sync();
        if (slicer.isNullObject) throw new HostError(CODES.INVALID, `there is no slicer “${args.slicer}” on ${ws.name}`);
        slicer.delete();
        await ctx.sync();
        return { deleted: args.slicer };
      });
    },

    async "excel.add_image"(args = {}) {
      const base64 = String(args.base64 ?? "").replace(/^data:[^;]+;base64,/, "");
      if (!base64) throw new HostError(CODES.INVALID, "add_image needs a picture: `attachment` (one the user attached) or `base64`");
      const anchorRef = resolveRef(args.sheet, args.anchor ?? "A1");
      guardAddress(anchorRef.address);
      const hasW = args.width !== undefined && args.width !== null && Number(args.width) > 0;
      const hasH = args.height !== undefined && args.height !== null && Number(args.height) > 0;
      return run(async (ctx) => {
        const ws = sheetOf(ctx, anchorRef.sheet);
        const at = ws.getRange(anchorRef.address);
        at.load("left,top");
        await ctx.sync();
        const shape = ws.shapes.addImage(base64);
        shape.left = at.left;
        shape.top = at.top;
        // Unlock proportions when both width and height are specified; lock when specifying only one.
        if (hasW && hasH) {
          shape.lockAspectRatio = false;
          shape.width = Number(args.width);
          shape.height = Number(args.height);
        } else if (hasW) {
          shape.lockAspectRatio = true;
          shape.width = Number(args.width);
        } else if (hasH) {
          shape.lockAspectRatio = true;
          shape.height = Number(args.height);
        }
        if (args.alt_text) shape.altTextDescription = String(args.alt_text);
        shape.load("name");
        await ctx.sync();
        return { sheet: ws.name, shape: shape.name, anchor: anchorRef.address };
      });
    },

    async "excel.delete_shape"(args = {}) {
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        const shape = ws.shapes.getItemOrNullObject(args.shape);
        shape.load("isNullObject");
        await ctx.sync();
        if (shape.isNullObject) throw new HostError(CODES.INVALID, `there is no shape “${args.shape}” on ${ws.name}`);
        shape.delete();
        await ctx.sync();
        return { deleted: args.shape };
      });
    },

    async "excel.list_pivots"(args = {}) {
      return run(async (ctx) => {
        const tables = args.sheet ? sheetOf(ctx, args.sheet).pivotTables : ctx.workbook.pivotTables;
        tables.load("items/name");
        await ctx.sync();
        const pivots = [];
        for (const pivot of tables.items) pivots.push(await describePivot(ctx, pivot));
        return { pivots };
      });
    },

    async "excel.update_pivot"(args = {}) {
      return run(async (ctx) => {
        const pivot = await pivotOf(ctx, args);
        const before = await describePivot(ctx, pivot);
        const field = fieldNamer(before);
        const AXES = { rows: pivot.rowHierarchies, columns: pivot.columnHierarchies, filters: pivot.filterHierarchies };
        const wanted = {};
        for (const axis of Object.keys(AXES)) if (Array.isArray(args[axis])) wanted[axis] = args[axis].map(field);
        const values = Array.isArray(args.values) ? args.values.map((v) => ({ field: field(typeof v === "string" ? v : v?.field), by: typeof v === "string" ? null : v?.summarize_by ?? null })) : null;
        if (values) for (const v of values) if (v.by) aggregation(v.by); // refuse a bad summary before touching anything
        const placed = Object.entries(wanted).flatMap(([axis, names]) => names.map((name) => [name, axis]));
        for (const [name, axis] of placed) {
          const other = placed.find(([n, a]) => n === name && a !== axis);
          if (other) throw new HostError(CODES.INVALID, `${name} cannot be in both ${axis} and ${other[1]}: a field sits on one axis of a pivot table`);
        }
        if (!placed.length && !Object.keys(wanted).length && !values && !args.refresh) {
          throw new HostError(CODES.INVALID, "update_pivot needs something to change: rows, columns, filters, values or refresh");
        }

        // Empty each area being set AND remove any moved field from whichever other axis
        // currently holds it, then fill in the requested order. Excel's own Values hierarchy
        // sits among the columns and cannot be removed.
        const movedFields = new Set(Object.values(wanted).flat());
        for (const [axis, coll] of Object.entries(AXES)) {
          const replacing = axis in wanted;
          for (const item of coll.items) {
            if (before.fields.includes(item.name) && (replacing || movedFields.has(item.name))) {
              coll.remove(item);
            }
          }
        }
        if (values) for (const item of pivot.dataHierarchies.items) pivot.dataHierarchies.remove(item);
        await ctx.sync();
        for (const [axis, names] of Object.entries(wanted)) for (const name of names) AXES[axis].add(pivot.hierarchies.getItem(name));
        for (const v of values ?? []) {
          const data = pivot.dataHierarchies.add(pivot.hierarchies.getItem(v.field));
          if (v.by) data.summarizeBy = aggregation(v.by);
        }
        const refresh = asBoolean(args.refresh, "refresh") ?? false;
        if (refresh) pivot.refresh();
        await ctx.sync();
        const after = await describePivot(ctx, pivot);
        return { ...after, refreshed: refresh };
      });
    },

    async "excel.sort_pivot"(args = {}) {
      return run(async (ctx) => {
        const pivot = await pivotOf(ctx, args);
        const shape = await describePivot(ctx, pivot);
        const name = fieldNamer(shape)(args.field);
        if (![...shape.rows, ...shape.columns].includes(name)) {
          throw new HostError(CODES.INVALID, `${name} is not in the rows or columns of ${shape.name}, so there is nothing to sort; rows: ${shape.rows.join(", ") || "none"}; columns: ${shape.columns.join(", ") || "none"}`);
        }
        const order = args.order === "desc" ? "Descending" : "Ascending";
        const target = pivot.hierarchies.getItem(name).fields.getItem(name);
        let by = null;
        if (args.by) {
          const wanted = String(args.by).toLowerCase();
          by = shape.values.find((v) => v.name.toLowerCase() === wanted) ?? shape.values.find((v) => String(v.field ?? "").toLowerCase() === wanted);
          if (!by) throw new HostError(CODES.INVALID, `${shape.name} has no value “${args.by}” to sort by; its values are ${shape.values.map((v) => v.name).join(", ") || "none"}`);
          target.sortByValues(order, pivot.dataHierarchies.getItem(by.name));
        } else {
          target.sortByLabels(order);
        }
        await ctx.sync();
        return { pivot: shape.name, sheet: shape.sheet, address: shape.address, field: name, order: args.order === "desc" ? "desc" : "asc", by: by?.name ?? "labels" };
      });
    },

    async "excel.filter_pivot"(args = {}) {
      return run(async (ctx) => {
        const pivot = await pivotOf(ctx, args);
        const shape = await describePivot(ctx, pivot);
        const name = fieldNamer(shape)(args.field);
        if (![...shape.rows, ...shape.columns, ...shape.filters].includes(name)) {
          throw new HostError(CODES.INVALID, `${name} is not in the rows, columns or filters of ${shape.name}; add it with update_pivot first`);
        }
        const items = (args.items ?? []).map(String);
        const target = pivot.hierarchies.getItem(name).fields.getItem(name);
        if (items.length) target.applyFilter({ manualFilter: { selectedItems: items } });
        else target.clearAllFilters();
        await ctx.sync();
        return { pivot: shape.name, sheet: shape.sheet, address: shape.address, field: name, showing: items.length ? items : "all" };
      });
    },

    // ─────────────────────────────────────────── rules, filters, tracing
    async "excel.insert_columns"(args = {}) {
      if (!args.address) throw new HostError(CODES.INVALID, "insert_columns needs a column address, e.g. B:B or C1");
      const ref = resolveRef(args.sheet, args.address);
      const parsed = parseRange(ref.address);
      if (parsed.entireRow) throw new HostError(CODES.INVALID, `${args.address} is a row range; pass columns like "B:B" to insert_columns`);
      const addr = formatRange(parsed);
      return run(async (ctx) => {
        const ws = sheetOf(ctx, ref.sheet);
        const cols = await wholeColumns(ctx, ws, addr, args.count);
        cols.range.insert("Right");
        await ctx.sync();
        return { sheet: ws.name, address: addr, inserted: cols.count };
      });
    },

    async "excel.delete_columns"(args = {}) {
      if (!args.address) throw new HostError(CODES.INVALID, "delete_columns needs a column address, e.g. B:B or C1");
      const ref = resolveRef(args.sheet, args.address);
      const parsed = parseRange(ref.address);
      if (parsed.entireRow) throw new HostError(CODES.INVALID, `${args.address} is a row range; pass columns like "B:B" to delete_columns`);
      const addr = formatRange(parsed);
      return run(async (ctx) => {
        const ws = sheetOf(ctx, ref.sheet);
        const cols = await wholeColumns(ctx, ws, addr, args.count);
        cols.range.delete("Left");
        await ctx.sync();
        return { sheet: ws.name, address: addr, deleted: cols.count };
      });
    },

    async "excel.conditional_format"(args = {}) {
      if (!args.address) throw new HostError(CODES.INVALID, "conditional_format needs an address, e.g. B2:B100");
      const ref = resolveRef(args.sheet, args.address);
      guardAddress(ref.address);
      const rule = args.rule;
      // A rule's colours are normalised before the rule is added: "0277BD" is a colour, and
      // "blue" is not, and Excel would have accepted neither silently.
      const fill = normaliseColour(args.fill, "fill") ?? "#FFC7CE";
      const fontColour = normaliseColour(args.font_color, "font_color");
      // A rule's operand is a formula as text: "=100", "=0.15" for "15%", "=1250.5" for "$1,250.50", "=AVERAGE(...)", or ="Closed" for text.
      const operand = (v) => {
        const s = String(v).trim();
        if (s.startsWith("=")) {
          if (localSeparatorIn(s)) {
            throw new HostError(CODES.INVALID, `formula has ";" between arguments; write formulas in English syntax using commas`);
          }
          return s;
        }
        if (/^-?\d+(?:\.\d+)?%$/.test(s)) return `=${Number(s.slice(0, -1)) / 100}`;
        const hasCurrencyOrSign = /^[+-]|[£$€¥]/.test(s);
        const cleaned = s.replace(/^([+-]?)\s*[£$€¥]\s*/, "$1").replace(/,/g, "");
        if (/^[+-]?\d+(?:\.\d+)?$/.test(cleaned)) {
          if (!hasCurrencyOrSign && /^0\d+$/.test(cleaned)) {
            return `="${String(v).replace(/"/g, '""')}"`;
          }
          return `=${Number(cleaned)}`;
        }
        return `="${String(v).replace(/"/g, '""')}"`;
      };
      const paint = (format) => {
        format.fill.color = fill;
        if (fontColour) format.font.color = fontColour;
      };
      const needsValue = ["greater_than", "less_than", "between", "equal_to", "contains_text"];
      if (needsValue.includes(rule) && (args.value === undefined || args.value === null || args.value === "")) {
        throw new HostError(CODES.INVALID, `${rule} needs a value to compare with`);
      }
      if (rule === "between" && (args.value2 === undefined || args.value2 === null || args.value2 === "")) {
        throw new HostError(CODES.INVALID, "between needs value and value2");
      }
      const operators = { greater_than: "GreaterThan", less_than: "LessThan", equal_to: "EqualTo", between: "Between" };
      const cellValueRule = operators[rule]
        ? { formula1: operand(args.value), ...(rule === "between" ? { formula2: operand(args.value2) } : {}), operator: operators[rule] }
        : null;
      let customFormula = null;
      if (rule === "custom_formula") {
        const raw = String(args.formula ?? args.value ?? "").trim();
        if (!raw) throw new HostError(CODES.INVALID, "custom_formula needs a formula, e.g. '=C2<AVERAGE($C$2:$C$100)'");
        customFormula = raw.startsWith("=") ? raw : `=${raw}`;
        if (localSeparatorIn(customFormula)) {
          throw new HostError(CODES.INVALID, `formula has ";" between arguments; write formulas in English syntax using commas`);
        }
      }
      let topBottomRule = null;
      if (rule === "top" || rule === "bottom") {
        const rawVal = String(args.value ?? 10).trim();
        const pctMatch = /^(\d+(?:\.\d+)?)%$/.exec(rawVal);
        if (pctMatch) {
          const pct = Math.round(Number(pctMatch[1]));
          if (!Number.isFinite(pct) || pct < 1 || pct > 100) {
            throw new HostError(CODES.INVALID, `${rule} percentage must be between 1% and 100%, got “${args.value}”`);
          }
          topBottomRule = { rank: pct, type: rule === "top" ? "TopPercent" : "BottomPercent" };
        } else {
          const rank = Math.round(Number(rawVal));
          if (!Number.isFinite(rank) || rank < 1) {
            throw new HostError(CODES.INVALID, `${rule} requires a positive count or percentage (e.g. 10 or "10%"), got “${args.value}”`);
          }
          topBottomRule = { rank, type: rule === "top" ? "TopItems" : "BottomItems" };
        }
      }
      return run(async (ctx) => {
        const ws = sheetOf(ctx, ref.sheet);
        const formats = ws.getRange(ref.address).conditionalFormats;
        if (cellValueRule) {
          const cf = formats.add("CellValue");
          paint(cf.cellValue.format);
          cf.cellValue.rule = cellValueRule;
        } else if (rule === "contains_text") {
          const cf = formats.add("ContainsText");
          paint(cf.textComparison.format);
          cf.textComparison.rule = { operator: "Contains", text: String(args.value) };
        } else if (topBottomRule) {
          const cf = formats.add("TopBottom");
          paint(cf.topBottom.format);
          cf.topBottom.rule = topBottomRule;
        } else if (rule === "duplicates" || rule === "above_average" || rule === "below_average") {
          const cf = formats.add("PresetCriteria");
          paint(cf.preset.format);
          const criterion = { duplicates: "DuplicateValues", above_average: "AboveAverage", below_average: "BelowAverage" }[rule];
          cf.preset.rule = { criterion };
        } else if (customFormula) {
          const cf = formats.add("Custom");
          paint(cf.custom.format);
          cf.custom.rule.formula = customFormula;
        } else if (rule === "color_scale") {
          const cf = formats.add("ColorScale");
          cf.colorScale.criteria = {
            minimum: { formula: null, type: "LowestValue", color: "#F8696B" },
            midpoint: { formula: "50", type: "Percent", color: "#FFEB84" },
            maximum: { formula: null, type: "HighestValue", color: "#63BE7B" },
          };
        } else if (rule === "data_bar") {
          formats.add("DataBar");
        } else {
          throw new HostError(CODES.INVALID, `${rule} is not a rule this add-in can add`);
        }
        await ctx.sync();
        return { sheet: ws.name, address: ref.address, rule };
      });
    },

    async "excel.list_conditional_formats"(args = {}) {
      const ref = resolveRef(args.sheet, args.address);
      if (ref.address) guardAddress(ref.address);
      return run(async (ctx) => {
        const ws = sheetOf(ctx, ref.sheet);
        const range = ref.address ? ws.getRange(ref.address) : ws.getUsedRangeOrNullObject(true);
        if (!ref.address) {
          range.load("isNullObject");
          await ctx.sync();
          if (range.isNullObject) return { sheet: ws.name, rules: [] };
        }
        const formats = range.conditionalFormats;
        formats.load("items/type,items/priority");
        await ctx.sync();
        return { sheet: ws.name, rules: formats.items.map((f, index) => ({ index, type: f.type, priority: f.priority })) };
      });
    },

    async "excel.clear_conditional_formats"(args = {}) {
      if (!args.address) throw new HostError(CODES.INVALID, "clear_conditional_formats needs an address, e.g. A1:D50");
      const ref = resolveRef(args.sheet, args.address);
      guardAddress(ref.address);
      return run(async (ctx) => {
        const ws = sheetOf(ctx, ref.sheet);
        ws.getRange(ref.address).conditionalFormats.clearAll();
        await ctx.sync();
        return { sheet: ws.name, address: ref.address, cleared: true };
      });
    },

    async "excel.data_validation"(args = {}) {
      if (!args.address) throw new HostError(CODES.INVALID, "data_validation needs an address, e.g. C2:C100");
      const ref = resolveRef(args.sheet, args.address);
      guardAddress(ref.address);
      const type = args.type;
      const bounds = ({ integer = false, nonNegative = false } = {}) => {
        const hasMin = args.min !== undefined && args.min !== null;
        const hasMax = args.max !== undefined && args.max !== null;
        if (!hasMin && !hasMax) throw new HostError(CODES.INVALID, `${type} needs min, max or both`);
        const minVal = hasMin ? Number(args.min) : null;
        const maxVal = hasMax ? Number(args.max) : null;
        if ((hasMin && !Number.isFinite(minVal)) || (hasMax && !Number.isFinite(maxVal))) {
          throw new HostError(CODES.INVALID, `${type} bounds must be finite numbers`);
        }
        if (integer && ((hasMin && !Number.isInteger(minVal)) || (hasMax && !Number.isInteger(maxVal)))) {
          throw new HostError(CODES.INVALID, `${type} bounds must be integers`);
        }
        if (nonNegative && ((hasMin && minVal < 0) || (hasMax && maxVal < 0))) {
          throw new HostError(CODES.INVALID, `${type} bounds must be non-negative`);
        }
        if (hasMin && hasMax) {
          if (minVal > maxVal) throw new HostError(CODES.INVALID, `min (${minVal}) cannot be greater than max (${maxVal})`);
          return { formula1: minVal, formula2: maxVal, operator: "Between" };
        }
        return hasMin ? { formula1: minVal, operator: "GreaterThanOrEqualTo" } : { formula1: maxVal, operator: "LessThanOrEqualTo" };
      };
      const formatListSource = (src) => {
        const body = src.startsWith("=") ? src.slice(1).trim() : src.trim();
        const bang = body.lastIndexOf("!");
        if (bang === -1) return `=${body}`;
        const rawSheet = body.slice(0, bang).trim();
        const addrPart = body.slice(bang + 1).trim();
        const unquoted = rawSheet.startsWith("'") && rawSheet.endsWith("'")
          ? rawSheet.slice(1, -1).replace(/''/g, "'")
          : rawSheet;
        const sheetPart = /^[A-Za-z_][A-Za-z0-9_.]*$/.test(unquoted) ? unquoted : quoteSheet(unquoted);
        return `=${sheetPart}!${addrPart}`;
      };
      let rule = null;
      if (type === "list") {
        const rangeSource =
          typeof args.source === "string" && args.source.trim()
            ? args.source.trim()
            : Array.isArray(args.values) && args.values.length === 1 && typeof args.values[0] === "string" && args.values[0].trim().startsWith("=")
              ? args.values[0].trim()
              : null;
        if (rangeSource) {
          rule = { list: { inCellDropDown: true, source: formatListSource(rangeSource) } };
        } else {
          const values = (args.values ?? []).map((v) => String(v));
          if (!values.length) throw new HostError(CODES.INVALID, "a list needs its values or a range source");
          // The source is one comma-separated string, so a choice cannot contain a comma.
          const bad = values.find((v) => v.includes(","));
          if (bad) throw new HostError(CODES.INVALID, `“${bad}” contains a comma, which a drop-down list cannot hold; put the choices in cells and name that range instead`);
          const joined = values.join(",");
          if (joined.length > 255) {
            throw new HostError(CODES.INVALID, `inline drop-down list is ${joined.length} characters (Excel's limit is 255); put the choices in cells and pass source instead`);
          }
          rule = { list: { inCellDropDown: true, source: joined } };
        }
      } else if (type === "whole_number") rule = { wholeNumber: bounds({ integer: true }) };
      else if (type === "decimal") rule = { decimal: bounds() };
      else if (type === "text_length") rule = { textLength: bounds({ integer: true, nonNegative: true }) };
      else if (type !== "clear") throw new HostError(CODES.INVALID, `${type} is not a kind of validation this add-in can set`);
      return run(async (ctx) => {
        const ws = sheetOf(ctx, ref.sheet);
        const validation = ws.getRange(ref.address).dataValidation;
        if (type === "clear") validation.clear();
        else {
          validation.rule = rule;
          if (args.error_message) validation.errorAlert = { message: String(args.error_message), showAlert: true, style: "Stop", title: "Not allowed here" };
        }
        await ctx.sync();
        return { sheet: ws.name, address: ref.address, validation: type };
      });
    },

    async "excel.filter"(args = {}) {
      const clear = asBoolean(args.clear, "clear") ?? false;
      if (!clear && !args.address) throw new HostError(CODES.INVALID, "filter needs the range to filter, header row included");
      const values = Array.isArray(args.values) ? args.values.map((v) => String(v)) : [];
      if (!clear && !values.length && !args.criterion) throw new HostError(CODES.INVALID, "filter needs values or a criterion such as \">100\"");
      const ref = resolveRef(args.sheet, args.address);
      let column = 1;
      if (!clear) {
        column = args.column === undefined ? 1 : Number(args.column);
        if (!Number.isInteger(column) || column < 1) {
          throw new HostError(CODES.INVALID, `column must be a positive integer (1-based within the range), got “${args.column}”`);
        }
      }
      return run(async (ctx) => {
        const ws = sheetOf(ctx, ref.sheet);
        if (clear) {
          if (args.table) {
            ws.load("name");
            await ctx.sync();
            const { table } = await tableOf(ctx, { sheet: ws.name, table: args.table });
            table.clearFilters?.();
          } else if (args.scope === "sheet") {
            ws.autoFilter.remove();
          } else {
            ws.autoFilter.remove();
            if (ws.tables) {
              ws.tables.load("items/name");
              await ctx.sync();
              for (const table of ws.tables.items) table.clearFilters?.();
            }
          }
          await ctx.sync();
          return { sheet: ws.name, filtered: false };
        }
        const criteria = values.length ? { filterOn: "Values", values } : { filterOn: "Custom", criterion1: String(args.criterion) };
        try {
          ws.autoFilter.apply(ws.getRange(ref.address), column - 1, criteria);
          await ctx.sync();
          return { sheet: ws.name, address: ref.address, column, filtered: true, showing: values.length ? values : args.criterion };
        } catch (err) {
          // Worksheet AutoFilter.apply rejects ranges that overlap an Excel Table;
          // fall back to filtering the overlapping table's column directly.
          const hit = await tableOverlapping(ctx, ws, ref.address);
          if (!hit) throw err;
          const colIdx = parseRange(bareAddress(ref.address)).start.col - hit.bounds.start.col + (column - 1);
          const tableCols = hit.bounds.end.col - hit.bounds.start.col + 1;
          if (colIdx < 0 || colIdx >= tableCols) {
            throw new HostError(CODES.BOUNDS, `column ${column} is outside table “${hit.table.name}” (${hit.address})`);
          }
          hit.table.columns.getItemAt(colIdx).filter.apply(criteria);
          await ctx.sync();
          return { sheet: ws.name, address: ref.address, table: hit.table.name, column, filtered: true, showing: values.length ? values : args.criterion };
        }
      });
    },

    async "excel.find_errors"(args = {}) {
      const max = Math.max(1, Math.min(Number(args.max ?? 50) || 50, 200));
      const names = args.sheet ? [args.sheet] : (await impl["excel.list_sheets"]()).sheets.filter((s) => s.used_range).map((s) => s.name);
      const errors = [];
      let sheetTruncated = false;
      let hitCap = false;
      for (const name of names) {
        if (errors.length >= max) {
          hitCap = true;
          break;
        }
        const fast = await run(async (ctx) => {
          const ws = sheetOf(ctx, name);
          const used = ws.getUsedRangeOrNullObject(true);
          used.load(["isNullObject", "address"]);
          await ctx.sync();
          if (used.isNullObject) return { sheet: ws.name, empty: true };
          if (typeof used.getSpecialCellsOrNullObject !== "function") return { sheet: ws.name, used: bareAddress(used.address), fallback: true };
          const found = [];
          const seen = new Set();
          let capped = false;
          for (const cellType of ["Formulas", "Constants"]) {
            const areas = used.getSpecialCellsOrNullObject(cellType, "Errors");
            areas.load("isNullObject");
            await ctx.sync();
            if (areas.isNullObject || !areas.areas) continue;
            const loadProps = ["areas/items/address", "areas/items/rowIndex", "areas/items/columnIndex", "areas/items/values"];
            try {
              areas.load([...loadProps, "areas/items/formulas2"]);
              await ctx.sync();
            } catch {
              areas.load([...loadProps, "areas/items/formulas"]);
              await ctx.sync();
            }
            for (const area of areas.areas.items) {
              const vals = area.values;
              const fmls = readFormulas(area);
              for (let r = 0; r < vals.length; r++) {
                for (let c = 0; c < vals[r].length; c++) {
                  const v = vals[r][c];
                  if (typeof v !== "string" || !ERROR_VALUE.test(v)) continue;
                  const cell = formatCell({ row: area.rowIndex + r + 1, col: area.columnIndex + c + 1 });
                  if (seen.has(cell)) continue;
                  seen.add(cell);
                  if (errors.length + found.length >= max) {
                    capped = true;
                    break;
                  }
                  const f = fmls?.[r]?.[c];
                  found.push({
                    sheet: ws.name,
                    cell,
                    error: v,
                    formula: typeof f === "string" && f.startsWith("=") && f !== v ? f : null,
                    anchor: excelAnchor(ws.name, cell),
                  });
                }
                if (capped) break;
              }
              if (capped) break;
            }
            if (capped) break;
          }
          return { sheet: ws.name, found, capped };
        });
        if (fast.empty) continue;
        if (fast.found) {
          errors.push(...fast.found);
          if (fast.capped) {
            hitCap = true;
            break;
          }
          continue;
        }
        // Banded fallback when getSpecialCellsOrNullObject is unavailable (scans up to 25,000 cells)
        const parsed = parseRange(fast.used);
        const cols = Math.max(1, parsed.end.col - parsed.start.col + 1);
        const totalRows = parsed.end.row - parsed.start.row + 1;
        const bandCols = Math.min(cols, 40);
        const bandRows = Math.max(1, Math.floor(LIMITS.readCells / bandCols));
        let cellsScanned = 0;
        for (let rowOff = 0; rowOff < totalRows && !hitCap; rowOff += bandRows) {
          const rLen = Math.min(bandRows, totalRows - rowOff);
          for (let colOff = 0; colOff < cols && !hitCap; colOff += bandCols) {
            if (cellsScanned >= 25000) {
              sheetTruncated = true;
              break;
            }
            const cLen = Math.min(bandCols, cols - colOff);
            const bandAddr = formatRange({
              start: { row: parsed.start.row + rowOff, col: parsed.start.col + colOff },
              end: { row: parsed.start.row + rowOff + rLen - 1, col: parsed.start.col + colOff + cLen - 1 },
            });
            const data = await impl["excel.read_range"]({ sheet: name, address: bandAddr, include_formulas: true });
            cellsScanned += rLen * cLen;
            const formulaAt = new Map((data.formulas ?? []).map((f) => [f.cell, f.formula]));
            const start = parseRange(data.address).start;
            for (let r = 0; r < data.values.length && !hitCap; r++) {
              for (let c = 0; c < data.values[r].length && !hitCap; c++) {
                const v = data.values[r][c];
                if (typeof v !== "string" || !ERROR_VALUE.test(v)) continue;
                if (errors.length >= max) {
                  hitCap = true;
                  break;
                }
                const cell = formatCell({ row: start.row + r, col: start.col + c });
                errors.push({ sheet: data.sheet, cell, error: v, formula: formulaAt.get(cell) ?? null, anchor: excelAnchor(data.sheet, cell) });
              }
            }
          }
          if (sheetTruncated) break;
        }
      }
      const truncated = sheetTruncated || hitCap;
      return {
        errors,
        sheets_searched: names.length,
        ...(truncated ? { truncated: true } : {}),
        ...(sheetTruncated ? { note: "a sheet was too large to read whole; errors beyond the part read are not listed" } : {}),
      };
    },

    async "excel.trace"(args = {}) {
      if (!args.cell) throw new HostError(CODES.INVALID, "trace needs a cell address, e.g. D14");
      const ref = resolveRef(args.sheet, args.cell);
      const parsedCell = parseRange(ref.address);
      if (parsedCell.entireRow || parsedCell.entireColumn || parsedCell.start.row !== parsedCell.end.row || parsedCell.start.col !== parsedCell.end.col) {
        throw new HostError(CODES.INVALID, `${args.cell} is not a single cell; trace takes one cell like D14`);
      }
      let direction = "precedents";
      if (args.direction !== undefined && args.direction !== null && args.direction !== "") {
        const d = String(args.direction).trim().toLowerCase();
        if (d !== "precedents" && d !== "dependents") {
          throw new HostError(CODES.INVALID, `direction must be "precedents" or "dependents", got “${args.direction}”`);
        }
        direction = d;
      }
      return run(async (ctx) => {
        const ws = sheetOf(ctx, ref.sheet);
        const cell = ws.getRange(ref.address);
        const fProp = formulaProp(cell);
        cell.load([fProp, "values"]);
        ctx.workbook.worksheets.load("items/name");
        await ctx.sync();
        const formula = readFormulas(cell)?.[0]?.[0];
        const value = cell.values?.[0]?.[0];
        const isFormula = typeof formula === "string" && formula.startsWith("=") && formula !== value;

        // Excel knows the answer exactly (it follows names and structured references);
        // where the build has no API for it, precedents can still be read off the formula.
        let refs = null;
        const method = direction === "dependents" ? "getDirectDependents" : "getDirectPrecedents";
        if (typeof cell[method] === "function") {
          try {
            const areas = cell[method]();
            areas.load("addresses");
            await ctx.sync();
            refs = parseAreaAddresses(areas.addresses, ws.name);
          } catch (err) {
            const notFound = err?.code === "ItemNotFound" || /ItemNotFound/i.test(String(err?.message ?? ""));
            if (direction === "dependents") {
              refs = notFound ? [] : null;
            } else {
              refs = null;
            }
          }
        }
        if (refs === null) {
          if (direction === "dependents") throw new HostError(CODES.UNSUPPORTED, "finding what depends on a cell needs ExcelApi 1.13; search for the cell's address in formulas instead");
          refs = isFormula ? formulaReferences(formula, ws.name) : [];
        }

        const sheetByLower = new Map(ctx.workbook.worksheets.items.map((s) => [s.name.toLowerCase(), s.name]));
        const shown = refs.slice(0, 12);
        const localMeta = shown.map((r) => {
          const canonicalSheet = sheetByLower.get(String(r.sheet).toLowerCase());
          if (!canonicalSheet) return { ref: r, external: true };
          const range = ctx.workbook.worksheets.getItem(canonicalSheet).getRange(r.address);
          range.load(["rowCount", "columnCount"]);
          return { ref: { sheet: canonicalSheet, address: r.address }, range, external: false };
        });
        if (localMeta.some((m) => !m.external)) await ctx.sync();
        // Clamp large/whole-column precedent ranges (e.g. SUM(Data!B:B)) to 5×5 before
        // loading values/formulas so tracing never OOMs Excel on 1M-cell columns.
        for (const m of localMeta) {
          if (m.external) continue;
          const rows = Math.min(m.range.rowCount, 5);
          const cols = Math.min(m.range.columnCount, 5);
          const target = m.range.rowCount > 5 || m.range.columnCount > 5
            ? m.range.getCell(0, 0).getResizedRange(rows - 1, cols - 1)
            : m.range;
          const targetProp = formulaProp(target);
          target.load(["values", targetProp]);
          m.slice = target;
          m.fProp = targetProp;
        }
        if (localMeta.some((m) => !m.external)) await ctx.sync();
        const cells = localMeta.map((m) => {
          if (m.external) {
            return { ref: `${m.ref.sheet}!${m.ref.address}`, external: true };
          }
          const single = m.range.rowCount * m.range.columnCount === 1;
          const f = readFormulas(m.slice)?.[0]?.[0];
          const v = m.slice.values[0][0];
          return {
            ref: `${m.ref.sheet}!${m.ref.address}`,
            anchor: excelAnchor(m.ref.sheet, m.ref.address),
            ...(single
              ? { value: v, ...(typeof f === "string" && f.startsWith("=") && f !== v ? { formula: f } : {}) }
              : { cells: m.range.rowCount * m.range.columnCount, first_values: m.slice.values.slice(0, 5).map((row) => row.slice(0, 5)) }),
          };
        });
        return {
          sheet: ws.name,
          cell: ref.address,
          value,
          formula: isFormula ? formula : null,
          direction,
          cells,
          ...(refs.length > shown.length ? { note: `${refs.length - shown.length} more not shown` } : {}),
          ...(direction === "precedents" && !isFormula ? { note: "this cell holds a value, not a formula, so it reads nothing" } : {}),
        };
      });
    },

    /**
     * Goal seek without a goal-seek API: iterate on a hidden scratch sheet and
     * propose the resulting input value as an ordinary write.
     */
    async "excel.goal_seek"(args = {}) {
      if (args.to_value === undefined || args.to_value === null || args.to_value === "" || !Number.isFinite(Number(args.to_value))) {
        throw new HostError(CODES.INVALID, `to_value must be a finite number, got “${args.to_value}”`);
      }
      const goal = Number(args.to_value);
      const tolerance = args.tolerance === undefined ? 1e-6 : Number(args.tolerance);
      if (!Number.isFinite(tolerance) || tolerance <= 0) {
        throw new HostError(CODES.INVALID, `tolerance must be a positive finite number, got “${args.tolerance}”`);
      }
      if (!args.set_cell || !String(args.set_cell).trim()) {
        throw new HostError(CODES.INVALID, "goal_seek requires set_cell (a single formula cell, e.g. C10)");
      }
      if (!args.by_changing || !String(args.by_changing).trim()) {
        throw new HostError(CODES.INVALID, "goal_seek requires by_changing (a single input cell, e.g. B4)");
      }
      const setRef = resolveRef(args.sheet, args.set_cell);
      const changeRef = resolveRef(args.sheet ?? setRef.sheet, args.by_changing);
      const isSingleCell = (addr) => {
        const p = parseRange(addr);
        return !p.entireRow && !p.entireColumn && p.start.row === p.end.row && p.start.col === p.end.col;
      };
      if (!isSingleCell(setRef.address)) {
        throw new HostError(CODES.INVALID, `set_cell (${args.set_cell}) must be a single cell`);
      }
      if (!isSingleCell(changeRef.address)) {
        throw new HostError(CODES.INVALID, `by_changing (${args.by_changing}) must be a single cell`);
      }
      const effTol = Math.max(tolerance, Math.abs(goal) * 1e-7);
      const setup = await describeTarget(setRef.sheet, setRef.address, null, { resize: false });
      const targetSheet = setup.sheet;
      const changeSetup = changeRef.sheet && changeRef.sheet !== targetSheet
        ? await describeTarget(changeRef.sheet, changeRef.address, null, { resize: false })
        : { sheet: targetSheet, address: changeRef.address };
      const changeSheet = changeSetup.sheet;
      const readTarget = () =>
        run(async (ctx) => {
          const ws = ctx.workbook.worksheets.getItem(targetSheet);
          const t = ws.getRange(setRef.address);
          const fProp = formulaProp(t);
          t.load(["values", fProp]);
          await ctx.sync();
          return { value: t.values?.[0]?.[0], formula: readFormulas(t)?.[0]?.[0] };
        });

      const initial = await readTarget();
      if (typeof initial.formula !== "string" || !initial.formula.startsWith("=") || initial.formula === initial.value) {
        throw new HostError(CODES.INVALID, `${args.set_cell} does not contain a formula, so there is nothing to solve`);
      }
      if (
        typeof initial.value === "boolean" ||
        (typeof initial.value === "string" && initial.value !== "" && !ERROR_VALUE.test(initial.value))
      ) {
        throw new HostError(CODES.INVALID, `${args.set_cell} evaluates to non-numeric value “${initial.value}”; goal_seek requires a numeric formula`);
      }
      const input = await impl["excel.read_range"]({ sheet: changeSheet, address: changeRef.address, include_formulas: true });
      if (input.formulas?.length) {
        throw new HostError(CODES.INVALID, `${args.by_changing} contains a formula (${input.formulas[0].formula}); goal_seek can only vary a plain input cell`);
      }
      const originalRaw = input.values?.[0]?.[0];
      const isBlankInput = originalRaw === undefined || originalRaw === null || originalRaw === "";
      if (!isBlankInput && (typeof originalRaw === "boolean" || !Number.isFinite(Number(originalRaw)))) {
        throw new HostError(CODES.INVALID, `${args.by_changing} holds non-numeric value “${originalRaw}”; goal_seek needs a numeric or empty input cell`);
      }
      const original = isBlankInput ? 0 : Number(originalRaw);

      const f = (x) =>
        run(async (ctx) => {
          ctx.workbook.worksheets.getItem(changeSheet).getRange(changeRef.address).values = [[x]];
          ctx.workbook.application?.calculate?.("Full");
          await ctx.sync();
          const t = ctx.workbook.worksheets.getItem(targetSheet).getRange(setRef.address);
          t.load("values");
          await ctx.sync();
          const v = t.values?.[0]?.[0];
          return typeof v === "number" && Number.isFinite(v) ? v : Number.NaN;
        });

      const initVal = typeof initial.value === "number" && Number.isFinite(initial.value) ? initial.value : Number.NaN;
      let best = { x: original, y: initial.value, err: Number.isFinite(initVal) ? Math.abs(initVal - goal) : Infinity };
      let solved = false;
      try {
        // 1. Bracket the solution by widening around the current value, retaining all finite
        // probes so non-monotonic curves (e.g. quadratics/NPV) still find a sign-change pair.
        const probes = [];
        let bracket = null;
        const recordProbe = (x, y) => {
          if (!Number.isFinite(y)) return;
          const err = Math.abs(y - goal);
          if (err < best.err) best = { x, y, err };
          for (const prev of probes) {
            if ((prev.y - goal) * (y - goal) <= 0) {
              bracket = prev.x <= x ? [prev, { x, y }] : [{ x, y }, prev];
              break;
            }
          }
          probes.push({ x, y });
        };
        const f0 = await f(original);
        recordProbe(original, f0);
        if (Number.isFinite(f0) && Math.abs(f0 - goal) <= effTol) {
          bracket = [{ x: original, y: f0 }, { x: original, y: f0 }];
        }
        let step = Math.max(Math.abs(original), 1) * 0.5;
        for (let i = 0; i < 36 && !bracket; i++) {
          const lo = original - step;
          const hi = original + step;
          recordProbe(lo, await f(lo));
          if (!bracket) recordProbe(hi, await f(hi));
          step *= 2;
        }
        if (!bracket) {
          throw new HostError(CODES.INVALID, `goal seek could not bracket a solution for ${args.set_cell} = ${goal} within ±${step}`);
        }
        let [{ x: a, y: fa }, { x: b, y: fb }] = bracket;
        // 2. Bisect
        for (let i = 0; i < 52 && best.err > effTol; i++) {
          const m = (a + b) / 2;
          const fm = await f(m);
          if (!Number.isFinite(fm)) break;
          const err = Math.abs(fm - goal);
          if (err < best.err) best = { x: m, y: fm, err };
          if (err <= effTol) break;
          if ((fa - goal) * (fm - goal) <= 0) { b = m; fb = fm; } else { a = m; fa = fm; }
        }
        solved = Number.isFinite(best.y) && best.err <= Math.max(effTol * 1000, 1e-4);
      } finally {
        // Leave the answer if found; otherwise restore the exact original cell value
        // (preserving blank/text inputs instead of overwriting empty cells with 0).
        await run(async (ctx) => {
          const restore = solved ? best.x : (originalRaw === undefined || originalRaw === null ? "" : asLiteral(originalRaw));
          ctx.workbook.worksheets.getItem(changeSheet).getRange(changeRef.address).values = [[restore]];
          ctx.workbook.application?.calculate?.("Full");
          await ctx.sync();
        });
      }
      if (!solved) {
        throw new HostError(CODES.INVALID, `goal seek did not converge: best ${args.set_cell} = ${best.y} (target ${goal}); ${args.by_changing} is unchanged`);
      }
      return {
        method: "bisection",
        sheet: targetSheet,
        set_cell: args.set_cell,
        by_changing: args.by_changing,
        solution: best.x,
        was: original,
        achieved: best.y,
        residual: best.err,
      };
    },

    // ── moved here from index.js: used in some sessions, never needed to open the pane

    async "excel.read_format"(args = {}) {
      guardAddress(args.address);
      const ref = resolveRef(args.sheet, args.address);
      return run(async (ctx) => {
        const ws = sheetOf(ctx, ref.sheet);
        const range = ws.getRange(ref.address);
        range.load(["address", "numberFormat"]);
        const fmt = range.format;
        fmt.load(["horizontalAlignment", "verticalAlignment", "wrapText"]);
        const font = fmt.font;
        font.load(["bold", "italic", "color", "size", "name"]);
        const fill = fmt.fill;
        fill.load(["color"]);
        await ctx.sync();
        return {
          sheet: ws.name,
          address: bareAddress(range.address),
          format: {
            bold: font.bold,
            italic: font.italic,
            fontColor: font.color,
            fontSize: font.size,
            fontName: font.name,
            fill: fill.color,
            numberFormat: range.numberFormat,
            wrapText: fmt.wrapText,
            horizontalAlignment: fmt.horizontalAlignment,
            verticalAlignment: fmt.verticalAlignment,
          },
        };
      });
    },

    async "excel.read_table"(args = {}) {
      return run(async (ctx) => {
        const { table, rows } = await tableOf(ctx, args);
        table.load(["name", "showHeaders", "worksheet/name"]);
        await ctx.sync();
        let headers = null;
        if (table.showHeaders !== false) {
          try {
            const hr = table.getHeaderRowRange();
            hr.load("values");
            await ctx.sync();
            headers = hr.values?.[0] ?? null;
          } catch {
            headers = null;
          }
        }
        const sheetName = table.worksheet?.name ?? args.sheet ?? null;
        if (rows === 0) {
          return {
            table: table.name,
            sheet: sheetName,
            address: null,
            ...(headers ? { headers } : {}),
            rows: 0,
            values: [],
            truncated: false,
          };
        }
        const max = Math.max(1, Math.min(Number(args.max_rows ?? 100) || 100, LIMITS.tableRows));
        const body = table.getDataBodyRange();
        body.load(["address", "rowCount", "columnCount"]);
        await ctx.sync();
        const totalRows = body.rowCount;
        const loadRows = Math.min(totalRows, max);
        const slice =
          totalRows > max && typeof body.getCell === "function" && body.columnCount > 0
            ? body.getCell(0, 0).getResizedRange(loadRows - 1, body.columnCount - 1)
            : body;
        slice.load("values");
        await ctx.sync();
        return {
          table: table.name,
          sheet: sheetName,
          address: bareAddress(body.address),
          ...(headers ? { headers } : {}),
          rows: totalRows,
          values: slice.values.slice(0, max),
          truncated: totalRows > max,
        };
      });
    },

    async "excel.list_charts"(args = {}) {
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        const charts = ws.charts;
        charts.load("items/name,items/chartType");
        await ctx.sync();
        return { sheet: ws.name, charts: charts.items.map((c) => ({ name: c.name, chart_type: c.chartType })) };
      });
    },

    async "excel.list_comments"(args = {}) {
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        const comments = ws.comments;
        try {
          comments.load("items/content,items/authorName,items/resolved,items/replies/items/content,items/replies/items/authorName");
          await ctx.sync();
        } catch {
          ws.load("name");
          comments.load("items/content,items/authorName,items/replies/items/content,items/replies/items/authorName");
          await ctx.sync();
        }
        // Where a comment sits is a method, not a property: ask for each one's range.
        const places = comments.items.map((c) => {
          const at = c.getLocation();
          at.load("address");
          return at;
        });
        await ctx.sync();
        return {
          sheet: ws.name,
          comments: comments.items.map((c, i) => {
            const replies = (c.replies?.items ?? []).map((r) => ({ text: r.content, author: r.authorName }));
            return {
              cell: bareAddress(places[i].address),
              text: c.content,
              author: c.authorName,
              resolved: Boolean(c.resolved),
              ...(replies.length ? { replies } : {}),
            };
          }),
        };
      });
    },

    async "excel.read_workbook_stats"() {
      const sheets = await impl["excel.list_sheets"]();
      let cells = 0;
      let formulas = 0;
      let tables = 0;
      let charts = 0;
      for (const s of sheets.sheets) {
        cells += s.rows * s.cols;
        if (s.used_range) {
          try {
            formulas += await run(async (ctx) => {
              const ws = sheetOf(ctx, s.name);
              const used = ws.getUsedRangeOrNullObject(true);
              used.load(["isNullObject", "rowCount", "columnCount"]);
              await ctx.sync();
              if (used.isNullObject) return 0;
              if (typeof used.getSpecialCellsOrNullObject === "function") {
                const areas = used.getSpecialCellsOrNullObject("Formulas");
                areas.load(["isNullObject", "cellCount"]);
                await ctx.sync();
                return areas.isNullObject ? 0 : Number(areas.cellCount ?? 0);
              }
              const rCount = Math.min(used.rowCount, 500);
              const cCount = Math.min(used.columnCount, 40);
              const slice = used.getCell(0, 0).getResizedRange(rCount - 1, cCount - 1);
              const fProp = formulaProp(slice);
              slice.load([fProp, "values"]);
              await ctx.sync();
              let n = 0;
              const fmls = readFormulas(slice);
              const vals = slice.values;
              for (let r = 0; r < fmls.length; r++) {
                for (let c = 0; c < fmls[r].length; c++) {
                  const f = fmls[r][c];
                  if (typeof f === "string" && f.startsWith("=") && f !== vals[r]?.[c]) n += 1;
                }
              }
              return n;
            });
          } catch { /* ignore formula count failure */ }
        }
        try {
          tables += (await impl["excel.list_tables"]({ sheet: s.name })).tables.length;
        } catch { /* not supported in this build */ }
        try {
          charts += (await impl["excel.list_charts"]({ sheet: s.name })).charts.length;
        } catch { /* ignore */ }
      }
      return { sheets: sheets.sheets.length, cells, formulas, tables, charts };
    },

    async "excel.append_columns"(args = {}) {
      guardValues(args.values, "values");
      const is1D = Array.isArray(args.values) && !args.values.some(Array.isArray);
      const raw = is1D ? args.values.map((v) => [v]) : args.values;
      const matrix = toMatrix(raw);
      const withHeaders = Array.isArray(args.headers) && args.headers.length ? [args.headers, ...matrix] : matrix;
      const used = await usedRangeOf(args.sheet);
      const parsed = used ? parseRange(used) : null;
      const startRow = parsed ? parsed.start.row : 1;
      const startCol = parsed ? parsed.end.col + 1 : 1;
      const address = formatCell({ row: startRow, col: startCol });
      const res = await impl["excel.write_range"]({ sheet: args.sheet, address, values: withHeaders });
      return { ...res, appended: widthOf(withHeaders), first_column: numberToColumn(startCol), rows: withHeaders.length };
    },

    async "excel.move_range"(args = {}) {
      if (!args.source || !args.dest) {
        throw new HostError(CODES.INVALID, 'move_range needs both source and dest addresses, e.g. source: "A1:B10", dest: "D1"');
      }
      const srcRef = resolveRef(args.sheet, args.source);
      const dstRef = resolveRef(args.dest_sheet ?? srcRef.sheet, args.dest);
      guardAddress(srcRef.address);
      guardAddress(dstRef.address);
      const destRect = parseRange(dstRef.address);
      const plan = await run(async (ctx) => {
        const src = sheetOf(ctx, srcRef.sheet);
        const source = src.getRange(srcRef.address);
        source.load(["address", "rowIndex", "columnIndex", "rowCount", "columnCount"]);
        const destSheet = dstRef.sheet ? sheetOf(ctx, dstRef.sheet) : src;
        await ctx.sync();
        const destAddr = formatRange({
          start: destRect.start,
          end: { row: destRect.start.row + source.rowCount - 1, col: destRect.start.col + source.columnCount - 1 },
        });
        return {
          srcSheet: src.name,
          destSheet: destSheet.name,
          destAddr,
          rowCount: source.rowCount,
          columnCount: source.columnCount,
          rowIndex: source.rowIndex,
          columnIndex: source.columnIndex,
        };
      });
      await guardSpill(plan.destSheet, plan.destAddr);
      return run(async (ctx) => {
        const src = sheetOf(ctx, plan.srcSheet);
        const source = src.getRange(srcRef.address);
        source.load(["address", "rowIndex", "columnIndex", "rowCount", "columnCount"]);
        const destSheet = sheetOf(ctx, plan.destSheet);
        await ctx.sync();
        // Prefer native moveTo (ExcelApi 1.9): atomic on overlapping ranges, moves formats
        // cleanly, and updates formula references.
        const dest = destSheet.getRangeByIndexes(
          destRect.start.row - 1,
          destRect.start.col - 1,
          source.rowCount,
          source.columnCount,
        );
        if (typeof source.moveTo === "function") {
          source.moveTo(dest);
        } else {
          dest.copyFrom(source, "All");
          const sameSheet = destSheet.name === src.name;
          const sr1 = source.rowIndex;
          const sc1 = source.columnIndex;
          const sr2 = sr1 + source.rowCount - 1;
          const sc2 = sc1 + source.columnCount - 1;
          const dr1 = destRect.start.row - 1;
          const dc1 = destRect.start.col - 1;
          const dr2 = dr1 + source.rowCount - 1;
          const dc2 = dc1 + source.columnCount - 1;
          const overlaps = sameSheet && sr1 <= dr2 && dr1 <= sr2 && sc1 <= dc2 && dc1 <= sc2;
          if (!overlaps) {
            source.clear("All");
          } else {
            // Clear only non-overlapping source cells so moved cells in the intersection survive.
            for (let r = sr1; r <= sr2; r++) {
              for (let c = sc1; c <= sc2; c++) {
                if (r < dr1 || r > dr2 || c < dc1 || c > dc2) {
                  src.getRangeByIndexes(r, c, 1, 1).clear("All");
                }
              }
            }
          }
        }
        dest.load("address");
        await ctx.sync();
        return { from: bareAddress(source.address), to: bareAddress(dest.address), sheet: destSheet.name };
      });
    },

    async "excel.copy_range"(args = {}) {
      if (!args.source || !args.dest) {
        throw new HostError(CODES.INVALID, 'copy_range needs both source and dest addresses, e.g. source: "A1:B10", dest: "D1"');
      }
      const srcRef = resolveRef(args.sheet, args.source);
      const dstRef = resolveRef(args.dest_sheet ?? srcRef.sheet, args.dest);
      guardAddress(srcRef.address);
      guardAddress(dstRef.address);
      const anchor = parseRange(dstRef.address);
      const plan = await run(async (ctx) => {
        const src = sheetOf(ctx, srcRef.sheet);
        const srcRange = src.getRange(srcRef.address);
        srcRange.load(["address", "rowCount", "columnCount"]);
        const destSheet = dstRef.sheet ? sheetOf(ctx, dstRef.sheet) : src;
        await ctx.sync();
        // Single-cell dest is a top-left anchor sized to source; multi-cell dest tiles source
        // when its dimensions are exact multiples of source (e.g. 1×1 into B2:B20).
        const dstRows = anchor.end.row - anchor.start.row + 1;
        const dstCols = anchor.end.col - anchor.start.col + 1;
        let outRows = srcRange.rowCount;
        let outCols = srcRange.columnCount;
        if (dstRows > 1 || dstCols > 1) {
          if (dstRows % srcRange.rowCount !== 0 || dstCols % srcRange.columnCount !== 0) {
            throw new HostError(
              CODES.INVALID,
              `destination ${dstRef.address} (${dstRows}×${dstCols}) must be a single cell or an exact multiple of source ${bareAddress(srcRange.address)} (${srcRange.rowCount}×${srcRange.columnCount})`,
            );
          }
          outRows = dstRows;
          outCols = dstCols;
        }
        const destAddr = formatRange({
          start: anchor.start,
          end: { row: anchor.start.row + outRows - 1, col: anchor.start.col + outCols - 1 },
        });
        return { srcSheet: src.name, destSheet: destSheet.name, destAddr, outRows, outCols };
      });
      await guardSpill(plan.destSheet, plan.destAddr);
      return run(async (ctx) => {
        const src = sheetOf(ctx, plan.srcSheet);
        const srcRange = src.getRange(srcRef.address);
        srcRange.load("address");
        const destSheet = sheetOf(ctx, plan.destSheet);
        const dest = destSheet.getRangeByIndexes(anchor.start.row - 1, anchor.start.col - 1, plan.outRows, plan.outCols);
        dest.copyFrom(srcRange, "All");
        dest.load("address");
        await ctx.sync();
        return { from: bareAddress(srcRange.address), to: bareAddress(dest.address), sheet: destSheet.name };
      });
    },

    async "excel.autofit"(args = {}) {
      const dim = String(args.dimension ?? "columns").trim().toLowerCase();
      if (!["columns", "rows", "both"].includes(dim)) {
        throw new HostError(CODES.INVALID, `dimension must be columns, rows, or both; got “${args.dimension}”`);
      }
      const ref = resolveRef(args.sheet, args.address);
      return run(async (ctx) => {
        const ws = sheetOf(ctx, ref.sheet);
        const range = ref.address ? ws.getRange(ref.address) : ws.getUsedRangeOrNullObject(true);
        if (!ref.address) {
          range.load("isNullObject");
          await ctx.sync();
          if (range.isNullObject) return { sheet: ws.name, resized: dim };
        }
        if (dim === "rows" || dim === "both") range.format.autofitRows();
        if (dim === "columns" || dim === "both") range.format.autofitColumns();
        await ctx.sync();
        return { sheet: ws.name, resized: dim };
      });
    },

    async "excel.resize"(args = {}) {
      if (!args.address) throw new HostError(CODES.INVALID, "resize needs an address, e.g. A:C or 1:10");
      const ref = resolveRef(args.sheet, args.address);
      if (args.column_width !== undefined && args.column_width !== null) {
        const w = Number(args.column_width);
        if (!Number.isFinite(w) || w <= 0 || w > 1500) {
          throw new HostError(CODES.INVALID, `column_width must be between 1 and 1500 points, got ${args.column_width}`);
        }
      }
      if (args.row_height !== undefined && args.row_height !== null) {
        const ht = Number(args.row_height);
        if (!Number.isFinite(ht) || ht <= 0 || ht > 409) {
          throw new HostError(CODES.INVALID, `row_height must be between 1 and 409 points, got ${args.row_height}`);
        }
      }
      return run(async (ctx) => {
        const ws = sheetOf(ctx, ref.sheet);
        const range = ws.getRange(ref.address);
        if (args.column_width !== undefined && args.column_width !== null) range.format.columnWidth = Number(args.column_width);
        if (args.row_height !== undefined && args.row_height !== null) range.format.rowHeight = Number(args.row_height);
        if (Array.isArray(args.column_widths) && typeof range.getColumn === "function") {
          args.column_widths.forEach((w, c) => { range.getColumn(c).format.columnWidth = w; });
        }
        if (Array.isArray(args.row_heights) && typeof range.getRow === "function") {
          args.row_heights.forEach((ht, r) => { range.getRow(r).format.rowHeight = ht; });
        }
        await ctx.sync();
        return { sheet: ws.name, address: ref.address };
      });
    },

    async "excel.rename_sheet"(args = {}) {
      const newName = guardSheetName(args.new_name, { required: true });
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        await ctx.sync();
        const from = ws.name;
        ws.name = newName;
        await ctx.sync();
        return { from, to: newName };
      });
    },

    async "excel.delete_sheet"(args = {}) {
      if (typeof args.sheet !== "string" || !args.sheet.trim()) {
        throw new HostError(CODES.INVALID, "delete_sheet requires the name of the sheet to delete");
      }
      const name = args.sheet.trim();
      return run(async (ctx) => {
        const ws = sheetOf(ctx, name);
        ws.delete();
        await ctx.sync();
        return { deleted: name };
      });
    },

    async "excel.insert_rows"(args = {}) {
      if (!args.address) throw new HostError(CODES.INVALID, "insert_rows needs a row address, e.g. 5:5 or A5");
      const ref = resolveRef(args.sheet, args.address);
      const parsed = parseRange(ref.address);
      if (parsed.entireColumn) throw new HostError(CODES.INVALID, `${args.address} is a column range; pass rows like "5:5" to insert_rows`);
      const addr = formatRange(parsed);
      return run(async (ctx) => {
        const ws = sheetOf(ctx, ref.sheet);
        const rows = await wholeRows(ctx, ws, addr, args.count);
        rows.range.insert("Down");
        await ctx.sync();
        return { sheet: ws.name, address: addr, inserted: rows.count };
      });
    },

    async "excel.delete_rows"(args = {}) {
      if (!args.address) throw new HostError(CODES.INVALID, "delete_rows needs a row address, e.g. 5:5 or A5");
      const ref = resolveRef(args.sheet, args.address);
      const parsed = parseRange(ref.address);
      if (parsed.entireColumn) throw new HostError(CODES.INVALID, `${args.address} is a column range; pass rows like "5:5" to delete_rows`);
      const addr = formatRange(parsed);
      return run(async (ctx) => {
        const ws = sheetOf(ctx, ref.sheet);
        const rows = await wholeRows(ctx, ws, addr, args.count);
        rows.range.delete("Up");
        await ctx.sync();
        return { sheet: ws.name, address: addr, deleted: rows.count };
      });
    },

    async "excel.create_table"(args = {}) {
      if (!args.address) throw new HostError(CODES.INVALID, "create_table needs an address, e.g. A1:D20");
      const ref = resolveRef(args.sheet, args.address);
      guardAddress(ref.address);
      let tableName = null;
      if (args.name !== undefined && args.name !== null && args.name !== "") {
        guardDefinedName(args.name);
        tableName = args.name.trim();
      }
      const hasHeaders = asBoolean(args.has_headers, "has_headers") ?? true;
      return run(async (ctx) => {
        const ws = sheetOf(ctx, ref.sheet);
        const range = ws.getRange(ref.address);
        const table = ws.tables.add(range, hasHeaders);
        try {
          if (tableName) table.name = tableName;
          table.load("name");
          await ctx.sync();
        } catch (err) {
          try {
            if (typeof table.convertToRange === "function") table.convertToRange();
            else table.delete?.();
            await ctx.sync();
          } catch { /* best-effort cleanup */ }
          throw err;
        }
        return { sheet: ws.name, table: table.name, address: ref.address };
      });
    },

    async "excel.delete_table"(args = {}) {
      return run(async (ctx) => {
        const { table } = await tableOf(ctx, args);
        if (typeof table.convertToRange === "function") table.convertToRange();
        else table.delete();
        await ctx.sync();
        return { deleted: args.table };
      });
    },

    async "excel.sort_range"(args = {}) {
      if (!args.address) throw new HostError(CODES.INVALID, "sort_range needs an address to sort, e.g. A1:D50");
      const ref = resolveRef(args.sheet, args.address);
      guardAddress(ref.address);
      const keys = Array.isArray(args.keys) ? args.keys : [];
      if (!keys.length) {
        throw new HostError(CODES.INVALID, "sort_range needs keys: [{ column: 2, ascending: true }] — column numbers count from 1 inside the range");
      }
      const hasHeader = asBoolean(args.has_header, "has_header") ?? true;
      const parsedKeys = keys.map((k) => {
        const col = Number(k.column);
        if (!Number.isInteger(col) || col < 1) {
          throw new HostError(CODES.INVALID, `sort key column must be a positive integer (1-based within the range), got “${k.column}”`);
        }
        return { col, ascending: asBoolean(k.ascending, "ascending") ?? true };
      });
      return run(async (ctx) => {
        const ws = sheetOf(ctx, ref.sheet);
        const range = ws.getRange(ref.address);
        range.load("columnCount");
        await ctx.sync();
        for (const k of parsedKeys) {
          if (k.col > range.columnCount) {
            throw new HostError(CODES.BOUNDS, `sort column ${k.col} is out of range (1..${range.columnCount}) for ${ref.address}`);
          }
        }
        const fields = parsedKeys.map((k) => ({ key: k.col - 1, ascending: k.ascending }));
        const hit = await tableOverlapping(ctx, ws, ref.address);
        if (hit && typeof hit.table.sort?.apply === "function") {
          const offset = parseRange(bareAddress(ref.address)).start.col - hit.bounds.start.col;
          const tableCols = hit.bounds.end.col - hit.bounds.start.col + 1;
          const tableFields = parsedKeys.map((k) => {
            const idx = offset + (k.col - 1);
            if (idx < 0 || idx >= tableCols) {
              throw new HostError(CODES.BOUNDS, `sort column ${k.col} is outside table “${hit.table.name}” (${hit.address})`);
            }
            return { key: idx, ascending: k.ascending };
          });
          hit.table.sort.apply(tableFields);
          await ctx.sync();
          return { sheet: ws.name, address: ref.address, table: hit.table.name, sorted_by: tableFields.length };
        }
        // The catalogue counts columns from 1 within the range; Excel counts from 0.
        range.sort.apply(fields, false, hasHeader);
        await ctx.sync();
        return { sheet: ws.name, address: ref.address, sorted_by: fields.length };
      });
    },

    async "excel.freeze_panes"(args = {}) {
      const freeze = asBoolean(args.freeze, "freeze") ?? true;
      const ref = resolveRef(args.sheet, args.address ?? "A2");
      const addr = ref.address;
      return run(async (ctx) => {
        const ws = sheetOf(ctx, ref.sheet);
        if (freeze) {
          const parsed = parseRange(addr);
          if (parsed.entireRow) {
            const count = parsed.end.row;
            if (typeof ws.freezePanes.freezeRows === "function") ws.freezePanes.freezeRows(count);
            else ws.freezePanes.freezeAt(ws.getRange(`1:${count}`));
          } else if (parsed.entireColumn) {
            const count = parsed.end.col;
            if (typeof ws.freezePanes.freezeColumns === "function") ws.freezePanes.freezeColumns(count);
            else ws.freezePanes.freezeAt(ws.getRange(`A:${numberToColumn(count)}`));
          } else {
            const { row, col } = parsed.start;
            if (row === 1 && col === 1) {
              ws.freezePanes.unfreeze();
              await ctx.sync();
              return { sheet: ws.name, frozen: false, at: null };
            }
            // Excel's freezeAt(A2) freezes BOTH row 1 and column A in desktop builds;
            // freezeRows / freezeColumns freeze only the intended axis cleanly, and for
            // row > 1 && col > 1 freezeAt is inclusive so freeze 0..row-2, 0..col-2.
            if (col === 1 && row > 1 && typeof ws.freezePanes.freezeRows === "function") {
              ws.freezePanes.freezeRows(row - 1);
            } else if (row === 1 && col > 1 && typeof ws.freezePanes.freezeColumns === "function") {
              ws.freezePanes.freezeColumns(col - 1);
            } else {
              const target = row > 1 && col > 1 ? ws.getRangeByIndexes(0, 0, row - 1, col - 1) : ws.getRange(addr);
              ws.freezePanes.freezeAt(target);
            }
          }
        } else {
          ws.freezePanes.unfreeze();
        }
        await ctx.sync();
        return { sheet: ws.name, frozen: freeze, at: freeze ? addr : null };
      });
    },

    async "excel.set_named_range"(args = {}) {
      guardDefinedName(args.name);
      if (!args.address) throw new HostError(CODES.INVALID, "set_named_range needs an address, e.g. B2:B9");
      const name = args.name.trim();
      const ref = resolveRef(args.sheet, args.address);
      parseRange(ref.address);
      return run(async (ctx) => {
        const ws = sheetOf(ctx, ref.sheet);
        const target = ws.getRange(ref.address);
        target.load("address");
        const existing = ctx.workbook.names.getItemOrNullObject(name);
        existing.load("isNullObject");
        await ctx.sync();
        const updated = !existing.isNullObject;
        if (updated) {
          // Delete + re-add works on ExcelApi 1.3+ (setting existing.formula needs 1.7+).
          existing.delete();
        }
        ctx.workbook.names.add(name, target);
        await ctx.sync();
        return { name, sheet: ws.name, address: ref.address, ...(updated ? { updated: true } : {}) };
      });
    },

    async "excel.delete_named_range"(args = {}) {
      guardDefinedName(args.name);
      const name = args.name.trim();
      return run(async (ctx) => {
        if (typeof ctx.workbook.names.getItemOrNullObject === "function") {
          const item = ctx.workbook.names.getItemOrNullObject(name);
          item.load("isNullObject");
          await ctx.sync();
          if (item.isNullObject) throw new HostError(CODES.INVALID, `there is no named range “${name}”; see excel.list_named_ranges`);
          item.delete();
        } else {
          ctx.workbook.names.getItem(name).delete();
        }
        await ctx.sync();
        return { deleted: name };
      });
    },

    async "excel.create_chart"(args = {}) {
      // "column", "pie", "columnClustered" — whatever the model wrote, Excel gets a ChartType.
      const type = chartType(args.chart_type);
      const srcRef = resolveRef(args.sheet, args.source);
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        const srcSheet = srcRef.sheet && srcRef.sheet !== args.sheet ? sheetOf(ctx, srcRef.sheet) : ws;
        const source = srcSheet.getRange(srcRef.address);
        const chart = ws.charts.add(type, source, "Auto");
        if (args.title) {
          chart.title.visible = true;
          chart.title.text = args.title;
        }
        if (typeof args.left === "number") chart.left = args.left;
        if (typeof args.top === "number") chart.top = args.top;
        if (typeof args.width === "number") chart.width = args.width;
        if (typeof args.height === "number") chart.height = args.height;
        chart.load(["name", "chartType"]);
        await ctx.sync();
        return { sheet: ws.name, chart: chart.name, chart_type: chart.chartType, title: args.title ?? null };
      });
    },

    async "excel.delete_chart"(args = {}) {
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        if (typeof ws.charts.getItemOrNullObject === "function") {
          const chart = ws.charts.getItemOrNullObject(args.chart);
          chart.load("isNullObject");
          await ctx.sync();
          if (chart.isNullObject) throw new HostError(CODES.INVALID, `there is no chart “${args.chart}” on ${ws.name}; see excel.list_charts`);
          chart.delete();
        } else {
          ws.charts.getItem(args.chart).delete();
        }
        await ctx.sync();
        return { deleted: args.chart };
      });
    },

    async "excel.delete_comment"(args = {}) {
      if (!args.cell) throw new HostError(CODES.INVALID, "delete_comment needs a cell address, e.g. B2");
      const ref = resolveRef(args.sheet, args.cell);
      guardAddress(ref.address);
      return run(async (ctx) => {
        const ws = sheetOf(ctx, ref.sheet);
        const comment = await commentOn(ctx, ws, ref.address);
        comment.delete();
        await ctx.sync();
        return { sheet: ws.name, cell: ref.address, deleted: true };
      });
    },

    async "excel.add_comment"(args = {}) {
      if (!args.cell) throw new HostError(CODES.INVALID, "add_comment needs a cell address, e.g. B2");
      const ref = resolveRef(args.sheet, args.cell);
      guardAddress(ref.address);
      return run(async (ctx) => {
        const ws = sheetOf(ctx, ref.sheet);
        const comment = ctx.workbook.comments.add(ws.getRange(ref.address), args.text);
        comment.load("content");
        await ctx.sync();
        return { sheet: ws.name, cell: ref.address, comment: comment.content };
      });
    },

    async "excel.respond_to_comment"(args = {}) {
      if (!args.cell) throw new HostError(CODES.INVALID, "respond_to_comment needs a cell address, e.g. B2");
      const ref = resolveRef(args.sheet, args.cell);
      guardAddress(ref.address);
      const resolve = asBoolean(args.resolve, "resolve");
      return run(async (ctx) => {
        const ws = sheetOf(ctx, ref.sheet);
        const target = await commentOn(ctx, ws, ref.address);
        if (args.text) target.replies.add(args.text);
        if (resolve !== undefined) target.resolved = resolve;
        await ctx.sync();
        return { sheet: ws.name, cell: ref.address, replied: Boolean(args.text), resolved: resolve ?? false };
      });
    },

    // ── power-user & audit verbs beyond standard Office add-ins

    async "excel.set_borders"(args = {}) {
      if (!args.address) throw new HostError(CODES.INVALID, "set_borders needs an address, e.g. A1:D10");
      const ref = resolveRef(args.sheet, args.address);
      guardAddress(ref.address);
      const preset = String(args.preset ?? "").toLowerCase();
      if (!["grid", "box", "underline", "total", "none"].includes(preset)) {
        throw new HostError(CODES.INVALID, `unknown border preset “${args.preset}”; use grid, box, underline, total, or none`);
      }
      const WEIGHTS = { hairline: "Hairline", thin: "Thin", medium: "Medium", thick: "Thick" };
      const weight = WEIGHTS[String(args.weight ?? "Thin").toLowerCase()];
      if (!weight) throw new HostError(CODES.INVALID, `unknown border weight “${args.weight}”; use Hairline, Thin, Medium, or Thick`);
      const color = args.color ? normaliseColour(args.color, "color") : null;
      return run(async (ctx) => {
        const ws = sheetOf(ctx, ref.sheet);
        const range = ws.getRange(ref.address);
        range.load(["rowCount", "columnCount"]);
        await ctx.sync();
        const setEdge = (edge, style, w = weight) => {
          const b = range.format.borders.getItem(edge);
          b.style = style;
          if (style !== "None") {
            if (style !== "Double") b.weight = w;
            if (color) b.color = color;
          }
        };
        const outerEdges = ["EdgeTop", "EdgeBottom", "EdgeLeft", "EdgeRight"];
        const applicable = [...outerEdges];
        if (range.rowCount > 1) applicable.push("InsideHorizontal");
        if (range.columnCount > 1) applicable.push("InsideVertical");
        if (preset === "none") {
          for (const e of applicable) setEdge(e, "None");
        } else if (preset === "grid") {
          for (const e of applicable) setEdge(e, "Continuous");
        } else if (preset === "box") {
          for (const e of outerEdges) setEdge(e, "Continuous");
        } else if (preset === "underline") {
          setEdge("EdgeBottom", "Continuous");
        } else if (preset === "total") {
          setEdge("EdgeTop", "Continuous", "Thin");
          setEdge("EdgeBottom", "Double");
        }
        await ctx.sync();
        return { sheet: ws.name, address: ref.address, preset };
      });
    },

    async "excel.set_page_setup"(args = {}) {
      const PAPERS = { letter: "Letter", a4: "A4", legal: "Legal", tabloid: "Tabloid", a3: "A3" };
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        const ps = ws.pageLayout;
        if (args.orientation) {
          const o = String(args.orientation).toLowerCase();
          if (o !== "landscape" && o !== "portrait") throw new HostError(CODES.INVALID, `orientation must be landscape or portrait, got “${args.orientation}”`);
          ps.orientation = o === "landscape" ? "Landscape" : "Portrait";
        }
        if (args.paper_size) {
          const p = PAPERS[String(args.paper_size).toLowerCase()];
          if (!p) throw new HostError(CODES.INVALID, `unsupported paper_size “${args.paper_size}”; use Letter, A4, Legal, Tabloid, or A3`);
          ps.paperSize = p;
        }
        if (typeof args.print_gridlines === "boolean") ps.printGridlines = args.print_gridlines;
        if (args.print_title_rows) {
          const rawRows = String(args.print_title_rows).trim();
          const normRows = /^\d+$/.test(rawRows) ? `${rawRows}:${rawRows}` : rawRows;
          ps.setPrintTitleRows(normRows);
        }
        if (args.fit_to_pages_wide !== undefined || args.fit_to_pages_tall !== undefined) {
          ps.zoom = {
            scale: null,
            horizontalFitToPages: args.fit_to_pages_wide ?? 0,
            verticalFitToPages: args.fit_to_pages_tall ?? 0,
          };
        }
        await ctx.sync();
        return { sheet: ws.name, orientation: args.orientation ?? null, fit_to_pages_wide: args.fit_to_pages_wide ?? null };
      });
    },

    async "excel.find_and_replace"(args = {}) {
      if (args.query === undefined || args.query === null || String(args.query) === "") {
        throw new HostError(CODES.INVALID, "find_and_replace requires a non-empty query string");
      }
      const ref = resolveRef(args.sheet, args.address);
      if (ref.address) guardAddress(ref.address);
      return run(async (ctx) => {
        const ws = sheetOf(ctx, ref.sheet);
        const target = ref.address ? ws.getRange(ref.address) : ws.getUsedRangeOrNullObject(true);
        target.load("isNullObject,address");
        await ctx.sync();
        if (target.isNullObject) return { sheet: ws.name, replaced: 0 };
        const matchCase = asBoolean(args.match_case, "match_case") ?? false;
        const completeMatch = asBoolean(args.complete_match, "complete_match") ?? false;
        const count = target.replaceAll(String(args.query), String(args.replace ?? ""), {
          matchCase,
          completeMatch,
        });
        await ctx.sync();
        return { sheet: ws.name, address: bareAddress(target.address), replaced: count.value ?? 0 };
      });
    },

    async "excel.remove_duplicates"(args = {}) {
      if (!args.address) throw new HostError(CODES.INVALID, "remove_duplicates needs an address covering the table or range, e.g. A1:D50");
      const ref = resolveRef(args.sheet, args.address);
      guardAddress(ref.address);
      const hasHeader = asBoolean(args.has_header, "has_header") ?? true;
      return run(async (ctx) => {
        const ws = sheetOf(ctx, ref.sheet);
        const range = ws.getRange(ref.address);
        range.load("columnCount,address");
        await ctx.sync();
        let cols;
        if (Array.isArray(args.columns) && args.columns.length) {
          cols = args.columns.map((c) => {
            const n = Number(c);
            if (!Number.isInteger(n) || n < 1 || n > range.columnCount) {
              throw new HostError(CODES.BOUNDS, `column ${c} is out of range (1..${range.columnCount}) for ${bareAddress(range.address)}`);
            }
            return n - 1;
          });
        } else {
          cols = Array.from({ length: range.columnCount }, (_, i) => i);
        }
        const res = range.removeDuplicates(cols, hasHeader);
        res.load(["removed", "uniqueRemaining"]);
        await ctx.sync();
        return { sheet: ws.name, address: bareAddress(range.address), removed: res.removed, remaining: res.uniqueRemaining };
      });
    },

    async "excel.set_tab_color"(args = {}) {
      const color = normaliseColour(args.color, "color") ?? "";
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        ws.load("tabColor");
        await ctx.sync();
        const before = ws.tabColor ?? "";
        ws.tabColor = color;
        await ctx.sync();
        return { sheet: ws.name, color, before };
      });
    },

    async "excel.set_internal_link"(args = {}) {
      if (!args.cell) throw new HostError(CODES.INVALID, 'cell is the cell that receives the link, e.g. "A1"');
      const ref = resolveRef(args.sheet, args.cell);
      guardAddress(ref.address);
      const srcParsed = parseRange(ref.address);
      if (srcParsed.start.row !== srcParsed.end.row || srcParsed.start.col !== srcParsed.end.col) {
        throw new HostError(CODES.INVALID, `cell (${args.cell}) must be a single cell, e.g. "A1"`);
      }
      if (typeof args.target_sheet !== "string" || !args.target_sheet.trim()) {
        throw new HostError(CODES.INVALID, 'target_sheet is the sheet the link goes to, e.g. "Sheet2"');
      }
      const targetCell = bareAddress(args.target_cell ?? "A1");
      guardAddress(targetCell);
      return run(async (ctx) => {
        const ws = sheetOf(ctx, ref.sheet);
        const destWs = sheetOf(ctx, args.target_sheet.trim());
        const destRange = destWs.getRange(targetCell);
        destRange.load("address");
        await ctx.sync();
        const targetRef = `${quoteSheet(destWs.name)}!${targetCell}`;
        const cell = ws.getRange(ref.address);
        cell.hyperlink = {
          documentReference: targetRef,
          textToDisplay: String(args.label || destWs.name),
        };
        await ctx.sync();
        return { sheet: ws.name, cell: ref.address, target: targetRef };
      });
    },

    async "excel.group_rows"(args = {}) {
      if (!args.address) throw new HostError(CODES.INVALID, "group_rows needs a row range, e.g. 2:4");
      const ref = resolveRef(args.sheet, args.address);
      const parsed = parseRange(ref.address);
      if (parsed.entireColumn) throw new HostError(CODES.INVALID, `${args.address} is a column range; pass rows like "2:4" to group_rows`);
      const addr = formatRange(parsed);
      const ungroup = asBoolean(args.ungroup, "ungroup") ?? false;
      return run(async (ctx) => {
        const ws = sheetOf(ctx, ref.sheet);
        const range = ws.getRange(addr).getEntireRow();
        if (ungroup) range.ungroup("ByRows");
        else range.group("ByRows");
        await ctx.sync();
        return { sheet: ws.name, address: addr, grouped: !ungroup };
      });
    },

    async "excel.group_columns"(args = {}) {
      if (!args.address) throw new HostError(CODES.INVALID, "group_columns needs a column range, e.g. B:C");
      const ref = resolveRef(args.sheet, args.address);
      const parsed = parseRange(ref.address);
      if (parsed.entireRow) throw new HostError(CODES.INVALID, `${args.address} is a row range; pass columns like "B:C" to group_columns`);
      const addr = formatRange(parsed);
      const ungroup = asBoolean(args.ungroup, "ungroup") ?? false;
      return run(async (ctx) => {
        const ws = sheetOf(ctx, ref.sheet);
        const range = ws.getRange(addr).getEntireColumn();
        if (ungroup) range.ungroup("ByColumns");
        else range.group("ByColumns");
        await ctx.sync();
        return { sheet: ws.name, address: addr, grouped: !ungroup };
      });
    },

    async "excel.inspect_formulas"(args = {}) {
      const VOLATILE = /\b(INDIRECT|OFFSET|NOW|TODAY|RAND|RANDBETWEEN|CELL|INFO)\s*\(/i;
      // Match external workbook refs like '[Other.xlsx]Sheet1'!A1 or [Book2.xlsx]Sheet1!A1,
      // NOT Excel Table structured references like [@Qty] or Table1[Price].
      const EXTERNAL_BOOK = /\[[^\]\n]+\.(?:xlsx?|xlsm|xlsb|csv)\]|'\[[^\]\n]+\][^'\n]*'!/i;
      const ref = resolveRef(args.sheet, args.address);
      if (ref.address) guardAddress(ref.address);
      return run(async (ctx) => {
        const ws = sheetOf(ctx, ref.sheet);
        const target = ref.address ? ws.getRange(ref.address) : ws.getUsedRangeOrNullObject(true);
        target.load("isNullObject,address,rowCount,columnCount");
        await ctx.sync();
        if (target.isNullObject) return { sheet: ws.name, cells: 0, formulas: 0, errors: [], volatile: [], hardcodedInFormulaCols: [], externalRefs: [] };

        const rCount = Math.min(target.rowCount, 200);
        const cCount = Math.min(target.columnCount, 40);
        const slice = target.getCell(0, 0).getResizedRange(rCount - 1, cCount - 1);
        const fProp = formulaProp(slice);
        slice.load(["address", "values", fProp, "rowIndex", "columnIndex"]);
        await ctx.sync();

        const r0 = slice.rowIndex ?? 0;
        const c0 = slice.columnIndex ?? 0;
        const cellAddr = (r, c) => `${numberToColumn(c0 + c + 1)}${r0 + r + 1}`;
        const errors = [];
        const volatile = [];
        const externalRefs = [];
        const colFormulaCounts = Array(cCount).fill(0);
        const colNumberCells = Array.from({ length: cCount }, () => []);
        let formulaCount = 0;

        const fmls = readFormulas(slice) ?? [];
        for (let r = 0; r < fmls.length; r += 1) {
          for (let c = 0; c < fmls[r].length; c += 1) {
            const f = fmls[r][c];
            const v = slice.values[r][c];
            const isF = typeof f === "string" && f.startsWith("=") && f !== v;
            if (isF) {
              formulaCount += 1;
              colFormulaCounts[c] += 1;
              const unquoted = f.replace(/"(?:""|[^"])*"/g, '""');
              if (VOLATILE.test(unquoted)) volatile.push({ cell: cellAddr(r, c), formula: f });
              if (EXTERNAL_BOOK.test(unquoted)) externalRefs.push({ cell: cellAddr(r, c), formula: f });
            } else if (typeof v === "number" && r > 0) {
              colNumberCells[c].push({ cell: cellAddr(r, c), value: v });
            }
            if (typeof v === "string" && ERROR_VALUE.test(v)) {
              errors.push({ cell: cellAddr(r, c), error: v, formula: isF ? f : null });
            }
          }
        }

        const hardcodedInFormulaCols = [];
        for (let c = 0; c < cCount; c += 1) {
          if (colFormulaCounts[c] >= 3 && colNumberCells[c].length > 0 && colNumberCells[c].length <= Math.ceil(colFormulaCounts[c] / 2)) {
            for (const item of colNumberCells[c].slice(0, 10)) hardcodedInFormulaCols.push(item);
          }
        }

        return {
          sheet: ws.name,
          address: bareAddress(slice.address),
          truncated: target.rowCount > rCount || target.columnCount > cCount,
          cells: rCount * cCount,
          formulas: formulaCount,
          errors: errors.slice(0, 30),
          volatile: volatile.slice(0, 20),
          externalRefs: externalRefs.slice(0, 20),
          hardcodedInFormulaCols: hardcodedInFormulaCols.slice(0, 20),
        };
      });
    },

    async "excel.summarize_column"(args = {}) {
      const ref = resolveRef(args.sheet, args.address);
      if (ref.address) guardAddress(ref.address);
      return run(async (ctx) => {
        const ws = sheetOf(ctx, ref.sheet);
        const target = ref.address ? ws.getRange(ref.address) : ws.getUsedRangeOrNullObject(true);
        target.load("isNullObject,address,rowCount,columnCount");
        await ctx.sync();
        if (target.isNullObject) return { sheet: ws.name, rows: 0, columns: [] };

        const rCount = Math.min(target.rowCount, 500);
        const cCount = Math.min(target.columnCount, 30);
        const slice = target.getCell(0, 0).getResizedRange(rCount - 1, cCount - 1);
        slice.load("address,values,text,numberFormat");
        await ctx.sync();

        const hasHeader = asBoolean(args.has_header, "has_header") ?? true;
        const headers = hasHeader ? slice.values[0] : Array.from({ length: cCount }, (_, i) => `Column ${i + 1}`);
        const dataRows = hasHeader ? slice.values.slice(1) : slice.values;
        const textRows = Array.isArray(slice.text) ? (hasHeader ? slice.text.slice(1) : slice.text) : [];
        const fmtRows = Array.isArray(slice.numberFormat) ? (hasHeader ? slice.numberFormat.slice(1) : slice.numberFormat) : [];
        const columns = [];

        for (let c = 0; c < cCount; c += 1) {
          const vals = dataRows.map((row) => row[c]);
          const nonEmpty = [];
          const nums = [];
          let dateCount = 0;
          const datePairs = [];
          const freq = new Map();
          for (let r = 0; r < vals.length; r += 1) {
            const v = vals[r];
            if (v === "" || v === null || v === undefined) continue;
            nonEmpty.push(v);
            const fmt = fmtRows[r]?.[c];
            const shown = textRows[r]?.[c];
            const isNum = typeof v === "number" && Number.isFinite(v);
            const isDate = isNum && isDateFormat(fmt);
            if (isDate) {
              dateCount += 1;
              datePairs.push({ serial: v, label: shown || String(v) });
            }
            if (isNum) nums.push(v);
            const k = isDate && shown ? String(shown) : String(v);
            freq.set(k, (freq.get(k) ?? 0) + 1);
          }
          const col = {
            name: String(headers[c] || `Column ${c + 1}`),
            count: vals.length,
            non_empty: nonEmpty.length,
            missing: vals.length - nonEmpty.length,
            unique: freq.size,
          };
          const isDateCol = nums.length > 0 && dateCount > nums.length / 2;
          const topValues = () =>
            [...freq.entries()]
              .sort((a, b) => b[1] - a[1])
              .slice(0, 5)
              .map(([value, count]) => ({ value, count }));
          if (isDateCol) {
            datePairs.sort((a, b) => a.serial - b.serial);
            col.date = {
              count: datePairs.length,
              min: datePairs[0].label,
              max: datePairs[datePairs.length - 1].label,
            };
            col.top_values = topValues();
          } else if (nums.length > 0) {
            nums.sort((a, b) => a - b);
            const n = nums.length;
            const sum = nums.reduce((a, b) => a + b, 0);
            const mean = sum / n;
            const variance = nums.reduce((a, x) => a + (x - mean) ** 2, 0) / n;
            const quantile = (q) => {
              const pos = q * (n - 1);
              const lo = Math.floor(pos);
              const hi = Math.ceil(pos);
              const val = nums[lo] + (nums[hi] - nums[lo]) * (pos - lo);
              return Math.round(val * 10000) / 10000;
            };
            col.numeric = {
              count: n,
              min: nums[0],
              p25: quantile(0.25),
              median: quantile(0.5),
              mean: Math.round(mean * 10000) / 10000,
              p75: quantile(0.75),
              max: nums[n - 1],
              stdev: Math.round(Math.sqrt(variance) * 10000) / 10000,
              sum: Math.round(sum * 10000) / 10000,
            };
            if (nums.length < nonEmpty.length) col.top_values = topValues();
          } else {
            col.top_values = topValues();
          }
          columns.push(col);
        }

        return {
          sheet: ws.name,
          address: bareAddress(slice.address),
          rows_profiled: dataRows.length,
          truncated: target.rowCount > rCount || target.columnCount > cCount,
          columns,
        };
      });
    },

    async "excel.insert_table_column"(args = {}) {
      if (typeof args.name !== "string" || !args.name.trim()) {
        throw new HostError(CODES.INVALID, "insert_table_column requires a non-empty column name");
      }
      const colName = args.name.trim();
      if (args.formula && localSeparatorIn(args.formula)) {
        throw new HostError(CODES.INVALID, `formula has ";" between arguments; write formulas in English syntax using commas`);
      }
      return run(async (ctx) => {
        const { table, rows } = await tableOf(ctx, args);
        table.load(["name", "worksheet/name"]);
        const col = table.columns.add(args.index ?? -1, null, colName);
        col.load("name");
        await ctx.sync();
        if (rows > 0 && (args.formula || Array.isArray(args.values))) {
          const body = col.getDataBodyRange();
          if (args.formula) {
            const formula = String(args.formula);
            const strippedFormula = formula.replace(/"(?:""|[^"])*"/g, "").replace(/\[[^\]]*\]/g, "");
            const hasRelativeA1 = /(?:^|[^A-Za-z0-9_$])\$?[A-Za-z]{1,3}\d{1,7}\b/.test(strippedFormula);
            if (rows > 1 && hasRelativeA1 && typeof body.getCell === "function") {
              const first = body.getCell(0, 0);
              setFormulas(first, [[formula]]);
              if (typeof first.autoFill === "function") first.autoFill(body, "FillCopy");
              else setFormulas(body, Array.from({ length: rows }, () => [formula]));
            } else {
              setFormulas(body, Array.from({ length: rows }, () => [formula]));
            }
          } else {
            body.values = Array.from({ length: rows }, (_, i) => {
              const v = args.values[i];
              return [v === null || v === undefined ? "" : asLiteral(v)];
            });
          }
          await ctx.sync();
        }
        return { sheet: table.worksheet?.name ?? args.sheet ?? null, table: table.name, column: col.name, rows };
      });
    },

    async "excel.toggle_table_totals"(args = {}) {
      const SUBTOTAL_FN = { sum: 109, average: 101, count: 103, min: 105, max: 104 };
      const escapeStructuredRef = (name) => String(name).replace(/(['[\]#@])/g, "'$1");
      const show = asBoolean(args.show, "show") ?? true;
      const entries = show && args.totals && typeof args.totals === "object" ? Object.entries(args.totals) : [];
      for (const [, spec] of entries) {
        const rawSpec = spec === null || spec === undefined ? "" : String(spec);
        if (rawSpec.startsWith("=") && localSeparatorIn(rawSpec)) {
          throw new HostError(CODES.INVALID, `formula has ";" between arguments; write formulas in English syntax using commas`);
        }
      }
      return run(async (ctx) => {
        const { table } = await tableOf(ctx, args);
        table.load(["name", "worksheet/name"]);
        // Validate ALL column keys before mutating table.showTotals so an invalid column name never partially mutates the table.
        const resolvedCols = [];
        if (entries.length) {
          for (const [colName, spec] of entries) {
            const col = table.columns.getItemOrNullObject ? table.columns.getItemOrNullObject(colName) : table.columns.getItem(colName);
            if (table.columns.getItemOrNullObject) col.load("isNullObject");
            resolvedCols.push({ colName, spec, col });
          }
          await ctx.sync();
          if (table.columns.getItemOrNullObject) {
            const missing = resolvedCols.find((c) => c.col.isNullObject);
            if (missing) throw new HostError(CODES.INVALID, `table ${table.name} has no column “${missing.colName}”`);
          }
        }
        table.showTotals = show;
        await ctx.sync();
        if (resolvedCols.length) {
          for (const { colName, spec, col } of resolvedCols) {
            const totalCell = col.getTotalRowRange();
            const rawSpec = spec === null || spec === undefined ? "" : String(spec);
            const fnCode = SUBTOTAL_FN[rawSpec.toLowerCase()];
            if (fnCode) setFormulas(totalCell, [[`=SUBTOTAL(${fnCode},[${escapeStructuredRef(colName)}])`]]);
            else if (rawSpec.startsWith("=")) setFormulas(totalCell, [[rawSpec]]);
            else totalCell.values = [[asLiteral(rawSpec)]];
          }
          await ctx.sync();
        }
        return { sheet: table.worksheet?.name ?? args.sheet ?? null, table: table.name, show_totals: show };
      });
    },

    async "excel.set_table_style"(args = {}) {
      return run(async (ctx) => {
        const { table } = await tableOf(ctx, args);
        table.load(["name", "worksheet/name"]);
        if (args.style) table.style = String(args.style);
        if (typeof args.banded_rows === "boolean") table.showBandedRows = args.banded_rows;
        if (typeof args.banded_columns === "boolean") table.showBandedColumns = args.banded_columns;
        if (typeof args.filter_button === "boolean") table.showFilterButton = args.filter_button;
        await ctx.sync();
        return { sheet: table.worksheet?.name ?? args.sheet ?? null, table: table.name, style: args.style ?? null };
      });
    },

    async "excel.dependency_map"() {
      return run(async (ctx) => {
        const sheets = ctx.workbook.worksheets;
        sheets.load("items/name");
        await ctx.sync();
        const canonicalName = new Map(sheets.items.map((w) => [w.name.toLowerCase(), w.name]));
        const list = sheets.items.slice(0, 20);
        const edgeCounts = new Map();
        const formulaTotals = {};
        const referenced = new Set();
        const referencing = new Set();
        let truncated = sheets.items.length > list.length;

        for (const ws of list) {
          const used = ws.getUsedRangeOrNullObject(true);
          used.load(["isNullObject", "rowCount", "columnCount"]);
          await ctx.sync();
          if (used.isNullObject) {
            formulaTotals[ws.name] = 0;
            continue;
          }
          const rCount = Math.min(used.rowCount, 500);
          const cCount = Math.min(used.columnCount, 40);
          if (used.rowCount > rCount || used.columnCount > cCount) truncated = true;
          const slice = used.getCell(0, 0).getResizedRange(rCount - 1, cCount - 1);
          const fProp = formulaProp(slice);
          slice.load(["values", fProp]);
          await ctx.sync();
          let count = 0;
          const fmls = readFormulas(slice) ?? [];
          const vals = slice.values ?? [];
          for (let r = 0; r < fmls.length; r += 1) {
            for (let c = 0; c < fmls[r].length; c += 1) {
              const f = fmls[r][c];
              if (typeof f !== "string" || !f.startsWith("=") || f === vals[r]?.[c]) continue;
              count += 1;
              for (const ref of formulaReferences(f)) {
                if (!ref.sheet || ref.sheet.toLowerCase() === ws.name.toLowerCase()) continue;
                const targetSheet = canonicalName.get(ref.sheet.toLowerCase()) ?? ref.sheet;
                const key = `${ws.name}\u0000${targetSheet}`;
                edgeCounts.set(key, (edgeCounts.get(key) ?? 0) + 1);
                referencing.add(ws.name);
                referenced.add(targetSheet);
              }
            }
          }
          formulaTotals[ws.name] = count;
        }

        const edges = [...edgeCounts.entries()]
          .map(([k, count]) => {
            const [from, to] = k.split("\u0000");
            return { from, to, references: count };
          })
          .sort((a, b) => b.references - a.references);

        const adj = new Map();
        const nodeSet = new Set();
        for (const e of edges) {
          nodeSet.add(e.from);
          nodeSet.add(e.to);
          if (!adj.has(e.from)) adj.set(e.from, []);
          adj.get(e.from).push(e.to);
        }
        const potentialCycles = findCycles(nodeSet, adj);
        const orphanSheets = list.map((w) => w.name).filter((n) => !referenced.has(n) && !referencing.has(n));
        return {
          sheets_scanned: list.length,
          truncated,
          edges,
          potential_cycles: potentialCycles,
          orphan_sheets: orphanSheets,
          formula_totals: formulaTotals,
        };
      });
    },

    async "excel.compare_ranges"(args = {}) {
      if (!args.address_a) throw new HostError(CODES.INVALID, "address_a is required");
      const refA = resolveRef(args.sheet_a, args.address_a);
      const refB = resolveRef(args.sheet_b ?? refA.sheet, args.address_b ?? refA.address);
      guardAddress(refA.address);
      guardAddress(refB.address);
      let tol = 1e-9;
      if (args.tolerance !== undefined && args.tolerance !== null && args.tolerance !== "") {
        const parsedTol = Number(args.tolerance);
        if (!Number.isFinite(parsedTol) || parsedTol < 0) {
          throw new HostError(CODES.INVALID, `tolerance must be a non-negative number, got “${args.tolerance}”`);
        }
        tol = parsedTol;
      }
      return run(async (ctx) => {
        const wsA = sheetOf(ctx, refA.sheet);
        const wsB = sheetOf(ctx, refB.sheet);
        wsA.load("name");
        wsB.load("name");
        const rA = wsA.getRange(refA.address);
        const rB = wsB.getRange(refB.address);
        rA.load(["address", "rowIndex", "columnIndex", "rowCount", "columnCount"]);
        rB.load(["address", "rowIndex", "columnIndex", "rowCount", "columnCount"]);
        await ctx.sync();
        const rows = Math.min(rA.rowCount, rB.rowCount, 500);
        const cols = Math.min(rA.columnCount, rB.columnCount, 50);
        const truncated = Math.min(rA.rowCount, rB.rowCount) > 500 || Math.min(rA.columnCount, rB.columnCount) > 50;
        const sliceA = (rA.rowCount > rows || rA.columnCount > cols) && typeof rA.getCell === "function"
          ? rA.getCell(0, 0).getResizedRange(rows - 1, cols - 1)
          : rA;
        const sliceB = (rB.rowCount > rows || rB.columnCount > cols) && typeof rB.getCell === "function"
          ? rB.getCell(0, 0).getResizedRange(rows - 1, cols - 1)
          : rB;
        const fPropA = formulaProp(sliceA);
        const fPropB = formulaProp(sliceB);
        sliceA.load(["values", fPropA]);
        sliceB.load(["values", fPropB]);
        await ctx.sync();
        const diffs = [];
        let changed = 0;
        let totalVariance = 0;
        let maxAbsDelta = 0;

        for (let r = 0; r < rows; r += 1) {
          for (let c = 0; c < cols; c += 1) {
            const va = sliceA.values[r]?.[c];
            const vb = sliceB.values[r]?.[c];
            const fa = readFormulas(sliceA)?.[r]?.[c];
            const fb = readFormulas(sliceB)?.[r]?.[c];
            const bothNum = typeof va === "number" && typeof vb === "number";
            const valueDiff = bothNum ? Math.abs(vb - va) > tol : va !== vb;
            const isFormulaA = typeof fa === "string" && fa.startsWith("=") && fa !== va;
            const isFormulaB = typeof fb === "string" && fb.startsWith("=") && fb !== vb;
            const formulaChanged = (isFormulaA || isFormulaB) && (isFormulaA !== isFormulaB || fa !== fb);
            if (!valueDiff && !formulaChanged) continue;
            changed += 1;
            const delta = bothNum ? Math.round((vb - va) * 1e6) / 1e6 : null;
            if (delta !== null) {
              totalVariance += delta;
              if (Math.abs(delta) > maxAbsDelta) maxAbsDelta = Math.abs(delta);
            }
            if (diffs.length < 50) {
              diffs.push({
                cell_a: formatCell({ row: rA.rowIndex + r + 1, col: rA.columnIndex + c + 1 }),
                cell_b: formatCell({ row: rB.rowIndex + r + 1, col: rB.columnIndex + c + 1 }),
                a: va,
                b: vb,
                ...(delta !== null ? { delta, pct_delta: va !== 0 ? Math.round(((vb - va) / Math.abs(va)) * 10000) / 100 : null } : {}),
                ...(formulaChanged ? { formula_a: fa, formula_b: fb } : {}),
              });
            }
          }
        }
        return {
          range_a: `${wsA.name}!${bareAddress(rA.address)}`,
          range_b: `${wsB.name}!${bareAddress(rB.address)}`,
          shape_mismatch: rA.rowCount !== rB.rowCount || rA.columnCount !== rB.columnCount,
          cells_compared: rows * cols,
          ...(truncated ? { truncated: true } : {}),
          identical: changed === 0 && !truncated && rA.rowCount === rB.rowCount && rA.columnCount === rB.columnCount,
          changed_count: changed,
          total_numeric_variance: Math.round(totalVariance * 1e6) / 1e6,
          max_abs_delta: Math.round(maxAbsDelta * 1e6) / 1e6,
          diffs,
        };
      });
    },

    async "excel.clean_range"(args = {}) {
      if (!args.address) throw new HostError(CODES.INVALID, "address is required");
      const ref = resolveRef(args.sheet, args.address);
      guardAddress(ref.address);
      const parsedRange = parseRange(ref.address);
      const totalCells = (parsedRange.end.row - parsedRange.start.row + 1) * (parsedRange.end.col - parsedRange.start.col + 1);
      if (totalCells > LIMITS.writeCells) {
        throw new HostError(CODES.TOO_LARGE, `that is ${totalCells} cells; the limit for one clean_range is ${LIMITS.writeCells}`);
      }
      const doTrim = asBoolean(args.trim, "trim") ?? true;
      const doCoerce = asBoolean(args.coerce_numbers, "coerce_numbers") ?? true;
      const textCase = String(args.text_case ?? "none").toLowerCase();
      if (!["none", "title", "upper", "lower"].includes(textCase)) {
        throw new HostError(CODES.INVALID, `text_case must be none, title, upper, or lower; got ${JSON.stringify(args.text_case)}`);
      }
      const toTitle = (s) => s.replace(/\w\S*/g, (w) => w[0].toUpperCase() + w.slice(1).toLowerCase());
      const tryNumber = (s) => {
        const trimmed = s.trim();
        if (!trimmed) return null;
        // Accounting negatives in parentheses: "($1,250.50)", "(500)", "(12.5%)"
        const paren = /^\(([^()]+)\)$/.exec(trimmed);
        const body = paren ? paren[1].trim() : trimmed;
        const pct = body.endsWith("%");
        const raw = (pct ? body.slice(0, -1) : body).trim();
        // Leading +/- sign before or after optional currency symbol: "-$1,250.50", "+$500", "$-1,250.50", "$+500"
        const signBefore = /^([+-])\s*([£$€¥]\s*)?(.+)$/.exec(raw);
        const signAfter = !signBefore ? /^([£$€¥]\s*)([+-])\s*(.+)$/.exec(raw) : null;
        const sign = signBefore ? signBefore[1] : signAfter ? signAfter[2] : "";
        const hasCurrency = Boolean((signBefore && signBefore[2]) || signAfter || /^[£$€¥]/.test(raw));
        const negative = Boolean(paren || sign === "-");
        const numPart = (signBefore ? signBefore[3] : signAfter ? signAfter[3] : raw.replace(/^[£$€¥]\s*/, "")).trim();
        // Only strip valid thousands-separator commas ("1,234.50"), never European decimal commas ("12,50").
        const stripped = /^\d{1,3}(?:,\d{3})+(?:\.\d+)?$/.test(numPart) ? numPart.replace(/,/g, "") : numPart;
        // Preserve leading-zero codes (ZIP "02138", ID "0042") as text unless formatted with currency/percent/sign.
        const plainInteger = !paren && !pct && !sign && !hasCurrency;
        if (plainInteger && /^0\d+$/.test(stripped)) return null;
        if (!/^\d+(?:\.\d+)?$/.test(stripped)) return null;
        const n = Number(stripped) * (negative ? -1 : 1);
        if (!Number.isFinite(n)) return null;
        return pct ? n / 100 : n;
      };
      return run(async (ctx) => {
        const ws = sheetOf(ctx, ref.sheet);
        ws.load("name");
        const range = ws.getRange(ref.address);
        const fProp = formulaProp(range);
        range.load(["address", "values", fProp, "hasSpill", "rowIndex", "columnIndex", "rowCount", "columnCount"]);
        await ctx.sync();
        // Detect dynamic-array spill children inside the range: external spills must not
        // be overwritten, and internal spill children must stay "" so the formula keeps spilling.
        const spillChildren = new Set();
        if (range.hasSpill && typeof range.getCell === "function") {
          const probes = [];
          for (let r = 0; r < range.rowCount && probes.length < SPILL_CHECK_CELLS; r++) {
            for (let c = 0; c < range.columnCount && probes.length < SPILL_CHECK_CELLS; c++) {
              const cell = range.getCell(r, c);
              if (typeof cell.getSpillParentOrNullObject !== "function") continue;
              const parent = cell.getSpillParentOrNullObject();
              parent.load(["isNullObject", "rowIndex", "columnIndex", "address"]);
              probes.push({ r, c, parent });
            }
          }
          if (probes.length) {
            await ctx.sync();
            for (const { r, c, parent } of probes) {
              if (parent.isNullObject) continue;
              const isParentItself = parent.rowIndex === range.rowIndex + r && parent.columnIndex === range.columnIndex + c;
              if (isParentItself) continue;
              const within =
                parent.rowIndex >= range.rowIndex && parent.rowIndex < range.rowIndex + range.rowCount &&
                parent.columnIndex >= range.columnIndex && parent.columnIndex < range.columnIndex + range.columnCount;
              if (!within) {
                throw new HostError(CODES.INVALID, `${ws.name}!${formatCell({ row: range.rowIndex + r + 1, col: range.columnIndex + c + 1 })} is filled by the array formula in ${bareAddress(parent.address)}; clean outside its spill range`);
              }
              spillChildren.add(`${r},${c}`);
            }
          }
        }
        let cleaned = 0;
        let coerced = 0;
        let formulasKept = 0;
        const fmls = readFormulas(range);
        const next = fmls.map((row, r) =>
          row.map((f, c) => {
            if (spillChildren.has(`${r},${c}`)) return "";
            const raw = range.values[r]?.[c];
            if (typeof f === "string" && f.startsWith("=") && f !== raw) {
              formulasKept += 1;
              return f;
            }
            if (typeof raw !== "string") return raw;
            let val = doTrim ? raw.replace(/\u00a0/g, " ").replace(/\s+/g, " ").trim() : raw;
            if (doCoerce) {
              const num = tryNumber(val);
              if (num !== null) {
                coerced += 1;
                cleaned += 1;
                return num;
              }
            }
            if (textCase === "upper") val = val.toUpperCase();
            else if (textCase === "lower") val = val.toLowerCase();
            else if (textCase === "title") val = toTitle(val);
            if (val !== raw) cleaned += 1;
            // Writing to range.formulas/formulas2 parses strings starting with =/+/-/@ as
            // formulas and coerces numeric/leading-zero/boolean/date strings unless escaped with '.
            return asLiteral(val, { forceText: NEEDS_TEXT_ESCAPE.test(val.trim()) });
          }),
        );
        setFormulas(range, next);
        await ctx.sync();
        return {
          sheet: ws.name,
          address: bareAddress(range.address),
          cells_cleaned: cleaned,
          numbers_coerced: coerced,
          formulas_preserved: formulasKept,
          anchor: excelAnchor(ws.name, bareAddress(range.address)),
        };
      });
    },

    async "excel.list_filters"(args = {}) {
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        ws.load("name");
        const af = ws.autoFilter;
        af?.load?.(["enabled", "isDataFiltered", "criteria"]);
        const tables = ws.tables;
        tables?.load?.("items/name");
        await ctx.sync();
        let sheetFilter = null;
        if (af?.enabled) {
          let rangeAddr = null;
          try {
            const r = af.getRange();
            r.load("address");
            await ctx.sync();
            rangeAddr = bareAddress(r.address);
          } catch { /* no range */ }
          sheetFilter = {
            enabled: true,
            filtered: Boolean(af.isDataFiltered),
            address: rangeAddr,
            criteria: af.criteria ?? [],
          };
        }
        const tableFilters = [];
        for (const t of tables?.items ?? []) {
          try {
            t.columns.load("items/name,items/filter/criteria");
            await ctx.sync();
            const active = t.columns.items
              .filter((col) => col.filter?.criteria)
              .map((col) => ({ column: col.name, criteria: col.filter.criteria }));
            if (active.length) tableFilters.push({ table: t.name, active });
          } catch { /* older Excel */ }
        }
        return { sheet: ws.name, sheet_filter: sheetFilter, table_filters: tableFilters };
      });
    },

    async "excel.convert_to_values"(args = {}) {
      if (!args.address) throw new HostError(CODES.INVALID, "address is required");
      const ref = resolveRef(args.sheet, args.address);
      guardAddress(ref.address);
      const target = await describeTarget(ref.sheet, ref.address, null, { resize: false });
      await guardSpill(target.sheet, target.address);
      return run(async (ctx) => {
        const ws = sheetOf(ctx, target.sheet);
        ws.load("name");
        const range = ws.getRange(ref.address);
        const fProp = formulaProp(range);
        range.load(["address", "values", fProp]);
        await ctx.sync();
        let formulaCount = 0;
        const fmls = readFormulas(range) ?? [];
        const vals = range.values;
        for (let r = 0; r < fmls.length; r++) {
          for (let c = 0; c < fmls[r].length; c++) {
            const f = fmls[r][c];
            if (typeof f === "string" && f.startsWith("=") && f !== vals[r]?.[c]) formulaCount += 1;
          }
        }
        if (typeof range.copyFrom === "function") {
          range.copyFrom(range, "Values");
        } else {
          range.values = vals.map((row) =>
            row.map((v) => (typeof v === "string" ? asLiteral(v, { forceText: NEEDS_TEXT_ESCAPE.test(v.trim()) }) : v)),
          );
        }
        await ctx.sync();
        return {
          sheet: ws.name,
          address: bareAddress(range.address),
          formulas_frozen: formulaCount,
          anchor: excelAnchor(ws.name, bareAddress(range.address)),
        };
      });
    },

    async "excel.set_sheet_visibility"(args = {}) {
      const VIS = new Set(["Visible", "Hidden", "VeryHidden"]);
      if (!args.sheet) throw new HostError(CODES.INVALID, "sheet is required");
      if (!VIS.has(args.visibility)) {
        throw new HostError(CODES.INVALID, `visibility must be Visible, Hidden, or VeryHidden; got ${JSON.stringify(args.visibility)}`);
      }
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        ws.load(["name", "visibility"]);
        await ctx.sync();
        const before = ws.visibility;
        ws.visibility = args.visibility;
        await ctx.sync();
        return { sheet: ws.name, before, visibility: args.visibility };
      });
    },

    async "excel.configure_chart_series"(args = {}) {
      if (args.chart === undefined || args.chart === null || String(args.chart).trim() === "") {
        throw new HostError(CODES.INVALID, "configure_chart_series needs a chart name or zero-based index");
      }
      const TRENDLINES = new Set(["Linear", "Exponential", "Polynomial", "MovingAverage"]);
      const color = args.color ? normaliseColour(args.color, "color") : null;
      const showDataLabels = asBoolean(args.show_data_labels, "show_data_labels");
      const showPercentage = asBoolean(args.show_percentage, "show_percentage");
      const showCategory = asBoolean(args.show_category, "show_category");
      if (args.axis_group !== undefined && args.axis_group !== "Primary" && args.axis_group !== "Secondary") {
        throw new HostError(CODES.INVALID, `axis_group must be Primary or Secondary, got “${args.axis_group}”`);
      }
      if (args.trendline && args.trendline !== "none" && !TRENDLINES.has(args.trendline)) {
        throw new HostError(CODES.INVALID, `unknown trendline “${args.trendline}”`);
      }
      let idx = 0;
      if (args.series_index !== undefined && args.series_index !== null) {
        if (typeof args.series_index !== "number" || !Number.isInteger(args.series_index) || args.series_index < 0) {
          throw new HostError(CODES.INVALID, `series_index must be a non-negative integer, got “${args.series_index}”`);
        }
        idx = args.series_index;
      }
      return run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        ws.load("name");
        const charts = ws.charts;
        charts.load("items/name,items/chartType");
        await ctx.sync();
        const chart =
          typeof args.chart === "number"
            ? charts.items[args.chart]
            : charts.items.find((c) => c.name === String(args.chart)) ?? charts.items[Number(args.chart)];
        if (!chart) throw new HostError(CODES.INVALID, `no chart “${args.chart}” on ${ws.name}`);
        const cType = chart.chartType;
        if (showPercentage !== undefined && cType && !PIE_OR_DOUGHNUT.test(cType)) {
          throw new HostError(CODES.INVALID, "show_percentage is only supported on Pie and Doughnut charts");
        }
        if (cType && NO_AXES_CHARTS.has(cType)) {
          if (args.axis_group === "Primary" || args.axis_group === "Secondary") {
            throw new HostError(CODES.INVALID, `${cType} charts do not support a ${args.axis_group} axis`);
          }
          if (args.trendline && args.trendline !== "none") {
            throw new HostError(CODES.INVALID, `${cType} charts do not support trendlines`);
          }
        }
        chart.series.load("items/name");
        await ctx.sync();
        const series = chart.series.items[idx];
        if (!series) throw new HostError(CODES.BOUNDS, `chart “${chart.name}” has no series at index ${idx}`);
        if (color) {
          series.format?.fill?.setSolidColor?.(color);
          if (series.format?.line) series.format.line.color = color;
        }
        const hasLabelConfig =
          showPercentage !== undefined ||
          showCategory !== undefined ||
          Boolean(args.number_format);
        if (showDataLabels !== undefined) series.hasDataLabels = showDataLabels;
        else if (hasLabelConfig) series.hasDataLabels = true;
        if (series.dataLabels && showDataLabels !== false) {
          if (showPercentage !== undefined) series.dataLabels.showPercentage = showPercentage;
          if (showCategory !== undefined) series.dataLabels.showCategoryName = showCategory;
          if (args.number_format) {
            series.dataLabels.linkNumberFormat = false;
            series.dataLabels.numberFormat = String(args.number_format);
          }
        }
        if (args.axis_group === "Primary" || args.axis_group === "Secondary") {
          series.axisGroup = args.axis_group;
        }
        if (args.trendline) {
          if (series.trendlines?.load) {
            series.trendlines.load("items");
            await ctx.sync();
            for (const tl of series.trendlines.items ?? []) tl.delete?.();
          }
          if (TRENDLINES.has(args.trendline)) {
            series.trendlines?.add?.(args.trendline);
          }
        }
        await ctx.sync();
        return { sheet: ws.name, chart: chart.name, series_index: idx, series_name: series.name };
      });
    },
  };
}
