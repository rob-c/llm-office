// What a change will overwrite, read just before it is made, so it can be undone.
//
// Loaded the first time a change is about to be made: a pane that is only being read
// from never needs it (docs/01 §7.3 — the budget is what it takes to open the pane).

import { parseRange, formatRange, formatCell, numberToColumn } from "../../core/a1.js";

/** @param {object} h  the adapter's helpers, as extra.js takes them, plus CREATED */
export function inverseFor(h) {
  const { Excel, run, sheetOf, tableOf, pivotOf, describePivot, bareAddress, usedRangeOf, describeTarget, resolveRef, asLiteral, impl, toMatrix, widthOf, CREATED, AGGREGATIONS } = h;

  const resolveSheet = async (sheet) => {
    if (sheet) return sheet;
    return run(async (ctx) => {
      const ws = sheetOf(ctx);
      await ctx.sync();
      return ws.name;
    });
  };

  /** Before-state for the inverse operation; null when there is none to capture. */
  return async function captureInverse(change) {
    const { verb, args } = change;
    if (verb === "excel.append_rows" && args.table) return null;
    if (verb === "excel.write_range" || verb === "excel.write_formulas" || verb === "excel.append_rows") {
      const matrix = args.values ?? args.formulas;
      const rows = Array.isArray(matrix) ? matrix.length : 1;
      const cols = widthOf(Array.isArray(matrix) ? matrix : [matrix]);
      let anchor = args.address;
      if (verb === "excel.append_rows" && !args.table) {
        const used = await usedRangeOf(args.sheet);
        anchor = `A${used ? parseRange(used).end.row + 1 : 1}`;
      }
      const where = await describeTarget(args.sheet, anchor, toMatrix(matrix, rows, cols));
      const before = await run(async (ctx) => {
        const ws = ctx.workbook.worksheets.getItem(where.sheet);
        const range = ws.getRange(where.address);
        range.load(["address", "formulas"]);
        await ctx.sync();
        return { address: bareAddress(range.address), formulas: range.formulas };
      });
      return { verb: "excel.write_formulas", args: { sheet: where.sheet, address: before.address, formulas: before.formulas } };
    }
    if (verb === "excel.format_range") {
      const before = await impl["excel.read_format"]({ sheet: args.sheet, address: args.address });
      const f = before.format;
      return {
        verb: "excel.format_range",
        args: {
          sheet: before.sheet, address: args.address,
          bold: f.bold, italic: f.italic,
          ...(f.fontSize !== undefined ? { font_size: f.fontSize } : {}),
          number_format: f.numberFormat,
          fill: f.fill, font_color: f.fontColor, wrap_text: f.wrapText,
          horizontal_alignment: f.horizontalAlignment,
        },
      };
    }
    if (verb === "excel.add_sheet") return { verb: "excel.delete_sheet", args: { sheet: args.name } };
    if (verb === "excel.duplicate_sheet") return { verb: "excel.delete_sheet", args: { sheet: args.new_name } };
    if (verb === "excel.rename_sheet") return { verb: "excel.rename_sheet", args: { sheet: args.new_name, new_name: args.sheet } };
    // Excel names what it creates, so these are finished from the result
    // (completeInverse). Before the fix the undo named whichever chart or table was
    // last *before* the new one — and deleted that.
    if (CREATED[verb]) return { verb: CREATED[verb].undo, args: { sheet: args.sheet, [CREATED[verb].key]: null } };
    if (verb === "excel.create_pivot") return { verb: "excel.delete_pivot", args: { sheet: args.dest_sheet, pivot: args.name } };
    if (verb === "excel.add_table_row") {
      const rows = await run(async (ctx) => (await tableOf(ctx, args)).rows);
      return { verb: "excel.delete_table_row", args: { sheet: args.sheet, table: args.table, index: Number.isInteger(args.index) && args.index >= 0 && args.index < rows ? args.index : rows } };
    }
    if (verb === "excel.delete_table_row") {
      const values = await run(async (ctx) => {
        const { table, rows } = await tableOf(ctx, args);
        if (!(args.index >= 0 && args.index < rows)) return null;
        const row = table.rows.getItemAt(args.index);
        row.load("values");
        await ctx.sync();
        return row.values?.[0] ?? null;
      });
      return values ? { verb: "excel.add_table_row", args: { sheet: args.sheet, table: args.table, index: args.index, values } } : null;
    }
    if (verb === "excel.move_sheet") {
      const before = await run(async (ctx) => {
        const ws = ctx.workbook.worksheets.getItem(args.sheet);
        ws.load("position");
        await ctx.sync();
        return ws.position;
      });
      return { verb: "excel.move_sheet", args: { sheet: args.sheet, position: before } };
    }
    if (verb === "excel.update_pivot") {
      // The whole layout as it is now, not only the areas named: a field that moves
      // comes off another axis. (A refresh cannot be un-read; the layout still can be.)
      const before = await run(async (ctx) => describePivot(ctx, await pivotOf(ctx, args)));
      return {
        verb: "excel.update_pivot",
        args: {
          sheet: before.sheet,
          pivot: before.name,
          rows: before.rows,
          columns: before.columns,
          filters: before.filters,
          values: before.values.map((v) => ({ field: v.field, ...(AGGREGATIONS[v.summarize_by] ? { summarize_by: v.summarize_by } : {}) })),
        },
      };
    }
    if (verb === "excel.add_comment") return { verb: "excel.delete_comment", args: { sheet: await resolveSheet(args.sheet), cell: args.cell } };
    if (verb === "excel.set_named_range") {
      // A name that already existed is being pointed somewhere else: the undo points it
      // back. Deleting it — what this used to do — lost a name the user had defined.
      const names = await impl["excel.list_named_ranges"]();
      const was = names.names.find((n) => String(n.name).toLowerCase() === String(args.name ?? "").toLowerCase());
      if (!was) return { verb: "excel.delete_named_range", args: { name: args.name } };
      const ref = /^=?(?:'((?:[^']|'')+)'|([^'!]+))!(\$?[A-Z]+\$?\d+(?::\$?[A-Z]+\$?\d+)?)$/.exec(String(was.refers_to ?? ""));
      // A name defined by a formula rather than a range cannot be put back with this verb.
      return ref ? { verb: "excel.set_named_range", args: { name: was.name, sheet: (ref[1] ?? ref[2]).replace(/''/g, "'"), address: ref[3].replace(/\$/g, "") } } : null;
    }
    if (verb === "excel.fill_down") {
      const ref = resolveRef(args.sheet, args.address);
      const before = await run(async (ctx) => {
        const ws = sheetOf(ctx, ref.sheet);
        const range = ws.getRange(ref.address);
        range.load(["address", "formulas"]);
        await ctx.sync();
        return { sheet: ws.name, address: bareAddress(range.address), formulas: range.formulas };
      });
      return { verb: "excel.write_formulas", args: { sheet: before.sheet, address: before.address, formulas: before.formulas } };
    }
    if (verb === "excel.append_columns") {
      const rows = Array.isArray(args.values) ? args.values.length : 1;
      const width = Math.max(
        1,
        widthOf(Array.isArray(args.values) ? args.values : [args.values]),
        Array.isArray(args.headers) ? args.headers.length : 0,
      );
      const height = Array.isArray(args.headers) && args.headers.length ? rows + 1 : rows;
      const used = await usedRangeOf(args.sheet);
      const sheetName = await run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        ws.load("name");
        await ctx.sync();
        return ws.name;
      });
      const startCol = used ? parseRange(used).end.col + 1 : 1;
      const address = `${numberToColumn(startCol)}1:${numberToColumn(startCol + width - 1)}${height}`;
      return { verb: "excel.clear_range", args: { sheet: sheetName, address, clear_type: "contents" } };
    }
    if (verb === "excel.copy_range") {
      // The destination is given as a corner, but the copy lands on a block the size of
      // the source: all of it is put back, as formulas where it held formulas. (The
      // undo used to restore the corner cell and leave the rest overwritten.)
      const srcRef = resolveRef(args.sheet, args.source);
      const dstRef = resolveRef(args.dest_sheet ?? srcRef.sheet, args.dest);
      const { start, end } = parseRange(srcRef.address);
      const corner = parseRange(dstRef.address).start;
      const address = formatRange({ start: corner, end: { row: corner.row + (end.row - start.row), col: corner.col + (end.col - start.col) } });
      const before = await run(async (ctx) => {
        const ws = sheetOf(ctx, dstRef.sheet);
        const range = ws.getRange(address);
        range.load("formulas");
        await ctx.sync();
        return { sheet: ws.name, formulas: range.formulas };
      });
      return { verb: "excel.write_formulas", args: { sheet: before.sheet, address, formulas: before.formulas } };
    }
    if (verb === "excel.resize") {
      const before = await run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        const range = ws.getRange(args.address);
        const fmt = range.format;
        fmt.load(["columnWidth", "rowHeight"]);
        await ctx.sync();
        return { sheet: ws.name, column_width: fmt.columnWidth, row_height: fmt.rowHeight };
      });
      const back = { sheet: before.sheet, address: args.address };
      if (args.column_width && before.column_width) back.column_width = before.column_width;
      if (args.row_height && before.row_height) back.row_height = before.row_height;
      return back.column_width || back.row_height ? { verb: "excel.resize", args: back } : null;
    }
    if (verb === "excel.insert_columns") {
      return { verb: "excel.delete_columns", args: { sheet: await resolveSheet(args.sheet), address: args.address, count: args.count } };
    }
    if (verb === "excel.filter") return args.clear ? null : { verb: "excel.filter", args: { sheet: await resolveSheet(args.sheet), clear: true } };
    if (verb === "excel.insert_rows") {
      return { verb: "excel.delete_rows", args: { sheet: await resolveSheet(args.sheet), address: args.address, ...(args.count !== undefined ? { count: args.count } : {}) } };
    }
    if (verb === "excel.set_number_format") {
      const before = await impl["excel.read_format"]({ sheet: args.sheet, address: args.address });
      return { verb: "excel.set_number_format", args: { sheet: before.sheet, address: args.address, format: before.format.numberFormat } };
    }
    if (verb === "excel.set_tab_color") {
      const before = await run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        ws.load(["name", "tabColor"]);
        await ctx.sync();
        return { sheet: ws.name, color: ws.tabColor ?? "" };
      });
      return { verb: "excel.set_tab_color", args: before };
    }
    if (verb === "excel.toggle_table_totals") {
      const before = await run(async (ctx) => {
        const { table } = await tableOf(ctx, args);
        table.load(["name", "showTotals", "worksheet/name"]);
        await ctx.sync();
        return { sheet: table.worksheet?.name ?? args.sheet, table: table.name, show: Boolean(table.showTotals) };
      });
      return { verb: "excel.toggle_table_totals", args: before };
    }
    if (verb === "excel.hide_rows") return { verb: "excel.hide_rows", args: { ...args, sheet: await resolveSheet(args.sheet), hidden: args.hidden === false } };
    if (verb === "excel.hide_columns") return { verb: "excel.hide_columns", args: { ...args, sheet: await resolveSheet(args.sheet), hidden: args.hidden === false } };
    if (verb === "excel.merge_cells") return { verb: "excel.unmerge_cells", args: { sheet: await resolveSheet(args.sheet), address: args.address } };
    if (verb === "excel.freeze_panes") {
      const before = await run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        ws.load("name");
        const loc = ws.freezePanes?.getLocationOrNullObject?.();
        if (loc) loc.load(["isNullObject", "address"]);
        await ctx.sync();
        return { sheet: ws.name, address: loc && !loc.isNullObject ? bareAddress(loc.address) : null };
      }).catch(() => ({ sheet: args.sheet, address: null }));
      return before.address
        ? { verb: "excel.freeze_panes", args: { sheet: before.sheet, address: before.address, freeze: true } }
        : { verb: "excel.freeze_panes", args: { sheet: before.sheet, freeze: false } };
    }
    if (verb === "excel.protect_sheet") return { verb: "excel.protect_sheet", args: { sheet: await resolveSheet(args.sheet), protect: args.protect === false } };
    if (verb === "excel.clean_range" || verb === "excel.convert_to_values") {
      const before = await impl["excel.read_range"]({ sheet: args.sheet, address: args.address, include_formulas: true });
      let formulas;
      if (Array.isArray(before.formulas) && Array.isArray(before.formulas[0])) {
        formulas = before.formulas;
      } else {
        const start = parseRange(before.address).start;
        const byCell = new Map((before.formulas ?? []).map((f) => [f.cell, f.formula]));
        formulas = before.values.map((row, r) =>
          row.map((val, c) => {
            const cellFormula = byCell.get(formatCell({ row: start.row + r, col: start.col + c }));
            if (cellFormula !== undefined) return cellFormula;
            return asLiteral(val, { forceText: typeof val === "string" && /^0\d+$/.test(val) });
          }),
        );
      }
      return { verb: "excel.write_formulas", args: { sheet: before.sheet, address: before.address, formulas } };
    }
    if (verb === "excel.set_sheet_visibility") {
      const before = await run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        ws.load(["name", "visibility"]);
        await ctx.sync();
        return { sheet: ws.name, visibility: ws.visibility };
      });
      return { verb: "excel.set_sheet_visibility", args: before };
    }
    if (verb === "excel.goal_seek") {
      const current = await impl["excel.read_range"]({ sheet: args.sheet, address: args.by_changing });
      return { verb: "excel.write_range", args: { sheet: current.sheet, address: current.address, values: current.values } };
    }
    return null;
  };
}
