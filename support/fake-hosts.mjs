// Fake Office hosts, for driving an adapter's verbs without Office.
//
// Each is the object model one adapter actually touches, in the batched shape Office uses
// (`load(...)` then one `sync()`), with just enough state that a verb can succeed and be checked.
// Anything an adapter asks for that these do not provide should throw loudly: a fake that answers
// everything hides the bug it is meant to catch.

/** One Excel range: values, address, a format object, and the rule/format collections an adapter uses. */
export function excelRange(values = [["Region", "Sales"], ["North", 100]], address = "Sheet1!A1:B2") {
  const rows = values.length;
  const cols = Math.max(...values.map((row) => (Array.isArray(row) ? row.length : 1)));
  const conditional = [];
  const range = {
    address,
    rowCount: rows,
    columnCount: cols,
    rowIndex: 0,
    columnIndex: 0,
    cellCount: rows * cols,
    isNullObject: false,
    values,
    formulas: values,
    text: values,
    numberFormat: null,
    rowHidden: false,
    columnHidden: false,
    format: {
      font: { load() {} },
      fill: { load() {} },
      borders: { getItem: () => ({ load() {} }), load() {} },
      horizontalAlignment: null,
      verticalAlignment: null,
      wrapText: false,
      columnWidth: 64,
      rowHeight: 15,
      autofitColumns() {},
      autofitRows() {},
      load() {},
    },
    dataValidation: {
      load() {},
      rule: {},
      errorAlert: { load() {}, style: "Stop", message: "" },
      prompt: { load() {}, showPrompt: false, title: "", message: "" },
      clear() {
        range.dataValidation.rule = {};
      },
    },
    conditionalFormats: {
      load() {},
      get items() {
        return conditional;
      },
      add: (type) => {
        // Office hands back a rule whose shape depends on its type; each carries a format to paint.
        const part = () => ({ format: { fill: {}, font: {} }, rule: {} });
        const made = {
          type,
          load() {},
          delete() {},
          format: { fill: {}, font: {} },
          rule: {},
          cellValue: part(),
          textConditionalFormat: part(),
          custom: part(),
          topBottom: part(),
          colorScale: { load() {}, criteria: {}, format: { fill: {} } },
        };
        conditional.push(made);
        return made;
      },
      getItemAt: (index) => conditional[index],
      clearAll: () => {
        conditional.length = 0;
      },
      getCount: () => conditional.length,
    },
    getConditionalFormats: () => range.conditionalFormats,
    sort: { load() {}, apply: () => {}, fields: { load() {}, add: () => ({}) }, clear() {} },
    autoFill: () => {},
    autoFillDest: () => {},
    copyFrom: () => {},
    removeDuplicates: (columns, includesHeader) => {
      range.deduped = { columns, includesHeader };
      return { load() {}, removed: 0, uniqueRemaining: rows };
    },
    group: (option) => {
      range.grouped = option;
    },
    ungroup: () => {
      range.ungrouped = true;
    },
    replaceAll: (find, replace, options) => {
      range.replaced = { find, replace, options };
      return { load() {}, count: 0 };
    },
    worksheet: { name: "Sheet1", load() {} },
    load() {},
    clear() {},
    merge() {},
    unmerge() {},
    insert() {},
    delete() {},
    getCell: () => range,
    getResizedRange: () => range,
    getEntireRow: () => range,
    getEntireColumn: () => range,
    getBoundingRect: () => range,
    getIntersectionOrNullObject: () => range,
    getRangeByIndexes: () => range,
    getOffsetRange: () => range,
    getSurroundingRegion: () => range,
    getSpecialCellsOrNullObject: () => range,
    getUsedRangeOrNullObject: () => range,
    getValuesOnly: () => range,
    getColumn: () => range,
    getRow: () => range,
  };
  return range;
}

/** A table with two rows and two columns, and the columns/rows collections an adapter uses. */
export function excelTable(name = "Sales") {
  const table = {
    name,
    showTotals: false,
    delete() {},
    getDataBodyRange: () => excelRange([["North", 100]]),
    getHeaderRowRange: () => excelRange([["Region", "Sales"]]),
    getTotalRowRange: () => excelRange([["Total", 100]]),
    style: "TableStyleMedium2",
    worksheet: { name: "Sheet1", load() {} },
    load() {},
    getRange: () => excelRange(),
    columns: {
      items: [{ name: "Region", load() {} }, { name: "Sales", load() {} }],
      load() {},
      add: () => ({ name: "New", load() {} }),
      getItem: () => ({ name: "Sales", load() {} }),
    },
    rows: {
      items: [{ values: [["North", 100]], load() {} }],
      count: 1,
      load() {},
      add: () => ({ values: [["South", 50]], load() {} }),
      getItemAt: () => ({ values: [["North", 100]], load() {} }),
    },
  };
  return table;
}

/** A pivot with the hierarchies an adapter reshapes. */
export function excelPivot(name = "Pivot1") {
  return {
    name,
    load() {},
    refresh() {},
    delete() {},
    layouts: [],
    rowHierarchies: { items: [{ name: "Region", load() {}, fields: { items: [], load() {} } }], load() {} },
    columnHierarchies: { items: [], load() {} },
    dataHierarchies: { items: [], load() {} },
    filterHierarchies: { items: [], load() {} },
    getDataSourceString: () => "Sheet1!A1:B9",
  };
}

/** A worksheet with the collections an adapter reaches for. */
export function excelSheet(name = "Sheet1") {
  const sheet = {
    name,
    position: 0,
    visibility: "Visible",
    tabColor: null,
    load() {},
    activate() {},
    delete() {},
    getRange: (address) => excelRange(undefined, `${name}!${address ?? "A1:B2"}`),
    getRangeByIndexes: () => excelRange(),
    getUsedRangeOrNullObject: () => excelRange(),
    getUsedRange: () => excelRange(),
    tables: {
      items: [excelTable()],
      load() {},
      add: () => excelTable("Table1"),
      getItem: () => excelTable(),
      getItemOrNullObject: () => excelTable(),
    },
    charts: {
      items: [{ name: "Chart1", load() {}, setPosition() {}, getImage: () => "AAAA", title: { load() {} }, axes: { load() {} }, delete() {} }],
      load() {},
      getItem: () => ({ name: "Chart1", load() {}, setPosition() {}, getImage: () => "AAAA", title: { load() {} }, axes: { load() {} }, delete() {} }),
      getItemOrNullObject: () => ({ name: "Chart1", load() {}, delete() {} }),
      add: () => ({
        name: "Chart1",
        load() {},
        setPosition() {},
        getImage: () => "AAAA",
        title: { load() {}, text: "" },
        legend: {
          load() {},
          visible: true,
          position: "Bottom",
          format: { font: {}, fill: {} },
        },
        axes: {
          load() {},
          categoryAxis: { load() {}, format: { font: {}, line: {} } },
          valueAxis: { load() {}, format: { font: {}, line: {} } },
        },
        series: { items: [{ load() {} }], load() {}, add: () => ({ load() {}, format: { line: {} } }) },
        dataLabels: { load() {}, showPercentage: false },
      }),
    },
    pivots: {
      items: [{ name: "Pivot1", load() {} }],
      load() {},
      getItem: () => excelPivot(),
      getItemOrNullObject: () => excelPivot(),
      add: () => ({ name: "Pivot1", load() {}, refresh() {}, layouts: [], rowHierarchies: { items: [] }, columnHierarchies: { items: [] }, dataHierarchies: { items: [] }, filterHierarchies: { items: [] } }),
    },
    slicers: {
      items: [{ name: "Slicer1", load() {} }],
      load() {},
      add: () => ({ name: "Slicer1", load() {} }),
      getItem: () => ({ name: "Slicer1", load() {}, delete() {} }),
      getItemOrNullObject: () => ({ name: "Slicer1", load() {}, delete() {} }),
    },
    copy() {},
    activate() {},
    pageLayout: {
      load() {},
      orientation: "Portrait",
      printGridlines: false,
      paperSize: "Letter",
      zoom: { load() {}, scale: 100 },
      setPrintArea() {},
      setPrintTitleRows() {},
      setPrintTitleColumns() {},
      getPrintAreaOrNullObject: () => ({ isNullObject: true, load() {} }),
    },
    freezePanes: {
      load() {},
      freezeAt: () => {},
      unfreeze: () => {},
      getLocationOrNullObject: () => ({ isNullObject: true, load() {} }),
    },
    protection: {
      load() {},
      protected: false,
      protect() {},
      unprotect() {},
    },
    getComments: () => ({ load() {}, items: [] }),
    findAllOrNullObject: () => ({ isNullObject: false, load() {}, areas: { items: [excelRange()], load() {} } }),
  };
  return sheet;
}

/** An `Excel` global whose run() hands the body a workbook and one sync(). */
export function fakeExcel() {
  const sheets = [excelSheet("Sheet1")];
  const find = (name) => sheets.find((sheet) => sheet.name === name);
  const workbook = {
    worksheets: {
      get items() {
        return sheets;
      },
      load() {},
      getItem: (name) => {
        const hit = find(name);
        if (!hit) throw new Error(`ItemNotFound: ${name}`);
        return hit;
      },
      getItemOrNullObject: (name) => find(name) ?? { isNullObject: true, load() {} },
      getActiveWorksheet: () => sheets[0],
      add: (name) => {
        // A new sheet is a new sheet: the workbook gains one rather than renaming what is there.
        const fresh = excelSheet(name ?? `Sheet${sheets.length + 1}`);
        sheets.push(fresh);
        return fresh;
      },
    },
    getSelectedRange: () => excelRange(),
    getActiveWorksheet: () => sheets[0],
    tables: {
      get items() {
        return sheets.flatMap((sheet) => sheet.tables.items);
      },
      load() {},
    },
    charts: {
      get items() {
        return sheets.flatMap((sheet) => sheet.charts.items);
      },
      load() {},
    },
    pivots: {
      get items() {
        return sheets.flatMap((sheet) => sheet.pivots.items);
      },
      load() {},
    },
    names: {
      items: [{ name: "Rates", refers_to: "=Sheet1!$B$2", load() {} }],
      load() {},
      add: () => ({ name: "New", load() {}, formula: "", delete() {} }),
      getItem: () => ({ name: "Rates", load() {}, formula: "=Sheet1!$B$2", delete() {} }),
      getItemOrNullObject: () => ({ isNullObject: true, load() {} }),
    },
    comments: {
      items: [{ id: "c1", content: "a note", authorName: "Ann", resolved: false, load() {} }],
      load() {},
      add: () => ({ id: "c1", load() {}, delete() {}, replies: { items: [], load() {}, add: () => ({}) } }),
      getItemByCell: () => ({ id: "c1", load() {}, delete() {}, content: "note", replies: { items: [], load() {}, add: () => ({}) } }),
      getItem: () => ({ id: "c1", load() {}, delete() {}, content: "note", replies: { items: [], load() {}, add: () => ({}) } }),
      getFirstOrNullObject: () => ({ isNullObject: false, id: "c1", load() {}, delete() {}, content: "note", replies: { items: [], load() {}, add: () => ({}) } }),
    },
    calculate() {},
    properties: { load() {} },
    getActiveCell: () => excelRange(),
  };
  const Excel = {
    run: async (body) => body({ workbook, sync: async () => {} }),
    ChartType: { columnClustered: "ColumnClustered" },
  };
  return { Excel, workbook, sheets, get sheet() { return sheets[0]; } };
}

// ───────────────────────────────────────────────────────────────────────────── Word

/** One Word paragraph: text, style, and the operations an insert or a search uses. */
export function wordParagraph(text = "A short memo.", style = "Normal", index = 0) {
  const paragraph = {
    text,
    style,
    index,
    alignment: "left",
    uniqueLocalId: `p${index}`,
    load() {},
    // insertText hands back a range: the callers set `.style` on it, so it must be an object.
    insertText(value) {
      paragraph.text = value;
      return { style: paragraph.style, font: {}, alignment: paragraph.alignment, load() {} };
    },
    insertParagraph(value, location) {
      paragraph.inserted = { value, location };
      return { style: paragraph.style, font: {}, load() {} };
    },
    clear() {
      paragraph.text = "";
    },
    getRange: () => ({
      text: paragraph.text,
      load() {},
      insertText(value) {
        paragraph.text = value;
      },
      insertTable() {},
      insertOoxml() {},
      insertParagraph() {},
      insertContentControl: () => ({ tag: "", load() {} }),
      search: () => ({ items: [], load() {} }),
      hidden: false,
      style: paragraph.style,
      delete() {},
      font: {},
      parentTableOrNullObject: { isNullObject: true, load() {} },
    }),
  };
  return paragraph;
}

/** A Word document: body, paragraphs, tables, selection, fields, sections and comments. */
export function fakeWord({ text = "A short memo.\nSecond paragraph.", paragraphs = 3 } = {}) {
  const items = Array.from({ length: paragraphs }, (_, i) =>
    wordParagraph(`Paragraph ${i + 1}.`, i === 0 ? "Heading 1" : "Normal", i),
  );
  const table = {
    load() {},
    values: [["a", "b"], ["c", "d"]],
    rowCount: 2,
    style: "Table Grid",
    rows: {
      items: [{ load() {}, values: [["a", "b"]] }, { load() {}, values: [["c", "d"]] }],
      load() {},
      getItemAt: () => ({ values: [["a", "b"]], load() {} }),
    },
    columns: { items: [{ load() {} }, { load() {} }], load() {} },
    getCellOrNullObject: () => ({ isNullObject: false, load() {}, body: { load() {}, paragraphs: { items: [], load() {} } } }),
    styleBuiltIn: "TableGrid",
  };
  const selection = {
    text: "selected text",
    style: "Normal",
    load() {},
    font: {},
    insertText(value) {
      selection.text = value;
      return { style: "Normal", font: {}, alignment: "left", load() {} };
    },
    insertTable() {},
    insertParagraph() {},
    insertOoxml() {},
    clear() {},
  };
  const comments = {
    items: [{ id: "c1", resolved: false, load() {}, reply() {}, delete() {} }],
    load() {},
    add: () => ({ id: "c2", load() {} }),
    getFirstOrNullObject: () => ({ isNullObject: false, id: "c1", load() {}, reply() {}, delete() {} }),
    getItemOrNullObject: () => ({ isNullObject: false, id: "c1", load() {}, reply() {}, delete() {} }),
  };
  const body = {
    text: `${text}\n${items.map((p) => p.text).join("\n")}`,
    style: "Normal",
    font: {},
    load() {},
    paragraphs: { items, load() {}, getFirst: () => items[0], getLast: () => items.at(-1), getItem: (i) => items[i] },
    tables: { items: [table], load() {}, add: () => table },
    insertText(value, location) {
      body.inserted = { value, location };
      return { style: "Normal", font: {}, load() {} };
    },
    // A paragraph insert returns a range, and six verbs set `.style` on what it returns.
    insertParagraph(value, location) {
      body.insertedParagraph = { value, location };
      return { style: "", font: {}, alignment: "left", load() {}, insertText() {}, insertParagraph() {} };
    },
    insertTable(rows, cols, location, values) {
      body.insertedTable = { rows, cols, location, values };
    },
    insertOoxml(xml, location) {
      body.insertedOoxml = { xml, location };
    },
    insertToc() {},
    insertBreak() {},
    getRange: () => ({ load() {}, insertOoxml() {}, insertText() {}, insertParagraph() {}, style: "Normal", font: {} }),
    search: () => ({ items: items.slice(0, 1), load() {} }),
    fields: { items: [{ code: "PAGE", load() {} }], load() {} },
    sections: { items: [{ load() {}, body: { load() {}, paragraphs: { items: [], load() {} } } }], load() {} },
    getComments: () => comments,
    insertComment: () => ({ id: "c2", load() {} }),
    getOoxml: () => "<w:document/>",
    parentBodyOrNullObject: { isNullObject: true, load() {} },
  };
  const Word = {
    run: async (fn) =>
      fn({
        document: {
          body,
          getSelection: () => selection,
          changeTrackingMode: "Off",
          settings: { load() {} },
          properties: { load() {}, title: "", author: "" },
          sections: body.sections,
          comments,
          save: async () => {},
        },
        sync: async () => {},
      }),
    InsertLocation: { replace: "Replace", end: "End", start: "Start", before: "Before", after: "After" },
    ChangeTrackingMode: { off: "Off", trackAll: "TrackAll" },
    Alignment: { left: "left", centered: "centered" },
    HeaderFooterType: { primary: "Primary", firstPage: "FirstPage", evenPages: "EvenPages" },
    FieldType: { page: "Page", numPages: "NumPages", date: "Date", time: "Time" },
    PaperSize: { letter: "Letter", a4: "A4" },
  };
  return { Word, body, items, table, selection, comments };
}

// ─────────────────────────────────────────────────────────────────────────── PowerPoint

/** A PowerPoint shape with the text frame, fill and line an adapter touches. */
export function pptShape(name = "Title 1", text = "Hello") {
  const shape = {
    name,
    id: `shape-${name}`,
    left: 40,
    top: 40,
    width: 300,
    height: 100,
    rotation: 0,
    load() {},
    delete() {},
    select() {},
    setZOrder() {},
    textFrame: {
      load() {},
      wordWrap: true,
      autoSize: "none",
      verticalAlignment: "middle",
      leftMargin: 0,
      rightMargin: 0,
      topMargin: 0,
      bottomMargin: 0,
      textRange: {
        text,
        load() {},
        font: { bold: false, italic: false, size: 18, color: "#000000", name: "Segoe UI" },
        paragraphFormat: { horizontalAlignment: "Left", bulletFormat: { visible: false }, lineSpacing: 1 },
        insertText() {},
        setSelectedDataAsync() {},
      },
    },
    fill: { load() {}, setSolidColor() {}, foregroundColor: "#FFFFFF", clear() {}, transparency: 0 },
    lineFormat: { load() {}, color: "#000000", weight: 1, visible: true, dashStyle: "Solid" },
    shadowFormat: { load() {} },
    group: null,
    table: null,
  };
  return shape;
}

/** A presentation: slides with shapes, a master with layouts, notes and a 960 × 540 canvas. */
export function fakePpt({ slides = 2 } = {}) {
  const layout = (name) => ({
    name,
    id: `layout-${name}`,
    load() {},
    shapes: { items: [], load() {} },
    getShapes: () => ({ load() {}, items: [] }),
  });
  const master = {
    load() {},
    layouts: { load() {}, items: [layout("Title Slide"), layout("Title and Content"), layout("Blank")], getItemAt: () => layout("Blank") },
    themeColor: null,
  };
  const makeSlide = (index) => {
    const shapes = [pptShape("Title 1", `Slide ${index + 1}`), pptShape("Content Placeholder 2", "Body")];
    const slide = {
      index,
      id: `slide-${index}`,
      layout: layout("Title and Content"),
      load() {},
      delete() {},
      duplicate() {},
      select() {},
      shapes: {
        items: shapes,
        load() {},
        addTextBox: () => shapes[1],
        addGeometricShape: () => shapes[1],
        addImage: () => shapes[1],
        addTable: () => Object.assign(shapes[1], { table: { rows: { items: [], load() {} }, columns: { items: [], load() {} }, load() {} } }),
        addChart: () => shapes[1],
        addLine: () => Object.assign(shapes[1], { kind: "line" }),
        getItem: () => shapes[0],
        getItemOrNullObject: (name) => shapes.find((s) => s.name === name) ?? { isNullObject: true, load() {} },
      },
      notes: { body: { text: "notes", load() {} }, load() {}, setNotes() {} },
    };
    return slide;
  };
  const all = Array.from({ length: slides }, (_, i) => makeSlide(i));
  const presentation = {
    slides: {
      items: all,
      load() {},
      add: () => all[0],
      getItemAt: (i) => all[i],
      getItemOrNullObject: (i) => all[i] ?? { isNullObject: true, load() {} },
    },
    slideMasters: {
      load() {},
      items: [master],
      getItemAt: () => master,
    },
    load() {},
    saveAsync: async () => {},
  };
  const PowerPoint = {
    run: async (fn) => fn({ presentation, slides: presentation.slides, sync: async () => {} }),
    ShapeType: { rectangle: "rectangle", roundedRectangle: "roundedRectangle" },
  };
  return { PowerPoint, presentation, slides: all, master };
}
