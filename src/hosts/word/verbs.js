// The Word verbs of the action catalogue (core/verbs.js says what an entry is).
//
// Kept beside the adapter that implements them, and loaded with it: a pane runs in one
// host, so it reads one host's verbs. Anything that needs the whole catalogue — the MCP
// relay, the scripts, the tests — imports core/catalogue.js.

import { def, RISK, S, clip } from "../../core/verbs.js";

// ───────────────────────────────────────────────────────────── Word

def("word", "snapshot", {
  risk: RISK.READ,
  description: "Heading outline, paragraph count and the current selection.",
  parameters: {},
  preview: () => "Read the document outline",
});

def("word", "read_paragraphs", {
  risk: RISK.READ,
  description: "Read a window of paragraphs with their styles.",
  parameters: {
    start: { type: "integer", description: "Zero-based. Default 0." },
    count: { type: "integer", description: "Default 20, max 50." },
  },
  preview: (a) => {
    const start = Number(a.start ?? 0);
    const count = Number(a.count ?? 20);
    return `Read paragraphs ${start}–${start + count - 1}`;
  },
});

def("word", "read_selection", {
  risk: RISK.READ,
  description: "The selected text, its style and paragraph index.",
  parameters: {},
  preview: () => "Read the selection",
});

def("word", "find_text", {
  risk: RISK.READ,
  description: "Find paragraphs containing a string.",
  parameters: { query: { type: "string" }, max: { type: "integer" } },
  required: ["query"],
  preview: (a) => `Find “${clip(a.query, 30)}”`,
});

def("word", "list_comments", {
  risk: RISK.READ,
  requires: { set: "WordApi", version: "1.4" },
  description: "List comment threads with their anchored text.",
  parameters: { include_resolved: { type: "boolean" } },
  preview: () => "Read comments",
});

def("word", "list_styles", {
  risk: RISK.READ,
  requires: { set: "WordApi", version: "1.5" },
  description: "Available paragraph styles.",
  parameters: {},
  preview: () => "List styles",
});

def("word", "capture_page", {
  risk: RISK.READ,
  description:
    "Render the current page (or the selection) as an image so you can see the formatting. Requires a Word build that exposes an image coercion; otherwise it says so.",
  parameters: { page: { type: "integer", description: "Omit for the page containing the selection." } },
  preview: () => "Look at the page",
});

def("word", "insert_ooxml", {
  risk: RISK.OVERWRITE,
  reversible: false,
  description:
    "Insert WordprocessingML (OOXML) at the end of the document or in place of the selection. A bare fragment — <w:p>, <w:tbl>, <w:r>, <w:sdt>, or several of them — is fine and is wrapped for you, so use it for shading, colour or structure the object model cannot express; each paragraph of a wrapped fragment is given a style of its own (Normal, or List Paragraph for a list item), so it does not inherit the style of the paragraph above it, and a whole <pkg:package> is inserted as given. The result says which paragraph the content landed at.",
  parameters: {
    ooxml: { type: "string", description: "A <w:p>…</w:p>, <w:tbl>…</w:tbl> or <w:sdt>…</w:sdt> fragment (several are fine), or a whole <pkg:package>." },
    location: { type: "string", enum: ["end", "replace"], description: "Default 'end'." },
  },
  required: ["ooxml"],
  preview: (a) => `Insert ${String(a.ooxml ?? "").length} characters of Word XML ${a.location === "replace" ? "in place of the selection" : "at the end"}`,
});

def("word", "read_document_stats", {
  risk: RISK.READ,
  description: "Words, paragraphs, tables, comments.",
  parameters: {},
  preview: () => "Read document statistics",
});


def("word", "insert_page_break", {
  risk: RISK.ADDITIVE,
  reversible: false,
  description: "Insert a page break at the end of the document.",
  parameters: {},
  preview: () => "Insert a page break",
});

def("word", "read_tables", {
  risk: RISK.READ,
  requires: { set: "WordApi", version: "1.3" },
  description: "Read the document's tables: dimensions and cell text.",
  parameters: { index: { type: "integer", description: "Omit for every table." } },
  preview: (a) => (a.index == null ? "Read all tables" : `Read table ${Number(a.index) + 1}`),
});


def("word", "insert_hyperlink", {
  risk: RISK.ADDITIVE,
  reversible: false,
  requires: { set: "WordApi", version: "1.3" },
  description: "Insert a hyperlink at the end of the document.",
  parameters: { text: { type: "string" }, url: { type: "string" } },
  required: ["text", "url"],
  preview: (a) => `Link “${clip(a.text, 30)}” → ${clip(a.url, 40)}`,
});

def("word", "get_ooxml", {
  risk: RISK.READ,
  description: "Read the document (or the selection) as OOXML. Use only when the plain readers cannot express the structure.",
  parameters: { target: { type: "string", enum: ["body", "selection"] } },
  preview: (a) => `Read ${a.target ?? "body"} as OOXML`,
});

def("word", "insert_toc", {
  risk: RISK.ADDITIVE,
  reversible: false,
  requires: { set: "WordApi", version: "1.5" },
  description: "Insert a table of contents at the start of the document, using the document's heading styles.",
  parameters: { include_page_numbers: { type: "boolean", description: "Default true." } },
  preview: (a) => `Insert a table of contents${a.include_page_numbers === false ? " (no page numbers)" : ""}`,
});

def("word", "read_fields", {
  risk: RISK.READ,
  requires: { set: "WordApi", version: "1.5" },
  description: "List the document's fields (TOC, REF, PAGE, DATE…) with their codes.",
  parameters: {},
  preview: () => "Read the document's fields",
});

def("word", "insert_text", {
  risk: RISK.ADDITIVE,
  reversible: true,
  description: "Insert a new paragraph at the start or end of the document, before or after a paragraph by zero-based index, or text just before or after the selection. The result says which paragraph it landed at.",
  parameters: {
    location: { type: "string", enum: ["start", "end", "before_paragraph", "after_paragraph", "after_selection", "before_selection"] },
    index: { type: "integer", description: "Zero-based paragraph index; required for before_paragraph / after_paragraph." },
    text: S.text,
    style: { type: "string" },
  },
  required: ["text"],
  preview: (a) =>
    a.location === "before_paragraph" || a.location === "after_paragraph"
      ? `Insert “${clip(a.text, 50)}” ${a.location === "before_paragraph" ? "before" : "after"} ¶${a.index ?? 0}`
      : `Insert ${clip(a.text, 50)} at the ${a.location ?? "end"}`,
});

def("word", "append_paragraphs", {
  risk: RISK.ADDITIVE,
  reversible: true,
  description: "Append paragraphs at the end of the document. The result says which paragraph they start at.",
  parameters: {
    paragraphs: { type: "array", items: { type: "string" } },
    style: { type: "string" },
  },
  required: ["paragraphs"],
  preview: (a) => `Append ${(a.paragraphs ?? []).length} paragraph(s)`,
});

def("word", "replace_paragraph", {
  risk: RISK.OVERWRITE,
  reversible: true,
  description: "Replace the text of one paragraph, keeping its style and numbering.",
  parameters: {
    index: { type: "integer" },
    text: S.text,
    keep_style: { type: "boolean", description: "Default true." },
  },
  required: ["index", "text"],
  preview: (a) => `Replace ¶${a.index}: “${clip(a.text, 50)}”`,
});

def("word", "replace_selection", {
  risk: RISK.OVERWRITE,
  reversible: true,
  description: "Replace the selected text.",
  parameters: { text: S.text },
  required: ["text"],
  preview: (a) => `Replace the selection with “${clip(a.text, 50)}”`,
});

def("word", "search_replace", {
  risk: RISK.OVERWRITE,
  reversible: true,
  description: "Find and replace text. Set all=false to change only the first match.",
  parameters: {
    query: { type: "string" },
    replace: { type: "string" },
    all: { type: "boolean", description: "Default false." },
  },
  required: ["query", "replace"],
  preview: (a) => `Replace “${clip(a.query, 20)}” with “${clip(a.replace, 20)}”${a.all ? " everywhere" : " once"}`,
});

def("word", "apply_style", {
  risk: RISK.OVERWRITE,
  reversible: true,
  requires: { set: "WordApi", version: "1.1" },
  description:
    "Apply a named style. Set target to 'paragraph' and give its zero-based index when the user named a paragraph; use 'selection' only when they selected text.",
  parameters: {
    style: { type: "string" },
    target: { type: "string", enum: ["selection", "paragraph"], description: "'paragraph' needs index; 'selection' uses what the user highlighted." },
    index: { type: "integer", description: "Zero-based paragraph index; required when target is 'paragraph'." },
  },
  required: ["style", "target"],
  preview: (a) => `Apply style “${a.style}” to ${a.target === "paragraph" ? `¶${a.index ?? 0}` : "the selection"}`,
});

def("word", "set_style_format", {
  risk: RISK.OVERWRITE,
  reversible: true,
  requires: { set: "WordApi", version: "1.5" },
  description:
    "Change a named style itself — Heading 1, Heading 2, Title, Subtitle, Normal, or a style of this document's own — so every paragraph with that style changes with it: colour, size, bold, italic, font. Word cannot recolour a style through the text, so this is how a document is given a palette: set it once on the heading styles rather than recolouring each heading. Style names come from list_styles; an unknown one is refused with the list.",
  parameters: {
    style: { type: "string", description: "A style name as list_styles reports it, e.g. \"Heading 1\"." },
    color: { type: "string", description: "Text colour, e.g. \"#1B5E20\" or \"1B5E20\"." },
    size: { type: "number", description: "Font size in points, e.g. 14." },
    bold: { type: "boolean" },
    italic: { type: "boolean" },
    font: { type: "string", description: "Font name, e.g. \"Calibri\"." },
  },
  required: ["style"],
  preview: (a) => {
    const what = [
      a.color && `text ${a.color}`,
      a.size !== undefined && `${a.size} pt`,
      a.bold === undefined ? null : a.bold ? "bold" : "not bold",
      a.italic === undefined ? null : a.italic ? "italic" : "not italic",
      a.font && `in ${a.font}`,
    ].filter(Boolean);
    return `Restyle “${a.style}”${what.length ? `: ${what.join(", ")}` : ""} — every paragraph using it follows`;
  },
});

def("word", "insert_table", {
  risk: RISK.ADDITIVE,
  reversible: false,
  requires: { set: "WordApi", version: "1.3" },
  description: "Insert a table at the end or start of the document, or before/after a paragraph by zero-based index. The result says which paragraph the table landed at; colour a cell with set_table_cell rather than rebuilding the table.",
  parameters: {
    rows: { type: "integer" },
    cols: { type: "integer" },
    cells: {
      type: "array",
      description: "Optional rows of cell text: [[\"a\",\"b\"],[\"c\",\"d\"]].",
      items: { type: "array", items: { type: "string" } },
    },
    location: { type: "string", enum: ["end", "start", "before_paragraph", "after_paragraph"] },
    index: { type: "integer", description: "Zero-based paragraph index for before_paragraph / after_paragraph." },
    style: { type: "string" },
  },
  required: ["rows", "cols"],
  preview: (a) =>
    a.location === "before_paragraph" || a.location === "after_paragraph"
      ? `Insert a ${a.rows}×${a.cols} table ${a.location === "before_paragraph" ? "before" : "after"} ¶${a.index ?? 0}`
      : `Insert a ${a.rows}×${a.cols} table`,
});

def("word", "insert_comment", {
  risk: RISK.ADDITIVE,
  reversible: true,
  requires: { set: "WordApi", version: "1.4" },
  description: "Attach a comment to a specific paragraph (by zero-based index) or to the current selection.",
  parameters: {
    text: S.text,
    index: { type: "integer", description: "Zero-based paragraph index to anchor the comment on. Omit to comment on the selection." },
  },
  required: ["text"],
  preview: (a) => `${Number.isInteger(a.index) ? `Comment on ¶${a.index}` : "Comment on the selection"}: “${clip(a.text, 40)}”`,
});

def("word", "delete_comment", {
  risk: RISK.DESTRUCTIVE,
  reversible: false,
  requires: { set: "WordApi", version: "1.4" },
  description: "Delete a comment and its replies. Give the comment_id from list_comments.",
  parameters: {
    comment_id: { type: "string" },
    text: { type: "string", description: "Used only to undo a comment just added: its exact text." },
  },
  preview: (a) => `Delete comment ${a.comment_id !== undefined && a.comment_id !== null && String(a.comment_id) !== "" ? `#${a.comment_id}` : `“${clip(a.text, 40)}”`}`,
});

def("word", "reply_comment", {
  risk: RISK.ADDITIVE,
  reversible: false,
  requires: { set: "WordApi", version: "1.4" },
  description: "Reply in an existing comment thread.",
  parameters: { comment_id: { type: "string" }, text: S.text, resolve: { type: "boolean" } },
  required: ["comment_id", "text"],
  preview: (a) => `Reply to comment ${a.comment_id}: “${clip(a.text, 40)}”`,
});

def("word", "set_track_changes", {
  risk: RISK.STRUCTURAL,
  reversible: true,
  requires: { set: "WordApi", version: "1.4" },
  description: "Turn tracked changes on or off for the document.",
  parameters: { mode: { type: "string", enum: ["off", "trackAll", "trackMineOnly"] } },
  required: ["mode"],
  preview: (a) => `Set tracked changes: ${a.mode}`,
});

def("word", "read_headers_footers", {
  risk: RISK.READ,
  description: "Read the header and footer text of each section of the document.",
  parameters: {},
  preview: () => "Read the headers and footers",
});

def("word", "update_headers_footers", {
  risk: RISK.OVERWRITE,
  reversible: true,
  description:
    "Replace the text of the header and/or footer. Without a section, every section is changed. This replaces what is there, including any page-number field: put a page number back with insert_field.",
  parameters: {
    section: { type: "integer", description: "Zero-based section. Omit for every section." },
    header: { type: "string" },
    footer: { type: "string" },
  },
  preview: (a) => {
    const hasH = a.header !== undefined && a.header !== null;
    const hasF = a.footer !== undefined && a.footer !== null;
    const sec = Number.isInteger(a.section) ? ` of section ${a.section + 1}` : "";
    if (hasH && hasF) return `Set the header and footer${sec}: header “${clip(a.header, 30)}”, footer “${clip(a.footer, 30)}”`;
    if (hasH) return `Set the header${sec}: “${clip(a.header, 40)}”`;
    if (hasF) return `Set the footer${sec}: “${clip(a.footer, 40)}”`;
    return `Update headers and footers${sec}`;
  },
});

def("word", "set_table_cell", {
  risk: RISK.OVERWRITE,
  reversible: true,
  requires: { set: "WordApi", version: "1.3" },
  description:
    "Set one cell of a table: its text, and optionally its shading (fill — a status cell's background), its text colour and whether the text is bold, so a status cell is coloured without rebuilding the table. Tables, rows and columns are zero-based; see read_tables.",
  parameters: {
    table: S.index,
    row: { type: "integer" },
    col: { type: "integer" },
    text: S.text,
    fill: { type: "string", description: "The cell's own background, as #RRGGBB. Omit to leave it as it is." },
    text_color: { type: "string", description: "The colour of the cell's text, as #RRGGBB." },
    bold: { type: "boolean", description: "Whether the cell's text is bold." },
  },
  required: ["table", "row", "col"],
  preview: (a) => `Set table ${(a.table ?? 0) + 1}, row ${(a.row ?? 0) + 1}, column ${(a.col ?? 0) + 1}${a.text !== undefined && a.text !== null ? ` to “${clip(a.text, 30)}”` : ""}${a.fill ? `, shaded ${a.fill}` : ""}${a.text_color ? `, text in ${a.text_color}` : ""}${a.bold === undefined ? "" : a.bold ? ", bold" : ", not bold"}`,
});

def("word", "add_table_row", {
  risk: RISK.ADDITIVE,
  reversible: true,
  requires: { set: "WordApi", version: "1.3" },
  description: "Add a row to a table: at the end, or before the row at `index`.",
  parameters: {
    table: S.index,
    values: { type: "array", items: { type: "string" }, description: "The cells of the new row, left to right." },
    index: { type: "integer", description: "Insert before this zero-based row. Omit to add at the end." },
  },
  required: ["table"],
  preview: (a) => `Add a row to table ${(a.table ?? 0) + 1}${a.values?.length ? `: ${clip(a.values.join(" | "), 40)}` : ""}`,
});

def("word", "delete_table_row", {
  risk: RISK.STRUCTURAL,
  reversible: true,
  requires: { set: "WordApi", version: "1.3" },
  description: "Delete one row of a table.",
  parameters: { table: S.index, index: { type: "integer", description: "Zero-based row." } },
  required: ["table", "index"],
  preview: (a) => `Delete row ${(a.index ?? 0) + 1} of table ${(a.table ?? 0) + 1}`,
});

def("word", "insert_list", {
  risk: RISK.ADDITIVE,
  reversible: true,
  requires: { set: "WordApi", version: "1.3" },
  description: "Insert a bulleted or numbered list, one paragraph per item, using the document's own list style. The result says which paragraph the first item landed at.",
  parameters: {
    items: { type: "array", items: { type: "string" } },
    style: { type: "string", enum: ["bullet", "number"] },
    location: { type: "string", enum: ["start", "end", "after_selection"] },
  },
  required: ["items"],
  preview: (a) => `Insert a ${a.style === "number" ? "numbered" : "bulleted"} list of ${a.items?.length ?? 0} items`,
});

const WORD_FIELDS = ["page", "num_pages", "date", "time", "author", "file_name", "title"];

def("word", "insert_field", {
  risk: RISK.ADDITIVE,
  reversible: false,
  requires: { set: "WordApi", version: "1.5" },
  description: "Insert a field that Word keeps up to date — a page number, the page count, today's date, the author, the file name or the title — at the selection, the start or end of the body, or in the header or footer.",
  parameters: {
    field: { type: "string", enum: WORD_FIELDS },
    location: { type: "string", enum: ["selection", "start", "end", "header", "footer"] },
    section: { type: "integer", description: "For header or footer: the zero-based section. Default 0." },
  },
  required: ["field"],
  preview: (a) => `Insert a ${String(a.field ?? "").replace(/_/g, " ")} field ${{ header: "in the header", footer: "in the footer", start: "at the start", end: "at the end" }[a.location] ?? "at the selection"}`,
});

def("word", "insert_image", {
  risk: RISK.ADDITIVE,
  reversible: false,
  requires: { set: "WordApi", version: "1.2" },
  description: "Insert a picture in line with the text. Use `attachment` for a picture the user attached to the conversation (1 is the first); otherwise give base64 PNG or JPEG data.",
  parameters: {
    attachment: { type: "integer", description: "Which picture the user attached, counting from 1." },
    base64: { type: "string" },
    width: { type: "number", description: "Points. The height follows unless given." },
    height: { type: "number" },
    alt_text: { type: "string", description: "What the picture shows, for people who cannot see it." },
    location: { type: "string", enum: ["start", "end", "after_selection"] },
  },
  preview: (a) => `Insert ${a.attachment ? `attached picture ${a.attachment}` : "a picture"} at the ${a.location === "after_selection" ? "selection" : a.location ?? "end"}`,
});

def("word", "resolve_comment", {
  risk: RISK.OVERWRITE,
  reversible: true,
  requires: { set: "WordApi", version: "1.4" },
  description: "Mark a comment thread resolved, or reopen it.",
  parameters: { comment_id: { type: "string" }, resolved: { type: "boolean" } },
  required: ["comment_id", "resolved"],
  preview: (a) => `${a.resolved === false ? "Reopen" : "Resolve"} comment ${a.comment_id}`,
});

def("word", "set_page_setup", {
  risk: RISK.OVERWRITE,
  reversible: true,
  requires: { set: "WordApiDesktop", version: "1.3" },
  description: "Set the page orientation, paper size and margins (in points; 72 points is an inch, 28.35 a centimetre). Without a section, every section is changed.",
  parameters: {
    section: { type: "integer", description: "Zero-based section. Omit for every section." },
    orientation: { type: "string", enum: ["portrait", "landscape"] },
    paper_size: { type: "string", enum: ["a3", "a4", "a5", "letter", "legal"] },
    margins: {
      type: "object",
      properties: { top: { type: "number" }, bottom: { type: "number" }, left: { type: "number" }, right: { type: "number" } },
    },
  },
  preview: (a) =>
    `Set the page: ${[a.orientation, a.paper_size?.toUpperCase?.(), a.margins ? `margins ${["top", "bottom", "left", "right"].filter((k) => a.margins[k] !== undefined).map((k) => `${k} ${a.margins[k]}pt`).join(", ")}` : ""].filter(Boolean).join(", ") || "no change"}`,
});

def("word", "delete_range", {
  risk: RISK.DESTRUCTIVE,
  reversible: false,
  description: "Delete the selection, or one or more consecutive paragraphs by index. Cannot be undone.",
  parameters: {
    target: { type: "string", enum: ["selection", "paragraph"] },
    index: S.index,
    count: { type: "integer", description: "How many consecutive paragraphs to delete starting at index. Default 1." },
  },
  required: ["target"],
  preview: (a) => (a.target === "paragraph" ? (a.count > 1 ? `Delete ${a.count} paragraphs from ¶${a.index ?? 0}` : `Delete ¶${a.index ?? 0}`) : "Delete the selection"),
});

def("word", "list_tracked_changes", {
  risk: RISK.READ,
  requires: { set: "WordApi", version: "1.6" },
  description:
    "List the tracked changes (revisions) in the document: what was added, deleted or reformatted, by whom and when. Use it to summarise a redline before anyone accepts it.",
  parameters: { max: { type: "integer", description: "Default 100." } },
  preview: () => "Read the tracked changes",
});

def("word", "accept_tracked_changes", {
  risk: RISK.OVERWRITE,
  reversible: false,
  requires: { set: "WordApi", version: "1.6" },
  description: "Accept tracked changes, making them part of the document: one by its index from list_tracked_changes, or all of them when no index is given.",
  parameters: { index: { type: "integer", description: "Which change, from list_tracked_changes. Omit to accept all." } },
  preview: (a) => (Number.isInteger(a.index) ? `Accept tracked change ${a.index + 1}` : "Accept all tracked changes"),
});

def("word", "reject_tracked_changes", {
  risk: RISK.DESTRUCTIVE,
  reversible: false,
  requires: { set: "WordApi", version: "1.6" },
  description: "Reject tracked changes, discarding the edits: one by its index from list_tracked_changes, or all of them. Cannot be undone.",
  parameters: { index: { type: "integer", description: "Which change, from list_tracked_changes. Omit to reject all." } },
  preview: (a) => (Number.isInteger(a.index) ? `Reject tracked change ${a.index + 1}` : "Reject all tracked changes"),
});

// ───────────────────────────────────────────── Word · power-user & audit verbs

def("word", "format_paragraph", {
  risk: RISK.OVERWRITE,
  reversible: false,
  description: "Directly format a paragraph (by index) or the current selection: bold, italic, underline, font name, size, text colour, highlight, alignment, and spacing.",
  parameters: {
    target: { type: "string", enum: ["paragraph", "selection"], description: "Default 'paragraph'." },
    index: { type: "integer", description: "Zero-based paragraph index when target is 'paragraph'." },
    bold: { type: "boolean" },
    italic: { type: "boolean" },
    underline: { type: "boolean" },
    font: { type: "string", description: "Font name, e.g. 'Calibri' or 'Georgia'." },
    size: { type: "number", description: "Font size in points." },
    color: { type: "string", description: "Text colour as #RRGGBB." },
    highlight: { type: "string", description: "Highlight colour name (Yellow, Turquoise, BrightGreen, Pink, Gray25, None)." },
    align: { type: "string", enum: ["Left", "Centered", "Right", "Justified"] },
    space_before: { type: "number", description: "Points before paragraph." },
    space_after: { type: "number", description: "Points after paragraph." },
    line_spacing: { type: "number", description: "Line spacing in points." },
  },
  preview: (a) => (a.target === "selection" ? "Format selected text" : `Format ¶${a.index ?? 0}`),
});

def("word", "insert_heading", {
  risk: RISK.ADDITIVE,
  reversible: true,
  description: "Insert a styled heading (Heading 1–6) at the start, end, selection, or before/after a paragraph index.",
  parameters: {
    text: S.text,
    level: { type: "integer", description: "Heading level 1 to 6. Default 1." },
    location: { type: "string", enum: ["end", "start", "after_selection", "before_paragraph", "after_paragraph"] },
    index: { type: "integer", description: "Zero-based paragraph index for before_paragraph / after_paragraph." },
  },
  required: ["text"],
  preview: (a) => `Insert Heading ${a.level ?? 1}: “${clip(a.text, 40)}”`,
});

def("word", "insert_section_break", {
  risk: RISK.STRUCTURAL,
  reversible: false,
  description: "Insert a section break (next page or continuous) at the end of the document, e.g. before switching orientation or headers.",
  parameters: {
    kind: { type: "string", enum: ["next_page", "continuous"], description: "Default 'next_page'." },
  },
  preview: (a) => `Insert ${a.kind === "continuous" ? "continuous" : "next-page"} section break`,
});

def("word", "add_footnote", {
  risk: RISK.ADDITIVE,
  reversible: false,
  requires: { set: "WordApi", version: "1.5" },
  description: "Attach a native Word footnote to the current selection or the end of a paragraph by index.",
  parameters: {
    text: S.text,
    index: { type: "integer", description: "Optional zero-based paragraph index; omit to attach at the selection." },
  },
  required: ["text"],
  preview: (a) => `Add footnote: “${clip(a.text, 40)}”`,
});

def("word", "list_footnotes", {
  risk: RISK.READ,
  requires: { set: "WordApi", version: "1.5" },
  description: "List all footnotes in the document with their text.",
  parameters: {},
  preview: () => "Read footnotes",
});

def("word", "add_bookmark", {
  risk: RISK.ADDITIVE,
  reversible: false,
  requires: { set: "WordApi", version: "1.4" },
  description: "Create a named Word bookmark on the current selection or a paragraph.",
  parameters: {
    name: { type: "string", description: "Bookmark name (letters, numbers, underscores; starts with a letter)." },
    index: { type: "integer", description: "Optional zero-based paragraph index; omit to bookmark the selection." },
  },
  required: ["name"],
  preview: (a) => `Bookmark “${a.name}”`,
});

def("word", "list_bookmarks", {
  risk: RISK.READ,
  requires: { set: "WordApi", version: "1.4" },
  description: "List bookmarks in the document.",
  parameters: {},
  preview: () => "List bookmarks",
});

def("word", "style_table", {
  risk: RISK.OVERWRITE,
  reversible: false,
  requires: { set: "WordApi", version: "1.3" },
  description: "Bulk-style an entire Word table in one call: header row fill/text/bold, alternating row shading (zebra banding), and body text colour.",
  parameters: {
    table: S.index,
    header_fill: { type: "string", description: "Header background colour (#RRGGBB)." },
    header_text_color: { type: "string", description: "Header text colour (#RRGGBB)." },
    header_bold: { type: "boolean", description: "Default true when header_fill is set." },
    band_fill: { type: "string", description: "Alternating body row fill (#RRGGBB)." },
    text_color: { type: "string", description: "Body text colour (#RRGGBB)." },
    style: { type: "string", description: "Optional built-in Word table style name." },
  },
  required: ["table"],
  preview: (a) => `Style table ${(a.table ?? 0) + 1}`,
});

def("word", "document_audit", {
  risk: RISK.READ,
  description:
    "One-shot document structure and quality audit: checks heading hierarchy skips (e.g. H1→H3), placeholder tokens (TODO, TBD, XXX, [INSERT]), empty paragraphs, very long sentences (>45 words), open comments, and pending tracked changes.",
  parameters: {},
  preview: () => "Audit document structure & consistency",
});

def("word", "apply_redline_diff", {
  risk: RISK.OVERWRITE,
  reversible: true,
  description:
    "Surgically edit one paragraph by applying only the minimal word-level changes between its current text and `new_text`. Automatically enables Track Changes for the edit (restoring the previous setting afterwards) unless `track: false` is passed, producing clean word-by-word redlines.",
  parameters: {
    index: { ...S.index, description: "Zero-based paragraph index." },
    new_text: { type: "string", description: "Target text for the paragraph." },
    track: { type: "boolean", description: "Automatically wrap this edit in Track Changes and restore afterwards. Default true." },
  },
  required: ["index", "new_text"],
  preview: (a) => `Apply surgical redline diff to paragraph ${a.index ?? 0}`,
});

def("word", "list_content_controls", {
  risk: RISK.READ,
  description: "List all Word Content Controls (structured template fields) with their id, tag, title, and current text.",
  parameters: {},
  preview: () => "List document content controls",
});

def("word", "insert_content_control", {
  risk: RISK.ADDITIVE,
  reversible: false,
  description: "Insert or wrap a tagged Word Content Control for reusable templates and forms. Give location ('end', 'start', 'before_paragraph', 'after_paragraph') to create a clean new paragraph for it, index to wrap an existing paragraph, or omit both to wrap the selection.",
  parameters: {
    tag: { type: "string", description: "Machine-readable tag name, e.g. 'ClientName'." },
    title: { type: "string", description: "Visible label shown on the control tab." },
    text: { type: "string", description: "Optional text to place inside the control." },
    location: { type: "string", enum: ["end", "start", "before_paragraph", "after_paragraph", "selection"], description: "Where to place a new paragraph for the control. Default: wrap paragraph at index, or selection." },
    index: { type: "integer", description: "Optional zero-based paragraph index." },
  },
  required: ["tag"],
  preview: (a) => `Insert content control “${a.title || a.tag}”`,
});

def("word", "fill_content_controls", {
  risk: RISK.OVERWRITE,
  reversible: true,
  description: "Batch-fill Word Content Controls by tag or title in one call (e.g. { ClientName: 'Acme Ltd', EffectiveDate: '2026-12-04' }).",
  parameters: {
    values: { type: "object", description: "Map of content control tag (or title) → replacement text." },
  },
  required: ["values"],
  preview: (a) => `Fill ${Object.keys(a.values ?? a.by_id ?? {}).length} content control(s)`,
});

def("word", "read_section", {
  risk: RISK.READ,
  description:
    "Read an entire Heading-to-Heading section by heading text (case-insensitive substring) or heading paragraph index, returning all paragraphs until the next heading of the same or higher level.",
  parameters: {
    heading: { type: "string", description: "Heading text (or substring) to locate." },
    index: { type: "integer", description: "Or zero-based paragraph index of the heading." },
  },
  preview: (a) => `Read section ${a.heading ? `“${clip(a.heading, 30)}”` : `at ¶${a.index ?? 0}`}`,
});

def("word", "add_table_column", {
  risk: RISK.ADDITIVE,
  reversible: false,
  requires: { set: "WordApi", version: "1.3" },
  description: "Add a column to an existing Word table at the start or end, optionally pre-filled with values.",
  parameters: {
    table: S.index,
    position: { type: "string", enum: ["Start", "End"], description: "Where to insert the column. Default 'End'." },
    values: { type: "array", items: { type: "string" }, description: "Optional cell values for each row in the new column." },
  },
  required: ["table"],
  preview: (a) => `Add column to table ${(a.table ?? 0) + 1}`,
});

def("word", "merge_table_cells", {
  risk: RISK.STRUCTURAL,
  reversible: false,
  requires: { set: "WordApi", version: "1.4" },
  description: "Merge a rectangular block of cells inside a Word table (inclusive zero-based row/column coordinates).",
  parameters: {
    table: S.index,
    top_row: { type: "integer" },
    left_col: { type: "integer" },
    bottom_row: { type: "integer" },
    right_col: { type: "integer" },
  },
  required: ["table", "top_row", "left_col", "bottom_row", "right_col"],
  preview: (a) => `Merge cells (${a.top_row},${a.left_col})–(${a.bottom_row},${a.right_col}) in table ${(a.table ?? 0) + 1}`,
});

def("word", "add_endnote", {
  risk: RISK.ADDITIVE,
  reversible: false,
  requires: { set: "WordApi", version: "1.5" },
  description: "Attach a native Word endnote to the current selection or the end of a paragraph by index.",
  parameters: {
    text: S.text,
    index: { type: "integer", description: "Optional zero-based paragraph index; omit to attach at selection." },
  },
  required: ["text"],
  preview: (a) => `Add endnote: “${clip(a.text, 40)}”`,
});

def("word", "read_properties", {
  risk: RISK.READ,
  requires: { set: "WordApi", version: "1.3" },
  description: "Read built-in Word document properties (title, author, subject, keywords, category, comments).",
  parameters: {},
  preview: () => "Read document properties",
});

def("word", "set_properties", {
  risk: RISK.OVERWRITE,
  reversible: true,
  requires: { set: "WordApi", version: "1.3" },
  description: "Update built-in Word document properties (title, author, subject, keywords, category, comments).",
  parameters: {
    title: { type: "string" },
    author: { type: "string" },
    subject: { type: "string" },
    keywords: { type: "string" },
    category: { type: "string" },
    comments: { type: "string" },
  },
  preview: () => "Update document properties",
});

def("word", "review_matrix", {
  risk: RISK.READ,
  description:
    "Compile every comment (open and resolved) and pending tracked change into one structured reviewer response matrix for sign-off or redline triage.",
  parameters: {},
  preview: () => "Compile reviewer comments & tracked-changes matrix",
});
