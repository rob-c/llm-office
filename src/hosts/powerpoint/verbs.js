// The PowerPoint verbs of the action catalogue (core/verbs.js says what an entry is).
//
// Kept beside the adapter that implements them, and loaded with it: a pane runs in one
// host, so it reads one host's verbs. Anything that needs the whole catalogue — the MCP
// relay, the scripts, the tests — imports core/catalogue.js.

import { def, RISK, S, clip } from "../../core/verbs.js";

// ───────────────────────────────────────────────────────────── PowerPoint

// A whole-deck verb can be pointed at part of the deck, and above 200 slides must be.
const SPAN = {
  from: { type: "integer", description: "First slide, as an index from 0. Default: the first." },
  to: { type: "integer", description: "Last slide, inclusive. Default: the last. At most 200 slides at a time." },
};
const spanText = (a) => (a.from != null || a.to != null ? ` on slides ${(a.from ?? 0) + 1}–${a.to != null ? a.to + 1 : "end"}` : "");

def("ppt", "snapshot", {
  risk: RISK.READ,
  description: "Slide list with titles and shape counts: the whole deck, or slides from…to.",
  parameters: { ...SPAN },
  preview: (a) => `Read the deck outline${spanText(a)}`,
});

def("ppt", "read_slide", {
  risk: RISK.READ,
  description: "Read one slide's shapes and text. For reviewing multiple slides, prefer ppt.read_slides to read up to 20 slides per call.",
  parameters: { index: S.index, include_notes: { type: "boolean" } },
  required: ["index"],
  preview: (a) => `Read slide ${(a.index ?? 0) + 1}`,
});

def("ppt", "read_slides", {
  risk: RISK.READ,
  description: "Read shapes and text for a range of slides in one call (up to 20 slides at a time). Use this instead of calling ppt.read_slide repeatedly when reviewing or auditing multi-slide decks.",
  parameters: {
    from: { type: "integer", description: "First slide, as an index from 0. Default 0." },
    to: { type: "integer", description: "Last slide, inclusive. Default: up to 10 slides from `from` (max 20 slides per call)." },
    include_notes: { type: "boolean", description: "Include speaker notes for each slide when available." },
  },
  preview: (a) => `Read slides ${(a.from ?? 0) + 1}–${a.to != null ? a.to + 1 : (a.from ?? 0) + 10}`,
});

def("ppt", "list_layouts", {
  risk: RISK.READ,
  description: "Layout names available in this presentation.",
  parameters: {},
  preview: () => "List slide layouts",
});

def("ppt", "list_shapes", {
  risk: RISK.READ,
  description: "Shapes on a slide, with names and types.",
  parameters: { index: S.index },
  required: ["index"],
  preview: (a) => `List shapes on slide ${(a.index ?? 0) + 1}`,
});

def("ppt", "read_notes", {
  risk: RISK.READ,
  description: "Read one slide's speaker notes.",
  parameters: { index: S.index },
  required: ["index"],
  preview: (a) => `Read the notes of slide ${(a.index ?? 0) + 1}`,
});

def("ppt", "read_theme", {
  risk: RISK.READ,
  description: "The deck's design: the slide master's name, its layouts, and the theme colours (as #RRGGBB) where this PowerPoint exposes them. Use the colours for anything you add, so it looks like part of the deck.",
  parameters: {},
  preview: () => "Read the deck's theme",
});

def("ppt", "find_text", {
  risk: RISK.READ,
  description: "Find text across every slide: which slides and shapes contain it. Use it before replace_text_everywhere, or to locate a topic in a long deck.",
  parameters: { query: { type: "string" }, max: { type: "integer", description: "Default 30." }, ...SPAN },
  required: ["query"],
  preview: (a) => `Find “${clip(a.query, 30)}” in the deck${spanText(a)}`,
});

def("ppt", "capture_slide", {
  risk: RISK.READ,
  requires: { set: "PowerPointApi", version: "1.8" },
  description: "Render a slide as an image so you can see what it looks like. Use it to check layout and formatting.",
  parameters: {
    index: { type: "integer", description: "Zero-based slide index." },
    width: { type: "integer", description: "Pixels wide. Default 960." },
  },
  required: ["index"],
  preview: (a) => `Look at slide ${(a.index ?? 0) + 1}`,
});

def("ppt", "read_document_stats", {
  risk: RISK.READ,
  description: "Slides, shapes, notes.",
  parameters: {},
  preview: () => "Read deck statistics",
});

def("ppt", "add_slide", {
  risk: RISK.ADDITIVE,
  reversible: true,
  description: "Add a slide using an existing layout, optionally with a title and bullets. The result says so when the slide has no title, which is worth fixing: an untitled slide says nothing on its own.",
  parameters: {
    layout: { type: "string", description: "Layout name or index. Use list_layouts first." },
    title: { type: "string" },
    bullets: { type: "array", items: { type: "string" }, description: "Body bullets, one per paragraph." },
    notes: { type: "string", description: "Speaker notes for this new slide (when speaker notes are supported in this PowerPoint build). Never use add_slide to add notes to an existing slide." },
    position: { type: "integer", description: "Zero-based insert position; default end." },
  },
  required: ["layout"],
  preview: (a) => `Add slide${a.title ? ` “${clip(a.title, 40)}”` : ""} using layout ${a.layout}`,
});

def("ppt", "duplicate_slide", {
  risk: RISK.ADDITIVE,
  reversible: true,
  requires: { set: "PowerPointApi", version: "1.8" },
  description: "Duplicate an existing slide — the template-faithful way to add one.",
  parameters: { index: S.index, position: { type: "integer" } },
  required: ["index"],
  preview: (a) => `Duplicate slide ${(a.index ?? 0) + 1}`,
});

def("ppt", "delete_slide", {
  risk: RISK.DESTRUCTIVE,
  reversible: false,
  description: "Delete a slide. Cannot be undone.",
  parameters: { index: S.index },
  required: ["index"],
  preview: (a) => `Delete slide ${(a.index ?? 0) + 1}`,
});

def("ppt", "move_slide", {
  risk: RISK.STRUCTURAL,
  reversible: true,
  requires: { set: "PowerPointApi", version: "1.8" },
  description: "Move a slide to a new position.",
  parameters: { from: { type: "integer" }, to: { type: "integer" } },
  required: ["from", "to"],
  preview: (a) => `Move slide ${(a.from ?? 0) + 1} → position ${(a.to ?? 0) + 1}`,
});

def("ppt", "set_shape_text", {
  risk: RISK.OVERWRITE,
  reversible: true,
  description: "Replace the text of one shape on a slide.",
  parameters: {
    slide: S.index,
    shape: { type: "string", description: "Shape name from list_shapes." },
    text: S.text,
  },
  required: ["slide", "shape", "text"],
  preview: (a) => `Set “${clip(a.shape, 20)}” on slide ${(a.slide ?? 0) + 1} to “${clip(a.text, 50)}”`,
});

def("ppt", "set_shape_bullets", {
  risk: RISK.OVERWRITE,
  reversible: true,
  description: "Replace a shape's content with bullet paragraphs, one per item. Give `levels` to indent some of them as sub-points.",
  parameters: {
    slide: S.index,
    shape: { type: "string" },
    items: { type: "array", items: { type: "string" } },
    levels: { type: "array", items: { type: "integer" }, description: "One per item: 0 for a top-level bullet, 1 for a sub-point, up to 4. Omit for a flat list." },
    level: { type: "integer", description: "The same level for every item." },
  },
  required: ["slide", "shape", "items"],
  preview: (a) => `Set ${(a.items ?? []).length} bullets on “${clip(a.shape, 20)}”, slide ${(a.slide ?? 0) + 1}`,
});


def("ppt", "add_text_box", {
  risk: RISK.ADDITIVE,
  reversible: true,
  requires: { set: "PowerPointApi", version: "1.4" },
  description: "Insert a text box on a slide.",
  parameters: {
    slide: S.index,
    text: { type: "string" },
    left: { type: "number", description: "Points from the left. Default 40." },
    top: { type: "number", description: "Points from the top. Default 200." },
    width: { type: "number", description: "Default 400." },
    height: { type: "number", description: "Default 80." },
    fill: { type: "string", description: "Background colour as #RRGGBB; none by default." },
    color: { type: "string", description: "Text colour as #RRGGBB. With a fill and no color, black or white is chosen to stay readable on it." },
    font_size: { type: "number", description: "Text size in points." },
    bold: { type: "boolean" },
    align: { type: "string", enum: ["Left", "Center", "Right", "Justify"] },
  },
  required: ["slide", "text"],
  preview: (a) => `Add a text box to slide ${(a.slide ?? 0) + 1}: “${clip(a.text, 40)}”`,
});

def("ppt", "add_chart", {
  risk: RISK.ADDITIVE,
  reversible: false,
  requires: { set: "PowerPointApi", version: "1.5" },
  description:
    "Draw a chart on a slide from numbers you give: column, bar, line or pie, in the deck's theme colours. It is placed as a picture — PowerPoint's add-in API cannot create an editable chart — so say that to the user, and keep the numbers in your reply.",
  parameters: {
    slide: S.index,
    chart_type: { type: "string", enum: ["column", "bar", "line", "pie"] },
    title: { type: "string" },
    categories: { type: "array", items: { type: "string" }, description: "The labels along the axis, or the slices of a pie." },
    series: {
      type: "array",
      description: "One entry per series; values line up with categories. A pie takes one.",
      items: { type: "object", properties: { name: { type: "string" }, values: { type: "array", items: { type: "number" } } }, required: ["values"] },
    },
    left: { type: "number", description: "Points from the left. Default 160." },
    top: { type: "number", description: "Points from the top. Default 120." },
    width: { type: "number", description: "Default 640." },
    height: { type: "number", description: "Default 360." },
    colors: { type: "array", items: { type: "string" }, description: "Series (or pie slice) colours as #RRGGBB, in order; the deck's theme colours otherwise." },
    background: { type: "string", description: "Chart background as #RRGGBB (white by default); match a dark slide." },
    text_color: { type: "string", description: "Labels and title as #RRGGBB; readable on the background by default." },
  },
  required: ["slide", "chart_type", "categories", "series"],
  preview: (a) => `Add a ${a.chart_type ?? "column"} chart${a.title ? ` “${clip(a.title, 30)}”` : ""} to slide ${(a.slide ?? 0) + 1} (${a.categories?.length ?? 0} categories, as a picture)`,
});

def("ppt", "apply_layout", {
  risk: RISK.STRUCTURAL,
  reversible: true,
  requires: { set: "PowerPointApi", version: "1.8" },
  description: "Change a slide's layout to another of the deck's own (see list_layouts). Its text moves into the new layout's placeholders.",
  parameters: { slide: S.index, layout: { type: "string", description: "Layout name, or its index." } },
  required: ["slide", "layout"],
  preview: (a) => `Change slide ${(a.slide ?? 0) + 1} to the “${clip(a.layout, 30)}” layout`,
});

const PPT_SHAPES = [
  "rectangle", "rounded_rectangle", "ellipse", "diamond", "triangle", "right_arrow", "left_arrow", "up_arrow", "down_arrow",
  "chevron", "pentagon_arrow", "hexagon", "pentagon", "octagon", "parallelogram", "trapezoid", "star", "heart", "cloud", "donut", "plaque", "line",
];
// Text and outline colour for a shape or text box: what a colourful slide needs besides a fill.
const PPT_TEXT_STYLE = {
  text_color: { type: "string", description: "Text colour as #RRGGBB. With a fill and no text_color, black or white is chosen to stay readable on it." },
  font_size: { type: "number", description: "Text size in points." },
  bold: { type: "boolean" },
};

// The four ways arrange_shape moves a shape, as a person would say them.
const ORDER_WORD = { back: "behind everything else", front: "over everything else", backward: "one place back", forward: "one place forward" };

// The parts of a shape's box that move_shape can change.
const BOX_WORD = { left: "from the left", top: "from the top", width: "wide", height: "high" };

def("ppt", "add_shape", {
  risk: RISK.ADDITIVE,
  reversible: true,
  requires: { set: "PowerPointApi", version: "1.4" },
  description:
    "Draw a shape on a slide, optionally with text in it: the building block for a simple diagram (boxes, then arrows or lines between them). Positions are in points; a standard widescreen slide is 960 wide by 540 high. Text is sized to fit the shape's longest word (9–18 pt) unless you give font_size, and the size chosen is in the result.",
  parameters: {
    slide: S.index,
    shape: { type: "string", enum: PPT_SHAPES },
    text: { type: "string", description: "Text inside the shape. Not for a line." },
    left: { type: "number", description: "Points from the left." },
    top: { type: "number", description: "Points from the top." },
    width: { type: "number", description: "Default 160." },
    height: { type: "number", description: "Default 80. For a line, how far it drops (0 is horizontal)." },
    fill: { type: "string", description: "Fill colour as #RRGGBB." },
    outline: { type: "string", description: "Border colour as #RRGGBB, or \"none\" for no border. For a line, the line's colour." },
    ...PPT_TEXT_STYLE,
    align: { type: "string", enum: ["Left", "Center", "Right", "Justify"], description: "Text alignment; centred by default." },
    send_to_back: { type: "boolean", description: "Put the shape behind everything else on the slide: a banner behind a title, or a full-slide rectangle (0,0,960,540) as a background colour." },
  },
  required: ["slide", "shape", "left", "top"],
  preview: (a) => `Add ${a.shape === "ellipse" ? "an" : "a"} ${String(a.shape ?? "shape").replace(/_/g, " ")}${a.text ? ` “${clip(a.text, 24)}”` : ""} to slide ${(a.slide ?? 0) + 1}`,
});

def("ppt", "add_image", {
  risk: RISK.ADDITIVE,
  reversible: false,
  requires: { set: "PowerPointApi", version: "1.5" },
  description: "Put a picture on a slide. Use `attachment` for a picture the user attached to the conversation (1 is the first); otherwise give base64 PNG or JPEG data. Never a URL: the pane does not fetch.",
  parameters: {
    slide: S.index,
    attachment: { type: "integer", description: "Which picture the user attached, counting from 1." },
    base64: { type: "string" },
    left: { type: "number" },
    top: { type: "number" },
    width: { type: "number" },
    height: { type: "number" },
  },
  required: ["slide"],
  preview: (a) => `Add ${a.attachment ? `attached picture ${a.attachment}` : "a picture"} to slide ${(a.slide ?? 0) + 1}`,
});

def("ppt", "add_table", {
  risk: RISK.ADDITIVE,
  reversible: true,
  requires: { set: "PowerPointApi", version: "1.8" },
  description: "Insert a table shape on a slide, optionally with a coloured header row and banded rows.",
  parameters: {
    slide: S.index,
    rows: { type: "integer" },
    cols: { type: "integer" },
    cells: {
      type: "array",
      description: "Optional rows of cell text: [[\"a\",\"b\"],[\"c\",\"d\"]].",
      items: { type: "array", items: { type: "string" } },
    },
    left: { type: "number", description: "Points from the left. Default 40." },
    top: { type: "number", description: "Points from the top. Default 120." },
    width: { type: "number", description: "Points; PowerPoint sizes it to the text if left out." },
    height: { type: "number", description: "Points." },
    header_fill: { type: "string", description: "Fill for the first row, as #RRGGBB; its text is bold and kept readable on it." },
    header_text_color: { type: "string", description: "Text colour of the first row, as #RRGGBB." },
    band_fill: { type: "string", description: "Fill for every other body row (banding), as #RRGGBB." },
    text_color: { type: "string", description: "Text colour of the body rows, as #RRGGBB." },
    font_size: { type: "number", description: "Text size in points for every cell." },
  },
  required: ["slide", "rows", "cols"],
  preview: (a) => `Add a ${a.rows}×${a.cols} table to slide ${(a.slide ?? 0) + 1}`,
});

def("ppt", "replace_text_everywhere", {
  risk: RISK.OVERWRITE,
  reversible: true,
  description: "Replace a string in every shape on every slide, or on slides from…to.",
  parameters: {
    query: { type: "string" },
    replace: { type: "string" },
    match_case: { type: "boolean", description: "Match letter case exactly. Default true; set false for case-insensitive replacement." },
    ...SPAN,
  },
  required: ["query", "replace"],
  preview: (a) => `Replace “${clip(a.query, 20)}” with “${clip(a.replace, 20)}” ${spanText(a) ? spanText(a).trim() : "on every slide"}`,
});


def("ppt", "format_shape", {
  risk: RISK.OVERWRITE,
  reversible: true,
  requires: { set: "PowerPointApi", version: "1.4" },
  description: "Format one shape's text: bold, italic, size, colour, alignment.",
  parameters: {
    slide: S.index,
    shape: { type: "string" },
    bold: { type: "boolean" },
    italic: { type: "boolean" },
    size: { type: "number", description: "Points." },
    color: { type: "string", description: "Hex colour." },
    align: { type: "string", enum: ["Left", "Center", "Right", "Justify"] },
  },
  required: ["slide", "shape"],
  preview: (a) => `Format “${clip(a.shape, 20)}” on slide ${(a.slide ?? 0) + 1}`,
});

def("ppt", "delete_shape", {
  risk: RISK.DESTRUCTIVE,
  reversible: false,
  description: "Delete one shape from a slide. Cannot be undone.",
  parameters: { slide: S.index, shape: { type: "string" } },
  required: ["slide", "shape"],
  preview: (a) => `Delete “${clip(a.shape, 20)}” from slide ${(a.slide ?? 0) + 1}`,
});

def("ppt", "arrange_shape", {
  risk: RISK.STRUCTURAL,
  reversible: true,
  requires: { set: "PowerPointApi", version: "1.8" },
  description:
    "Move one shape through the slide's stacking order, so a banner already drawn can go behind a title: back (behind everything), front (over everything), backward or forward (one place). Use it when an add reports that the new shape covers text.",
  parameters: {
    slide: S.index,
    shape: { type: "string", description: "Shape name from list_shapes." },
    order: { type: "string", enum: ["back", "front", "backward", "forward"], description: "Where it goes in the stacking order." },
  },
  required: ["slide", "shape", "order"],
  preview: (a) => `Move “${clip(a.shape, 20)}” ${ORDER_WORD[a.order] ?? "in the stacking order"} on slide ${(a.slide ?? 0) + 1}`,
});

def("ppt", "move_shape", {
  risk: RISK.STRUCTURAL,
  reversible: true,
  requires: { set: "PowerPointApi", version: "1.4" },
  description:
    "Move or resize a shape that is already on a slide, in points: give any of left, top, width, height and the rest stay where they are. Use it when an add reports that the new shape covers text — a top just below the text it covers puts the shape clear without deleting and redrawing it. Undo puts the old geometry back.",
  parameters: {
    slide: S.index,
    shape: { type: "string", description: "Shape name from list_shapes." },
    left: { type: "number", description: "Points from the left of the slide." },
    top: { type: "number", description: "Points from the top of the slide." },
    width: { type: "number", description: "Points wide." },
    height: { type: "number", description: "Points high. 0 flattens a line." },
  },
  required: ["slide", "shape"],
  preview: (a) => {
    const parts = Object.keys(BOX_WORD).filter((key) => a[key] !== undefined && a[key] !== null).map((key) => `${key} ${a[key]}`);
    return `Move “${clip(a.shape, 20)}” on slide ${(a.slide ?? 0) + 1}${parts.length ? ` to ${parts.join(", ")}` : ""}`;
  },
});

def("ppt", "set_notes", {
  risk: RISK.OVERWRITE,
  reversible: true,
  description: "Set speaker notes for a slide.",
  parameters: { slide: S.index, text: S.text },
  required: ["slide", "text"],
  preview: (a) => `Set speaker notes on slide ${(a.slide ?? 0) + 1}`,
});

// ─────────────────────────────────────── PowerPoint · power-user & audit verbs

def("ppt", "get_selection", {
  risk: RISK.READ,
  requires: { set: "PowerPointApi", version: "1.5" },
  description: "Read which slide(s) and shape(s) the user currently has selected in PowerPoint.",
  parameters: {},
  preview: () => "Read selected slides & shapes",
});

def("ppt", "set_slide_background", {
  risk: RISK.OVERWRITE,
  reversible: true,
  requires: { set: "PowerPointApi", version: "1.8" },
  description: "Set a solid background colour across a slide (960×540 full-bleed backdrop placed behind every shape, with readable foreground contrast recommendation).",
  parameters: {
    slide: S.index,
    color: { type: "string", description: "Hex background colour, e.g. '#0F172A' or '#F8FAFC'." },
  },
  required: ["slide", "color"],
  preview: (a) => `Set slide ${(a.slide ?? 0) + 1} background to ${a.color}`,
});

def("ppt", "set_shape_style", {
  risk: RISK.OVERWRITE,
  reversible: false,
  requires: { set: "PowerPointApi", version: "1.4" },
  description: "Update visual styling on an existing shape: solid fill colour, outline colour/weight (or 'none'), and transparency.",
  parameters: {
    slide: S.index,
    shape: { type: "string", description: "Shape name from list_shapes." },
    fill: { type: "string", description: "Fill colour (#RRGGBB) or 'none'." },
    outline: { type: "string", description: "Outline colour (#RRGGBB) or 'none'." },
    outline_weight: { type: "number", description: "Outline weight in points." },
    transparency: { type: "number", description: "Fill transparency 0 (opaque) to 1 (transparent)." },
  },
  required: ["slide", "shape"],
  preview: (a) => `Style shape “${clip(a.shape, 24)}” on slide ${(a.slide ?? 0) + 1}`,
});

def("ppt", "format_table_cell", {
  risk: RISK.OVERWRITE,
  reversible: false,
  requires: { set: "PowerPointApi", version: "1.9" },
  description: "Update one cell inside an existing PowerPoint table shape: text, background fill, text colour, bold, and font size.",
  parameters: {
    slide: S.index,
    shape: { type: "string", description: "Table shape name from list_shapes." },
    row: { type: "integer", description: "Zero-based row index." },
    col: { type: "integer", description: "Zero-based column index." },
    text: { type: "string" },
    fill: { type: "string", description: "Cell fill colour (#RRGGBB)." },
    text_color: { type: "string", description: "Text colour (#RRGGBB)." },
    bold: { type: "boolean" },
    font_size: { type: "number" },
  },
  required: ["slide", "shape", "row", "col"],
  preview: (a) => `Update table cell (${a.row},${a.col}) on slide ${(a.slide ?? 0) + 1}`,
});

def("ppt", "add_callout_card", {
  risk: RISK.ADDITIVE,
  reversible: false,
  requires: { set: "PowerPointApi", version: "1.4" },
  description:
    "Add a polished KPI / callout card in one step: rounded background card with a top accent bar, big headline metric, and subtitle label, automatically contrast-checked.",
  parameters: {
    slide: S.index,
    metric: { type: "string", description: "Big headline value, e.g. '94.2%' or '$1.4M'." },
    label: { type: "string", description: "Short caption underneath, e.g. 'Customer Retention'." },
    left: { type: "number", description: "Points from left." },
    top: { type: "number", description: "Points from top." },
    width: { type: "number", description: "Default 210." },
    height: { type: "number", description: "Default 110." },
    fill: { type: "string", description: "Card fill (#RRGGBB). Default '#F8FAFC'." },
    accent: { type: "string", description: "Top accent bar & metric colour (#RRGGBB). Default '#2563EB'." },
    text_color: { type: "string", description: "Label text colour (#RRGGBB)." },
  },
  required: ["slide", "metric", "label", "left", "top"],
  preview: (a) => `Add KPI card “${clip(a.metric, 16)} — ${clip(a.label, 24)}” to slide ${(a.slide ?? 0) + 1}`,
});

def("ppt", "align_shapes", {
  risk: RISK.STRUCTURAL,
  reversible: false,
  requires: { set: "PowerPointApi", version: "1.4" },
  description: "Align or evenly distribute multiple shapes on a slide (`left`, `center`, `right`, `top`, `middle`, `bottom`, `distribute_h`, `distribute_v`).",
  parameters: {
    slide: S.index,
    shapes: { type: "array", items: { type: "string" }, description: "Names of 2+ shapes from list_shapes." },
    mode: { type: "string", enum: ["left", "center", "right", "top", "middle", "bottom", "distribute_h", "distribute_v"] },
  },
  required: ["slide", "shapes", "mode"],
  preview: (a) => `Align ${(a.shapes ?? []).length} shapes (${a.mode}) on slide ${(a.slide ?? 0) + 1}`,
});

def("ppt", "deck_audit", {
  risk: RISK.READ,
  description:
    "One-shot presentation design & quality audit across the deck: checks for untitled slides, wall-of-text slides (>80 words), overlapping text shapes, missing speaker notes, and placeholder tokens (TODO, TBD, Click to add).",
  parameters: { ...SPAN },
  preview: (a) => `Audit presentation design${spanText(a)}`,
});

def("ppt", "hide_slide", {
  risk: RISK.OVERWRITE,
  reversible: false,
  requires: { set: "PowerPointApi", version: "1.8" },
  description: "Hide or unhide a slide (for appendix or backup slides).",
  parameters: {
    slide: S.index,
    hidden: { type: "boolean", description: "Default true." },
  },
  required: ["slide"],
  preview: (a) => `${a.hidden === false ? "Unhide" : "Hide"} slide ${(a.slide ?? 0) + 1}`,
});

def("ppt", "read_slide_geometry", {
  risk: RISK.READ,
  requires: { set: "PowerPointApi", version: "1.4" },
  description:
    "Return the exact bounding-box spatial map of every shape on a slide (left, top, width, height, zOrder, fill, text) plus a suggested unobstructed content box below the title so you can place diagrams, cards, or charts cleanly without overlapping.",
  parameters: { index: S.index },
  required: ["index"],
  preview: (a) => `Read layout geometry of slide ${(a.index ?? 0) + 1}`,
});

def("ppt", "add_card_grid", {
  risk: RISK.ADDITIVE,
  reversible: false,
  requires: { set: "PowerPointApi", version: "1.4" },
  description:
    "Draw a clean horizontal row of 2–4 styled content/KPI cards across a slide in one call, with auto-spaced margins, top accent bars, and contrast-checked text.",
  parameters: {
    slide: S.index,
    items: {
      type: "array",
      description: "2 to 4 cards: [{ title, body, accent? }].",
      items: {
        type: "object",
        properties: {
          title: { type: "string" },
          body: { type: "string" },
          accent: { type: "string", description: "Optional #RRGGBB accent colour." },
        },
        required: ["title", "body"],
      },
    },
    top: { type: "number", description: "Top edge in points. Default 130." },
    height: { type: "number", description: "Card height in points. Default 320." },
    fill: { type: "string", description: "Card background (#RRGGBB). Default '#F8FAFC'." },
    accent: { type: "string", description: "Default accent colour (#RRGGBB). Default '#2563EB'." },
  },
  required: ["slide", "items"],
  preview: (a) => `Add ${(a.items ?? []).length}-card grid to slide ${(a.slide ?? 0) + 1}`,
});

def("ppt", "add_process_flow", {
  risk: RISK.ADDITIVE,
  reversible: false,
  requires: { set: "PowerPointApi", version: "1.4" },
  description:
    "Draw a crisp horizontal chevron process flow (2–6 stages) in one call, with auto-calculated spacing, contrast-checked labels, and optional detail captions below each stage.",
  parameters: {
    slide: S.index,
    steps: {
      type: "array",
      description: "2 to 6 stages: [{ label, detail? }].",
      items: {
        type: "object",
        properties: {
          label: { type: "string" },
          detail: { type: "string" },
        },
        required: ["label"],
      },
    },
    top: { type: "number", description: "Top edge in points. Default 170." },
    colors: { type: "array", items: { type: "string" }, description: "Optional #RRGGBB palette per stage." },
  },
  required: ["slide", "steps"],
  preview: (a) => `Add ${(a.steps ?? []).length}-step process flow to slide ${(a.slide ?? 0) + 1}`,
});

def("ppt", "add_timeline", {
  risk: RISK.ADDITIVE,
  reversible: false,
  requires: { set: "PowerPointApi", version: "1.4" },
  description:
    "Draw a clean horizontal milestone timeline (2–6 milestones) in one call: horizontal rail, circular nodes, dates above, and titles/details below.",
  parameters: {
    slide: S.index,
    milestones: {
      type: "array",
      description: "2 to 6 milestones: [{ date, title, detail? }].",
      items: {
        type: "object",
        properties: {
          date: { type: "string" },
          title: { type: "string" },
          detail: { type: "string" },
        },
        required: ["date", "title"],
      },
    },
    top: { type: "number", description: "Rail Y position in points. Default 250." },
    accent: { type: "string", description: "Milestone colour (#RRGGBB). Default '#2563EB'." },
  },
  required: ["slide", "milestones"],
  preview: (a) => `Add ${(a.milestones ?? []).length}-milestone timeline to slide ${(a.slide ?? 0) + 1}`,
});

def("ppt", "match_size", {
  risk: RISK.STRUCTURAL,
  reversible: false,
  requires: { set: "PowerPointApi", version: "1.4" },
  description: "Make 2 or more shapes match the same width, height, or both (using the first, largest, smallest, or average size).",
  parameters: {
    slide: S.index,
    shapes: { type: "array", items: { type: "string" }, description: "Names of 2+ shapes." },
    dimension: { type: "string", enum: ["width", "height", "both"], description: "Default 'both'." },
    reference: { type: "string", enum: ["first", "max", "min", "average"], description: "Default 'first'." },
  },
  required: ["slide", "shapes"],
  preview: (a) => `Match ${a.dimension ?? "both"} of ${(a.shapes ?? []).length} shapes on slide ${(a.slide ?? 0) + 1}`,
});

def("ppt", "normalize_typography", {
  risk: RISK.OVERWRITE,
  reversible: false,
  requires: { set: "PowerPointApi", version: "1.4" },
  description: "Unify title and body font sizes and colours across a range of slides so a multi-author deck looks consistent.",
  parameters: {
    title_size: { type: "number", description: "Font size in points for title shapes (e.g. 28)." },
    body_size: { type: "number", description: "Font size in points for body shapes (e.g. 16)." },
    title_color: { type: "string", description: "Hex colour for titles (#RRGGBB)." },
    body_color: { type: "string", description: "Hex colour for body text (#RRGGBB)." },
    ...SPAN,
  },
  preview: (a) => `Normalise deck typography${spanText(a)}`,
});

def("ppt", "export_rehearsal_script", {
  risk: RISK.READ,
  description:
    "Compile all slide titles, speaker notes (where supported), and estimated speaking time (~130 words/minute) across the deck into a structured rehearsal script.",
  parameters: { ...SPAN, words_per_minute: { type: "integer", description: "Speaking pace. Default 130." } },
  preview: (a) => `Compile rehearsal script${spanText(a)}`,
});
