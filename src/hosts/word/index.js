// Word host adapter.
//
// Word's object model is sequential and slow to read, so everything here pages
// by paragraph index and never loads the whole body. Tracked changes are the
// undo: when tracking is on, adds/overwrites become native revisions.

import { HostError, CODES, asHostError } from "../../core/errors.js";
import { normaliseColour } from "../../core/colour.js";
import { VERBS, asBoolean } from "../../core/verbs.js";
import { refuseExternalWrite } from "../../core/external.js";
import "./verbs.js"; // this host's part of the catalogue
import { wordAnchor, hashText, parseAnchor } from "../../core/citations.js";
import { wordDiff } from "../../core/diff.js";
import { fitToBudget, snapshotText, clip } from "../../core/snapshot.js";

export const LIMITS = { paragraphs: 50, chars: 12_000, selectionChars: 8000 };

// What Word cannot do in any version: reported to the pane, which then does not offer
// the verb to the model at all — a tool that always fails only teaches it to give up.
// The edits Word records as revisions. Comments, page setup and headers are not text
// revisions: those keep the pane's own undo whether tracking is on or not.
const TRACKED_EDITS = new Set([
  "word.replace_paragraph", "word.replace_selection", "word.search_replace", "word.insert_text", "word.append_paragraphs",
  "word.insert_list", "word.insert_table", "word.set_table_cell", "word.add_table_row", "word.delete_table_row",
  "word.insert_ooxml", "word.insert_hyperlink", "word.insert_page_break", "word.insert_toc", "word.insert_field",
  "word.insert_image", "word.apply_style", "word.delete_range",
  "word.format_paragraph", "word.insert_heading", "word.insert_section_break", "word.add_footnote", "word.style_table",
  "word.apply_redline_diff", "word.insert_content_control", "word.fill_content_controls", "word.add_table_column", "word.merge_table_cells", "word.add_endnote",
]);

// The catalogue's names → Word.FieldType, Word.PaperSize and the PageSetup margin properties.
const FIELD_TYPES = { page: "Page", num_pages: "NumPages", date: "Date", time: "Time", author: "Author", file_name: "FileName", title: "Title" };
const PAPER = { a3: "A3", a4: "A4", a5: "A5", letter: "Letter", legal: "Legal" };
const MARGIN = { top: "topMargin", bottom: "bottomMargin", left: "leftMargin", right: "rightMargin" };

const UNAVAILABLE = {
  "word.capture_page": "Word has no way to render a page as an image; read the paragraphs and their styles instead",
};

// insertOoxml takes a *package*, not a fragment. A model writing a shaded call-out or a
// coloured heading sends a bare <w:p>…</w:p>, and real Word refuses that with InvalidArgument
// every time (seen live, 2026-12-01). So a fragment is wrapped in the minimal flat-OPC package
// Word will read, and the result says that it was; a package is passed through untouched.
const OOXML_ROOT = /^\s*(?:(?:<\?[\s\S]*?\?>|<!--[\s\S]*?-->)\s*)*<([A-Za-z_][\w.-]*(?::[\w.-]+)?)[\s/>]/;
const LEADING_PI = /^\s*(?:<\?[\s\S]*?\?>\s*)+/;
const NAMESPACES = [
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"',
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"',
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"',
  'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"',
].join(" ");

/** A WordprocessingML fragment inside a flat-OPC package: one relationship, one part. */
export function ooxmlPackage(fragment) {
  // Strip any leading XML/processing declarations before embedding inside <pkg:xmlData> or <w:body>.
  const clean = String(fragment ?? "").replace(LEADING_PI, "");
  // Detect root tag via OOXML_ROOT so leading XML comments are handled cleanly.
  const root = OOXML_ROOT.exec(clean)?.[1] ?? "";
  let document;
  if (root === "w:document") {
    document = clean;
  } else if (root === "w:body") {
    document = `<w:document ${NAMESPACES}>${clean}</w:document>`;
  } else {
    // A bare <w:r> or <w:hyperlink> cannot sit directly inside <w:body>; wrap it in a paragraph.
    const bodyContent = root === "w:r" || root === "w:hyperlink" ? `<w:p>${clean}</w:p>` : clean;
    document = `<w:document ${NAMESPACES}><w:body>${bodyContent}</w:body></w:document>`;
  }
  return [
    `<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage" ${NAMESPACES}>`,
    '<pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">',
    '<pkg:xmlData><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">',
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>',
    "</Relationships></pkg:xmlData></pkg:part>",
    '<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">',
    `<pkg:xmlData>${document}</pkg:xmlData></pkg:part>`,
    "</pkg:package>",
  ].join("");
}

// One XML tag (or comment / CDATA / processing instruction to skip): a name, its attributes (allowing `>` inside quotes) and self-closing slash.
const XML_TOKEN = /<!--[\s\S]*?-->|<!\[CDATA\[[\s\S]*?\]\]>|<\?[\s\S]*?\?>|<(\/?)([^\s/>]+)((?:"[^"]*"|'[^']*'|[^>"'])*?)(\/?)>/g;

/**
 * The first tag that is left open, or opened and never closed in the right order, as a sentence.
 * Comments, CDATA and processing instructions (<?xml ...?>, <?mso-application ...?>) are skipped.
 */
function unbalancedTag(text) {
  const stack = [];
  for (const m of text.matchAll(XML_TOKEN)) {
    if (!m[2]) continue; // comment, CDATA, or processing instruction
    const closing = m[1] === "/";
    const name = m[2];
    if (m[4] === "/") continue; // self-closing
    if (!closing) {
      stack.push(name);
      continue;
    }
    if (stack.length === 0) return `</${name}> closes nothing`;
    const opened = stack.pop();
    if (opened !== name) return `</${name}> closes <${opened}>, which is still open`;
  }
  return stack.length ? `<${stack[stack.length - 1]}> is never closed` : "";
}

/**
 * Every paragraph of a fragment given a style of its own.
 *
 * A `<w:p>` with no `<w:pStyle>` takes the style of the paragraph it is put after, so a list of
 * attendees inserted below a heading came out as Heading 2 (seen live in Word, 2026-12-01). A
 * wrapped fragment therefore gets an explicit style on every paragraph: `Normal`, or
 * `ListParagraph` for a paragraph carrying `<w:numPr>` (a list item keeps its list look). The
 * style is merged into an existing `<w:pPr>`, as first child, which is where the schema puts it.
 * A paragraph that already names its style, and a whole package (its author said what it should
 * be), are left exactly as they are.
 *
 * @returns {{xml: string, paragraphs: number, styled: number}} the fragment, how many
 *          paragraphs it has, and how many of them were given a style here.
 */
export function explicitParagraphStyles(fragment) {
  const text = String(fragment ?? "");
  const edits = []; // { from, to, text }: replacements and insertions, in original offsets
  const open = []; // one frame per open <w:p>
  let paragraphs = 0;
  let styled = 0;

  const settle = (frame) => {
    if (!frame) return;
    const style = frame.pPr?.hasNum || frame.numPrWithoutPPr ? "ListParagraph" : "Normal";
    if (frame.pPr) {
      if (frame.pPr.hasStyle) return;
      if (frame.pPr.selfClosing) {
        // <w:pPr/> → the child it has not got
        const head = text.slice(frame.pPr.from, frame.pPr.to - 2);
        edits.push({ from: frame.pPr.from, to: frame.pPr.to, text: `${head}><w:pStyle w:val="${style}"/></w:pPr>` });
      } else {
        edits.push({ from: frame.pPr.to, to: frame.pPr.to, text: `<w:pStyle w:val="${style}"/>` });
      }
    } else {
      edits.push({ from: frame.afterStart, to: frame.afterStart, text: `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>` });
    }
    styled += 1;
  };

  for (const m of text.matchAll(XML_TOKEN)) {
    if (!m[2]) continue; // skip XML comments, CDATA and processing instructions
    const closing = m[1] === "/";
    const qname = m[2];
    const selfClosing = m[4] === "/";
    const afterTag = m.index + m[0].length;

    if (qname === "w:p") {
      if (closing) {
        settle(open.pop());
        continue;
      }
      paragraphs += 1;
      if (selfClosing) {
        // An empty paragraph: keep its attributes, give it the style it lacks.
        edits.push({ from: m.index, to: afterTag, text: `${text.slice(m.index, afterTag - 2)}><w:pPr><w:pStyle w:val="Normal"/></w:pPr></w:p>` });
        styled += 1;
        continue;
      }
      open.push({ afterStart: afterTag, depth: 0, pPr: null, contentSeen: false, numPrWithoutPPr: false });
      continue;
    }

    const frame = open[open.length - 1];
    if (!frame) continue;

    if (!closing && qname === "w:pPr" && frame.depth === 0 && !frame.pPr && !frame.contentSeen) {
      // The paragraph's own properties, as its first child: where a style belongs.
      frame.pPr = { from: m.index, to: afterTag, selfClosing, hasStyle: false, hasNum: false };
      if (!selfClosing) frame.depth += 1;
      continue;
    }
    // Inside the paragraph: depth 0 is its own children, depth 1 the children of its <w:pPr>.
    if (!closing && qname === "w:pStyle" && frame.depth === 1 && frame.pPr) frame.pPr.hasStyle = true;
    if (!closing && qname === "w:numPr") {
      if (frame.depth === 1 && frame.pPr) frame.pPr.hasNum = true;
      else if (frame.depth === 0) frame.numPrWithoutPPr = true;
    }
    if (!closing && frame.depth === 0) frame.contentSeen = true;
    if (closing) frame.depth = Math.max(0, frame.depth - 1);
    else if (!selfClosing) frame.depth += 1;
  }

  // Insertions are applied back to front, so each offset is still the original string's.
  let xml = text;
  for (const edit of [...edits].sort((a, b) => b.from - a.from)) xml = xml.slice(0, edit.from) + edit.text + xml.slice(edit.to);
  return { xml, paragraphs, styled };
}

/**
 * What insertOoxml is handed: a package as given, or a fragment wrapped in one.
 * Not XML at all is refused here, with a message that says what was expected.
 */
export function asOoxmlPackage(xml, { replacing = false } = {}) {
  const text = String(xml ?? "").trim();
  const root = OOXML_ROOT.exec(text)?.[1] ?? null;
  if (!root) {
    throw new HostError(
      CODES.INVALID,
      `ooxml must be XML: a WordprocessingML fragment such as <w:p>…</w:p>, <w:tbl>…</w:tbl> or <w:sdt>…</w:sdt>, or a whole <pkg:package>. This is not XML: “${clip(text, 40)}”`,
    );
  }
  // Well-formed, or refused here: an unclosed tag reads as XML to a person and as a corrupt
  // part to Word, whose error arrives as "the OOXML is not valid" with nothing to act on.
  const unclosed = unbalancedTag(text);
  if (unclosed) throw new HostError(CODES.INVALID, `ooxml must be well-formed XML: ${unclosed}`);
  // A package is the author's own document part: nothing in it is rewritten.
  if (root === "pkg:package") return { xml: text, wrapped: false, paragraphs: 0, styled: 0 };
  const stripped = text.replace(LEADING_PI, "");
  const isInline = root === "w:r" || root === "w:hyperlink";
  // When replacing an inline selection with a bare <w:r>/<w:hyperlink>, skip explicitParagraphStyles
  // so the inline run inherits the host paragraph's style instead of forcing Normal.
  if (replacing && isInline) {
    return { xml: ooxmlPackage(stripped), wrapped: true, paragraphs: 0, styled: 0 };
  }
  // Wrap a bare <w:r> or <w:hyperlink> in <w:p> before styling so it gets Normal style and valid WordprocessingML.
  const bodyFrag = isInline ? `<w:p>${stripped}</w:p>` : stripped;
  const styled = explicitParagraphStyles(bodyFrag);
  return { xml: ooxmlPackage(styled.xml), wrapped: true, paragraphs: styled.paragraphs, styled: styled.styled };
}

// A colour argument, as Word records it (#RRGGBB, uppercased): accepted the way a model
// writes one — "0277BD", "#0277bd", "#27B" — and refused only when it is not a colour,
// with the shape to use. The normaliser is core/colour.js, shared by all three hosts.
const hexColour = (value, name) => normaliseColour(value, name);
const isAutoColour = (v) => typeof v === "string" && (v === "" || /^auto$/i.test(v.trim()));
const BARE_HEX = /^[0-9A-Fa-f]{6}$/;
const FULL_HEX = /^#[0-9A-Fa-f]{6}$/;
const normReadColour = (v) => {
  if (typeof v !== "string") return null;
  if (FULL_HEX.test(v)) return v;
  if (BARE_HEX.test(v)) return `#${v}`;
  return null;
};
const SETTINGS_PART_RE = /<pkg:part\b[^>]*\bpkg:name\s*=\s*["']\/word\/(?:_rels\/settings\.xml\.rels|settings\.xml)["'][^>]*>[\s\S]*?<\/pkg:part>/gi;
const ATTACHED_TEMPLATE_RE = /<(?:w:)?attachedTemplate\b[^>]*\/?>/gi;
const stripSettingsFromOoxml = (xml) => String(xml ?? "").replace(SETTINGS_PART_RE, "").replace(ATTACHED_TEMPLATE_RE, "");
const hasCommentId = (id) => id !== undefined && id !== null && String(id) !== "";
const safeIsoDate = (value) => {
  if (!value) return null;
  const d = value instanceof Date ? value : new Date(value);
  return Number.isNaN(d.getTime()) ? null : d.toISOString();
};
const titleFromUrl = (url) => {
  if (!url) return "document";
  const raw = String(url).split(/[?#]/)[0].replace(/\/+$/, "").split("/").pop() || "document";
  try {
    return decodeURIComponent(raw);
  } catch {
    return raw;
  }
};

/**
 * Where an insertion landed, in the document's own numbering: a paragraph index the model can
 * quote, and words for the one case that matters most — the start of the document.
 */
const landedAt = (index) => ({ paragraph: index, where: index === 0 ? "at the start of the document" : `at paragraph ${index + 1}` });

export function createWordAdapter({ Word = globalThis.Word, documentUrl = null } = {}) {
  if (!Word) throw new Error("Office.js is not loaded (Word global is missing)");

  let version = 1;
  const makeLock = () => {
    let q = Promise.resolve();
    return (fn) => {
      const next = q.then(fn, fn);
      q = next.catch(() => {});
      return next;
    };
  };
  const withLock = makeLock();
  const withExecLock = makeLock();

  const rawRun = async (fn) => {
    try {
      return await Word.run(async (ctx) => fn(ctx));
    } catch (err) {
      throw asHostError(err);
    }
  };
  const run = rawRun;

  /** Detach newly created paragraph(s) from an inherited list (e.g. when inserted after a list item). */
  async function detachFromInheritedList(ctx, targets) {
    const list = Array.isArray(targets) ? targets : [targets];
    try {
      for (const p of list) p.load?.("isListItem");
      await ctx.sync();
      let detached = false;
      for (const p of list) {
        if (p.isListItem && typeof p.detachFromList === "function") {
          p.detachFromList();
          detached = true;
        }
      }
      if (detached) await ctx.sync();
    } catch { /* host lacks list API */ }
  }

  /** Reset paragraph or table-range style to Normal, with async sync inside try/catch. */
  async function resetToNormal(ctx, targets) {
    const list = Array.isArray(targets) ? targets : [targets];
    try {
      for (const t of list) t.styleBuiltIn = "Normal";
      await ctx.sync();
    } catch {
      for (const t of list) t.style = "Normal";
      await ctx.sync();
    }
  }

  /**
   * A paragraph's alignment and its place in a list, read before its text is replaced.
   * `list` is undefined on a Word that has no list objects (before WordApi 1.3): there
   * the numbering is neither read nor touched.
   */
  async function shapeOf(ctx, paragraph) {
    paragraph.load("alignment");
    await ctx.sync();
    const shape = { alignment: paragraph.alignment };
    try {
      const item = paragraph.listItemOrNullObject;
      const list = paragraph.listOrNullObject;
      item.load("isNullObject,level");
      list.load("isNullObject,id");
      await ctx.sync();
      shape.list = item.isNullObject || list.isNullObject ? null : { id: list.id, level: item.level };
    } catch { /* no list API here */ }
    return shape;
  }

  /** Put a paragraph's style, alignment and list membership back; returns what still differs. */
  async function restoreShape(ctx, paragraph, want) {
    const now = await shapeOf(ctx, paragraph);
    paragraph.load("style");
    await ctx.sync();
    const settable = (alignment) => ["Left", "Centered", "Right", "Justified"].includes(alignment);
    const wantStyle = Boolean(want.style);
    const differs = {
      style: wantStyle && paragraph.style !== want.style,
      alignment: settable(want.alignment) && now.alignment !== want.alignment,
      numbering: want.list !== undefined && now.list !== undefined && (want.list?.id !== now.list?.id || want.list?.level !== now.list?.level),
    };
    if (!Object.values(differs).some(Boolean)) return [];
    if (differs.style) paragraph.style = want.style;
    if (differs.alignment) paragraph.alignment = want.alignment;
    if (differs.style || differs.alignment) await ctx.sync().catch(() => {});
    if (differs.numbering) {
      if (!want.list) paragraph.detachFromList();
      else if (now.list?.id === want.list.id) paragraph.listItemOrNullObject.level = want.list.level;
      else paragraph.attachToList(want.list.id, want.list.level);
      // Word may refuse (a list that no longer exists cannot be rejoined). Isolated from
      // style/alignment so a failed list operation never rolls back style or alignment.
      await ctx.sync().catch(() => {});
    }
    const after = await shapeOf(ctx, paragraph);
    paragraph.load("style");
    await ctx.sync();
    return [
      wantStyle && paragraph.style !== want.style ? "style" : null,
      settable(want.alignment) && after.alignment !== want.alignment ? "alignment" : null,
      want.list !== undefined && after.list !== undefined && (want.list?.id !== after.list?.id || want.list?.level !== after.list?.level) ? "list numbering" : null,
    ].filter(Boolean);
  }

  const paragraphInfo = (p, i) => ({ index: i, text: p.text ?? "", style: p.style ?? "Normal" });
  /** Strip Word's internal footnote/endnote/field/cell control characters and normalise \r to \n. */
  const cleanWordText = (value) =>
    String(value ?? "")
      .replace(/[\u0001\u0002\u0007]/g, "")
      .replace(/\r\n?/g, "\n");
  /** Models sometimes emit literal two-character "\\n" escapes inside text; turn them into real newlines unless inside a Windows/UNC path. */
  const unescapeNewlines = (text) =>
    String(text ?? "").replace(/(?:[A-Za-z]:\\|\\\\)[^\s"'<>|]*|\\n/g, (m) => (m === "\\n" ? "\n" : m));
  const activeTracking = (doc) => (doc?.changeTrackingMode && doc.changeTrackingMode !== "Off" ? doc.changeTrackingMode : null);

  /** Read document.changeTrackingMode in an isolated try/catch so WordApi 1.1–1.3 builds never fail. */
  async function readTrackingMode(ctx) {
    try {
      if (typeof ctx.document.load !== "function") return null;
      ctx.document.load("changeTrackingMode");
      await ctx.sync();
      return activeTracking(ctx.document);
    } catch {
      return null;
    }
  }

  async function readSelectionInfo(ctx, allItems) {
    const sel = ctx.document.getSelection();
    sel.load(["text", "style"]);
    const pCol = sel.paragraphs;
    const hasFirstNull = typeof pCol?.getFirstOrNullObject === "function";
    const first = pCol ? (hasFirstNull ? pCol.getFirstOrNullObject() : pCol.getFirst()) : null;
    if (first) first.load(hasFirstNull ? ["isNullObject", "text"] : "text");
    await ctx.sync();
    const rawText = sel.text ?? "";
    const text = clip(rawText, LIMITS.selectionChars);
    const validPara = first && !first.isNullObject;
    const firstText = validPara ? first.text : null;
    const index = validPara ? await resolveParagraphIndex(ctx, first, firstText, allItems) : -1;
    return {
      text,
      style: sel.style ?? "Normal",
      paragraph: index >= 0 ? index : null,
      anchor: index >= 0 ? wordAnchor(index, firstText ?? text) : null,
      truncated: rawText.length > LIMITS.selectionChars,
    };
  }

  const impl = {
    async "word.snapshot"() {
      return run(async (ctx) => {
        const body = ctx.document.body;
        const paragraphs = body.paragraphs;
        paragraphs.load("items/text,items/style");
        await ctx.sync();
        const all = paragraphs.items.map(paragraphInfo);
        const tracking = await readTrackingMode(ctx);
        let sel = null;
        try {
          if (typeof ctx.document.getSelection === "function") {
            const info = await readSelectionInfo(ctx, paragraphs.items);
            sel = { text: info.text, style: info.style, paragraph: info.paragraph };
          }
        } catch { /* best-effort selection */ }
        return {
          paragraphs: all.length,
          outline: all.filter((p) => /^Heading/i.test(p.style)).slice(0, 60),
          selection: sel,
          ...(tracking ? { track_changes: tracking } : {}),
        };
      });
    },

    async "word.read_paragraphs"(args = {}) {
      const start = args.start === undefined ? 0 : args.start;
      if (!Number.isInteger(start) || start < 0) {
        throw new HostError(CODES.INVALID, `start must be a non-negative integer; got ${JSON.stringify(args.start)}`);
      }
      const count = args.count === undefined ? 20 : args.count;
      if (!Number.isInteger(count) || count < 1 || count > LIMITS.paragraphs) {
        throw new HostError(CODES.INVALID, `count must be an integer between 1 and ${LIMITS.paragraphs}; got ${JSON.stringify(args.count)}`);
      }
      return run(async (ctx) => {
        const paragraphs = ctx.document.body.paragraphs;
        paragraphs.load("items/text,items/style");
        await ctx.sync();
        const items = paragraphs.items.slice(start, start + count).map((p, i) => paragraphInfo(p, start + i));
        const total = paragraphs.items.length;
        const tracking = await readTrackingMode(ctx);
        return {
          start,
          count: items.length,
          total,
          paragraphs: items.map((p) => ({ ...p, anchor: wordAnchor(p.index, p.text) })),
          truncated: start + count < total,
          ...(tracking ? { track_changes: tracking } : {}),
        };
      });
    },

    async "word.read_selection"() {
      return run(async (ctx) => {
        const all = ctx.document.body.paragraphs;
        all.load("items/text");
        await ctx.sync();
        return readSelectionInfo(ctx, all.items);
      });
    },

    async "word.find_text"(args = {}) {
      const query = String(args.query ?? "");
      if (!query) throw new HostError(CODES.INVALID, "find_text needs a non-empty query");
      const max = args.max === undefined ? 20 : args.max;
      if (!Number.isInteger(max) || max < 1 || max > 50) {
        throw new HostError(CODES.INVALID, `max must be an integer between 1 and 50; got ${JSON.stringify(args.max)}`);
      }
      return run(async (ctx) => {
        const paragraphs = ctx.document.body.paragraphs;
        paragraphs.load("items/text,items/style");
        await ctx.sync();
        const hits = [];
        const needle = query.toLowerCase();
        paragraphs.items.forEach((p, i) => {
          const text = p.text ?? "";
          if (hits.length < max && cleanWordText(text).toLowerCase().includes(needle)) {
            hits.push({ index: i, text: clip(text, 200), style: p.style, anchor: wordAnchor(i, text) });
          }
        });
        return { query, hits, paragraphs: paragraphs.items.length };
      });
    },

    async "word.list_comments"(args = {}) {
      const includeResolved = asBoolean(args.include_resolved, "include_resolved") ?? false;
      return run(async (ctx) => {
        const comments = commentsOf(ctx);
        comments.load("items/id,items/content,items/authorName,items/resolved");
        const all = ctx.document.body.paragraphs;
        all.load("items/text");
        await ctx.sync();
        const visible = includeResolved ? comments.items : comments.items.filter((c) => !c.resolved);
        const loadPlace = (c) => {
          try {
            const pCol = c.getRange().paragraphs;
            const para = pCol.getFirstOrNullObject ? pCol.getFirstOrNullObject() : pCol.getFirst();
            para.load(pCol.getFirstOrNullObject ? ["isNullObject", "text"] : "text");
            return para;
          } catch {
            return null;
          }
        };
        const places = visible.map(loadPlace);
        if (places.some(Boolean)) {
          try {
            await ctx.sync();
          } catch {
            for (let i = 0; i < visible.length; i += 1) {
              const para = loadPlace(visible[i]);
              places[i] = para;
              if (para) {
                try {
                  await ctx.sync();
                } catch {
                  places[i] = null;
                }
              }
            }
          }
        }
        const loadReplies = (c) => {
          try {
            if (!c.replies || typeof c.replies.load !== "function") return null;
            c.replies.load("items/id,items/content,items/authorName");
            return c.replies;
          } catch {
            return null;
          }
        };
        const replyCols = visible.map(loadReplies);
        if (replyCols.some(Boolean)) {
          try {
            await ctx.sync();
          } catch {
            for (let i = 0; i < visible.length; i += 1) {
              const col = loadReplies(visible[i]);
              replyCols[i] = col;
              if (col) {
                try {
                  await ctx.sync();
                } catch {
                  replyCols[i] = null;
                }
              }
            }
          }
        }
        const out = [];
        for (let i = 0; i < visible.length; i += 1) {
          const c = visible[i];
          let on = null;
          let validPara = null;
          try {
            const p = places[i];
            if (p && !p.isNullObject) {
              on = p.text ?? null;
              validPara = p;
            }
          } catch { /* not loaded */ }
          const index = validPara ? await resolveParagraphIndex(ctx, validPara, on, all.items) : -1;
          let replies = [];
          try {
            replies = (replyCols[i]?.items ?? []).map((r) => ({
              id: r.id != null ? String(r.id) : null,
              author: r.authorName ?? "",
              text: r.content ?? "",
            }));
          } catch { /* replies not loaded */ }
          out.push({
            id: String(c.id),
            text: c.content,
            author: c.authorName,
            resolved: Boolean(c.resolved),
            on: on === null ? null : clip(cleanWordText(on), 120),
            anchor: index === -1 ? null : wordAnchor(index, on ?? ""),
            replies,
          });
        }
        return { comments: out };
      });
    },

    async "word.list_styles"() {
      return run(async (ctx) => {
        const styles = ctx.document.getStyles();
        styles.load("items/nameLocal,items/type");
        await ctx.sync();
        return { styles: styles.items.map((s) => ({ name: s.nameLocal, type: s.type })) };
      });
    },

    /** Word has no API that renders a page as an image, in any version. */
    async "word.capture_page"() {
      throw new HostError(CODES.UNSUPPORTED, UNAVAILABLE["word.capture_page"]);
    },

    async "word.insert_ooxml"(args = {}, run) {
      if (!args.ooxml) throw new HostError(CODES.INVALID, "ooxml is required");
      const loc = args.location ?? "end";
      if (loc !== "end" && loc !== "replace") {
        throw new HostError(CODES.INVALID, `insert_ooxml location must be "end" or "replace"; got ${JSON.stringify(args.location)}`);
      }
      const replacing = loc === "replace";
      // A bare fragment is the normal case here, and is wrapped before Word sees it.
      const { xml, wrapped, styled } = asOoxmlPackage(args.ooxml, { replacing });
      return run(async (ctx) => {
        const target = replacing ? ctx.document.getSelection() : ctx.document.body;
        if (typeof target.insertOoxml !== "function") {
          throw new HostError(CODES.UNSUPPORTED, "this Word build cannot insert OOXML fragments");
        }
        // Where it lands, before it lands: at the end that is the document's current length;
        // "in place of the selection" with nothing selected goes in at the cursor, which is
        // not where the model thought it went (seen live, 2026-12-01).
        const before = await endInsertIndex(ctx);
        const at = replacing ? await selectionParagraph(ctx) : null;
        let anchorIdx = -1;
        if (replacing) {
          target.insertOoxml(xml, "Replace");
          await ctx.sync();
        } else {
          // Word joins body.insertOoxml(..., "End") onto the previous paragraph (inheriting
          // its heading style). Create a fresh Normal paragraph first, then replace it so
          // the inserted OOXML lands cleanly on its own paragraph(s).
          const anchor = ctx.document.body.insertParagraph("", "End");
          try {
            await detachFromInheritedList(ctx, anchor);
            await resetToNormal(ctx, anchor);
            anchorIdx = await resolveParagraphIndex(ctx, anchor, null, []);
            anchor.insertOoxml(xml, "Replace");
            await ctx.sync();
          } catch (err) {
            anchor.delete();
            await ctx.sync().catch(() => {});
            throw err;
          }
        }
        const after = await paragraphCount(ctx);
        const landedIdx = replacing ? at.index : anchorIdx >= 0 ? anchorIdx : Math.min(before, Math.max(0, after - 1));
        const placed = landedIdx !== null ? landedAt(landedIdx) : {};
        const notes = [];
        if (wrapped) notes.push("The fragment was wrapped in a flat OPC package: Word's insertOoxml takes a package, not a bare fragment.");
        if (styled) {
          const many = styled !== 1;
          notes.push(`Its ${many ? `${styled} paragraphs were` : "paragraph was"} given ${many ? "styles" : "a style"} of ${many ? "their" : "its"} own — Normal, or List Paragraph for a list item — so ${many ? "none of them takes" : "it does not take"} the style of the paragraph above.`);
        }
        if (replacing && !at.selected) {
          notes.push(`Nothing was selected, so the XML went in at the cursor${placed.where ? `: ${placed.where}` : ""}.`);
        }
        return {
          inserted: String(args.ooxml).length,
          location: loc,
          wrapped,
          ...(wrapped ? { styled } : {}),
          ...placed,
          ...(notes.length ? { note: notes.join(" ") } : {}),
        };
      });
    },

    async "word.read_document_stats"() {
      return run(async (ctx) => {
        const body = ctx.document.body;
        const paragraphs = body.paragraphs;
        paragraphs.load("items/text,items/style");
        await ctx.sync();
        const all = paragraphs.items.map(paragraphInfo);
        let tableCount = 0;
        if (body.tables && typeof body.tables.load === "function") {
          try {
            body.tables.load("items");
            await ctx.sync();
            tableCount = (body.tables.items ?? []).length;
          } catch { /* tables API unavailable */ }
        }
        let commentCount = null;
        try {
          const cs = commentsOf(ctx, { optional: true });
          if (cs) {
            cs.load("items");
            await ctx.sync();
            commentCount = (cs.items ?? []).length;
          }
        } catch { /* comments API unavailable */ }
        return {
          paragraphs: all.length,
          words: all.reduce((n, p) => {
            const clean = cleanWordText(p.text).trim();
            return n + (clean ? clean.split(/\s+/).length : 0);
          }, 0),
          headings: all.filter((p) => /^Heading/i.test(p.style)).length,
          tables: tableCount,
          ...(commentCount !== null ? { comments: commentCount } : {}),
        };
      });
    },

    async "word.insert_page_break"(_args, run) {
      return run(async (ctx) => {
        const body = ctx.document.body;
        // insertBreak is the real API; the form-feed paragraph is the fallback for
        // builds without it (and for the test fake).
        if (typeof body.insertBreak === "function") body.insertBreak("Page", "End");
        else body.insertParagraph("\f", "End");
        await ctx.sync();
        return { page_break: true };
      });
    },

    async "word.read_tables"(args = {}) {
      const hasIndex = args.index !== undefined && args.index !== null;
      if (hasIndex && (!Number.isInteger(args.index) || args.index < 0)) {
        throw new HostError(CODES.INVALID, `table index must be a non-negative integer; got ${JSON.stringify(args.index)}`);
      }
      return run(async (ctx) => {
        const tables = ctx.document.body.tables;
        tables.load("items");
        await ctx.sync();
        if (hasIndex && args.index >= tables.items.length) {
          throw new HostError(CODES.BOUNDS, `there is no table ${args.index + 1}; the document has ${tables.items.length}`);
        }
        const targets = hasIndex ? [[args.index, tables.items[args.index]]] : [...tables.items.entries()];
        const out = [];
        for (const [i, table] of targets) {
          const { rows, cols, values, isUniform } = await readTableData(ctx, table);
          out.push({ index: i, rows, cols, values, ...(isUniform ? {} : { is_uniform: false }) });
        }
        return { tables: out };
      });
    },

    async "word.insert_toc"(args = {}, run) {
      const pageNumbers = asBoolean(args.include_page_numbers, "include_page_numbers") ?? true;
      return run(async (ctx) => {
        // A table of contents is a field: there is no insertToc in Office.js. \o "1-3"
        // takes headings 1 to 3, \h makes the entries links, \n drops the page numbers.
        const start = ctx.document.body.getRange("Start");
        if (typeof start.insertField !== "function") {
          throw new HostError(CODES.UNSUPPORTED, "a table of contents needs WordApi 1.5 (Range.insertField)");
        }
        // In a paragraph of its own: inserted inline at the start of the body, the field's
        // end lands in the document's first paragraph, which is then part of the TOC — Word
        // will not delete it on its own (GeneralException, seen live 2026-12-01).
        const holder = ctx.document.body.insertParagraph("", "Start");
        try {
          await detachFromInheritedList(ctx, holder);
          await resetToNormal(ctx, holder); // not the heading it was put above, or it lists itself
          holder.getRange("Start").insertField("Start", "TOC", `\\o "1-3" \\h${pageNumbers ? "" : " \\n"}`, false);
          await ctx.sync();
        } catch (err) {
          holder.delete?.();
          await ctx.sync().catch(() => {});
          throw err;
        }
        return { toc: true, page_numbers: pageNumbers };
      });
    },

    async "word.read_fields"() {
      return run(async (ctx) => {
        const fields = ctx.document.body.fields;
        if (!fields) throw new HostError(CODES.UNSUPPORTED, "fields need WordApi 1.5");
        // A field's result is a range, not a string: ask for its text.
        fields.load("items/code,items/result/text");
        await ctx.sync();
        const collected = (fields.items ?? []).map((f) => ({
          code: cleanWordText(f.code).trim(),
          result: cleanWordText(typeof f.result === "string" ? f.result : f.result?.text).slice(0, 200),
          location: "body",
        }));
        if (ctx.document.sections && typeof ctx.document.sections.load === "function") {
          try {
            const sections = await sectionsOf(ctx);
            const edgeTargets = [];
            for (const { section, index: secIdx } of sections) {
              for (const [loc, getter] of [["header", "getHeader"], ["footer", "getFooter"]]) {
                const edge = section[getter]?.("Primary");
                if (edge?.fields && typeof edge.fields.load === "function") {
                  edgeTargets.push({ secIdx, loc, col: edge.fields });
                }
              }
            }
            if (edgeTargets.length) {
              const pushFields = ({ secIdx, loc, col }) => {
                for (const f of col.items ?? []) {
                  collected.push({
                    code: cleanWordText(f.code).trim(),
                    result: cleanWordText(typeof f.result === "string" ? f.result : f.result?.text).slice(0, 200),
                    location: loc,
                    section: secIdx,
                  });
                }
              };
              try {
                for (const e of edgeTargets) e.col.load("items/code,items/result/text");
                await ctx.sync();
                for (const e of edgeTargets) pushFields(e);
              } catch {
                // Batch header/footer sync failed on one edge: isolate per-edge.
                for (const e of edgeTargets) {
                  try {
                    e.col.load("items/code,items/result/text");
                    await ctx.sync();
                    pushFields(e);
                  } catch { /* edge fields unavailable */ }
                }
              }
            }
          } catch { /* sections unavailable */ }
        }
        const total = collected.length;
        return {
          total,
          truncated: total > 100,
          fields: collected.slice(0, 100).map((f, index) => ({ index, ...f })),
        };
      });
    },

    async "word.insert_hyperlink"(args = {}, run) {
      const text = String(args.text ?? "").trim();
      const url = String(args.url ?? "").trim();
      if (!text) throw new HostError(CODES.INVALID, "insert_hyperlink requires non-empty text");
      if (!url) throw new HostError(CODES.INVALID, "insert_hyperlink requires a non-empty url");
      if (!/^(?:https?:\/\/|mailto:|#)/i.test(url)) {
        throw new HostError(CODES.INVALID, `insert_hyperlink url must use an https, http, mailto, or # anchor link; got “${clip(url, 40)}”`);
      }
      return run(async (ctx) => {
        const body = ctx.document.body;
        const before = await endInsertIndex(ctx);
        const paragraph = body.insertParagraph("", "End");
        try {
          await detachFromInheritedList(ctx, paragraph);
          await resetToNormal(ctx, paragraph);
          // A link is a property of a range, not a method: there is no insertHyperlink.
          const range = paragraph.insertText(text, "End");
          range.hyperlink = url;
          await ctx.sync();
        } catch (err) {
          paragraph.delete?.();
          await ctx.sync().catch(() => {});
          throw err;
        }
        const resolved = await resolveParagraphIndex(ctx, paragraph, null, []);
        return { text, url, ...landedAt(resolved >= 0 ? resolved : before) };
      });
    },

    async "word.get_ooxml"(args = {}) {
      const targetKind = args.target ?? "body";
      if (targetKind !== "body" && targetKind !== "selection") {
        throw new HostError(CODES.INVALID, `get_ooxml target must be "body" or "selection"; got ${JSON.stringify(args.target)}`);
      }
      return run(async (ctx) => {
        const target = targetKind === "selection" ? ctx.document.getSelection() : ctx.document.body;
        if (typeof target.getOoxml !== "function") throw new HostError(CODES.UNSUPPORTED, "getOoxml is not available in this Word build");
        const result = target.getOoxml();
        try {
          await ctx.sync();
        } catch (err) {
          if (targetKind === "selection") throw new HostError(CODES.INVALID, "nothing is selected, so there is no XML to read; select some text or use target \"body\"");
          throw err;
        }
        const full = String(result.value ?? result);
        return { target: targetKind, length: full.length, truncated: full.length > 20000, ooxml: full.slice(0, 20000) };
      });
    },

    async "word.insert_text"(args = {}, run) {
      const where = args.location ?? "end";
      if (!["start", "end", "before_paragraph", "after_paragraph", "after_selection", "before_selection"].includes(where)) {
        throw new HostError(CODES.INVALID, `insert_text location must be start, end, before_paragraph, after_paragraph, after_selection, or before_selection; got ${JSON.stringify(args.location)}`);
      }
      if (args.text === undefined || args.text === null) {
        throw new HostError(CODES.INVALID, "insert_text requires text");
      }
      if ((where === "before_paragraph" || where === "after_paragraph") && (!Number.isInteger(args.index) || args.index < 0)) {
        throw new HostError(CODES.INVALID, `paragraph index must be a non-negative integer; got ${JSON.stringify(args.index)}`);
      }
      const text = unescapeNewlines(args.text);
      const lines = text.split(/\r\n|\r|\n/);
      return run(async (ctx) => {
        if (where === "before_paragraph" || where === "after_paragraph") {
          const paragraphs = ctx.document.body.paragraphs;
          paragraphs.load("items");
          await ctx.sync();
          const idx = args.index;
          const anchor = paragraphs.items[idx];
          if (!anchor) throw new HostError(CODES.BOUNDS, `there is no paragraph ${idx}`);
          const first = anchor.insertParagraph(lines[0], where === "before_paragraph" ? "Before" : "After");
          const made = [first];
          let prev = first;
          for (const extra of lines.slice(1)) {
            prev = prev.insertParagraph(extra, "After");
            made.push(prev);
          }
          await detachFromInheritedList(ctx, made);
          if (args.style) for (const p of made) p.style = args.style;
          await ctx.sync();
          const landed = where === "before_paragraph" ? idx : idx + 1;
          return { inserted: clip(text, 80), location: where, as: "paragraph", ...landedAt(landed) };
        }
        const location = { start: "Start", end: "End", after_selection: "After", before_selection: "Before" }[where];
        // At the start or end of the document the text is a paragraph of its own; text
        // run straight into the first heading ("DRAFTQuarterly review") is never meant.
        const whole = where === "start" || where === "end";
        const before = await endInsertIndex(ctx);
        const at = whole ? null : await selectionParagraph(ctx);
        let first;
        if (whole) {
          const made = [];
          if (where === "start") {
            first = ctx.document.body.insertParagraph(lines[0], "Start");
            made.push(first);
            let prev = first;
            for (const extra of lines.slice(1)) {
              prev = prev.insertParagraph(extra, "After");
              made.push(prev);
            }
          } else {
            for (const line of lines) {
              const p = ctx.document.body.insertParagraph(line, "End");
              made.push(p);
            }
            first = made[0];
          }
          await detachFromInheritedList(ctx, made);
          if (args.style) for (const p of made) p.style = args.style;
          await ctx.sync();
        } else {
          const range = ctx.document.getSelection().insertText(text, location);
          if (args.style) range.style = args.style;
          await ctx.sync();
        }
        const resolved = where === "end" ? await resolveParagraphIndex(ctx, first, null, []) : -1;
        const index = whole
          ? (where === "start" ? 0 : resolved >= 0 ? resolved : before)
          : (at.index ?? null);
        return {
          inserted: clip(text, 80),
          location: where,
          as: whole ? "paragraph" : "text",
          ...(index !== null ? landedAt(index) : {}),
        };
      });
    },

    async "word.append_paragraphs"(args = {}, run) {
      if (!Array.isArray(args.paragraphs) || !args.paragraphs.length) {
        throw new HostError(CODES.INVALID, "append_paragraphs needs a non-empty paragraphs array");
      }
      const items = args.paragraphs.flatMap((t) => unescapeNewlines(t).split(/\r\n|\r|\n/));
      return run(async (ctx) => {
        const body = ctx.document.body;
        const before = await endInsertIndex(ctx);
        const made = items.map((text) => body.insertParagraph(text, "End"));
        await detachFromInheritedList(ctx, made);
        if (args.style) for (const p of made) p.style = args.style;
        await ctx.sync();
        const resolved = await resolveParagraphIndex(ctx, made[0], null, []);
        const landed = resolved >= 0 ? resolved : before;
        return { appended: items.length, style: args.style ?? null, ...landedAt(landed) };
      });
    },

    async "word.replace_paragraph"(args = {}, run) {
      if (!Number.isInteger(args.index) || args.index < 0) {
        throw new HostError(CODES.INVALID, `paragraph index must be a non-negative integer; got ${JSON.stringify(args.index)}`);
      }
      if (args.text === undefined || args.text === null) {
        throw new HostError(CODES.INVALID, "replace_paragraph requires text");
      }
      const keepStyle = asBoolean(args.keep_style, "keep_style") ?? true;
      const text = unescapeNewlines(args.text);
      const lines = text.split(/\r\n|\r|\n/);
      return run(async (ctx) => {
        const paragraphs = ctx.document.body.paragraphs;
        paragraphs.load("items/text,items/style");
        await ctx.sync();
        const target = paragraphs.items[args.index];
        if (!target) throw new HostError(CODES.BOUNDS, `there is no paragraph ${args.index}`);
        const tracking = await readTrackingMode(ctx);
        const before = { text: target.text, style: target.style };
        // What makes a paragraph look the way it does besides its style (docs/08 §4.2):
        // where it sits on the line, and its place in a list. Replacing the text can
        // reset any of the three.
        const shape = keepStyle ? await shapeOf(ctx, target) : null;
        const range = target.insertText(lines[0], "Replace");
        if (keepStyle) range.style = before.style;
        let prev = target;
        const extras = [];
        for (const extra of lines.slice(1)) {
          prev = prev.insertParagraph(extra, "After");
          if (keepStyle && before.style) prev.style = before.style;
          extras.push(prev);
        }
        await ctx.sync();
        let lost = [];
        if (keepStyle) {
          // Put back what moved, then look again: a silent reset is the classic Word bug.
          lost = await restoreShape(ctx, target, { style: before.style, ...shape });
          if (lost.length) lost = await restoreShape(ctx, target, { style: before.style, ...shape });
          for (const extra of extras) {
            await restoreShape(ctx, extra, { style: before.style, ...shape });
          }
        }
        const notes = [];
        if (lost.length) notes.push(`Word changed this paragraph's ${lost.join(" and ")} when its text was replaced, and would not take ${lost.length === 1 ? "it" : "them"} back. Check paragraph ${args.index + 1}.`);
        if (tracking) notes.push("Track Changes is active: Word retains the deleted text as a tracked revision alongside the new text until accepted or rejected.");
        return {
          index: args.index,
          before,
          anchor: wordAnchor(args.index, lines[0]),
          ...(notes.length ? { note: notes.join(" ") } : {}),
        };
      });
    },

    async "word.replace_selection"(args = {}, run) {
      if (args.text === undefined || args.text === null) {
        throw new HostError(CODES.INVALID, "replace_selection requires text");
      }
      const text = unescapeNewlines(args.text);
      return run(async (ctx) => {
        const sel = ctx.document.getSelection();
        sel.load("text");
        await ctx.sync();
        const before = sel.text ?? "";
        if (!before) throw new HostError(CODES.NO_SELECTION, "nothing is selected, so there is nothing to replace");
        const at = await selectionParagraph(ctx);
        sel.insertText(text, "Replace");
        await ctx.sync();
        let anchor = null;
        if (at.index !== null) {
          const paragraphs = ctx.document.body.paragraphs;
          paragraphs.load("items/text");
          await ctx.sync();
          const fullText = paragraphs.items[at.index]?.text ?? text;
          anchor = wordAnchor(at.index, fullText);
        }
        return { before: clip(before, 200), after: clip(text, 200), anchor };
      });
    },

    async "word.search_replace"(args = {}, run) {
      const query = String(args.query ?? "");
      if (!query) throw new HostError(CODES.INVALID, "search_replace needs a non-empty query");
      if (/[\r\n]/.test(query)) throw new HostError(CODES.INVALID, "search_replace query cannot span multiple lines");
      if (args.replace === undefined || args.replace === null) {
        throw new HostError(CODES.INVALID, "search_replace requires replace (pass \"\" to delete matches)");
      }
      const all = asBoolean(args.all, "all") ?? false;
      const replacement = unescapeNewlines(args.replace);
      return run(async (ctx) => {
        const body = ctx.document.body;
        const canNativeSearch = query.length <= 255 && !query.includes("^");
        if (canNativeSearch) {
          try {
            const results = body.search(query, { matchCase: false, matchWholeWord: false });
            results.load("items/text");
            await ctx.sync();
            const matches = results.items;
            if (!matches.length) return { replaced: 0, query };
            const targets = all ? matches : [matches[0]];
            // Replace back-to-front so earlier edits do not shift later match ranges.
            for (let i = targets.length - 1; i >= 0; i -= 1) targets[i].insertText(replacement, "Replace");
            await ctx.sync();
            return { replaced: targets.length, query, replacement };
          } catch (err) {
            if (!/SearchStringInvalidOrTooLong|InvalidArgument/i.test(String(err?.code ?? err?.message ?? err))) throw err;
          }
        }
        // Paragraph-level fallback for >255-char, caret-containing, or Word special-char queries.
        const paragraphs = body.paragraphs;
        paragraphs.load("items/text,items/style");
        await ctx.sync();
        const planned = [];
        for (let idx = 0; idx < paragraphs.items.length; idx += 1) {
          const p = paragraphs.items[idx];
          const text = String(p.text ?? "");
          const res = replaceLiteralCI(text, query, replacement, all);
          if (!res.count) continue;
          if (/[\u0001\u0002]/.test(text)) {
            throw new HostError(
              CODES.INVALID,
              `paragraph ${idx + 1} contains footnote, endnote, or inline-object anchors that whole-paragraph fallback replacement would destroy; use a shorter query without special characters`,
            );
          }
          planned.push({ p, style: p.style, res });
          if (!all) break;
        }
        let replaced = 0;
        for (const { p, style, res } of planned) {
          const shape = await shapeOf(ctx, p);
          const range = p.insertText(res.text, "Replace");
          if (style) range.style = style;
          await ctx.sync();
          await restoreShape(ctx, p, { style, ...shape });
          replaced += res.count;
        }
        return replaced ? { replaced, query, replacement } : { replaced: 0, query };
      });
    },

    async "word.apply_style"(args = {}, run) {
      const style = String(args.style ?? "").trim();
      if (!style) throw new HostError(CODES.INVALID, "apply_style requires a non-empty style name");
      const targetKind = args.target ?? "selection";
      if (targetKind !== "selection" && targetKind !== "paragraph") {
        throw new HostError(CODES.INVALID, `apply_style target must be "selection" or "paragraph"; got ${JSON.stringify(args.target)}`);
      }
      if (targetKind === "paragraph" && (!Number.isInteger(args.index) || args.index < 0)) {
        throw new HostError(CODES.INVALID, `paragraph index must be a non-negative integer; got ${JSON.stringify(args.index)}`);
      }
      return run(async (ctx) => {
        let target;
        if (targetKind === "paragraph") {
          const paragraphs = ctx.document.body.paragraphs;
          paragraphs.load("items/style");
          await ctx.sync();
          target = paragraphs.items[args.index];
          if (!target) throw new HostError(CODES.BOUNDS, `there is no paragraph ${args.index}`);
        } else {
          target = ctx.document.getSelection();
        }
        target.style = style;
        await ctx.sync();
        return { style, target: targetKind };
      });
    },

    /**
     * A style's own font, changed once for every paragraph using it (WordApi 1.5): recolouring
     * each heading does not recolour the style, which is why palettes were lost (2026-12-01).
     */
    async "word.set_style_format"(args = {}) {
      const name = String(args.style ?? "").trim();
      if (!name) throw new HostError(CODES.INVALID, "style is required: a name from list_styles, e.g. \"Heading 1\"");
      const colour = isAutoColour(args.color) ? "Auto" : hexColour(args.color, "color");
      const size = args.size === undefined || args.size === null ? undefined : Number(args.size);
      if (size !== undefined && !(size > 0 && size <= 400)) {
        throw new HostError(CODES.INVALID, `size is a font size in points (1–400), and ${JSON.stringify(args.size)} is not`);
      }
      const bold = asBoolean(args.bold, "bold");
      const italic = asBoolean(args.italic, "italic");
      const fontName = args.font === undefined || args.font === null ? undefined : String(args.font).trim();
      if (fontName !== undefined && !fontName) throw new HostError(CODES.INVALID, "font is a font name, e.g. \"Calibri\"");
      if ([colour, size, bold, italic, fontName].every((v) => v === undefined)) {
        throw new HostError(CODES.INVALID, "set_style_format needs something to change: color, size, bold, italic or font");
      }
      return run(async (ctx) => {
        const style = await styleNamed(ctx, name);
        if (style.type === "List" || style.type === "Table") {
          throw new HostError(CODES.INVALID, `style “${style.nameLocal}” is a ${style.type} style and does not support font formatting`);
        }
        const font = style.font;
        font.load("color,size,bold,italic,name");
        await ctx.sync();
        const before = { color: font.color ?? null, size: font.size ?? null, bold: font.bold ?? null, italic: font.italic ?? null, font: font.name ?? null };
        if (colour !== undefined) font.color = colour;
        if (size !== undefined) font.size = size;
        if (bold !== undefined) font.bold = bold;
        if (italic !== undefined) font.italic = italic;
        if (fontName !== undefined) font.name = fontName;
        await ctx.sync();
        const changed = [
          colour !== undefined ? "colour" : null,
          size !== undefined ? "size" : null,
          bold !== undefined ? "bold" : null,
          italic !== undefined ? "italic" : null,
          fontName !== undefined ? "font" : null,
        ].filter(Boolean);
        return {
          style: style.nameLocal,
          changed,
          before,
          ...(colour !== undefined ? { color: colour } : {}),
          ...(size !== undefined ? { size } : {}),
          ...(bold !== undefined ? { bold } : {}),
          ...(italic !== undefined ? { italic } : {}),
          ...(fontName !== undefined ? { font: fontName } : {}),
          note: `Every paragraph using “${style.nameLocal}” now has ${changed.join(", ")} set on the style itself; there is nothing to recolour paragraph by paragraph.`,
        };
      });
    },

    async "word.insert_table"(args = {}, run) {
      const rawCells = args.cells;
      if (rawCells !== undefined && !Array.isArray(rawCells)) {
        throw new HostError(CODES.INVALID, "cells must be a 2D array of rows");
      }
      const inferredCols = Array.isArray(rawCells)
        ? Math.max(1, ...rawCells.map((r) => (Array.isArray(r) ? r.length : 0)))
        : 1;
      const rows = Number(args.rows ?? (Array.isArray(rawCells) ? rawCells.length : 1));
      const cols = Number(args.cols ?? inferredCols);
      if (!Number.isInteger(rows) || rows < 1 || rows > 100) {
        throw new HostError(CODES.INVALID, `rows must be an integer between 1 and 100, and “${clip(args.rows, 20)}” is not`);
      }
      if (!Number.isInteger(cols) || cols < 1 || cols > 20) {
        throw new HostError(CODES.INVALID, `cols must be an integer between 1 and 20, and “${clip(args.cols, 20)}” is not`);
      }
      let values;
      if (Array.isArray(rawCells)) {
        if (rawCells.length > rows) {
          throw new HostError(CODES.INVALID, `cells has ${rawCells.length} rows, which exceeds rows=${rows}`);
        }
        values = Array.from({ length: rows }, (_, r) => {
          const row = rawCells[r];
          if (row !== undefined && !Array.isArray(row)) {
            throw new HostError(CODES.INVALID, `cells[${r}] must be an array of cell values`);
          }
          if (row && row.length > cols) {
            throw new HostError(CODES.INVALID, `cells[${r}] has ${row.length} columns, which exceeds cols=${cols}`);
          }
          return Array.from({ length: cols }, (_, c) => {
            const cell = row?.[c];
            return cell === undefined || cell === null ? "" : String(cell);
          });
        });
      } else {
        values = Array.from({ length: rows }, () => Array(cols).fill(""));
      }
      const loc = args.location ?? "end";
      if (!["end", "start", "before_paragraph", "after_paragraph"].includes(loc)) {
        throw new HostError(CODES.INVALID, `insert_table location must be end, start, before_paragraph, or after_paragraph; got ${JSON.stringify(args.location)}`);
      }
      if ((loc === "before_paragraph" || loc === "after_paragraph") && (!Number.isInteger(args.index) || args.index < 0)) {
        throw new HostError(CODES.INVALID, `paragraph index must be a non-negative integer; got ${JSON.stringify(args.index)}`);
      }
      return run(async (ctx) => {
        const existingTables = ctx.document.body.tables;
        existingTables.load("items");
        await ctx.sync();
        const beforeTables = existingTables.items.length;
        let table;
        let landed;
        let tableIndex;
        if (loc === "before_paragraph" || loc === "after_paragraph") {
          const paragraphs = ctx.document.body.paragraphs;
          paragraphs.load("items");
          await ctx.sync();
          const idx = args.index;
          const anchor = paragraphs.items[idx];
          if (!anchor) throw new HostError(CODES.BOUNDS, `there is no paragraph ${idx}`);
          const parentTbl = anchor.parentTableOrNullObject;
          if (parentTbl && typeof parentTbl.load === "function") {
            parentTbl.load("isNullObject");
            await ctx.sync();
            if (!parentTbl.isNullObject) {
              throw new HostError(CODES.INVALID, `paragraph ${idx} is inside an existing table; choose a paragraph outside the table to avoid nested table insertion`);
            }
          }
          tableIndex = await tablesBeforeParagraph(ctx, anchor, beforeTables);
          table = anchor.insertTable(rows, cols, loc === "before_paragraph" ? "Before" : "After", values);
          landed = loc === "before_paragraph" ? idx : idx + 1;
        } else {
          const before = await endInsertIndex(ctx);
          table = ctx.document.body.insertTable(rows, cols, loc === "start" ? "Start" : "End", values);
          landed = loc === "start" ? 0 : before;
          tableIndex = loc === "start" ? 0 : beforeTables;
        }
        // Prevent newly inserted tables from inheriting a preceding Heading style into every cell;
        // reset paragraph style before applying any requested Word table style.
        try {
          if (typeof table?.getRange === "function") {
            await resetToNormal(ctx, table.getRange("Whole"));
          }
          if (args.style) table.style = args.style;
          await ctx.sync();
        } catch (err) {
          table?.delete?.();
          await ctx.sync().catch(() => {});
          throw err;
        }
        return { index: tableIndex, rows, cols, style: args.style ?? null, ...landedAt(landed) };
      });
    },

    async "word.insert_comment"(args = {}) {
      const text = String(args.text ?? "").trim();
      if (!text) throw new HostError(CODES.INVALID, "insert_comment requires non-empty text");
      const hasIndex = args.index !== undefined && args.index !== null;
      if (hasIndex && (!Number.isInteger(args.index) || args.index < 0)) {
        throw new HostError(CODES.INVALID, `paragraph index must be a non-negative integer; got ${JSON.stringify(args.index)}`);
      }
      return run(async (ctx) => {
        if (hasIndex) {
          const paragraphs = ctx.document.body.paragraphs;
          paragraphs.load("items/text");
          await ctx.sync();
          const target = paragraphs.items[args.index];
          if (!target) throw new HostError(CODES.BOUNDS, `there is no paragraph ${args.index}`);
          const range = target.getRange();
          if (typeof range.insertComment !== "function") {
            throw new HostError(CODES.UNSUPPORTED, "comments require WordApi 1.4");
          }
          const comment = range.insertComment(args.text);
          comment.load("id");
          await ctx.sync();
          return {
            comment_id: String(comment.id),
            text: clip(args.text, 80),
            paragraph: args.index,
            on_text: clip(cleanWordText(target.text), 80),
            anchor: wordAnchor(args.index, target.text),
          };
        }
        const sel = ctx.document.getSelection();
        if (typeof sel.insertComment !== "function") {
          throw new HostError(CODES.UNSUPPORTED, "comments require WordApi 1.4");
        }
        sel.load("text");
        const comment = sel.insertComment(args.text);
        comment.load("id");
        await ctx.sync();
        return { comment_id: String(comment.id), text: clip(args.text, 80), on_text: clip(cleanWordText(sel.text), 80) };
      });
    },

    /** Remove a comment: by its id, or (to undo one just added) by its text. */
    async "word.delete_comment"(args = {}) {
      const hasId = hasCommentId(args.comment_id);
      const hasText = args.text !== undefined && args.text !== null && String(args.text) !== "";
      if (!hasId && !hasText) {
        throw new HostError(CODES.INVALID, "delete_comment requires comment_id or text");
      }
      return run(async (ctx) => {
        const comments = commentsOf(ctx);
        comments.load("items/id,items/content");
        await ctx.sync();
        const matches = comments.items.filter((c) => (hasId ? String(c.id) === String(args.comment_id) : c.content === args.text));
        const target = matches.at(-1);
        if (!target) throw new HostError(CODES.INVALID, "there is no such comment");
        target.delete();
        await ctx.sync();
        return { deleted: true, comment_id: String(target.id) };
      });
    },

    async "word.reply_comment"(args = {}) {
      if (!hasCommentId(args.comment_id)) {
        throw new HostError(CODES.INVALID, "reply_comment requires comment_id");
      }
      const text = String(args.text ?? "").trim();
      if (!text) throw new HostError(CODES.INVALID, "reply_comment requires non-empty text");
      const resolve = asBoolean(args.resolve, "resolve") ?? false;
      return run(async (ctx) => {
        const comments = commentsOf(ctx);
        comments.load("items/id");
        await ctx.sync();
        const target = comments.items.find((c) => String(c.id) === String(args.comment_id));
        if (!target) throw new HostError(CODES.INVALID, `there is no comment ${args.comment_id}`);
        target.reply(args.text);
        if (resolve) target.resolved = true;
        await ctx.sync();
        return { comment_id: String(args.comment_id), replied: true, resolved: resolve };
      });
    },

    async "word.read_headers_footers"() {
      return run(async (ctx) => ({ sections: await edgesOf(ctx) }));
    },

    async "word.update_headers_footers"(args = {}) {
      // per_section is what an undo sends: each section's header and footer as they
      // were, as OOXML, so a page-number field comes back as a field.
      const perSection = Array.isArray(args.per_section) ? args.per_section : null;
      const hasHeader = args.header !== undefined && args.header !== null;
      const hasFooter = args.footer !== undefined && args.footer !== null;
      if (!hasHeader && !hasFooter && !perSection) {
        throw new HostError(CODES.INVALID, "update_headers_footers needs a header, a footer, or both");
      }
      return run(async (ctx) => {
        const sections = await sectionsOf(ctx, args.section);
        for (const { section, index } of sections) {
          if (perSection) {
            const was = perSection.find((s) => s.section === index);
            if (was?.header_ooxml !== undefined) section.getHeader("Primary").insertOoxml(was.header_ooxml, "Replace");
            if (was?.footer_ooxml !== undefined) section.getFooter("Primary").insertOoxml(was.footer_ooxml, "Replace");
            continue;
          }
          if (hasHeader) section.getHeader("Primary").insertText(String(args.header), "Replace");
          if (hasFooter) section.getFooter("Primary").insertText(String(args.footer), "Replace");
        }
        await ctx.sync();
        return { sections: sections.map((s) => s.index), header: hasHeader ? args.header : null, footer: hasFooter ? args.footer : null };
      });
    },

    async "word.set_table_cell"(args = {}, run) {
      if (!Number.isInteger(args.table) || args.table < 0) {
        throw new HostError(CODES.INVALID, `table index must be a non-negative integer; got ${JSON.stringify(args.table)}`);
      }
      if (!Number.isInteger(args.row) || args.row < 0 || !Number.isInteger(args.col) || args.col < 0) {
        throw new HostError(CODES.INVALID, `row and col must be non-negative integers; got row=${JSON.stringify(args.row)}, col=${JSON.stringify(args.col)}`);
      }
      const hasText = args.text !== undefined && args.text !== null;
      // Checked before Office sees anything: a colour Word would refuse is the model's typo,
      // and the message says the shape to use (fill is cell shading, not a font colour).
      const clearFill = args.fill === "";
      const fill = clearFill ? "" : hexColour(args.fill, "fill");
      const textColor = isAutoColour(args.text_color) ? "Auto" : hexColour(args.text_color, "text_color");
      const bold = asBoolean(args.bold, "bold");
      const formatting = fill !== undefined || textColor !== undefined || bold !== undefined;
      if (!hasText && !formatting) {
        throw new HostError(CODES.INVALID, "set_table_cell needs text, fill, text_color, or bold");
      }
      return run(async (ctx) => {
        const { table, rows, cols, rowLengths, isUniform } = await tableAt(ctx, args.table);
        const rowCols = rowLengths[args.row] ?? cols;
        if (args.row >= rows || args.col >= rowCols) {
          throw new HostError(CODES.BOUNDS, `table ${args.table + 1} row ${args.row + 1} has ${rowCols} column(s) across ${rows} row(s); there is no row ${args.row + 1}, column ${args.col + 1}`);
        }
        const cell = await cellAt(ctx, table, args.row, args.col, isUniform);
        cell.load("value,shadingColor");
        if (formatting) cell.body.font.load("color,bold");
        await ctx.sync();
        const before = cell.value;
        // Shading is the cell's own property; the text's colour and weight are the font's.
        // Two cell colours, not a whole table rebuilt to recolour them (seen live, 2026-12-01).
        if (hasText) cell.value = String(args.text);
        if (fill !== undefined && !clearFill) cell.shadingColor = fill;
        if (textColor !== undefined) cell.body.font.color = textColor;
        if (bold !== undefined) cell.body.font.bold = bold;
        await ctx.sync();
        if (clearFill) {
          // Some Mac Word builds reject shadingColor = "" with InvalidArgument; fall back to white.
          try {
            cell.shadingColor = "";
            await ctx.sync();
          } catch {
            cell.shadingColor = "#FFFFFF";
            await ctx.sync();
          }
        }
        return {
          table: args.table,
          row: args.row,
          col: args.col,
          before,
          text: hasText ? String(args.text) : before,
          ...(fill !== undefined ? { fill } : {}),
          ...(textColor !== undefined ? { text_color: textColor } : {}),
          ...(bold !== undefined ? { bold } : {}),
          changed: [
            ...(hasText ? ["text"] : []),
            ...(fill !== undefined ? ["fill"] : []),
            ...(textColor !== undefined ? ["text colour"] : []),
            ...(bold !== undefined ? ["bold"] : []),
          ],
        };
      });
    },

    async "word.add_table_row"(args = {}, run) {
      if (args.values !== undefined && args.values !== null && !Array.isArray(args.values)) {
        throw new HostError(CODES.INVALID, "values must be an array of cell strings");
      }
      const hasIndex = args.index !== undefined && args.index !== null;
      if (hasIndex && (!Number.isInteger(args.index) || args.index < 0)) {
        throw new HostError(CODES.INVALID, `row index must be a non-negative integer; got ${JSON.stringify(args.index)}`);
      }
      return run(async (ctx) => {
        const { table, rows, cols, rowLengths, isUniform } = await tableAt(ctx, args.table);
        if (hasIndex && args.index > rows) {
          throw new HostError(CODES.BOUNDS, `table ${args.table + 1} has ${rows} rows; cannot insert before row ${args.index + 1}`);
        }
        const at = hasIndex ? args.index : rows;
        const targetCols = (at < rows ? rowLengths[at] : rowLengths[rows - 1]) || cols;
        const given = (args.values ?? []).map((v) => String(v ?? ""));
        if (given.length > targetCols) {
          throw new HostError(CODES.INVALID, `table ${args.table + 1} has ${targetCols} columns; ${given.length} values were given`);
        }
        const values = [[...given, ...Array(targetCols - given.length).fill("")]];
        if (at >= rows && isUniform) {
          table.addRows("End", 1, values);
        } else {
          table.rows.load("items");
          await ctx.sync();
          if (at >= rows) table.rows.items[rows - 1].insertRows("After", 1, values);
          else table.rows.items[at].insertRows("Before", 1, values);
        }
        await ctx.sync();
        return { table: args.table, index: at, rows: rows + 1, values: values[0] };
      });
    },

    async "word.delete_table_row"(args = {}, run) {
      if (!Number.isInteger(args.index) || args.index < 0) {
        throw new HostError(CODES.INVALID, `row index must be a non-negative integer; got ${JSON.stringify(args.index)}`);
      }
      return run(async (ctx) => {
        const { table, rows, values, isUniform } = await tableAt(ctx, args.table);
        if (args.index >= rows) throw new HostError(CODES.BOUNDS, `table ${args.table + 1} has ${rows} rows; there is no row ${args.index + 1}`);
        if (rows === 1) throw new HostError(CODES.INVALID, "that is the table's only row; deleting it would delete the table");
        if (!isUniform && table.rows && typeof table.rows.load === "function") {
          table.rows.load("items");
          await ctx.sync();
          const rowObj = table.rows.items?.[args.index];
          if (rowObj && typeof rowObj.delete === "function") {
            rowObj.delete();
            await ctx.sync();
            return { table: args.table, index: args.index, rows: rows - 1, deleted: values[args.index] };
          }
        }
        table.deleteRows(args.index, 1);
        await ctx.sync();
        return { table: args.table, index: args.index, rows: rows - 1, deleted: values[args.index] };
      });
    },

    async "word.insert_list"(args = {}, run) {
      if (!Array.isArray(args.items)) {
        throw new HostError(CODES.INVALID, "insert_list requires an items array");
      }
      const items = args.items
        .flatMap((t) => unescapeNewlines(t).split(/\r\n|\r|\n/))
        .filter((t) => t.trim());
      if (!items.length) throw new HostError(CODES.INVALID, "insert_list needs at least one item");
      const rawStyle = args.style ?? "bullet";
      if (rawStyle !== "bullet" && rawStyle !== "number") {
        throw new HostError(CODES.INVALID, `insert_list style must be "bullet" or "number"; got ${JSON.stringify(args.style)}`);
      }
      const numbered = rawStyle === "number";
      const where = args.location ?? "end";
      if (where !== "start" && where !== "end" && where !== "after_selection") {
        throw new HostError(CODES.INVALID, `insert_list location must be "start", "end", or "after_selection"; got ${JSON.stringify(args.location)}`);
      }
      return run(async (ctx) => {
        const body = ctx.document.body;
        // Where the first item will be, read before it is written: an index the model can
        // quote back, instead of having to read the document to find its own list.
        const before = await endInsertIndex(ctx);
        const at = where === "after_selection" ? await selectionParagraph(ctx) : null;
        // The first item where asked, each next one after the one before: the order holds
        // wherever the list goes.
        const first =
          where === "start" ? body.insertParagraph(items[0], "Start")
          : where === "after_selection" ? ctx.document.getSelection().insertParagraph(items[0], "After")
          : body.insertParagraph(items[0], "End");
        const made = [first];
        for (const text of items.slice(1)) made.push(made[made.length - 1].insertParagraph(text, "After"));
        try {
          // A real list, not a style: Word.BuiltInStyleName has no "ListBullet"/"ListNumber"
          // (real Word answers InvalidArgument), and a list style's name is translated.
          // Written after the last item of a list, the new paragraphs join that list, and
          // startNewList refuses a paragraph already in one (GeneralException, seen live).
          for (const paragraph of made) paragraph.load("isListItem");
          await ctx.sync();
          for (const paragraph of made) if (paragraph.isListItem) paragraph.detachFromList();
          await resetToNormal(ctx, made);
          const list = first.startNewList();
          list.load("id");
          await ctx.sync();
          if (numbered) list.setLevelNumbering(0, "Arabic", [0, "."]);
          else list.setLevelBullet(0, "Solid");
          for (const paragraph of made.slice(1)) paragraph.attachToList(list.id, 0);
          await ctx.sync();
        } catch (err) {
          // Office.js applies a batch up to the call that fails: take back the items already
          // written, or a "failed" call leaves half a list in the document.
          for (const paragraph of made) paragraph.delete();
          await ctx.sync().catch(() => {});
          throw err;
        }
        const resolved = where !== "start" ? await resolveParagraphIndex(ctx, first, null, []) : -1;
        const selBase = at?.endIndex ?? at?.index ?? null;
        const landed =
          where === "start" ? 0
          : resolved >= 0 ? resolved
          : where === "end" ? before
          : selBase !== null ? selBase + 1 : null;
        return { items: items.length, style: rawStyle, location: where, ...(landed !== null ? landedAt(landed) : {}) };
      });
    },

    async "word.insert_field"(args = {}, run) {
      const type = FIELD_TYPES[args.field];
      if (!type) throw new HostError(CODES.INVALID, `“${args.field}” is not a field this add-in inserts; use one of ${Object.keys(FIELD_TYPES).join(", ")}`);
      const where = args.location === undefined || args.location === null ? "selection" : String(args.location).trim().toLowerCase();
      if (!["selection", "start", "end", "header", "footer"].includes(where)) {
        throw new HostError(CODES.INVALID, `insert_field location must be selection, start, end, header, or footer; got ${JSON.stringify(args.location)}`);
      }
      return run(async (ctx) => {
        let target;
        let insertLoc = "End";
        if (where === "selection") {
          target = ctx.document.getSelection();
        } else if (where === "start" || where === "end") {
          insertLoc = where === "start" ? "Start" : "End";
          target = ctx.document.body.getRange(insertLoc);
        } else {
          const [{ section }] = await sectionsOf(ctx, args.section ?? 0);
          const edge = where === "header" ? section.getHeader("Primary") : section.getFooter("Primary");
          target = edge.getRange("End");
        }
        if (typeof target.insertField !== "function") {
          throw new HostError(CODES.UNSUPPORTED, "inserting fields requires WordApi 1.5 (Range.insertField)");
        }
        target.insertField(insertLoc, type, "", true);
        await ctx.sync();
        return { field: args.field, location: where };
      });
    },

    async "word.insert_image"(args = {}, run) {
      const base64 = String(args.base64 ?? "").replace(/^data:[^,]*;base64,/i, "").replace(/\s+/g, "");
      if (!base64) throw new HostError(CODES.INVALID, "insert_image needs a picture: `attachment` (one the user attached) or `base64`");
      const where = args.location ?? "end";
      if (where !== "start" && where !== "end" && where !== "after_selection") {
        throw new HostError(CODES.INVALID, `insert_image location must be start, end, or after_selection; got ${JSON.stringify(args.location)}`);
      }
      const width = args.width === undefined || args.width === null ? null : Number(args.width);
      if (width !== null && !(width > 0 && width <= 2000)) {
        throw new HostError(CODES.INVALID, `width must be a number in (0, 2000] points; got ${JSON.stringify(args.width)}`);
      }
      const height = args.height === undefined || args.height === null ? null : Number(args.height);
      if (height !== null && !(height > 0 && height <= 2000)) {
        throw new HostError(CODES.INVALID, `height must be a number in (0, 2000] points; got ${JSON.stringify(args.height)}`);
      }
      return run(async (ctx) => {
        const picture =
          where === "after_selection"
            ? ctx.document.getSelection().insertInlinePictureFromBase64(base64, "After")
            : ctx.document.body.insertInlinePictureFromBase64(base64, where === "start" ? "Start" : "End");
        if (width !== null || height !== null) {
          // Explicitly lock aspect ratio when only one dimension is given, and unlock when both are given.
          picture.lockAspectRatio = width === null || height === null;
          if (width !== null) picture.width = width;
          if (height !== null) picture.height = height;
        }
        if (args.alt_text) picture.altTextDescription = String(args.alt_text);
        await ctx.sync();
        return { inserted: "picture", location: where, width, height };
      });
    },

    async "word.resolve_comment"(args = {}) {
      if (!hasCommentId(args.comment_id)) {
        throw new HostError(CODES.INVALID, "resolve_comment requires comment_id");
      }
      const resolved = asBoolean(args.resolved, "resolved") ?? true;
      return run(async (ctx) => {
        const comments = commentsOf(ctx);
        comments.load("items/id,items/resolved");
        await ctx.sync();
        const target = comments.items.find((c) => String(c.id) === String(args.comment_id));
        if (!target) throw new HostError(CODES.INVALID, `there is no comment ${args.comment_id}`);
        const before = Boolean(target.resolved);
        target.resolved = resolved;
        await ctx.sync();
        return { comment_id: String(args.comment_id), resolved, before };
      });
    },

    async "word.set_page_setup"(args = {}) {
      const rawOri = args.orientation !== undefined && args.orientation !== null ? String(args.orientation).trim().toLowerCase() : null;
      const orientation = rawOri ? { portrait: "Portrait", landscape: "Landscape" }[rawOri] : null;
      if (rawOri && !orientation) throw new HostError(CODES.INVALID, "orientation is portrait or landscape");
      const rawPaper = args.paper_size !== undefined && args.paper_size !== null ? String(args.paper_size).trim().toLowerCase() : null;
      const paper = rawPaper ? PAPER[rawPaper] : null;
      if (rawPaper && !paper) throw new HostError(CODES.INVALID, `paper_size is one of ${Object.keys(PAPER).join(", ")}`);
      if (args.margins !== undefined && args.margins !== null && (typeof args.margins !== "object" || Array.isArray(args.margins))) {
        throw new HostError(CODES.INVALID, "margins must be an object with top, bottom, left, and/or right in points");
      }
      const margins = {};
      for (const [side, value] of Object.entries(args.margins ?? {})) {
        if (value === undefined || value === null) continue;
        const num = Number(value);
        if (!MARGIN[side] || !(num >= 0 && num <= 720)) {
          throw new HostError(CODES.INVALID, `margin ${side}: ${value} — margins are top, bottom, left, right, in points from 0 to 720`);
        }
        margins[side] = num;
      }
      // An undo sends each section's settings back as they were.
      const perSection = Array.isArray(args.per_section) ? args.per_section : null;
      if (!orientation && !paper && !Object.keys(margins).length && !perSection) throw new HostError(CODES.INVALID, "set_page_setup needs an orientation, a paper size or margins");
      return run(async (ctx) => {
        const sections = await sectionsOf(ctx, args.section);
        for (const { section, index } of sections) {
          const setup = section.pageSetup;
          if (!setup) throw new HostError(CODES.UNSUPPORTED, "page setup requires WordApiDesktop 1.3");
          const want = perSection?.find((s) => s.section === index);
          if (perSection && !want) continue;
          const o = want ? want.orientation : orientation;
          const p = want ? want.paper_size : paper;
          // Orientation first: turning the page swaps its width and height.
          if (o) setup.orientation = o;
          if (p && p !== "Custom") setup.paperSize = p;
          else if (want?.page_width > 0 && want?.page_height > 0) {
            setup.pageWidth = want.page_width;
            setup.pageHeight = want.page_height;
          }
          for (const [side, value] of Object.entries(want ? (want.margins ?? {}) : margins)) {
            if (!MARGIN[side] || value === undefined || value === null) continue;
            const num = Number(value);
            if (Number.isFinite(num)) setup[MARGIN[side]] = num;
          }
        }
        await ctx.sync();
        return { sections: sections.map((s) => s.index), orientation: rawOri ?? null, paper_size: rawPaper ?? null, margins: Object.keys(margins).length ? margins : null };
      });
    },

    async "word.delete_range"(args = {}, run) {
      if (args.target !== "paragraph" && args.target !== "selection") {
        throw new HostError(CODES.INVALID, `delete_range target must be "paragraph" or "selection"; got ${JSON.stringify(args.target)}`);
      }
      if (args.target === "paragraph") {
        if (!Number.isInteger(args.index) || args.index < 0) {
          throw new HostError(CODES.INVALID, `paragraph index must be a non-negative integer; got ${JSON.stringify(args.index)}`);
        }
        const count = args.count === undefined ? 1 : args.count;
        if (!Number.isInteger(count) || count < 1) {
          throw new HostError(CODES.INVALID, `count must be a positive integer; got ${JSON.stringify(args.count)}`);
        }
        return run(async (ctx) => {
          const paragraphs = ctx.document.body.paragraphs;
          paragraphs.load("items/text");
          await ctx.sync();
          const targets = paragraphs.items.slice(args.index, args.index + count);
          if (!targets.length) throw new HostError(CODES.BOUNDS, `there is no paragraph ${args.index + 1}; the document has ${paragraphs.items.length}`);
          const text = targets[0].text;
          const deletesAll = targets.length === paragraphs.items.length;
          const isGeneral = (e) => /GeneralException/i.test(String(e?.code ?? e?.message ?? e));
          const clearPara = (p) => {
            if (typeof p.clear === "function") p.clear();
            else p.insertText("", "Replace");
          };
          let cleared = deletesAll;
          try {
            // Delete from the end backwards so indexes remain valid inside Word.
            // Word cannot delete the document's final remaining paragraph mark: clear it instead.
            const stopAt = deletesAll ? 1 : 0;
            for (let i = targets.length - 1; i >= stopAt; i -= 1) targets[i].delete();
            if (deletesAll) clearPara(targets[0]);
            await ctx.sync();
          } catch (err) {
            if (!isGeneral(err)) throw err;
            // Word throws GeneralException for unremovable structural paragraphs (e.g. sole
            // paragraph of a table cell or sole trailing paragraph after a table): retry one by
            // one and clear any paragraph Word refuses to delete.
            try {
              for (let i = targets.length - 1; i >= 0; i -= 1) {
                try {
                  targets[i].delete();
                  await ctx.sync();
                } catch (delErr) {
                  if (!isGeneral(delErr)) throw delErr;
                  clearPara(targets[i]);
                  await ctx.sync();
                  cleared = true;
                }
              }
            } catch (fallbackErr) {
              if (!isGeneral(fallbackErr)) throw fallbackErr;
              throw new HostError(CODES.INVALID, `Word would not delete paragraph ${Number(args.index) + 1} (“${clip(text, 60)}”). It is most likely part of a table of contents, a field's result, a locked content control, or the final paragraph mark, which Word only removes as a whole; read the paragraphs around it to see what it belongs to.`);
            }
          }
          return {
            deleted: "paragraph",
            index: args.index,
            ...(targets.length > 1 ? { count: targets.length } : {}),
            text: clip(text, 120),
            ...(cleared ? { note: "Word keeps a structural or final paragraph mark, so the unremovable paragraph was cleared." } : {}),
          };
        });
      }
      return run(async (ctx) => {
        const selection = ctx.document.getSelection();
        selection.load("text");
        await ctx.sync();
        if (!selection.text) throw new HostError(CODES.NO_SELECTION, "nothing is selected, so there is nothing to delete");
        const text = selection.text;
        selection.delete();
        await ctx.sync();
        return { deleted: "selection", text: clip(text, 120) };
      });
    },

    async "word.list_tracked_changes"(args = {}) {
      const max = args.max === undefined ? 100 : args.max;
      if (!Number.isInteger(max) || max < 1 || max > 300) {
        throw new HostError(CODES.INVALID, `max must be an integer between 1 and 300; got ${JSON.stringify(args.max)}`);
      }
      return run(async (ctx) => {
        const changes = trackedChanges(ctx);
        changes.load("items/type,items/text,items/author,items/date");
        await ctx.sync();
        const items = changes.items ?? [];
        return {
          count: items.length,
          changes: items.slice(0, max).map((c, index) => ({
            index,
            type: String(c.type ?? "").toLowerCase(), // added | deleted | formatted
            text: clip(cleanWordText(c.text), 240),
            author: c.author ?? null,
            date: safeIsoDate(c.date),
          })),
          truncated: items.length > max,
        };
      });
    },

    async "word.accept_tracked_changes"(args = {}) {
      return resolveTracked(args, "accept");
    },

    async "word.reject_tracked_changes"(args = {}) {
      return resolveTracked(args, "reject");
    },

    async "word.set_track_changes"(args = {}) {
      if (args.mode === undefined || args.mode === null) {
        throw new HostError(CODES.INVALID, "set_track_changes requires mode: off, trackAll, or trackMineOnly");
      }
      const raw = String(args.mode).trim().toLowerCase();
      const mode = { off: "Off", trackall: "TrackAll", trackmineonly: "TrackMineOnly" }[raw];
      if (!mode) {
        throw new HostError(CODES.INVALID, `unknown track changes mode “${args.mode}”; use off, trackAll, or trackMineOnly`);
      }
      return run(async (ctx) => {
        const doc = ctx.document;
        doc.load("changeTrackingMode");
        await ctx.sync();
        const before = doc.changeTrackingMode;
        doc.changeTrackingMode = mode;
        await ctx.sync();
        return { mode, before };
      });
    },

    // ── power-user & audit verbs beyond standard Office add-ins

    async "word.format_paragraph"(args = {}, run) {
      const targetKind = args.target ?? "paragraph";
      if (targetKind !== "paragraph" && targetKind !== "selection") {
        throw new HostError(CODES.INVALID, `format_paragraph target must be "paragraph" or "selection"; got ${JSON.stringify(args.target)}`);
      }
      if (targetKind === "paragraph" && (!Number.isInteger(args.index) || args.index < 0)) {
        throw new HostError(CODES.INVALID, `paragraph index must be a non-negative integer; got ${JSON.stringify(args.index)}`);
      }
      const ALIGNS = { left: "Left", center: "Centered", centered: "Centered", right: "Right", justify: "Justified", justified: "Justified" };
      const bold = asBoolean(args.bold, "bold");
      const italic = asBoolean(args.italic, "italic");
      const underline = asBoolean(args.underline, "underline");
      const fontName = args.font === undefined || args.font === null ? undefined : String(args.font).trim();
      if (fontName !== undefined && !fontName) throw new HostError(CODES.INVALID, "font must be a non-empty font name");
      const size = args.size === undefined || args.size === null ? undefined : Number(args.size);
      if (size !== undefined && !(size > 0 && size <= 400)) {
        throw new HostError(CODES.INVALID, `size must be a font size in points (1–400); got ${JSON.stringify(args.size)}`);
      }
      const color = isAutoColour(args.color) ? "Auto" : hexColour(args.color, "color");
      let align = null;
      if (args.align !== undefined && args.align !== null && String(args.align).trim() !== "") {
        align = ALIGNS[String(args.align).trim().toLowerCase()];
        if (!align) throw new HostError(CODES.INVALID, `unknown alignment “${args.align}”; use Left, Centered, Right, or Justified`);
      }
      const hasHighlight = args.highlight !== undefined && args.highlight !== null && String(args.highlight).trim() !== "";
      const highlightValue = hasHighlight ? (/^none$/i.test(String(args.highlight).trim()) ? null : String(args.highlight).trim()) : undefined;
      const spaceBefore = args.space_before === undefined || args.space_before === null ? undefined : Number(args.space_before);
      if (spaceBefore !== undefined && !(spaceBefore >= 0 && spaceBefore <= 1000)) {
        throw new HostError(CODES.INVALID, `space_before must be a non-negative number (0–1000 pt); got ${JSON.stringify(args.space_before)}`);
      }
      const spaceAfter = args.space_after === undefined || args.space_after === null ? undefined : Number(args.space_after);
      if (spaceAfter !== undefined && !(spaceAfter >= 0 && spaceAfter <= 1000)) {
        throw new HostError(CODES.INVALID, `space_after must be a non-negative number (0–1000 pt); got ${JSON.stringify(args.space_after)}`);
      }
      const lineSpacing = args.line_spacing === undefined || args.line_spacing === null ? undefined : Number(args.line_spacing);
      if (lineSpacing !== undefined && !(lineSpacing > 0 && lineSpacing <= 1000)) {
        throw new HostError(CODES.INVALID, `line_spacing must be a positive number (0–1000 pt); got ${JSON.stringify(args.line_spacing)}`);
      }
      const hasParaProps = align !== null || spaceBefore !== undefined || spaceAfter !== undefined || lineSpacing !== undefined;
      const hasAny =
        bold !== undefined || italic !== undefined || underline !== undefined ||
        fontName !== undefined || size !== undefined || color !== undefined ||
        highlightValue !== undefined || hasParaProps;
      if (!hasAny) {
        throw new HostError(CODES.INVALID, "format_paragraph needs at least one formatting property to change");
      }
      return run(async (ctx) => {
        let target;
        let paras;
        if (targetKind === "selection") {
          target = ctx.document.getSelection();
          target.load("text");
          const pCol = hasParaProps ? target.paragraphs : null;
          if (pCol) pCol.load("items");
          await ctx.sync();
          if (!target.text && !hasParaProps) {
            throw new HostError(CODES.NO_SELECTION, "nothing is selected, so there is no text to format; select text or pass paragraph-level properties");
          }
          paras = pCol ? (pCol.items ?? []) : [];
        } else {
          const paragraphs = ctx.document.body.paragraphs;
          paragraphs.load("items");
          await ctx.sync();
          target = paragraphs.items[args.index];
          if (!target) throw new HostError(CODES.BOUNDS, `there is no paragraph ${args.index}`);
          paras = [target];
        }
        const font = target.font;
        if (bold !== undefined) font.bold = bold;
        if (italic !== undefined) font.italic = italic;
        if (underline !== undefined) font.underline = underline ? "Single" : "None";
        if (fontName !== undefined) font.name = fontName;
        if (size !== undefined) font.size = size;
        if (color !== undefined) font.color = color;
        if (highlightValue !== undefined) font.highlightColor = highlightValue;
        if (hasParaProps) {
          for (const p of paras) {
            if (align) p.alignment = align;
            if (spaceBefore !== undefined) p.spaceBefore = spaceBefore;
            if (spaceAfter !== undefined) p.spaceAfter = spaceAfter;
            if (lineSpacing !== undefined) p.lineSpacing = lineSpacing;
          }
        }
        await ctx.sync();
        return { ok: true, target: targetKind === "selection" ? "selection" : `¶${args.index}` };
      });
    },

    async "word.insert_heading"(args = {}, run) {
      const rawLevel = args.level ?? 1;
      const level = Number(rawLevel);
      if (!Number.isInteger(level) || level < 1 || level > 6) {
        throw new HostError(CODES.INVALID, `heading level must be an integer 1..6, got ${JSON.stringify(rawLevel)}`);
      }
      if (args.text === undefined || args.text === null) {
        throw new HostError(CODES.INVALID, "insert_heading requires text");
      }
      const loc = args.location ?? "end";
      if (!["end", "start", "after_selection", "before_paragraph", "after_paragraph"].includes(loc)) {
        throw new HostError(CODES.INVALID, `insert_heading location must be end, start, after_selection, before_paragraph, or after_paragraph; got ${JSON.stringify(args.location)}`);
      }
      if ((loc === "before_paragraph" || loc === "after_paragraph") && (!Number.isInteger(args.index) || args.index < 0)) {
        throw new HostError(CODES.INVALID, `paragraph index must be a non-negative integer; got ${JSON.stringify(args.index)}`);
      }
      const text = unescapeNewlines(args.text).replace(/\r\n|\r|\n/g, " ");
      const styleName = `Heading ${level}`;
      return run(async (ctx) => {
        const before = loc === "end" ? await endInsertIndex(ctx) : 0;
        const at = loc === "after_selection" ? await selectionParagraph(ctx) : null;
        let para;
        if (loc === "start") {
          para = ctx.document.body.insertParagraph(text, "Start");
        } else if (loc === "after_selection") {
          para = ctx.document.getSelection().insertParagraph(text, "After");
        } else if (loc === "before_paragraph" || loc === "after_paragraph") {
          const paragraphs = ctx.document.body.paragraphs;
          paragraphs.load("items");
          await ctx.sync();
          const anchor = paragraphs.items[args.index];
          if (!anchor) throw new HostError(CODES.BOUNDS, `there is no paragraph ${args.index}`);
          para = anchor.insertParagraph(text, loc === "before_paragraph" ? "Before" : "After");
        } else {
          para = ctx.document.body.insertParagraph(text, "End");
        }
        await detachFromInheritedList(ctx, para);
        try {
          para.styleBuiltIn = `Heading${level}`;
          await ctx.sync();
        } catch {
          para.style = styleName;
          await ctx.sync();
        }
        const resolved = loc === "end" || loc === "after_selection" ? await resolveParagraphIndex(ctx, para, null, []) : -1;
        const selBase = at?.endIndex ?? at?.index ?? null;
        const landed =
          loc === "start" ? 0
          : loc === "before_paragraph" ? args.index
          : loc === "after_paragraph" ? args.index + 1
          : resolved >= 0 ? resolved
          : loc === "end" ? before
          : selBase !== null ? selBase + 1 : null;
        return { ok: true, heading: styleName, text: clip(text, 80), ...(landed !== null ? landedAt(landed) : {}) };
      });
    },

    async "word.insert_section_break"(args = {}, run) {
      const kind = String(args.kind ?? "next_page").toLowerCase();
      if (kind !== "next_page" && kind !== "continuous") {
        throw new HostError(CODES.INVALID, `section break kind must be next_page or continuous, got “${args.kind}”`);
      }
      return run(async (ctx) => {
        ctx.document.body.insertBreak(kind === "continuous" ? "SectionContinuous" : "SectionNext", "End");
        await ctx.sync();
        return { ok: true, kind };
      });
    },

    async "word.add_footnote"(args = {}, run) {
      const text = unescapeNewlines(args.text);
      if (!text.trim()) throw new HostError(CODES.INVALID, "add_footnote requires non-empty text");
      const hasIndex = args.index !== undefined && args.index !== null;
      if (hasIndex && (!Number.isInteger(args.index) || args.index < 0)) {
        throw new HostError(CODES.INVALID, `paragraph index must be a non-negative integer, got ${JSON.stringify(args.index)}`);
      }
      return run(async (ctx) => {
        let range;
        if (hasIndex) {
          const paragraphs = ctx.document.body.paragraphs;
          paragraphs.load("items");
          await ctx.sync();
          const p = paragraphs.items[args.index];
          if (!p) throw new HostError(CODES.BOUNDS, `there is no paragraph ${args.index}`);
          range = p.getRange("End");
        } else {
          range = ctx.document.getSelection();
        }
        if (typeof range.insertFootnote !== "function") {
          throw new HostError(CODES.UNSUPPORTED, "footnotes require WordApi 1.5");
        }
        range.insertFootnote(text);
        await ctx.sync();
        return { ok: true, text: clip(text, 80) };
      });
    },

    async "word.list_footnotes"() {
      return run(async (ctx) => {
        const footnotes = ctx.document.body.footnotes;
        if (!footnotes) throw new HostError(CODES.UNSUPPORTED, "listing footnotes requires WordApi 1.5");
        footnotes.load("items/body/text");
        await ctx.sync();
        return {
          footnotes: footnotes.items.map((fn, i) => ({ index: i, text: cleanWordText(fn.body?.text).trim() })),
        };
      });
    },

    async "word.add_bookmark"(args = {}, run) {
      const name = String(args.name ?? "").trim().replace(/[^A-Za-z0-9_]/g, "_");
      if (!name || !/^[A-Za-z]/.test(name)) throw new HostError(CODES.INVALID, "bookmark name must start with a letter and contain letters, numbers or underscores");
      if (name.length > 40) throw new HostError(CODES.INVALID, `bookmark name “${name}” is longer than Word's 40-character limit`);
      const hasIndex = args.index !== undefined && args.index !== null;
      if (hasIndex && (!Number.isInteger(args.index) || args.index < 0)) {
        throw new HostError(CODES.INVALID, `paragraph index must be a non-negative integer, got ${JSON.stringify(args.index)}`);
      }
      return run(async (ctx) => {
        let range;
        if (hasIndex) {
          const paragraphs = ctx.document.body.paragraphs;
          paragraphs.load("items");
          await ctx.sync();
          const p = paragraphs.items[args.index];
          if (!p) throw new HostError(CODES.BOUNDS, `there is no paragraph ${args.index}`);
          range = p.getRange("Content");
        } else {
          range = ctx.document.getSelection();
        }
        if (typeof range.insertBookmark !== "function") {
          throw new HostError(CODES.UNSUPPORTED, "bookmarks require WordApi 1.4");
        }
        range.insertBookmark(name);
        await ctx.sync();
        return { ok: true, name };
      });
    },

    async "word.list_bookmarks"() {
      return run(async (ctx) => {
        const range = ctx.document.body.getRange("Whole");
        if (typeof range.getBookmarks !== "function") {
          throw new HostError(CODES.UNSUPPORTED, "this Word build cannot list bookmarks (needs WordApi 1.4)");
        }
        const res = range.getBookmarks(false, true);
        await ctx.sync();
        return { bookmarks: res.value ?? [] };
      });
    },

    async "word.style_table"(args = {}, run) {
      const headerFill = hexColour(args.header_fill, "header_fill");
      const headerTextColor = hexColour(args.header_text_color, "header_text_color");
      const headerBold = asBoolean(args.header_bold, "header_bold");
      const bandFill = hexColour(args.band_fill, "band_fill");
      const textColor = hexColour(args.text_color, "text_color");
      const styleName = args.style === undefined || args.style === null ? undefined : String(args.style).trim();
      if (styleName !== undefined && !styleName) {
        throw new HostError(CODES.INVALID, "style must be a non-empty table style name");
      }
      if ([headerFill, headerTextColor, headerBold, bandFill, textColor, styleName].every((v) => v === undefined)) {
        throw new HostError(CODES.INVALID, "style_table needs at least one styling option (header_fill, header_text_color, header_bold, band_fill, text_color, or style)");
      }
      return run(async (ctx) => {
        const { table, rows, cols } = await tableAt(ctx, args.table);
        if (styleName !== undefined) table.style = styleName;
        const tableRows = table.rows;
        tableRows.load("items");
        await ctx.sync();
        const rowItems = tableRows.items ?? [];
        for (let r = 0; r < rowItems.length; r += 1) {
          const cells = rowItems[r].cells;
          try {
            cells.load("items");
            await ctx.sync();
          } catch {
            continue; // vertically merged row whose cells Word refuses to enumerate
          }
          const isHeader = r === 0;
          const isBanded = !isHeader && r % 2 === 0;
          for (const cell of cells.items ?? []) {
            if (isHeader) {
              if (headerFill) cell.shadingColor = headerFill;
              if (headerTextColor) cell.body.font.color = headerTextColor;
              if (headerBold === false) cell.body.font.bold = false;
              else if (headerFill || headerBold === true) cell.body.font.bold = true;
            } else {
              if (bandFill) cell.shadingColor = isBanded ? bandFill : "#FFFFFF";
              if (textColor) cell.body.font.color = textColor;
            }
          }
          try {
            await ctx.sync();
          } catch { /* isolate merged/protected row styling errors */ }
        }
        return { ok: true, table: args.table, rows, cols };
      });
    },

    async "word.document_audit"() {
      const PLACEHOLDER = /\b(TODO|TBD|TBA|FIXME|XXX)\b|\[(?:INSERT|TBD|TODO)[^\]]*\]/i;
      return run(async (ctx) => {
        const paragraphs = ctx.document.body.paragraphs;
        paragraphs.load("items/text,items/style");
        await ctx.sync();
        const headingSkips = [];
        const placeholders = [];
        const longSentences = [];
        let emptyParagraphs = 0;
        let lastHeadingLevel = 0;
        let words = 0;

        paragraphs.items.forEach((p, idx) => {
          const raw = String(p.text ?? "");
          const text = cleanWordText(raw).replace(/\f/g, "").trim();
          const style = String(p.style ?? "");
          if (!text) {
            // Form-feed page breaks (\f), inline objects/footnotes (\u0001/\u0002), and table cell markers (\u0007) are structural marks, not bogus empty paragraphs.
            if (!/[\f\u0001\u0002\u0007]/.test(raw)) emptyParagraphs += 1;
            return;
          }
          words += text.split(/\s+/).filter(Boolean).length;
          const hm = /^Heading\s*(\d)$/i.exec(style);
          if (hm) {
            const level = Number(hm[1]);
            if (lastHeadingLevel === 0 && level > 1) {
              headingSkips.push({ index: idx, from: "start", to: style, text: clip(text, 60) });
            } else if (lastHeadingLevel > 0 && level > lastHeadingLevel + 1) {
              headingSkips.push({ index: idx, from: `Heading ${lastHeadingLevel}`, to: style, text: clip(text, 60) });
            }
            lastHeadingLevel = level;
          }
          if (PLACEHOLDER.test(text)) {
            placeholders.push({ index: idx, text: clip(text, 80) });
          }
          for (const sentence of text.split(/(?<=[.!?])\s+/)) {
            const wc = sentence.split(/\s+/).filter(Boolean).length;
            if (wc > 45 && longSentences.length < 15) {
              longSentences.push({ index: idx, words: wc, preview: clip(sentence, 90) });
            }
          }
        });

        let openComments = null;
        try {
          const commentCol = commentsOf(ctx, { optional: true });
          if (commentCol) {
            commentCol.load("items/resolved");
            await ctx.sync();
            openComments = (commentCol.items ?? []).filter((c) => !c.resolved).length;
          }
        } catch {
          openComments = null;
        }

        let trackedChanges = null;
        try {
          const tcCol = ctx.document.body.getTrackedChanges?.();
          if (tcCol) {
            tcCol.load("items");
            await ctx.sync();
            trackedChanges = (tcCol.items ?? []).length;
          }
        } catch {
          trackedChanges = null;
        }

        return {
          paragraphs: paragraphs.items.length,
          words,
          empty_paragraphs: emptyParagraphs,
          heading_skips: headingSkips.slice(0, 20),
          placeholders: placeholders.slice(0, 20),
          long_sentences: longSentences,
          ...(openComments !== null ? { open_comments: openComments } : {}),
          ...(trackedChanges !== null ? { pending_tracked_changes: trackedChanges } : {}),
        };
      });
    },

    async "word.apply_redline_diff"(args = {}) {
      if (!Number.isInteger(args.index) || args.index < 0) {
        throw new HostError(CODES.INVALID, `paragraph index must be a non-negative integer; got ${JSON.stringify(args.index)}`);
      }
      if (args.new_text === undefined || args.new_text === null) {
        throw new HostError(CODES.INVALID, "apply_redline_diff requires new_text");
      }
      const track = asBoolean(args.track, "track") ?? true;
      const nextText = unescapeNewlines(args.new_text);
      if (/[\r\n]/.test(nextText)) {
        throw new HostError(CODES.INVALID, "apply_redline_diff edits a single paragraph; new_text cannot contain line breaks");
      }
      // Pre-check no-op before toggling Track Changes so unchanged paragraphs never flip document tracking.
      const pre = await run(async (ctx) => {
        const paragraphs = ctx.document.body.paragraphs;
        paragraphs.load("items/text");
        await ctx.sync();
        const p = paragraphs.items[args.index];
        if (!p) throw new HostError(CODES.BOUNDS, `there is no paragraph ${args.index}`);
        const rawBefore = String(p.text ?? "");
        const hasAnchors = /[\u0001\u0002]/.test(rawBefore) && !/[\u0001\u0002]/.test(nextText);
        const before = hasAnchors ? rawBefore.replace(/[\u0001\u0002]/g, "") : rawBefore;
        return { rawBefore, before };
      });
      if (pre.before === nextText) {
        return { index: args.index, changed: false, edits: 0, anchor: wordAnchor(args.index, pre.rawBefore), tracked: false };
      }

      const doEdit = () =>
        run(async (ctx) => {
          const paragraphs = ctx.document.body.paragraphs;
          paragraphs.load("items/text,items/style");
          await ctx.sync();
          const p = paragraphs.items[args.index];
          if (!p) throw new HostError(CODES.BOUNDS, `there is no paragraph ${args.index}`);
          const rawBefore = String(p.text ?? "");
          const beforeStyle = p.style;
          // Preserve Word footnote/endnote (\u0002) and inline object (\u0001) anchors when the
          // caller supplies clean prose without them, so redlining never deletes footnotes.
          const hasAnchors = /[\u0001\u0002]/.test(rawBefore) && !/[\u0001\u0002]/.test(nextText);
          const before = hasAnchors ? rawBefore.replace(/[\u0001\u0002]/g, "") : rawBefore;
          // Record anchor boundary offsets in the cleaned `before` string so hunk context never crosses an anchor.
          const anchorOffsets = [];
          if (hasAnchors) {
            let cleanPos = 0;
            for (const ch of rawBefore) {
              if (ch === "\u0001" || ch === "\u0002") {
                if (anchorOffsets[anchorOffsets.length - 1] !== cleanPos) anchorOffsets.push(cleanPos);
              } else {
                cleanPos += 1;
              }
            }
          }
          const hasAnchorInside = (lo, hi) => anchorOffsets.some((pos) => pos > lo && pos < hi);
          const hasAnchorInClosed = (lo, hi) => anchorOffsets.some((pos) => pos >= lo && pos <= hi);

          const ops = wordDiff(before, nextText);
          // Track each op's [posStart, posEnd] in `before` for anchor-safe segmentation.
          let cursor = 0;
          const opMeta = ops.map((op) => {
            const start = cursor;
            if (op.op === "same" || op.op === "del") cursor += op.text.length;
            return { ...op, posStart: start, posEnd: cursor };
          });

          // Merge adjacent edits separated by <= 24 unchanged chars (unless an anchor sits in the bridge)
          // and split shared context budgets in half so surgical search ranges are strictly disjoint.
          const spans = [];
          for (let i = 0; i < opMeta.length; i += 1) {
            if (opMeta[i].op === "same") continue;
            let removed = "";
            let added = "";
            const remStart = opMeta[i].posStart;
            let j = i;
            while (j < opMeta.length && opMeta[j].op !== "same") {
              if (opMeta[j].op === "del") removed += opMeta[j].text;
              else added += opMeta[j].text;
              j += 1;
            }
            const remEnd = opMeta[j - 1].posEnd;
            const prev = spans.at(-1);
            if (
              prev &&
              i === prev.end + 1 &&
              opMeta[prev.end].text.length <= 24 &&
              !hasAnchorInClosed(opMeta[prev.end].posStart, opMeta[prev.end].posEnd)
            ) {
              const bridge = opMeta[prev.end].text;
              prev.removed += bridge + removed;
              prev.added += bridge + added;
              prev.end = j;
              prev.remEnd = remEnd;
            } else {
              spans.push({ start: i, end: j, removed, added, remStart, remEnd });
            }
            i = j - 1;
          }

          let crossesAnchor = false;
          const hunks = spans.map((sp, idx) => {
            if (hasAnchorInside(sp.remStart, sp.remEnd)) crossesAnchor = true;
            const leftSame = sp.start > 0 ? opMeta[sp.start - 1].text : "";
            const rightSame = sp.end < opMeta.length ? opMeta[sp.end].text : "";
            const leftBudget = idx > 0 ? Math.min(12, Math.floor(leftSame.length / 2)) : 16;
            const rightBudget = idx + 1 < spans.length ? Math.min(12, Math.floor(rightSame.length / 2)) : 16;
            let leftCtx = leftBudget === 0 ? "" : leftSame.slice(-leftBudget);
            let rightCtx = rightSame.slice(0, rightBudget);
            // Word treats '^' as a special search token (^p, ^t, ...); trim it out of surrounding context.
            const leftCaret = leftCtx.lastIndexOf("^");
            if (leftCaret >= 0) leftCtx = leftCtx.slice(leftCaret + 1);
            const rightCaret = rightCtx.indexOf("^");
            if (rightCaret >= 0) rightCtx = rightCtx.slice(0, rightCaret);
            if (anchorOffsets.length) {
              // Clamp leftCtx to start at or after the rightmost anchor <= sp.remStart.
              const leftFloor = anchorOffsets.filter((pos) => pos <= sp.remStart).at(-1);
              if (leftFloor !== undefined) {
                const maxLeft = sp.remStart - leftFloor;
                if (leftCtx.length > maxLeft) leftCtx = maxLeft === 0 ? "" : leftCtx.slice(-maxLeft);
              }
              // Clamp rightCtx to end at or before the leftmost anchor >= sp.remEnd.
              const rightCeil = anchorOffsets.find((pos) => pos >= sp.remEnd);
              if (rightCeil !== undefined) {
                const maxRight = rightCeil - sp.remEnd;
                if (rightCtx.length > maxRight) rightCtx = rightCtx.slice(0, maxRight);
              }
            }
            return {
              find: `${leftCtx}${sp.removed}${rightCtx}`,
              replace: `${leftCtx}${sp.added}${rightCtx}`,
              leftCtx,
              removed: sp.removed,
              added: sp.added,
              rightCtx,
            };
          });
          let surgicalApplied = 0;
          let fallbackUsed = false;
          if (!crossesAnchor && hunks.length > 0 && hunks.length <= 12 && hunks.every((hk) => hk.find.length > 0 && hk.find.length <= 240 && !hk.find.includes("^"))) {
            try {
              const searches = hunks.map((hk) => {
                const found = p.search(hk.find, { matchCase: true });
                found.load("items");
                return { hk, found };
              });
              await ctx.sync();
              const allUnique = searches.every((s) => s.found.items.length === 1);
              if (allUnique) {
                // Narrow each context-anchored range to only the changed sub-range when Word supports
                // Range.search(), so unchanged context characters are never redlined or stripped of formatting.
                const narrowed = searches.map((s) => {
                  const ctxRange = s.found.items[0];
                  if (typeof ctxRange.search !== "function") return null;
                  const { removed, leftCtx, rightCtx } = s.hk;
                  if (removed.length > 0) {
                    const sub = ctxRange.search(removed, { matchCase: true });
                    sub.load("items");
                    return { mode: "Replace", sub };
                  }
                  if (leftCtx.length > 0) {
                    const sub = ctxRange.search(leftCtx, { matchCase: true });
                    sub.load("items");
                    return { mode: "After", sub };
                  }
                  const sub = ctxRange.search(rightCtx, { matchCase: true });
                  sub.load("items");
                  return { mode: "Before", sub };
                });
                if (narrowed.some(Boolean)) await ctx.sync();
                for (let k = searches.length - 1; k >= 0; k -= 1) {
                  const n = narrowed[k];
                  if (n && n.sub.items.length === 1) {
                    n.sub.items[0].insertText(searches[k].hk.added, n.mode);
                  } else {
                    searches[k].found.items[0].insertText(searches[k].hk.replace, "Replace");
                  }
                  surgicalApplied += 1;
                }
                await ctx.sync();
              } else {
                fallbackUsed = true;
              }
            } catch {
              fallbackUsed = true;
            }
          } else {
            fallbackUsed = true;
          }
          if (fallbackUsed) {
            if (hasAnchors) {
              throw new HostError(
                CODES.INVALID,
                `paragraph ${args.index + 1} contains footnote, endnote, or inline-object anchors that a whole-paragraph fallback would remove; apply smaller edits that do not cross anchors`,
              );
            }
            const shape = await shapeOf(ctx, p);
            const range = p.insertText(nextText, "Replace");
            if (beforeStyle) range.style = beforeStyle;
            await ctx.sync();
            await restoreShape(ctx, p, { style: beforeStyle, ...shape });
            surgicalApplied = 1;
          }
          return {
            index: args.index,
            changed: true,
            surgical: !fallbackUsed,
            edits: surgicalApplied,
            anchor: wordAnchor(args.index, nextText),
          };
        });
      const canTrack = track && (await canTrackChanges());
      const out = canTrack ? await withTracking(doEdit) : await doEdit();
      return { ...out, tracked: canTrack };
    },

    async "word.list_content_controls"() {
      return run(async (ctx) => {
        const ccs = ctx.document.contentControls;
        ccs.load("items/id,items/tag,items/title,items/text,items/appearance");
        await ctx.sync();
        return {
          count: ccs.items.length,
          controls: ccs.items.map((c) => ({
            id: c.id,
            tag: c.tag ?? "",
            title: c.title ?? "",
            text: clip(c.text ?? "", 240),
            appearance: c.appearance ?? null,
          })),
        };
      });
    },

    async "word.insert_content_control"(args = {}, run) {
      const tag = String(args.tag ?? "").trim();
      if (!tag) throw new HostError(CODES.INVALID, "tag is required for insert_content_control");
      const loc = args.location ?? null;
      if (loc !== null && !["end", "start", "before_paragraph", "after_paragraph", "selection"].includes(loc)) {
        throw new HostError(CODES.INVALID, `insert_content_control location must be end, start, before_paragraph, after_paragraph, or selection; got ${JSON.stringify(args.location)}`);
      }
      if ((loc === "before_paragraph" || loc === "after_paragraph") && (!Number.isInteger(args.index) || args.index < 0)) {
        throw new HostError(CODES.INVALID, `paragraph index must be a non-negative integer; got ${JSON.stringify(args.index)}`);
      }
      if (loc === null && args.index !== undefined && args.index !== null && (!Number.isInteger(args.index) || args.index < 0)) {
        throw new HostError(CODES.INVALID, "paragraph index must be a non-negative integer");
      }
      const hasText = args.text !== undefined && args.text !== null;
      const ccText = hasText ? unescapeNewlines(args.text) : "";
      return run(async (ctx) => {
        let range;
        let landed = null;
        let createdParaObj = null;
        if (loc === "selection") {
          range = ctx.document.getSelection();
        } else if (loc === "start" || loc === "end") {
          const before = await endInsertIndex(ctx);
          createdParaObj = ctx.document.body.insertParagraph(ccText, loc === "start" ? "Start" : "End");
          landed = loc === "start" ? 0 : before;
        } else if (loc === "before_paragraph" || loc === "after_paragraph") {
          const paragraphs = ctx.document.body.paragraphs;
          paragraphs.load("items");
          await ctx.sync();
          const idx = args.index;
          const anchor = paragraphs.items[idx];
          if (!anchor) throw new HostError(CODES.BOUNDS, `there is no paragraph ${idx}`);
          createdParaObj = anchor.insertParagraph(ccText, loc === "before_paragraph" ? "Before" : "After");
          landed = loc === "before_paragraph" ? idx : idx + 1;
        } else if (args.index !== undefined && args.index !== null) {
          const paragraphs = ctx.document.body.paragraphs;
          paragraphs.load("items");
          await ctx.sync();
          const p = paragraphs.items[args.index];
          if (!p) throw new HostError(CODES.BOUNDS, `there is no paragraph ${args.index}`);
          range = p.getRange("Content");
          landed = args.index;
        } else {
          range = ctx.document.getSelection();
        }
        let cc;
        try {
          if (createdParaObj) {
            await detachFromInheritedList(ctx, createdParaObj);
            await resetToNormal(ctx, createdParaObj);
            range = createdParaObj.getRange("Content");
          }
          cc = range.insertContentControl();
          cc.tag = tag;
          if (args.title) cc.title = String(args.title);
          if (hasText && !createdParaObj) cc.insertText(ccText, "Replace");
          cc.load("id,tag,title");
          await ctx.sync();
        } catch (err) {
          if (createdParaObj) {
            createdParaObj.delete?.();
            await ctx.sync().catch(() => {});
          }
          throw err;
        }
        if (loc === "end" && createdParaObj) {
          const resolved = await resolveParagraphIndex(ctx, createdParaObj, null, []);
          if (resolved >= 0) landed = resolved;
        }
        return { ok: true, id: cc.id, tag: cc.tag, title: cc.title ?? "", ...(landed !== null ? landedAt(landed) : {}) };
      });
    },

    async "word.fill_content_controls"(args = {}, run) {
      const byId = args.by_id && typeof args.by_id === "object" && !Array.isArray(args.by_id) ? args.by_id : null;
      const map = args.values && typeof args.values === "object" && !Array.isArray(args.values) ? args.values : null;
      if ((!map || !Object.keys(map).length) && (!byId || !Object.keys(byId).length)) {
        throw new HostError(CODES.INVALID, "values must be a non-empty object mapping tag/title -> text");
      }
      return run(async (ctx) => {
        const ccs = ctx.document.contentControls;
        ccs.load("items/id,items/tag,items/title,items/text,items/cannotEdit");
        await ctx.sync();
        const updated = [];
        const missing = [];
        const skipped = [];
        const pending = [];
        const queueControl = (cc, val) => {
          if (cc.cannotEdit) {
            skipped.push({ id: cc.id, tag: cc.tag || cc.title, reason: "cannotEdit" });
            return;
          }
          pending.push({ cc, text: unescapeNewlines(val) });
        };
        if (byId) {
          for (const [id, val] of Object.entries(byId)) {
            const hit = ccs.items.find((c) => String(c.id) === String(id));
            if (!hit) {
              missing.push(id);
              continue;
            }
            queueControl(hit, val);
          }
        } else {
          for (const [key, val] of Object.entries(map)) {
            const matches = ccs.items.filter((c) => c.tag === key || c.title === key);
            if (!matches.length) {
              missing.push(key);
              continue;
            }
            for (const cc of matches) queueControl(cc, val);
          }
        }
        if (pending.length) {
          try {
            for (const { cc, text } of pending) cc.insertText(text, "Replace");
            await ctx.sync();
            for (const { cc, text } of pending) {
              updated.push({ id: cc.id, tag: cc.tag || cc.title, value: clip(text, 80) });
            }
          } catch {
            for (const { cc, text } of pending) {
              try {
                cc.insertText(text, "Replace");
                await ctx.sync();
                updated.push({ id: cc.id, tag: cc.tag || cc.title, value: clip(text, 80) });
              } catch {
                skipped.push({ id: cc.id, tag: cc.tag || cc.title, reason: "locked" });
              }
            }
          }
        }
        return {
          updated_count: updated.length,
          updated,
          missing,
          ...(skipped.length ? { skipped } : {}),
        };
      });
    },

    async "word.read_section"(args = {}) {
      const hasIndex = args.index !== undefined && args.index !== null;
      if (hasIndex && (!Number.isInteger(args.index) || args.index < 0)) {
        throw new HostError(CODES.INVALID, `paragraph index must be a non-negative integer; got ${JSON.stringify(args.index)}`);
      }
      const headingQuery = args.heading !== undefined && args.heading !== null ? String(args.heading).trim() : "";
      if (!hasIndex && !headingQuery) {
        throw new HostError(CODES.INVALID, "read_section needs a non-empty heading or a paragraph index");
      }
      return run(async (ctx) => {
        const paragraphs = ctx.document.body.paragraphs;
        paragraphs.load("items/text,items/style");
        await ctx.sync();
        const items = paragraphs.items;
        const levelOf = (style) => {
          const m = /^Heading\s*(\d)$/i.exec(String(style ?? ""));
          return m ? Number(m[1]) : 0;
        };
        let start = -1;
        if (hasIndex) {
          if (args.index >= items.length) throw new HostError(CODES.BOUNDS, `there is no paragraph ${args.index}`);
          start = args.index;
        } else {
          const needle = headingQuery.toLowerCase();
          start = items.findIndex((p) => levelOf(p.style) > 0 && cleanWordText(p.text).toLowerCase().includes(needle));
          if (start < 0) start = items.findIndex((p) => cleanWordText(p.text).toLowerCase().includes(needle));
        }
        if (start < 0) throw new HostError(CODES.INVALID, `section heading “${headingQuery}” not found`);
        const baseLevel = levelOf(items[start].style) || 9;
        let sectionEnd = start;
        for (let i = start + 1; i < items.length; i += 1) {
          const lv = levelOf(items[i].style);
          if (lv > 0 && lv <= baseLevel) break;
          sectionEnd = i;
        }
        const out = [];
        let chars = 0;
        let truncated = false;
        for (let i = start; i <= sectionEnd; i += 1) {
          const text = String(items[i].text ?? "");
          if (out.length === 0 && text.length > LIMITS.chars) {
            out.push({ index: i, style: items[i].style, text: text.slice(0, LIMITS.chars), anchor: wordAnchor(i, text) });
            truncated = true;
            break;
          }
          if (chars + text.length > LIMITS.chars && out.length > 0) {
            truncated = true;
            break;
          }
          chars += text.length;
          out.push({ index: i, style: items[i].style, text, anchor: wordAnchor(i, text) });
        }
        return {
          heading: String(items[start].text ?? "").trim(),
          level: baseLevel === 9 ? null : baseLevel,
          start_index: start,
          end_index: out[out.length - 1].index,
          section_end_index: sectionEnd,
          truncated,
          paragraphs: out,
        };
      });
    },

    async "word.add_table_column"(args = {}, run) {
      const rawPos = args.position === undefined || args.position === null ? "end" : String(args.position).trim().toLowerCase();
      const pos = { start: "Start", end: "End" }[rawPos];
      if (!pos) throw new HostError(CODES.INVALID, `unknown column position “${args.position}”; use Start or End`);
      if (args.values !== undefined && args.values !== null && !Array.isArray(args.values)) {
        throw new HostError(CODES.INVALID, "values must be an array of cell strings");
      }
      return run(async (ctx) => {
        const { table, rows, isUniform } = await tableAt(ctx, args.table);
        if (!isUniform) {
          throw new HostError(CODES.INVALID, `table ${args.table + 1} has merged cells (non-uniform); Word cannot add a column to a non-uniform table`);
        }
        if (Array.isArray(args.values) && args.values.length > rows) {
          throw new HostError(CODES.INVALID, `table ${args.table + 1} has ${rows} rows; ${args.values.length} values were given`);
        }
        if (typeof table.addColumns !== "function") {
          throw new HostError(CODES.UNSUPPORTED, "adding table columns requires WordApi 1.3");
        }
        const vals = Array.isArray(args.values)
          ? Array.from({ length: rows }, (_, i) => [String(args.values[i] ?? "")])
          : undefined;
        if (vals) table.addColumns(pos, 1, vals);
        else table.addColumns(pos, 1);
        await ctx.sync();
        return { ok: true, table: args.table, position: pos, rows };
      });
    },

    async "word.merge_table_cells"(args = {}, run) {
      const coords = [args.top_row, args.left_col, args.bottom_row, args.right_col];
      if (coords.some((n) => !Number.isInteger(n) || n < 0)) {
        throw new HostError(CODES.INVALID, "top_row, left_col, bottom_row, right_col must be non-negative integers");
      }
      const [tr, lc, br, rc] = coords;
      if (br < tr || rc < lc) throw new HostError(CODES.INVALID, "bottom_row >= top_row and right_col >= left_col required");
      if (tr === br && lc === rc) throw new HostError(CODES.INVALID, "merge_table_cells needs at least two cells (cannot merge a single cell with itself)");
      return run(async (ctx) => {
        const { table, rows, cols, rowLengths } = await tableAt(ctx, args.table);
        const maxRow = Math.min(rows, rowLengths.length);
        if (br >= maxRow) {
          throw new HostError(CODES.BOUNDS, `merge coordinates out of range for ${rows}×${cols} table`);
        }
        for (let r = tr; r <= br; r += 1) {
          if (rc >= rowLengths[r]) {
            throw new HostError(CODES.BOUNDS, `merge coordinates out of range on row ${r + 1} (${rowLengths[r]} cell(s))`);
          }
        }
        if (typeof table.mergeCells !== "function") {
          throw new HostError(CODES.UNSUPPORTED, "merging Word table cells requires WordApi 1.4");
        }
        table.mergeCells(tr, lc, br, rc);
        await ctx.sync();
        return { ok: true, table: args.table, merged: { top_row: tr, left_col: lc, bottom_row: br, right_col: rc } };
      });
    },

    async "word.add_endnote"(args = {}, run) {
      const text = unescapeNewlines(args.text);
      if (!text.trim()) throw new HostError(CODES.INVALID, "add_endnote requires non-empty text");
      const hasIndex = args.index !== undefined && args.index !== null;
      if (hasIndex && (!Number.isInteger(args.index) || args.index < 0)) {
        throw new HostError(CODES.INVALID, "paragraph index must be a non-negative integer");
      }
      return run(async (ctx) => {
        let range;
        if (hasIndex) {
          const paragraphs = ctx.document.body.paragraphs;
          paragraphs.load("items");
          await ctx.sync();
          const p = paragraphs.items[args.index];
          if (!p) throw new HostError(CODES.BOUNDS, `there is no paragraph ${args.index}`);
          range = p.getRange("End");
        } else {
          range = ctx.document.getSelection();
        }
        if (typeof range.insertEndnote !== "function") {
          throw new HostError(CODES.UNSUPPORTED, "endnotes require WordApi 1.5");
        }
        range.insertEndnote(text);
        await ctx.sync();
        return { ok: true, text: clip(text, 80) };
      });
    },

    async "word.read_properties"() {
      return run(async (ctx) => {
        const props = ctx.document.properties;
        if (!props) throw new HostError(CODES.UNSUPPORTED, "document properties require WordApi 1.3");
        props.load("title,author,subject,keywords,category,comments");
        await ctx.sync();
        return {
          title: props.title ?? "",
          author: props.author ?? "",
          subject: props.subject ?? "",
          keywords: props.keywords ?? "",
          category: props.category ?? "",
          comments: props.comments ?? "",
        };
      });
    },

    async "word.set_properties"(args = {}) {
      const updated = ["title", "author", "subject", "keywords", "category", "comments"].filter(
        (key) => args[key] !== undefined && args[key] !== null,
      );
      if (!updated.length) {
        throw new HostError(CODES.INVALID, "set_properties needs at least one property (title, author, subject, keywords, category, or comments)");
      }
      return run(async (ctx) => {
        const props = ctx.document.properties;
        if (!props) throw new HostError(CODES.UNSUPPORTED, "document properties require WordApi 1.3");
        for (const key of updated) props[key] = String(args[key]);
        await ctx.sync();
        return { ok: true, updated };
      });
    },

    async "word.review_matrix"() {
      return run(async (ctx) => {
        const comments = [];
        let commentsAvailable = false;
        try {
          const cs = commentsOf(ctx, { optional: true });
          if (cs) {
            cs.load("items/id,items/authorName,items/content,items/resolved,items/creationDate");
            await ctx.sync();
            commentsAvailable = true;
            for (const c of cs.items ?? []) {
              comments.push({
                id: String(c.id),
                author: c.authorName ?? "",
                text: clip(cleanWordText(c.content), 200),
                resolved: Boolean(c.resolved),
                date: safeIsoDate(c.creationDate),
              });
            }
          }
        } catch { /* host without comments API */ }

        const revisions = [];
        let trackedAvailable = false;
        try {
          if (typeof ctx.document.body.getTrackedChanges === "function") {
            const tc = ctx.document.body.getTrackedChanges();
            // Word.TrackedChange (WordApi 1.6) has author, type, text, date — no id property.
            tc.load("items/author,items/type,items/text,items/date");
            await ctx.sync();
            trackedAvailable = true;
            for (const [index, ch] of (tc.items ?? []).entries()) {
              revisions.push({
                index,
                author: ch.author ?? "",
                type: String(ch.type ?? "").toLowerCase(),
                text: clip(cleanWordText(ch.text), 160),
                date: safeIsoDate(ch.date),
              });
            }
          }
        } catch { /* host without tracked changes API */ }

        return {
          comments_available: commentsAvailable,
          tracked_changes_available: trackedAvailable,
          open_comments: comments.filter((c) => !c.resolved).length,
          resolved_comments: comments.filter((c) => c.resolved).length,
          tracked_changes: revisions.length,
          comments_truncated: comments.length > 50,
          revisions_truncated: revisions.length > 50,
          comments: comments.slice(0, 50),
          revisions: revisions.slice(0, 50),
        };
      });
    },
  };

  /**
   * How many paragraphs the body has. Read before an insertion, this is the index the
   * insertion lands at when it goes in at the end; only the collection stub is loaded, not
   * each paragraph's text (docs/08 §4.7).
   */
  async function paragraphCount(ctx) {
    const paragraphs = ctx.document.body.paragraphs;
    paragraphs.load("items");
    await ctx.sync();
    return paragraphs.items.length;
  }

  /**
   * Where `body.insertParagraph(..., "End")` will land: Word inserts *before* a trailing
   * empty paragraph mark, so when the last paragraph is empty (`""`) the new paragraph takes
   * `length - 1` rather than `length` (seen live on Mac Word).
   */
  async function endInsertIndex(ctx) {
    const paragraphs = ctx.document.body.paragraphs;
    paragraphs.load("items/text");
    await ctx.sync();
    const items = paragraphs.items;
    if (items.length > 0 && items[items.length - 1].text === "") return items.length - 1;
    return items.length;
  }

  /**
   * Resolve a paragraph's exact zero-based index in the body without colliding on blank or
   * duplicate paragraph text. Uses WordApi 1.1 range expansion from body start when available;
   * returns -1 if the paragraph is outside the document body (e.g. header/footer/footnote).
   */
  async function resolveParagraphIndex(ctx, para, paraText, allItems) {
    const bodyStart = ctx.document.body.getRange?.("Start");
    const paraStart = para.getRange?.("Start");
    if (bodyStart?.expandTo && paraStart) {
      try {
        const span = bodyStart.expandTo(paraStart).paragraphs;
        span.load("items");
        await ctx.sync();
        const count = span.items?.length ?? 0;
        return count > 0 ? count - 1 : -1;
      } catch {
        return -1;
      }
    }
    return paraText != null ? allItems.findIndex((p) => p.text === paraText) : -1;
  }

  /** Count how many tables appear before `anchor` paragraph, for reporting insert_table index. */
  async function tablesBeforeParagraph(ctx, anchor, fallbackCount) {
    const bodyStart = ctx.document.body.getRange?.("Start");
    const paraStart = anchor.getRange?.("Start");
    if (bodyStart?.expandTo && paraStart) {
      const span = bodyStart.expandTo(paraStart);
      if (span?.tables?.load) {
        span.tables.load("items");
        await ctx.sync();
        return span.tables.items?.length ?? fallbackCount;
      }
    }
    return fallbackCount;
  }

  /** The document's comments collection (WordApi 1.4), or refusal if unavailable. */
  function commentsOf(ctx, { optional = false } = {}) {
    const comments = ctx.document.body.getComments
      ? ctx.document.body.getComments()
      : ctx.document.getComments?.();
    if (!comments && !optional) throw new HostError(CODES.UNSUPPORTED, "comments need WordApi 1.4");
    return comments ?? null;
  }

  /** Access one table cell safely: walks rows/cells on non-uniform merged tables. */
  async function cellAt(ctx, table, row, col, isUniform) {
    if (!isUniform && table.rows && typeof table.rows.load === "function") {
      table.rows.load("items");
      await ctx.sync();
      const rowObj = table.rows.items?.[row];
      if (rowObj?.cells && typeof rowObj.cells.load === "function") {
        rowObj.cells.load("items");
        await ctx.sync();
        const found = rowObj.cells.items?.[col];
        if (found) return found;
      }
    }
    return table.getCell(row, col);
  }

  /**
   * The paragraph the selection starts and ends in (null when outside the body),
   * and whether any text was selected.
   */
  async function selectionParagraph(ctx) {
    const sel = ctx.document.getSelection();
    sel.load("text");
    const pCol = sel.paragraphs;
    if (!pCol) {
      await ctx.sync();
      return { index: null, endIndex: null, selected: String(sel.text ?? "").length > 0 };
    }
    const hasFirstNull = typeof pCol.getFirstOrNullObject === "function";
    const first = hasFirstNull ? pCol.getFirstOrNullObject() : pCol.getFirst();
    first.load(hasFirstNull ? ["isNullObject", "text"] : "text");
    const hasLastNull = typeof pCol.getLastOrNullObject === "function";
    const last = hasLastNull ? pCol.getLastOrNullObject() : typeof pCol.getLast === "function" ? pCol.getLast() : null;
    if (last) last.load(hasLastNull ? ["isNullObject", "text"] : "text");
    const all = ctx.document.body.paragraphs;
    all.load("items/text");
    await ctx.sync();
    const validFirst = first && !first.isNullObject;
    const startIdx = validFirst ? await resolveParagraphIndex(ctx, first, first.text, all.items) : -1;
    const validLast = last && !last.isNullObject;
    const rawEnd = validLast ? await resolveParagraphIndex(ctx, last, last.text, all.items) : startIdx;
    return {
      index: startIdx >= 0 ? startIdx : null,
      endIndex: rawEnd >= 0 ? rawEnd : null,
      selected: String(sel.text ?? "").length > 0,
    };
  }

  /** One section by index, or all of them when index is omitted/null: [{section, index}]. */
  async function sectionsOf(ctx, index) {
    if (index !== undefined && index !== null && (!Number.isInteger(index) || index < 0)) {
      throw new HostError(CODES.INVALID, `section index must be a non-negative integer; got ${JSON.stringify(index)}`);
    }
    const sections = ctx.document.sections;
    sections.load("items");
    await ctx.sync();
    const all = sections.items.map((section, i) => ({ section, index: i }));
    if (index === undefined || index === null) return all;
    if (!all[index]) throw new HostError(CODES.BOUNDS, `there is no section ${index + 1}; the document has ${all.length}`);
    return [all[index]];
  }

  /** Header and footer text of each section. */
  async function edgesOf(ctx) {
    const sections = await sectionsOf(ctx);
    const edges = sections.map(({ section }) => ({ header: section.getHeader("Primary"), footer: section.getFooter("Primary") }));
    for (const e of edges) {
      e.header.load("text");
      e.footer.load("text");
    }
    await ctx.sync();
    return edges.map((e, i) => ({ section: i, header: e.header.text ?? "", footer: e.footer.text ?? "" }));
  }

  /**
   * Read a table's rows, max column count, per-row cell counts, and text values.
   * Loads rowCount/isUniform before values so non-uniform (merged) tables skip `table.values`
   * and walk `table.rows` -> `row.cells` -> `cell.value` with per-row isolation.
   */
  async function readTableData(ctx, table) {
    let values = null;
    let rowCount;
    let isUniform = true;
    try {
      table.load(["rowCount", "isUniform"]);
      await ctx.sync();
      rowCount = table.rowCount;
      if (table.isUniform === false) {
        isUniform = false;
      } else {
        table.load("values");
        await ctx.sync();
        if (Array.isArray(table.values)) {
          values = table.values.map((r) => (Array.isArray(r) ? r.map((cell) => cleanWordText(cell)) : []));
        }
      }
    } catch {
      isUniform = false;
    }
    if (values === null) {
      const tRows = table.rows;
      if (tRows && typeof tRows.load === "function") {
        tRows.load("items");
        await ctx.sync();
        values = [];
        for (const row of tRows.items ?? []) {
          try {
            const cells = row.cells;
            cells.load("items/value");
            await ctx.sync();
            values.push((cells.items ?? []).map((cell) => cleanWordText(cell.value)));
          } catch {
            isUniform = false;
            values.push([]);
          }
        }
      } else {
        values = [];
      }
    }
    const rowLengths = values.map((r) => r.length);
    const cols = rowLengths.reduce((m, n) => Math.max(m, n), 0);
    const rows = rowCount ?? values.length;
    if (isUniform && rowLengths.some((n) => n !== cols)) isUniform = false;
    return { rows, cols, values, rowLengths, isUniform };
  }

  /** A table by index, with its size and text; or a refusal that says how many there are. */
  async function tableAt(ctx, index) {
    if (!Number.isInteger(index) || index < 0) {
      throw new HostError(CODES.INVALID, `table index must be a non-negative integer; got ${JSON.stringify(index)}`);
    }
    const tables = ctx.document.body.tables;
    tables.load("items");
    await ctx.sync();
    const table = tables.items[index];
    if (!table) throw new HostError(CODES.BOUNDS, `there is no table ${index + 1}; the document has ${tables.items.length}`);
    const data = await readTableData(ctx, table);
    return { table, ...data };
  }

  /** A style by name (any case), or a refusal that lists this document's names. */
  async function styleNamed(ctx, wanted) {
    const name = String(wanted ?? "").trim();
    const styles = ctx.document.getStyles();
    styles.load("items/nameLocal,items/type");
    await ctx.sync();
    const items = styles.items ?? [];
    const style =
      items.find((s) => s.nameLocal === name) ?? items.find((s) => String(s.nameLocal).toLowerCase() === name.toLowerCase());
    if (!style) {
      throw new HostError(
        CODES.INVALID,
        `there is no style “${clip(name || wanted, 30)}” in this document; list_styles has the names: ${items.map((s) => s.nameLocal).join(", ")}`,
      );
    }
    return style;
  }

  /** The document's revisions, or a refusal that says which version of Word has them. */
  function trackedChanges(ctx) {
    if (typeof ctx.document.body.getTrackedChanges !== "function") {
      throw new HostError(CODES.UNSUPPORTED, "reading tracked changes needs WordApi 1.6; this version of Word does not have it");
    }
    return ctx.document.body.getTrackedChanges();
  }

  /** Accept or reject one revision (by its index in the list) or all of them. */
  async function resolveTracked(args, action) {
    const hasIndex = args.index !== undefined && args.index !== null;
    if (hasIndex && (!Number.isInteger(args.index) || args.index < 0)) {
      throw new HostError(CODES.INVALID, `tracked change index must be a non-negative integer; got ${JSON.stringify(args.index)}`);
    }
    return run(async (ctx) => {
      const changes = trackedChanges(ctx);
      changes.load("items/type");
      await ctx.sync();
      const count = changes.items.length;
      if (!count) return { [`${action}ed`]: 0, remaining: 0 };
      if (hasIndex) {
        const one = changes.items[args.index];
        if (!one) throw new HostError(CODES.BOUNDS, `there is no tracked change ${args.index + 1}; the document has ${count}`);
        one[action]();
        await ctx.sync();
        return { [`${action}ed`]: 1, remaining: count - 1 };
      }
      changes[`${action}All`]();
      await ctx.sync();
      return { [`${action}ed`]: count, remaining: 0 };
    });
  }

  // "Track my edits" (docs/08 §4.1). Tracking is the document's own setting, not a flag
  // on an edit, so an edit is made tracked by switching tracking on around it — and the
  // setting is always put back: an add-in that leaves track changes on for the rest of
  // a document's life has changed the author's policy without asking.
  let trackEdits = false;
  // apply_redline_diff manages its own tracking so execute never double-wraps withTracking.
  const tracksThis = (verb) => trackEdits && TRACKED_EDITS.has(verb) && verb !== "word.apply_redline_diff";

  async function canTrackChanges() {
    try {
      return await rawRun(async (ctx) => {
        const doc = ctx.document;
        if (typeof doc?.load !== "function") return false;
        doc.load("changeTrackingMode");
        await ctx.sync();
        return doc.changeTrackingMode !== undefined;
      });
    } catch {
      return false;
    }
  }

  async function enableTracking() {
    try {
      return await rawRun(async (ctx) => {
        const doc = ctx.document;
        if (typeof doc?.load !== "function") return null;
        doc.load("changeTrackingMode");
        await ctx.sync();
        const mode = doc.changeTrackingMode;
        if (mode == null) return null;
        if (mode !== "TrackAll") {
          doc.changeTrackingMode = "TrackAll";
          await ctx.sync();
        }
        return mode;
      });
    } catch {
      return null;
    }
  }

  async function restoreTracking(before) {
    if (before == null || before === "TrackAll") return;
    await rawRun(async (ctx) => {
      ctx.document.changeTrackingMode = before;
      await ctx.sync();
    }).catch(() => {}); // the edit's own error is the one worth reporting
  }

  async function withTracking(fn) {
    const before = await enableTracking();
    try {
      return await fn();
    } finally {
      await restoreTracking(before);
    }
  }

  async function execute({ verb, args = {} }) {
    const fn = impl[verb];
    if (!fn) throw new HostError(CODES.UNSUPPORTED, `${verb} is not implemented for Word in this build`);
    const isWrite = VERBS[verb]?.risk !== "read";
    // Fields and OOXML can make Word fetch a picture, a document or a template from
    // anywhere: refused before anything is written (core/external.js).
    if (isWrite) refuseExternalWrite({ host: "word", verb, args });
    const runCall = async () => {
      const tracked = tracksThis(verb);
      const trackState = tracked ? { started: false, active: false, before: null } : null;
      const callRun = trackState
        ? async (work) => {
            if (!trackState.started) {
              trackState.started = true;
              const before = await enableTracking();
              if (before != null) {
                trackState.before = before;
                trackState.active = true;
              }
            }
            return rawRun(work);
          }
        : rawRun;
      let result;
      try {
        result = await fn(args, callRun);
      } catch (error) {
        throw asHostError(error);
      } finally {
        if (trackState?.active) await restoreTracking(trackState.before);
      }
      // The adapter owns its version counter: every mutating execute moves it, once.
      // Doing this at the call sites meant the auto-apply path forgot, and a document
      // that had just been written to looked unchanged to the drift detector.
      if (VERBS[verb] && isWrite) version += 1;
      return trackState?.active && result && typeof result === "object" ? { ...result, tracked: true } : result;
    };
    return isWrite || trackEdits ? withExecLock(runCall) : runCall();
  }

  async function captureInverse(change) {
    const { verb, args = {} } = change;
    // A tracked edit is undone in Word — reject the revision — which is better than any
    // inverse we could apply: Word knows exactly what it changed. So there is none here.
    if (tracksThis(verb)) return null;
    if (verb === "word.replace_paragraph") {
      if (!Number.isInteger(args.index) || args.index < 0) return null;
      if (args.text !== undefined && args.text !== null && /[\r\n]/.test(unescapeNewlines(args.text))) return null;
      const out = await run(async (ctx) => {
        const paragraphs = ctx.document.body.paragraphs;
        paragraphs.load("items/text");
        await ctx.sync();
        const p = paragraphs.items[args.index];
        return p ? p.text : null;
      });
      return out == null ? null : { verb: "word.replace_paragraph", args: { index: args.index, text: out, keep_style: true } };
    }
    if (verb === "word.replace_selection") {
      if (args.text !== undefined && args.text !== null && /[\r\n]/.test(unescapeNewlines(args.text))) return null;
      // Snapshot the whole single paragraph rather than re-running replace_selection: after
      // Word replaces a selection it collapses the range to a cursor, so replace_selection
      // Undo would concatenate onto the replacement text ("FinalDraft").
      const snap = await run(async (ctx) => {
        const at = await selectionParagraph(ctx);
        if (!at.selected || at.index === null || at.index !== at.endIndex) return null;
        const paragraphs = ctx.document.body.paragraphs;
        paragraphs.load("items/text");
        await ctx.sync();
        const p = paragraphs.items[at.index];
        return p ? { index: at.index, text: p.text } : null;
      }).catch(() => null);
      return snap ? { verb: "word.replace_paragraph", args: { index: snap.index, text: snap.text, keep_style: true } } : null;
    }
    if (verb === "word.search_replace") {
      // Replacing A→B is undone safely: when B does not already exist in the document we can
      // reverse-replace B→matchedA (preserving original casing); when B already exists, is empty
      // (deletion), or exceeds Word's search limits, we capture the matched paragraph snapshot.
      const all = asBoolean(args.all, "all") ?? false;
      const query = String(args.query ?? "");
      if (!query || /[\r\n]/.test(query) || args.replace === undefined || args.replace === null || all) return null;
      const replacement = unescapeNewlines(args.replace);
      if (/[\r\n]/.test(replacement)) return null;
      const findParagraphSnapshot = async (ctx) => {
        const paragraphs = ctx.document.body.paragraphs;
        if (!paragraphs || typeof paragraphs.load !== "function") return null;
        paragraphs.load("items/text");
        await ctx.sync();
        const lower = query.toLowerCase();
        const idx = paragraphs.items.findIndex((p) => String(p.text ?? "").toLowerCase().includes(lower));
        if (idx < 0) return null;
        const text = paragraphs.items[idx].text;
        return /[\u0001\u0002]/.test(String(text))
          ? null
          : { verb: "word.replace_paragraph", args: { index: idx, text, keep_style: true } };
      };
      if (!replacement || query.length > 255 || query.includes("^")) {
        return run(findParagraphSnapshot).catch(() => null);
      }
      return run(async (ctx) => {
        try {
          const results = ctx.document.body.search(query, { matchCase: false, matchWholeWord: false });
          results.load("items/text");
          const canSearchRep = replacement.length <= 255 && !replacement.includes("^");
          const existing = canSearchRep
            ? ctx.document.body.search(replacement, { matchCase: false, matchWholeWord: false })
            : null;
          if (existing) existing.load("items/text");
          await ctx.sync();
          if (!results.items.length) return null;
          if (existing && !existing.items.length) {
            const matchedText = results.items[0].text || query;
            return { verb: "word.search_replace", args: { query: replacement, replace: matchedText, all: false } };
          }
        } catch (err) {
          if (!/SearchStringInvalidOrTooLong|InvalidArgument/i.test(String(err?.code ?? err?.message ?? err))) throw err;
        }
        return findParagraphSnapshot(ctx);
      }).catch(() => null);
    }
    if (verb === "word.set_style_format") {
      const was = await run(async (ctx) => {
        const style = await styleNamed(ctx, args.style);
        if (style.type === "List" || style.type === "Table") return null;
        const font = style.font;
        font.load("color,size,bold,italic,name");
        await ctx.sync();
        return { color: font.color ?? null, size: font.size ?? null, bold: font.bold ?? null, italic: font.italic ?? null, font: font.name ?? null };
      }).catch(() => null);
      if (!was) return null;
      const back = { style: args.style };
      if (args.color !== undefined) {
        if (was.color === null || isAutoColour(was.color)) back.color = "Auto";
        else {
          const hex = normReadColour(was.color);
          if (hex) back.color = hex;
        }
      }
      if (args.size !== undefined && was.size) back.size = was.size;
      if (args.bold !== undefined && was.bold !== null) back.bold = was.bold;
      if (args.italic !== undefined && was.italic !== null) back.italic = was.italic;
      if (args.font !== undefined && was.font) back.font = was.font;
      return Object.keys(back).length > 1 ? { verb: "word.set_style_format", args: back } : null;
    }
    if (verb === "word.apply_style") {
      const targetKind = args.target ?? "selection";
      if (targetKind !== "paragraph" && targetKind !== "selection") return null;
      if (targetKind === "paragraph" && (!Number.isInteger(args.index) || args.index < 0)) return null;
      const snap = await run(async (ctx) => {
        if (targetKind === "paragraph") {
          const paragraphs = ctx.document.body.paragraphs;
          paragraphs.load("items/style");
          await ctx.sync();
          const prev = paragraphs.items[args.index]?.style || null;
          return prev ? { style: prev, index: args.index } : null;
        }
        const at = await selectionParagraph(ctx);
        if (at.index === null || at.index !== at.endIndex) return null;
        const sel = ctx.document.getSelection();
        sel.load("style");
        await ctx.sync();
        // Word returns "" when a selection spans mixed styles; refuse to guess "Normal".
        return sel.style ? { style: sel.style, index: at.index } : null;
      });
      if (!snap) return null;
      return {
        verb: "word.apply_style",
        args: { style: snap.style, target: "paragraph", index: snap.index },
      };
    }
    if (verb === "word.set_track_changes") {
      const out = await run(async (ctx) => {
        const doc = ctx.document;
        doc.load("changeTrackingMode");
        await ctx.sync();
        return doc.changeTrackingMode;
      });
      return { verb: "word.set_track_changes", args: { mode: { TrackAll: "trackAll", TrackMineOnly: "trackMineOnly" }[out] ?? "off" } };
    }
    if (verb === "word.update_headers_footers") {
      // As OOXML, so a page-number field in the old header comes back as a field.
      // Strip settings.xml / attachedTemplate so templated .docx Undo is never blocked by refuseExternalWrite.
      const before = await run(async (ctx) => {
        const sections = await sectionsOf(ctx, args.section);
        const read = sections.map(({ section, index }) => ({
          index,
          header: (args.header !== undefined && args.header !== null) || args.per_section ? section.getHeader("Primary").getOoxml() : null,
          footer: (args.footer !== undefined && args.footer !== null) || args.per_section ? section.getFooter("Primary").getOoxml() : null,
        }));
        await ctx.sync();
        return read.map((r) => ({
          section: r.index,
          ...(r.header ? { header_ooxml: stripSettingsFromOoxml(r.header.value) } : {}),
          ...(r.footer ? { footer_ooxml: stripSettingsFromOoxml(r.footer.value) } : {}),
        }));
      });
      return { verb: "word.update_headers_footers", args: { per_section: before } };
    }
    if (verb === "word.set_table_cell") {
      // The text and whatever formatting the change touched, as they were: shading is the
      // cell's, colour and weight are the font's, and each is put back separately.
      const wantsFont = args.text_color !== undefined || args.bold !== undefined;
      const was = await run(async (ctx) => {
        const { table, rows, cols, rowLengths, isUniform } = await tableAt(ctx, args.table);
        const rowCols = rowLengths[args.row] ?? cols;
        if (!Number.isInteger(args.row) || !Number.isInteger(args.col) || args.row < 0 || args.col < 0 || args.row >= rows || args.col >= rowCols) {
          return null;
        }
        const cell = await cellAt(ctx, table, args.row, args.col, isUniform);
        cell.load("value,shadingColor");
        if (wantsFont) cell.body.font.load("color,bold");
        await ctx.sync();
        return {
          text: cell.value,
          shading: cell.shadingColor,
          colour: wantsFont ? (cell.body?.font?.color ?? null) : null,
          bold: wantsFont && typeof cell.body?.font?.bold === "boolean" ? cell.body.font.bold : undefined,
        };
      });
      if (!was || was.text === undefined) return null;
      const back = { table: args.table, row: args.row, col: args.col, text: was.text };
      if (args.fill !== undefined) {
        back.fill = normReadColour(was.shading) ?? "";
      }
      if (args.text_color !== undefined) {
        if (isAutoColour(was.colour)) back.text_color = "Auto";
        else {
          const hex = normReadColour(was.colour);
          if (hex) back.text_color = hex;
        }
      }
      if (args.bold !== undefined && was.bold !== undefined) back.bold = was.bold;
      return { verb: "word.set_table_cell", args: back };
    }
    if (verb === "word.add_table_row") {
      const hasIndex = args.index !== undefined && args.index !== null;
      if (hasIndex && (!Number.isInteger(args.index) || args.index < 0)) return null;
      const rows = await run(async (ctx) => (await tableAt(ctx, args.table)).rows);
      if (hasIndex && args.index > rows) return null;
      return { verb: "word.delete_table_row", args: { table: args.table, index: hasIndex ? args.index : rows } };
    }
    if (verb === "word.delete_table_row") {
      if (!Number.isInteger(args.index) || args.index < 0) return null;
      const data = await run(async (ctx) => tableAt(ctx, args.table));
      if (!data.isUniform) return null;
      const values = data.values?.[args.index];
      return values ? { verb: "word.add_table_row", args: { table: args.table, index: args.index, values } } : null;
    }
    if (verb === "word.apply_redline_diff") {
      // Tracked redlines are undone natively by rejecting the Word revisions, not by
      // stacking another replace_paragraph on top of active tracked changes.
      if (asBoolean(args.track, "track") !== false && (await canTrackChanges())) return null;
      if (!Number.isInteger(args.index) || args.index < 0) return null;
      const before = await run(async (ctx) => {
        const paragraphs = ctx.document.body.paragraphs;
        paragraphs.load("items/text");
        await ctx.sync();
        return paragraphs.items[args.index]?.text ?? null;
      }).catch(() => null);
      if (before === null || /[\u0001\u0002]/.test(before)) return null;
      return { verb: "word.replace_paragraph", args: { index: args.index, text: before } };
    }
    if (verb === "word.fill_content_controls") {
      if (!args.values || typeof args.values !== "object" || Array.isArray(args.values)) return null;
      const keys = Object.keys(args.values);
      if (!keys.length) return null;
      const snap = await run(async (ctx) => {
        const ccs = ctx.document.contentControls;
        ccs.load("items/id,items/tag,items/title,items/text");
        await ctx.sync();
        const prevByKey = {};
        const prevById = {};
        let duplicate = false;
        for (const k of keys) {
          const hits = ccs.items.filter((c) => c.tag === k || c.title === k);
          if (!hits.length) continue;
          if (hits.length > 1) duplicate = true;
          prevByKey[k] = hits[0].text ?? "";
          for (const h of hits) {
            if (h.id !== undefined && h.id !== null) {
              const idKey = String(h.id);
              if (idKey in prevById) duplicate = true;
              else prevById[idKey] = h.text ?? "";
            }
          }
        }
        return { prevByKey, prevById, duplicate };
      }).catch(() => null);
      if (!snap || !Object.keys(snap.prevByKey).length) return null;
      if (snap.duplicate && Object.keys(snap.prevById).length) {
        return { verb: "word.fill_content_controls", args: { by_id: snap.prevById } };
      }
      return { verb: "word.fill_content_controls", args: { values: snap.prevByKey } };
    }
    if (verb === "word.set_properties") {
      const before = await impl["word.read_properties"]().catch(() => null);
      if (!before) return null;
      const back = {};
      for (const k of ["title", "author", "subject", "keywords", "category", "comments"]) {
        if (args[k] !== undefined && args[k] !== null) back[k] = before[k];
      }
      return Object.keys(back).length ? { verb: "word.set_properties", args: back } : null;
    }
    if (verb === "word.append_paragraphs") {
      if (!Array.isArray(args.paragraphs) || !args.paragraphs.length) return null;
      const count = args.paragraphs.reduce((n, t) => n + unescapeNewlines(t).split(/\r\n|\r|\n/).length, 0);
      const before = await run((ctx) => endInsertIndex(ctx));
      return { verb: "word.delete_range", args: { target: "paragraph", index: before, count } };
    }
    if (verb === "word.insert_text") {
      const where = args.location ?? "end";
      if (args.text === undefined || args.text === null) return null;
      if (where !== "start" && where !== "end" && where !== "before_paragraph" && where !== "after_paragraph") return null;
      if ((where === "before_paragraph" || where === "after_paragraph") && (!Number.isInteger(args.index) || args.index < 0)) return null;
      const count = unescapeNewlines(args.text).split(/\r\n|\r|\n/).length;
      const index =
        where === "start" ? 0
        : where === "before_paragraph" ? args.index
        : where === "after_paragraph" ? args.index + 1
        : await run((ctx) => endInsertIndex(ctx));
      return { verb: "word.delete_range", args: { target: "paragraph", index, ...(count > 1 ? { count } : {}) } };
    }
    if (verb === "word.insert_heading") {
      const loc = args.location ?? "end";
      if (!["end", "start", "after_selection", "before_paragraph", "after_paragraph"].includes(loc)) return null;
      if ((loc === "before_paragraph" || loc === "after_paragraph") && (!Number.isInteger(args.index) || args.index < 0)) return null;
      if (loc === "after_selection") {
        const endIdx = await run(async (ctx) => (await selectionParagraph(ctx)).endIndex);
        if (endIdx === null) return null;
        return { verb: "word.delete_range", args: { target: "paragraph", index: endIdx + 1 } };
      }
      const index =
        loc === "start" ? 0
        : loc === "before_paragraph" ? args.index
        : loc === "after_paragraph" ? args.index + 1
        : await run((ctx) => endInsertIndex(ctx));
      return { verb: "word.delete_range", args: { target: "paragraph", index } };
    }
    if (verb === "word.insert_list") {
      if (!Array.isArray(args.items)) return null;
      const count = args.items.flatMap((t) => unescapeNewlines(t).split(/\r\n|\r|\n/)).filter((t) => t.trim()).length;
      const where = args.location ?? "end";
      if (!count || (where !== "start" && where !== "end" && where !== "after_selection")) return null;
      if (where === "after_selection") {
        const endIdx = await run(async (ctx) => (await selectionParagraph(ctx)).endIndex);
        if (endIdx === null) return null;
        return { verb: "word.delete_range", args: { target: "paragraph", index: endIdx + 1, count } };
      }
      const index =
        where === "start" ? 0
        : await run((ctx) => endInsertIndex(ctx));
      return { verb: "word.delete_range", args: { target: "paragraph", index, count } };
    }
    if (verb === "word.resolve_comment") {
      if (!hasCommentId(args.comment_id)) return null;
      const resolved = asBoolean(args.resolved, "resolved") ?? true;
      return { verb: "word.resolve_comment", args: { comment_id: String(args.comment_id), resolved: !resolved } };
    }
    if (verb === "word.set_page_setup") {
      const before = await run(async (ctx) => {
        const sections = await sectionsOf(ctx, args.section);
        for (const { section } of sections) {
          if (!section.pageSetup) throw new HostError(CODES.UNSUPPORTED, "page setup requires WordApiDesktop 1.3");
          section.pageSetup.load("orientation,paperSize,pageWidth,pageHeight,topMargin,bottomMargin,leftMargin,rightMargin");
        }
        await ctx.sync();
        return sections.map(({ section, index }) => {
          const s = section.pageSetup;
          const m = {};
          for (const [side, prop] of Object.entries(MARGIN)) {
            if (typeof s[prop] === "number" && Number.isFinite(s[prop])) m[side] = s[prop];
          }
          return {
            section: index,
            orientation: s.orientation,
            paper_size: s.paperSize,
            ...(s.paperSize === "Custom" && s.pageWidth > 0 && s.pageHeight > 0 ? { page_width: s.pageWidth, page_height: s.pageHeight } : {}),
            margins: m,
          };
        });
      });
      return { verb: "word.set_page_setup", args: { per_section: before } };
    }
    if (verb === "word.insert_comment") return { verb: "word.delete_comment", args: { text: args.text ?? "" } };
    return null;
  }

  /** Refine a creation or toggle inverse once Word assigns an ID, landed index, or actual prior state. */
  function completeInverse(change) {
    if (change.verb === "word.insert_comment" && change.result?.comment_id) {
      return { verb: "word.delete_comment", args: { comment_id: change.result.comment_id } };
    }
    if (change.verb === "word.resolve_comment" && typeof change.result?.before === "boolean") {
      return {
        verb: "word.resolve_comment",
        args: { comment_id: String(change.result.comment_id ?? change.args?.comment_id), resolved: change.result.before },
      };
    }
    if (change.inverse?.verb === "word.delete_range") {
      if (Number.isInteger(change.result?.paragraph)) {
        return { ...change.inverse, args: { ...change.inverse.args, index: change.result.paragraph } };
      }
      return null;
    }
    return undefined;
  }

  /** What is selected, for the chip in the composer. */
  async function selection() {
    try {
      const sel = await impl["word.read_selection"]();
      const words = sel.text.trim() ? sel.text.trim().split(/\s+/).length : 0;
      return {
        label: sel.paragraph !== null ? `¶${sel.paragraph}` : "selection",
        paragraph: sel.paragraph,
        text: clip(sel.text, 80),
        words,
        detail: words ? `${words} word${words === 1 ? "" : "s"} selected` : "cursor",
      };
    } catch {
      return null;
    }
  }

  /** The headings a person can name with @. */
  async function mentionables() {
    const snap = await impl["word.snapshot"]();
    return { headings: snap.outline.map((h) => ({ index: h.index, text: clip(h.text, 60) })) };
  }

  async function facts() {
    const stats = await impl["word.read_document_stats"]();
    return { paragraphs: stats.paragraphs, words: stats.words };
  }

  async function capabilities() {
    const stats = await impl["word.read_document_stats"]();
    return {
      kind: "word",
      requirements: { WordApi: "1.1" },
      unavailable: UNAVAILABLE,
      documentId: docIdFrom(documentUrl),
      url: documentUrl,
      readOnly: false,
      size: { unit: "paragraphs", value: stats.paragraphs },
      limits: { maxRead: LIMITS.chars, maxWrite: LIMITS.chars },
    };
  }

  async function snapshot({ budgetTokens = 1000 } = {}) {
    const snap = await impl["word.snapshot"]();
    const sel = snap.selection
      ? { text: snap.selection.text, style: snap.selection.style, paragraphIndex: snap.selection.paragraph }
      : null;
    const data = {
      title: titleFromUrl(documentUrl),
      outline: snap.outline,
      selection: sel,
      size: { unit: "paragraphs", value: snap.paragraphs },
      ...(snap.track_changes ? { track_changes: snap.track_changes } : {}),
    };
    return fitToBudget(data, { budgetTokens, render: (d) => snapshotText("word", d) });
  }

  async function navigate(anchor) {
    const parsed = typeof anchor === "object" && anchor !== null ? anchor : parseAnchor(anchor);
    if (!parsed || parsed.kind !== "word" || typeof parsed.index !== "number") return;
    const index = parsed.index;
    await run(async (ctx) => {
      const paragraphs = ctx.document.body.paragraphs;
      paragraphs.load("items/text");
      await ctx.sync();
      const items = paragraphs.items;
      let targetIdx = index >= 0 && index < items.length ? index : -1;
      let target = targetIdx >= 0 ? items[targetIdx] : null;
      if (parsed.hash && (!target || hashText(target.text) !== parsed.hash)) {
        // Re-anchor outward by distance d = 1..20 so the closest matching paragraph wins.
        const wanted = parsed.hash;
        for (let d = 1; d <= 20; d += 1) {
          const prev = index - d;
          if (prev >= 0 && prev < items.length && hashText(items[prev].text) === wanted) {
            targetIdx = prev;
            target = items[prev];
            break;
          }
          const next = index + d;
          if (next >= 0 && next < items.length && hashText(items[next].text) === wanted) {
            targetIdx = next;
            target = items[next];
            break;
          }
        }
      }
      if (target) {
        if (parsed.endIndex != null && parsed.endIndex > index) {
          const span = parsed.endIndex - index;
          const endPara = items[Math.min(items.length - 1, targetIdx + span)];
          const startRange = target.getRange?.("Whole");
          const endRange = endPara?.getRange?.("Whole");
          if (startRange && endRange && typeof startRange.expandTo === "function") {
            startRange.expandTo(endRange).select();
          } else {
            target.select();
          }
        } else {
          target.select();
        }
      }
      await ctx.sync();
    });
  }

  return {
    kind: "word",
    documentUrl,
    capabilities,
    facts,
    snapshot,
    selection,
    mentionables,
    execute,
    captureInverse,
    completeInverse,
    /** Make text edits as tracked changes (and restore the document's own setting after each). */
    setTrackEdits(on) {
      trackEdits = Boolean(on);
      return trackEdits;
    },
    tracksEdits: () => trackEdits,
    navigate,
    preview: (change) => change.preview,
    version: () => version,
    bumpVersion: () => (version += 1),
    withLock,
    __impl: impl,
  };
}

export function replaceLiteralCI(text, query, replacement, all) {
  if (!query) return { text, count: 0 };
  const escaped = query.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  const re = new RegExp(escaped, all ? "gi" : "i");
  let count = 0;
  const out = text.replace(re, () => {
    count += 1;
    return replacement;
  });
  return { text: out, count };
}

function docIdFrom(url) {
  const base = String(url ?? "untitled-word");
  let h = 0x811c9dc5;
  for (let i = 0; i < base.length; i++) {
    h ^= base.charCodeAt(i);
    h = Math.imul(h, 0x01000193) >>> 0;
  }
  return `doc_${h.toString(36)}`;
}
