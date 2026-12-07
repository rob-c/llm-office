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
  // A bare <w:r> or <w:hyperlink> cannot sit directly inside <w:body>; wrap it in a paragraph.
  const root = OOXML_ROOT.exec(clean)?.[1] ?? "";
  const bodyContent = root === "w:r" || root === "w:hyperlink" ? `<w:p>${clean}</w:p>` : clean;
  // A whole <w:document> is already the part's content; anything else becomes its body.
  const document = /^\s*<w:document[\s>]/.test(clean)
    ? clean
    : `<w:document ${NAMESPACES}><w:body>${bodyContent}</w:body></w:document>`;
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

// One XML tag (or comment / CDATA / processing instruction to skip): a name, its attributes and self-closing slash.
const XML_TOKEN = /<!--[\s\S]*?-->|<!\[CDATA\[[\s\S]*?\]\]>|<\?[\s\S]*?\?>|<(\/?)([^\s/>]+)([^>]*?)(\/?)>/g;

/**
 * The first tag that is left open, or opened and never closed in the right order, as a sentence.
 * Comments, CDATA and processing instructions (<?xml ...?>, <?mso-application ...?>) are skipped.
 */
function unbalancedTag(text) {
  const stack = [];
  for (const m of text.matchAll(XML_TOKEN)) {
    if (!m[2]) continue; // comment, CDATA, or processing instruction
    const closing = m[1] === "/";
    const name = elementName(m[2]);
    if (m[4] === "/") continue; // self-closing
    if (!closing) {
      stack.push(name);
      continue;
    }
    if (stack.length === 0) return `</${m[2]}> closes nothing`;
    const opened = stack.pop();
    if (opened !== name) return `</${m[2]}> closes <${opened}>, which is still open`;
  }
  return stack.length ? `<${stack[stack.length - 1]}> is never closed` : "";
}

/** A tag's name without its namespace prefix: `w:pStyle` and `pStyle` are the same element here. */
const elementName = (name) => (name.includes(":") ? name.slice(name.indexOf(":") + 1) : name);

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
    const local = elementName(m[2]);
    const selfClosing = m[4] === "/";
    const afterTag = m.index + m[0].length;

    if (local === "p") {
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

    if (!closing && local === "pPr" && frame.depth === 0 && !frame.pPr && !frame.contentSeen) {
      // The paragraph's own properties, as its first child: where a style belongs.
      frame.pPr = { from: m.index, to: afterTag, selfClosing, hasStyle: false, hasNum: false };
      if (!selfClosing) frame.depth += 1;
      continue;
    }
    // Inside the paragraph: depth 0 is its own children, depth 1 the children of its <w:pPr>.
    if (!closing && local === "pStyle" && frame.depth === 1 && frame.pPr) frame.pPr.hasStyle = true;
    if (!closing && local === "numPr") {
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
export function asOoxmlPackage(xml) {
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
  // Wrap a bare <w:r> or <w:hyperlink> in <w:p> before styling so it gets Normal style and valid WordprocessingML.
  const stripped = text.replace(LEADING_PI, "");
  const bodyFrag = root === "w:r" || root === "w:hyperlink" ? `<w:p>${stripped}</w:p>` : stripped;
  const styled = explicitParagraphStyles(bodyFrag);
  return { xml: ooxmlPackage(styled.xml), wrapped: true, paragraphs: styled.paragraphs, styled: styled.styled };
}

// A colour argument, as Word records it (#RRGGBB, uppercased): accepted the way a model
// writes one — "0277BD", "#0277bd", "#27B" — and refused only when it is not a colour,
// with the shape to use. The normaliser is core/colour.js, shared by all three hosts.
const hexColour = (value, name) => normaliseColour(value, name);

/**
 * Where an insertion landed, in the document's own numbering: a paragraph index the model can
 * quote, and words for the one case that matters most — the start of the document.
 */
const landedAt = (index) => ({ paragraph: index, where: index === 0 ? "at the start of the document" : `at paragraph ${index + 1}` });

export function createWordAdapter({ Word = globalThis.Word, documentUrl = null } = {}) {
  if (!Word) throw new Error("Office.js is not loaded (Word global is missing)");

  let version = 1;
  let queue = Promise.resolve();

  const run = async (fn) => {
    try {
      return await Word.run(async (ctx) => fn(ctx));
    } catch (err) {
      throw asHostError(err);
    }
  };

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
    const differs = {
      style: paragraph.style !== want.style,
      alignment: settable(want.alignment) && now.alignment !== want.alignment,
      numbering: want.list !== undefined && now.list !== undefined && (want.list?.id !== now.list?.id || want.list?.level !== now.list?.level),
    };
    if (differs.style) paragraph.style = want.style;
    if (differs.alignment) paragraph.alignment = want.alignment;
    if (differs.numbering) {
      if (!want.list) paragraph.detachFromList();
      else if (now.list?.id === want.list.id) paragraph.listItemOrNullObject.level = want.list.level;
      else paragraph.attachToList(want.list.id, want.list.level);
    }
    if (!Object.values(differs).some(Boolean)) return [];
    // Word may refuse (a list that no longer exists cannot be rejoined). The text is
    // already replaced, so that is something to report, not a reason to throw.
    await ctx.sync().catch(() => {});
    const after = await shapeOf(ctx, paragraph);
    paragraph.load("style");
    await ctx.sync();
    return [
      paragraph.style !== want.style ? "style" : null,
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
  /** Models sometimes emit literal two-character "\\n" escapes inside text; turn them into real newlines unless inside a Windows path. */
  const unescapeNewlines = (text) => String(text ?? "").replace(/(^|[^:\\])\\n/g, "$1\n");
  const activeTracking = (doc) => (doc?.changeTrackingMode && doc.changeTrackingMode !== "Off" ? doc.changeTrackingMode : null);

  const impl = {
    async "word.snapshot"() {
      return run(async (ctx) => {
        const body = ctx.document.body;
        const paragraphs = body.paragraphs;
        ctx.document.load?.("changeTrackingMode");
        paragraphs.load("items/text,items/style");
        await ctx.sync();
        const all = paragraphs.items.map(paragraphInfo);
        const tracking = activeTracking(ctx.document);
        return {
          paragraphs: all.length,
          outline: all.filter((p) => /^Heading/i.test(p.style)).slice(0, 60),
          ...(tracking ? { track_changes: tracking } : {}),
        };
      });
    },

    async "word.read_paragraphs"(args = {}) {
      const start = Math.max(args.start ?? 0, 0);
      const count = Math.min(args.count ?? 20, LIMITS.paragraphs);
      return run(async (ctx) => {
        const paragraphs = ctx.document.body.paragraphs;
        ctx.document.load?.("changeTrackingMode");
        paragraphs.load("items/text,items/style");
        await ctx.sync();
        const items = paragraphs.items.slice(start, start + count).map((p, i) => paragraphInfo(p, start + i));
        const total = paragraphs.items.length;
        const tracking = activeTracking(ctx.document);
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
        const sel = ctx.document.getSelection();
        sel.load(["text", "style"]);
        const first = sel.paragraphs.getFirstOrNullObject ? sel.paragraphs.getFirstOrNullObject() : sel.paragraphs.getFirst();
        first.load(sel.paragraphs.getFirstOrNullObject ? ["isNullObject", "text"] : "text");
        const all = ctx.document.body.paragraphs;
        all.load("items/text");
        await ctx.sync();
        const text = clip(sel.text ?? "", LIMITS.selectionChars);
        const validPara = first && !first.isNullObject;
        const firstText = validPara ? first.text : null;
        const index = validPara ? await resolveParagraphIndex(ctx, first, firstText, all.items) : -1;
        return {
          text,
          style: sel.style ?? "Normal",
          paragraph: index >= 0 ? index : null,
          anchor: index >= 0 ? wordAnchor(index, firstText ?? text) : null,
          truncated: (sel.text ?? "").length > LIMITS.selectionChars,
        };
      });
    },

    async "word.find_text"(args = {}) {
      const query = String(args.query ?? "");
      const max = Math.min(args.max ?? 20, 50);
      return run(async (ctx) => {
        const paragraphs = ctx.document.body.paragraphs;
        paragraphs.load("items/text,items/style");
        await ctx.sync();
        const hits = [];
        paragraphs.items.forEach((p, i) => {
          const text = p.text ?? "";
          if (hits.length < max && text.toLowerCase().includes(query.toLowerCase())) {
            hits.push({ index: i, text: clip(text, 200), style: p.style, anchor: wordAnchor(i, text) });
          }
        });
        return { query, hits, paragraphs: paragraphs.items.length };
      });
    },

    async "word.list_comments"(args = {}) {
      return run(async (ctx) => {
        const comments = ctx.document.body.getComments
          ? ctx.document.body.getComments()
          : ctx.document.getComments?.();
        if (!comments) throw new HostError(CODES.UNSUPPORTED, "comments need WordApi 1.4");
        comments.load("items/id,items/content,items/authorName,items/resolved");
        const all = ctx.document.body.paragraphs;
        all.load("items/text");
        await ctx.sync();
        const places = comments.items.map((c) => {
          try {
            const pCol = c.getRange().paragraphs;
            const para = pCol.getFirstOrNullObject ? pCol.getFirstOrNullObject() : pCol.getFirst();
            para.load(pCol.getFirstOrNullObject ? ["isNullObject", "text"] : "text");
            return para;
          } catch {
            return null;
          }
        });
        const replyCols = comments.items.map((c) => {
          try {
            if (!c.replies || typeof c.replies.load !== "function") return null;
            c.replies.load("items/id,items/content,items/authorName");
            return c.replies;
          } catch {
            return null;
          }
        });
        await ctx.sync().catch(() => {});
        const out = [];
        for (let i = 0; i < comments.items.length; i += 1) {
          const c = comments.items[i];
          if (!args.include_resolved && c.resolved) continue;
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
          const replies = (replyCols[i]?.items ?? []).map((r) => ({
            id: r.id != null ? String(r.id) : null,
            author: r.authorName ?? "",
            text: r.content ?? "",
          }));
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

    async "word.insert_ooxml"(args = {}) {
      if (!args.ooxml) throw new HostError(CODES.INVALID, "ooxml is required");
      // A bare fragment is the normal case here, and is wrapped before Word sees it.
      const { xml, wrapped, styled } = asOoxmlPackage(args.ooxml);
      const replacing = args.location === "replace";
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
            anchor.styleBuiltIn = "Normal";
          } catch {
            anchor.style = "Normal";
          }
          await ctx.sync();
          anchorIdx = await resolveParagraphIndex(ctx, anchor, null, []);
          try {
            anchor.insertOoxml(xml, "Replace");
            await ctx.sync();
          } catch (err) {
            anchor.delete();
            await ctx.sync().catch(() => {});
            throw err;
          }
        }
        const after = await paragraphCount(ctx);
        const placed = landedAt(replacing ? at.index : anchorIdx >= 0 ? anchorIdx : Math.min(before, Math.max(0, after - 1)));
        const notes = [];
        if (wrapped) notes.push("The fragment was wrapped in a flat OPC package: Word's insertOoxml takes a package, not a bare fragment.");
        if (styled) {
          const many = styled !== 1;
          notes.push(`Its ${many ? `${styled} paragraphs were` : "paragraph was"} given ${many ? "styles" : "a style"} of ${many ? "their" : "its"} own — Normal, or List Paragraph for a list item — so ${many ? "none of them takes" : "it does not take"} the style of the paragraph above.`);
        }
        if (replacing && !at.selected) notes.push(`Nothing was selected, so the XML went in at the cursor: ${placed.where}.`);
        return {
          inserted: String(args.ooxml).length,
          location: args.location ?? "end",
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
        const tables = body.tables;
        tables.load("items");
        await ctx.sync();
        const all = paragraphs.items.map(paragraphInfo);
        return {
          paragraphs: all.length,
          words: all.reduce((n, p) => n + (p.text.trim() ? p.text.trim().split(/\s+/).length : 0), 0),
          headings: all.filter((p) => /^Heading/i.test(p.style)).length,
          tables: tables.items.length,
        };
      });
    },

    async "word.insert_page_break"() {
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
      return run(async (ctx) => {
        const tables = ctx.document.body.tables;
        tables.load("items");
        await ctx.sync();
        const out = [];
        for (const [i, table] of tables.items.entries()) {
          if (args.index !== undefined && args.index !== i) continue;
          const { rows, cols, values, isUniform } = await readTableData(ctx, table);
          out.push({ index: i, rows, cols, values, ...(isUniform ? {} : { is_uniform: false }) });
        }
        return { tables: out };
      });
    },

    async "word.insert_toc"(args = {}) {
      return run(async (ctx) => {
        // A table of contents is a field: there is no insertToc in Office.js. \o "1-3"
        // takes headings 1 to 3, \h makes the entries links, \n drops the page numbers.
        const pageNumbers = args.include_page_numbers !== false;
        const start = ctx.document.body.getRange("Start");
        if (typeof start.insertField !== "function") {
          throw new HostError(CODES.UNSUPPORTED, "a table of contents needs WordApi 1.5 (Range.insertField)");
        }
        // In a paragraph of its own: inserted inline at the start of the body, the field's
        // end lands in the document's first paragraph, which is then part of the TOC — Word
        // will not delete it on its own (GeneralException, seen live 2026-12-01).
        const holder = ctx.document.body.insertParagraph("", "Start");
        holder.styleBuiltIn = "Normal"; // not the heading it was put above, or it lists itself
        holder.getRange("Start").insertField("Start", "TOC", `\\o "1-3" \\h${pageNumbers ? "" : " \\n"}`, false);
        await ctx.sync();
        return { toc: true, page_numbers: pageNumbers };
      });
    },

    async "word.read_fields"(args = {}) {
      return run(async (ctx) => {
        const fields = ctx.document.body.fields;
        if (!fields) throw new HostError(CODES.UNSUPPORTED, "fields need WordApi 1.5");
        // A field's result is a range, not a string: ask for its text.
        fields.load("items/code,items/result/text");
        await ctx.sync();
        return {
          fields: fields.items.slice(0, 100).map((f, index) => ({
            index,
            code: cleanWordText(f.code).trim(),
            result: cleanWordText(typeof f.result === "string" ? f.result : f.result?.text).slice(0, 200),
          })),
        };
      });
    },

    async "word.insert_hyperlink"(args = {}) {
      return run(async (ctx) => {
        const body = ctx.document.body;
        const paragraph = body.insertParagraph("", "End");
        // A link is a property of a range, not a method: there is no insertHyperlink.
        const range = paragraph.insertText(args.text ?? "", "End");
        range.hyperlink = args.url ?? "";
        await ctx.sync();
        return { text: args.text, url: args.url };
      });
    },

    async "word.get_ooxml"(args = {}) {
      return run(async (ctx) => {
        const target = args.target === "selection" ? ctx.document.getSelection() : ctx.document.body;
        if (typeof target.getOoxml !== "function") throw new HostError(CODES.UNSUPPORTED, "getOoxml is not available in this Word build");
        const result = target.getOoxml();
        try {
          await ctx.sync();
        } catch (err) {
          if (args.target === "selection") throw new HostError(CODES.INVALID, "nothing is selected, so there is no XML to read; select some text or use target \"body\"");
          throw err;
        }
        const ooxml = result.value ?? result;
        return { target: args.target ?? "body", length: String(ooxml).length, ooxml: String(ooxml).slice(0, 20000) };
      });
    },

    async "word.insert_text"(args = {}) {
      const where = args.location ?? "end";
      const text = unescapeNewlines(args.text);
      return run(async (ctx) => {
        if (where === "before_paragraph" || where === "after_paragraph") {
          const paragraphs = ctx.document.body.paragraphs;
          paragraphs.load("items");
          await ctx.sync();
          const idx = args.index ?? 0;
          const anchor = paragraphs.items[idx];
          if (!anchor) throw new HostError(CODES.BOUNDS, `there is no paragraph ${idx}`);
          const para = anchor.insertParagraph(text, where === "before_paragraph" ? "Before" : "After");
          if (args.style) para.style = args.style;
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
        const range = whole ? ctx.document.body.insertParagraph(text, location) : ctx.document.getSelection().insertText(text, location);
        if (args.style) range.style = args.style;
        await ctx.sync();
        const resolved = where === "end" ? await resolveParagraphIndex(ctx, range, null, []) : -1;
        const index = whole
          ? (where === "start" ? 0 : resolved >= 0 ? resolved : before)
          : Math.max(0, (at?.index ?? 0) + (where === "after_selection" ? 1 : 0));
        return { inserted: clip(text, 80), location: where, as: whole ? "paragraph" : "text", ...landedAt(index) };
      });
    },

    async "word.append_paragraphs"(args = {}) {
      const items = (args.paragraphs ?? []).map(unescapeNewlines);
      return run(async (ctx) => {
        const body = ctx.document.body;
        const before = await endInsertIndex(ctx);
        let first = null;
        for (const text of items) {
          const made = body.insertParagraph(text, "End");
          if (args.style) made.style = args.style;
          if (!first) first = made;
        }
        await ctx.sync();
        const resolved = first ? await resolveParagraphIndex(ctx, first, null, []) : -1;
        const landed = resolved >= 0 ? resolved : before;
        return { appended: items.length, style: args.style ?? null, ...(items.length ? landedAt(landed) : {}) };
      });
    },

    async "word.replace_paragraph"(args = {}) {
      const keepStyle = args.keep_style !== false;
      const text = unescapeNewlines(args.text);
      return run(async (ctx) => {
        const paragraphs = ctx.document.body.paragraphs;
        ctx.document.load?.("changeTrackingMode");
        paragraphs.load("items/text,items/style");
        await ctx.sync();
        const target = paragraphs.items[args.index];
        if (!target) throw new HostError(CODES.BOUNDS, `there is no paragraph ${args.index}`);
        const tracking = activeTracking(ctx.document);
        const before = { text: target.text, style: target.style };
        // What makes a paragraph look the way it does besides its style (docs/08 §4.2):
        // where it sits on the line, and its place in a list. Replacing the text can
        // reset any of the three.
        const shape = keepStyle ? await shapeOf(ctx, target) : null;
        const range = target.insertText(text, "Replace");
        if (keepStyle) range.style = before.style;
        await ctx.sync();
        let lost = [];
        if (keepStyle) {
          // Put back what moved, then look again: a silent reset is the classic Word bug.
          lost = await restoreShape(ctx, target, { style: before.style, ...shape });
          if (lost.length) lost = await restoreShape(ctx, target, { style: before.style, ...shape });
        }
        const notes = [];
        if (lost.length) notes.push(`Word changed this paragraph's ${lost.join(" and ")} when its text was replaced, and would not take ${lost.length === 1 ? "it" : "them"} back. Check paragraph ${args.index + 1}.`);
        if (tracking) notes.push("Track Changes is active: Word retains the deleted text as a tracked revision alongside the new text until accepted or rejected.");
        return {
          index: args.index,
          before,
          anchor: wordAnchor(args.index, text),
          ...(notes.length ? { note: notes.join(" ") } : {}),
        };
      });
    },

    async "word.replace_selection"(args = {}) {
      return run(async (ctx) => {
        const sel = ctx.document.getSelection();
        sel.load("text");
        await ctx.sync();
        const before = sel.text;
        const range = sel.insertText(args.text ?? "", "Replace");
        await ctx.sync();
        return { before: clip(before, 200), after: clip(args.text, 200), anchor: wordAnchor(0, args.text ?? "") };
      });
    },

    async "word.search_replace"(args = {}) {
      const query = String(args.query ?? "");
      if (!query) throw new HostError(CODES.INVALID, "search_replace needs a non-empty query");
      const all = asBoolean(args.all, "all") ?? false;
      const replacement = unescapeNewlines(args.replace);
      return run(async (ctx) => {
        const body = ctx.document.body;
        const canNativeSearch = query.length <= 255 && !/[\r\n]/.test(query);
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
        // Paragraph-level fallback for >255-char, multiline, or Word special-char queries.
        const paragraphs = body.paragraphs;
        paragraphs.load("items/text,items/style");
        await ctx.sync();
        let replaced = 0;
        for (const p of paragraphs.items) {
          const text = String(p.text ?? "");
          const res = replaceLiteralCI(text, query, replacement, all);
          if (!res.count) continue;
          const style = p.style;
          const range = p.insertText(res.text, "Replace");
          if (style) range.style = style;
          replaced += res.count;
          if (!all) break;
        }
        if (replaced) await ctx.sync();
        return replaced ? { replaced, query, replacement } : { replaced: 0, query };
      });
    },

    async "word.apply_style"(args = {}) {
      return run(async (ctx) => {
        let target;
        if (args.target === "paragraph") {
          const paragraphs = ctx.document.body.paragraphs;
          paragraphs.load("items/style");
          await ctx.sync();
          target = paragraphs.items[args.index ?? 0];
          if (!target) throw new HostError(CODES.BOUNDS, `there is no paragraph ${args.index}`);
        } else {
          target = ctx.document.getSelection();
        }
        target.style = args.style;
        await ctx.sync();
        return { style: args.style, target: args.target ?? "selection" };
      });
    },

    /**
     * A style's own font, changed once for every paragraph using it (WordApi 1.5): recolouring
     * each heading does not recolour the style, which is why palettes were lost (2026-12-01).
     */
    async "word.set_style_format"(args = {}) {
      const name = String(args.style ?? "").trim();
      if (!name) throw new HostError(CODES.INVALID, "style is required: a name from list_styles, e.g. \"Heading 1\"");
      const colour = hexColour(args.color, "color");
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

    async "word.insert_table"(args = {}) {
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
          const idx = args.index ?? 0;
          const anchor = paragraphs.items[idx];
          if (!anchor) throw new HostError(CODES.BOUNDS, `there is no paragraph ${idx}`);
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
        if (typeof table?.getRange === "function") {
          const tblRange = table.getRange("Whole");
          try {
            tblRange.styleBuiltIn = "Normal";
          } catch {
            tblRange.style = "Normal";
          }
        }
        if (args.style) table.style = args.style;
        await ctx.sync();
        return { index: tableIndex, rows, cols, style: args.style ?? null, ...landedAt(landed) };
      });
    },

    async "word.insert_comment"(args = {}) {
      return run(async (ctx) => {
        if (Number.isInteger(args.index)) {
          const paragraphs = ctx.document.body.paragraphs;
          paragraphs.load("items/text");
          await ctx.sync();
          const target = paragraphs.items[args.index];
          if (!target) throw new HostError(CODES.BOUNDS, `there is no paragraph ${args.index}`);
          const comment = target.getRange().insertComment(args.text ?? "");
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
        sel.load("text");
        const comment = sel.insertComment(args.text ?? "");
        comment.load("id");
        await ctx.sync();
        return { comment_id: String(comment.id), text: clip(args.text, 80), on_text: clip(cleanWordText(sel.text), 80) };
      });
    },

    /** Remove a comment: by its id, or (to undo one just added) by its text. */
    async "word.delete_comment"(args = {}) {
      return run(async (ctx) => {
        const comments = ctx.document.body.getComments();
        comments.load("items/id,items/content");
        await ctx.sync();
        const matches = comments.items.filter((c) => (args.comment_id ? String(c.id) === String(args.comment_id) : c.content === args.text));
        const target = matches.at(-1);
        if (!target) throw new HostError(CODES.INVALID, "there is no such comment");
        target.delete();
        await ctx.sync();
        return { deleted: true, comment_id: String(target.id) };
      });
    },

    async "word.reply_comment"(args = {}) {
      const resolve = asBoolean(args.resolve, "resolve") ?? false;
      return run(async (ctx) => {
        const comments = ctx.document.body.getComments();
        comments.load("items/id");
        await ctx.sync();
        const target = comments.items.find((c) => String(c.id) === String(args.comment_id));
        if (!target) throw new HostError(CODES.INVALID, `there is no comment ${args.comment_id}`);
        target.reply(args.text ?? "");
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
      if (args.header === undefined && args.footer === undefined && !perSection) {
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
          if (args.header !== undefined) section.getHeader("Primary").insertText(String(args.header), "Replace");
          if (args.footer !== undefined) section.getFooter("Primary").insertText(String(args.footer), "Replace");
        }
        await ctx.sync();
        return { sections: sections.map((s) => s.index), header: args.header ?? null, footer: args.footer ?? null };
      });
    },

    async "word.set_table_cell"(args = {}) {
      // Checked before Office sees anything: a colour Word would refuse is the model's typo,
      // and the message says the shape to use (fill is cell shading, not a font colour).
      const clearFill = args.fill === "";
      const fill = clearFill ? "" : hexColour(args.fill, "fill");
      const textColor = hexColour(args.text_color, "text_color");
      const formatting = fill !== undefined || textColor !== undefined || args.bold !== undefined;
      return run(async (ctx) => {
        const { table, rows, cols, rowLengths } = await tableAt(ctx, args.table);
        const rowCols = rowLengths[args.row] ?? cols;
        if (!(args.row >= 0 && args.row < rows) || !(args.col >= 0 && args.col < rowCols)) {
          throw new HostError(CODES.BOUNDS, `table ${args.table + 1} row ${args.row + 1} has ${rowCols} column(s) across ${rows} row(s); there is no row ${args.row + 1}, column ${args.col + 1}`);
        }
        const cell = table.getCell(args.row, args.col);
        cell.load("value,shadingColor");
        if (formatting) cell.body.font.load("color,bold");
        await ctx.sync();
        const before = cell.value;
        // Shading is the cell's own property; the text's colour and weight are the font's.
        // Two cell colours, not a whole table rebuilt to recolour them (seen live, 2026-12-01).
        const bold = asBoolean(args.bold, "bold");
        cell.value = String(args.text ?? "");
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
          text: String(args.text ?? ""),
          ...(fill !== undefined ? { fill } : {}),
          ...(textColor !== undefined ? { text_color: textColor } : {}),
          ...(bold !== undefined ? { bold } : {}),
          changed: ["text", ...(fill !== undefined ? ["fill"] : []), ...(textColor !== undefined ? ["text colour"] : []), ...(bold !== undefined ? ["bold"] : [])],
        };
      });
    },

    async "word.add_table_row"(args = {}) {
      return run(async (ctx) => {
        const { table, rows, cols } = await tableAt(ctx, args.table);
        const given = (args.values ?? []).map((v) => String(v ?? ""));
        if (given.length > cols) throw new HostError(CODES.INVALID, `table ${args.table + 1} has ${cols} columns; ${given.length} values were given`);
        const values = [[...given, ...Array(cols - given.length).fill("")]];
        const at = Number.isInteger(args.index) && args.index < rows ? Math.max(0, args.index) : rows;
        if (at >= rows) table.addRows("End", 1, values);
        else {
          table.rows.load("items");
          await ctx.sync();
          table.rows.items[at].insertRows("Before", 1, values);
        }
        await ctx.sync();
        return { table: args.table, index: at, rows: rows + 1, values: values[0] };
      });
    },

    async "word.delete_table_row"(args = {}) {
      return run(async (ctx) => {
        const { table, rows, values } = await tableAt(ctx, args.table);
        if (!(args.index >= 0 && args.index < rows)) throw new HostError(CODES.BOUNDS, `table ${args.table + 1} has ${rows} rows; there is no row ${args.index + 1}`);
        if (rows === 1) throw new HostError(CODES.INVALID, "that is the table's only row; deleting it would delete the table");
        table.deleteRows(args.index, 1);
        await ctx.sync();
        return { table: args.table, index: args.index, rows: rows - 1, deleted: values[args.index] };
      });
    },

    async "word.insert_list"(args = {}) {
      const items = (args.items ?? []).map((t) => String(t ?? "")).filter((t) => t.trim());
      if (!items.length) throw new HostError(CODES.INVALID, "insert_list needs at least one item");
      const numbered = args.style === "number";
      const where = args.location ?? "end";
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
        const resolved = where === "end" ? await resolveParagraphIndex(ctx, first, null, []) : -1;
        const landed = where === "start" ? 0 : where === "end" ? (resolved >= 0 ? resolved : before) : Math.max(0, (at?.index ?? 0) + 1);
        return { items: items.length, style: numbered ? "number" : "bullet", location: where, ...landedAt(landed) };
      });
    },

    async "word.insert_field"(args = {}) {
      const type = FIELD_TYPES[args.field];
      if (!type) throw new HostError(CODES.INVALID, `“${args.field}” is not a field this add-in inserts; use one of ${Object.keys(FIELD_TYPES).join(", ")}`);
      const where = args.location ?? "selection";
      return run(async (ctx) => {
        if (where === "selection") ctx.document.getSelection().insertField("End", type, "", true);
        else if (where === "start" || where === "end") ctx.document.body.getRange(where === "start" ? "Start" : "End").insertField(where === "start" ? "Start" : "End", type, "", true);
        else {
          const [{ section }] = await sectionsOf(ctx, args.section ?? 0);
          const edge = where === "header" ? section.getHeader("Primary") : section.getFooter("Primary");
          edge.getRange("End").insertField("End", type, "", true);
        }
        await ctx.sync();
        return { field: args.field, location: where };
      });
    },

    async "word.insert_image"(args = {}) {
      const base64 = String(args.base64 ?? "").replace(/^data:[^;]+;base64,/, "");
      if (!base64) throw new HostError(CODES.INVALID, "insert_image needs a picture: `attachment` (one the user attached) or `base64`");
      const where = args.location ?? "end";
      return run(async (ctx) => {
        const picture =
          where === "after_selection"
            ? ctx.document.getSelection().insertInlinePictureFromBase64(base64, "After")
            : ctx.document.body.insertInlinePictureFromBase64(base64, where === "start" ? "Start" : "End");
        if (args.width || args.height) {
          // When both dimensions are given, unlock aspect ratio so height does not overwrite width.
          if (args.width && args.height) picture.lockAspectRatio = false;
          if (args.width) picture.width = Number(args.width);
          if (args.height) picture.height = Number(args.height);
        }
        if (args.alt_text) picture.altTextDescription = String(args.alt_text);
        await ctx.sync();
        return { inserted: "picture", location: where, width: args.width ?? null, height: args.height ?? null };
      });
    },

    async "word.resolve_comment"(args = {}) {
      return run(async (ctx) => {
        const comments = ctx.document.body.getComments();
        comments.load("items/id,items/resolved");
        await ctx.sync();
        const target = comments.items.find((c) => String(c.id) === String(args.comment_id));
        if (!target) throw new HostError(CODES.INVALID, `there is no comment ${args.comment_id}`);
        const before = Boolean(target.resolved);
        const resolved = asBoolean(args.resolved, "resolved") ?? true;
        target.resolved = resolved;
        await ctx.sync();
        return { comment_id: String(args.comment_id), resolved, before };
      });
    },

    async "word.set_page_setup"(args = {}) {
      const orientation = args.orientation ? { portrait: "Portrait", landscape: "Landscape" }[args.orientation] : null;
      const paper = args.paper_size ? PAPER[args.paper_size] : null;
      if (args.orientation && !orientation) throw new HostError(CODES.INVALID, "orientation is portrait or landscape");
      if (args.paper_size && !paper) throw new HostError(CODES.INVALID, `paper_size is one of ${Object.keys(PAPER).join(", ")}`);
      const margins = args.margins ?? {};
      for (const [side, value] of Object.entries(margins)) {
        if (!MARGIN[side] || !(Number(value) >= 0 && Number(value) <= 720)) throw new HostError(CODES.INVALID, `margin ${side}: ${value} — margins are top, bottom, left, right, in points from 0 to 720`);
      }
      // An undo sends each section's settings back as they were.
      const perSection = Array.isArray(args.per_section) ? args.per_section : null;
      if (!orientation && !paper && !Object.keys(margins).length && !perSection) throw new HostError(CODES.INVALID, "set_page_setup needs an orientation, a paper size or margins");
      return run(async (ctx) => {
        const sections = await sectionsOf(ctx, args.section);
        for (const { section, index } of sections) {
          const setup = section.pageSetup;
          const want = perSection?.find((s) => s.section === index);
          if (perSection && !want) continue;
          const o = want ? want.orientation : orientation;
          const p = want ? want.paper_size : paper;
          // Orientation first: turning the page swaps its width and height.
          if (o) setup.orientation = o;
          if (p && p !== "Custom") setup.paperSize = p;
          for (const [side, value] of Object.entries(want ? want.margins : margins)) setup[MARGIN[side]] = Number(value);
        }
        await ctx.sync();
        return { sections: sections.map((s) => s.index), orientation: args.orientation ?? null, paper_size: args.paper_size ?? null, margins: Object.keys(margins).length ? margins : null };
      });
    },

    async "word.delete_range"(args = {}) {
      return run(async (ctx) => {
        if (args.target === "paragraph") {
          if (!Number.isInteger(args.index) || args.index < 0) {
            throw new HostError(CODES.INVALID, `paragraph index must be a non-negative integer; got ${JSON.stringify(args.index)}`);
          }
          const count = args.count === undefined ? 1 : args.count;
          if (!Number.isInteger(count) || count < 1) {
            throw new HostError(CODES.INVALID, `count must be a positive integer; got ${JSON.stringify(args.count)}`);
          }
          const paragraphs = ctx.document.body.paragraphs;
          paragraphs.load("items/text");
          await ctx.sync();
          const targets = paragraphs.items.slice(args.index, args.index + count);
          if (!targets.length) throw new HostError(CODES.BOUNDS, `there is no paragraph ${args.index + 1}; the document has ${paragraphs.items.length}`);
          const text = targets[0].text;
          try {
            // Delete from the end backwards so indexes remain valid inside Word.
            for (let i = targets.length - 1; i >= 0; i -= 1) targets[i].delete();
            await ctx.sync();
          } catch (err) {
            // Word refuses, with a bare GeneralException, to delete a paragraph that belongs
            // to something bigger — a table of contents above all (seen live, 2026-12-01).
            if (!/GeneralException/i.test(String(err?.code ?? err?.message ?? err))) throw err;
            throw new HostError(CODES.INVALID, `Word would not delete paragraph ${Number(args.index) + 1} (“${clip(text, 60)}”). It is most likely part of a table of contents, a field's result or a locked content control, which Word only removes as a whole; read the paragraphs around it to see what it belongs to.`);
          }
          return { deleted: "paragraph", index: args.index, ...(targets.length > 1 ? { count: targets.length } : {}), text: clip(text, 120) };
        }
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
      const max = Math.min(Number(args.max ?? 100), 300);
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
            text: clip(c.text ?? "", 240),
            author: c.author ?? null,
            date: c.date ? new Date(c.date).toISOString() : null,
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
      const raw = args.mode === undefined ? "off" : String(args.mode).trim().toLowerCase();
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

    async "word.format_paragraph"(args = {}) {
      const ALIGNS = { left: "Left", center: "Centered", centered: "Centered", right: "Right", justify: "Justified", justified: "Justified" };
      const color = args.color ? normaliseColour(args.color, "color") : null;
      let align = null;
      if (args.align !== undefined && args.align !== null && String(args.align).trim() !== "") {
        align = ALIGNS[String(args.align).trim().toLowerCase()];
        if (!align) throw new HostError(CODES.INVALID, `unknown alignment “${args.align}”; use Left, Centered, Right, or Justified`);
      }
      const hasHighlight = args.highlight !== undefined && args.highlight !== null && String(args.highlight).trim() !== "";
      const highlightValue = hasHighlight ? (/^none$/i.test(String(args.highlight).trim()) ? null : String(args.highlight).trim()) : undefined;
      return run(async (ctx) => {
        let target;
        if (args.target === "selection") {
          target = ctx.document.getSelection();
        } else {
          const paragraphs = ctx.document.body.paragraphs;
          paragraphs.load("items");
          await ctx.sync();
          target = paragraphs.items[args.index ?? 0];
          if (!target) throw new HostError(CODES.BOUNDS, `there is no paragraph ${args.index ?? 0}`);
        }
        const font = target.font;
        if (typeof args.bold === "boolean") font.bold = args.bold;
        if (typeof args.italic === "boolean") font.italic = args.italic;
        if (typeof args.underline === "boolean") font.underline = args.underline ? "Single" : "None";
        if (args.font) font.name = String(args.font);
        if (typeof args.size === "number" && Number.isFinite(args.size)) font.size = args.size;
        if (color) font.color = color;
        if (highlightValue !== undefined) font.highlightColor = highlightValue;
        const hasParaProps = align || typeof args.space_before === "number" || typeof args.space_after === "number" || typeof args.line_spacing === "number";
        if (hasParaProps) {
          let paras = [target];
          if (args.target === "selection") {
            const pCol = target.paragraphs;
            pCol.load("items");
            await ctx.sync();
            paras = pCol.items ?? [];
          }
          for (const p of paras) {
            if (align) p.alignment = align;
            if (typeof args.space_before === "number" && Number.isFinite(args.space_before)) p.spaceBefore = args.space_before;
            if (typeof args.space_after === "number" && Number.isFinite(args.space_after)) p.spaceAfter = args.space_after;
            if (typeof args.line_spacing === "number" && Number.isFinite(args.line_spacing)) p.lineSpacing = args.line_spacing;
          }
        }
        await ctx.sync();
        return { ok: true, target: args.target === "selection" ? "selection" : `¶${args.index ?? 0}` };
      });
    },

    async "word.insert_heading"(args = {}) {
      const rawLevel = args.level ?? 1;
      const level = Number(rawLevel);
      if (!Number.isInteger(level) || level < 1 || level > 6) {
        throw new HostError(CODES.INVALID, `heading level must be an integer 1..6, got ${JSON.stringify(rawLevel)}`);
      }
      const text = String(args.text ?? "");
      const styleName = `Heading ${level}`;
      return run(async (ctx) => {
        const loc = args.location ?? "end";
        let para;
        if (loc === "start") {
          para = ctx.document.body.insertParagraph(text, "Start");
        } else if (loc === "after_selection") {
          para = ctx.document.getSelection().insertParagraph(text, "After");
        } else if (loc === "before_paragraph" || loc === "after_paragraph") {
          const paragraphs = ctx.document.body.paragraphs;
          paragraphs.load("items");
          await ctx.sync();
          const anchor = paragraphs.items[args.index ?? 0];
          if (!anchor) throw new HostError(CODES.BOUNDS, `there is no paragraph ${args.index ?? 0}`);
          para = anchor.insertParagraph(text, loc === "before_paragraph" ? "Before" : "After");
        } else {
          para = ctx.document.body.insertParagraph(text, "End");
        }
        try {
          para.styleBuiltIn = `Heading${level}`;
        } catch {
          para.style = styleName;
        }
        await ctx.sync();
        return { ok: true, heading: styleName, text: clip(text, 80) };
      });
    },

    async "word.insert_section_break"(args = {}) {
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

    async "word.add_footnote"(args = {}) {
      const text = String(args.text ?? "");
      return run(async (ctx) => {
        let range;
        if (args.index !== undefined && args.index !== null) {
          if (!Number.isInteger(args.index) || args.index < 0) throw new HostError(CODES.INVALID, `paragraph index must be a non-negative integer, got ${JSON.stringify(args.index)}`);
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

    async "word.add_bookmark"(args = {}) {
      const name = String(args.name ?? "").replace(/[^A-Za-z0-9_]/g, "_");
      if (!name || !/^[A-Za-z]/.test(name)) throw new HostError(CODES.INVALID, "bookmark name must start with a letter and contain letters, numbers or underscores");
      if (name.length > 40) throw new HostError(CODES.INVALID, `bookmark name “${name}” is longer than Word's 40-character limit`);
      return run(async (ctx) => {
        let range;
        if (args.index !== undefined && args.index !== null) {
          if (!Number.isInteger(args.index) || args.index < 0) throw new HostError(CODES.INVALID, `paragraph index must be a non-negative integer, got ${JSON.stringify(args.index)}`);
          const paragraphs = ctx.document.body.paragraphs;
          paragraphs.load("items");
          await ctx.sync();
          const p = paragraphs.items[args.index];
          if (!p) throw new HostError(CODES.BOUNDS, `there is no paragraph ${args.index}`);
          range = p.getRange("Whole");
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
        const res = range.getBookmarks(true, true);
        await ctx.sync();
        return { bookmarks: res.value ?? [] };
      });
    },

    async "word.style_table"(args = {}) {
      const headerFill = args.header_fill ? normaliseColour(args.header_fill, "header_fill") : null;
      const headerTextColor = args.header_text_color ? normaliseColour(args.header_text_color, "header_text_color") : null;
      const bandFill = args.band_fill ? normaliseColour(args.band_fill, "band_fill") : null;
      const textColor = args.text_color ? normaliseColour(args.text_color, "text_color") : null;
      return run(async (ctx) => {
        const { table, rows, cols } = await tableAt(ctx, args.table ?? 0);
        if (args.style) table.style = String(args.style);
        const tableRows = table.rows;
        tableRows.load("items");
        await ctx.sync();
        const cellCollections = tableRows.items.map((row) => {
          const cells = row.cells;
          cells.load("items");
          return cells;
        });
        await ctx.sync();
        for (let r = 0; r < cellCollections.length; r += 1) {
          const isHeader = r === 0;
          const isBanded = !isHeader && r % 2 === 0;
          for (const cell of cellCollections[r].items) {
            if (isHeader) {
              if (headerFill) cell.shadingColor = headerFill;
              if (headerTextColor) cell.body.font.color = headerTextColor;
              if (args.header_bold === false) cell.body.font.bold = false;
              else if (headerFill || headerTextColor || args.header_bold === true) cell.body.font.bold = true;
            } else {
              if (bandFill && isBanded) cell.shadingColor = bandFill;
              if (textColor) cell.body.font.color = textColor;
            }
          }
        }
        await ctx.sync();
        return { ok: true, table: args.table ?? 0, rows, cols };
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
          const text = String(p.text ?? "").trim();
          const style = String(p.style ?? "");
          if (!text) {
            emptyParagraphs += 1;
            return;
          }
          words += text.split(/\s+/).filter(Boolean).length;
          const hm = /^Heading\s+(\d)$/i.exec(style);
          if (hm) {
            const level = Number(hm[1]);
            if (lastHeadingLevel > 0 && level > lastHeadingLevel + 1) {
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
          const commentCol = ctx.document.body.getComments ? ctx.document.body.getComments() : ctx.document.getComments?.();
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
      const nextText = String(args.new_text ?? "");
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
          if (before === nextText) {
            return { index: args.index, changed: false, edits: 0, anchor: wordAnchor(args.index, rawBefore) };
          }
          const ops = wordDiff(before, nextText);
          // Merge adjacent edits separated by <= 24 unchanged chars and split shared context
          // budgets in half so surgical search ranges are strictly disjoint (never duplicate text).
          const spans = [];
          for (let i = 0; i < ops.length; i += 1) {
            if (ops[i].op === "same") continue;
            let removed = "";
            let added = "";
            let j = i;
            while (j < ops.length && ops[j].op !== "same") {
              if (ops[j].op === "del") removed += ops[j].text;
              else added += ops[j].text;
              j += 1;
            }
            const prev = spans.at(-1);
            if (prev && i === prev.end + 1 && ops[prev.end].text.length <= 24) {
              const bridge = ops[prev.end].text;
              prev.removed += bridge + removed;
              prev.added += bridge + added;
              prev.end = j;
            } else {
              spans.push({ start: i, end: j, removed, added });
            }
            i = j - 1;
          }
          const hunks = spans.map((sp, idx) => {
            const leftSame = sp.start > 0 ? ops[sp.start - 1].text : "";
            const rightSame = sp.end < ops.length ? ops[sp.end].text : "";
            const leftBudget = idx > 0 ? Math.min(12, Math.floor(leftSame.length / 2)) : 16;
            const rightBudget = idx + 1 < spans.length ? Math.min(12, Math.floor(rightSame.length / 2)) : 16;
            const leftCtx = leftSame.slice(-leftBudget);
            const rightCtx = rightSame.slice(0, rightBudget);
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
          if (hunks.length > 0 && hunks.length <= 12 && hunks.every((hk) => hk.find.length > 0 && hk.find.length <= 240)) {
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
          } else {
            fallbackUsed = true;
          }
          if (fallbackUsed) {
            const shape = await shapeOf(ctx, p);
            const range = p.insertText(nextText, "Replace");
            if (beforeStyle) range.style = beforeStyle;
            await ctx.sync();
            if (beforeStyle) await restoreShape(ctx, p, { style: beforeStyle, ...shape });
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
      const canTrack = args.track !== false && (await run(async (ctx) => typeof ctx.document?.load === "function"));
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

    async "word.insert_content_control"(args = {}) {
      const tag = String(args.tag ?? "").trim();
      if (!tag) throw new HostError(CODES.INVALID, "tag is required for insert_content_control");
      const loc = args.location ?? null;
      return run(async (ctx) => {
        let range;
        let landed = null;
        let createdPara = false;
        let createdParaObj = null;
        if (loc === "start" || loc === "end") {
          const before = await endInsertIndex(ctx);
          const para = ctx.document.body.insertParagraph(args.text !== undefined ? String(args.text) : "", loc === "start" ? "Start" : "End");
          para.style = "Normal";
          range = para.getRange("Whole");
          landed = loc === "start" ? 0 : before;
          createdPara = true;
          createdParaObj = para;
        } else if (loc === "before_paragraph" || loc === "after_paragraph") {
          const paragraphs = ctx.document.body.paragraphs;
          paragraphs.load("items");
          await ctx.sync();
          const idx = args.index ?? 0;
          const anchor = paragraphs.items[idx];
          if (!anchor) throw new HostError(CODES.BOUNDS, `there is no paragraph ${idx}`);
          const para = anchor.insertParagraph(args.text !== undefined ? String(args.text) : "", loc === "before_paragraph" ? "Before" : "After");
          para.style = "Normal";
          range = para.getRange("Whole");
          landed = loc === "before_paragraph" ? idx : idx + 1;
          createdPara = true;
        } else if (args.index !== undefined && args.index !== null) {
          if (!Number.isInteger(args.index) || args.index < 0) throw new HostError(CODES.INVALID, "paragraph index must be a non-negative integer");
          const paragraphs = ctx.document.body.paragraphs;
          paragraphs.load("items");
          await ctx.sync();
          const p = paragraphs.items[args.index];
          if (!p) throw new HostError(CODES.BOUNDS, `there is no paragraph ${args.index}`);
          range = p.getRange("Whole");
          landed = args.index;
        } else {
          range = ctx.document.getSelection();
        }
        const cc = range.insertContentControl();
        cc.tag = tag;
        if (args.title) cc.title = String(args.title);
        if (args.text !== undefined && !createdPara) cc.insertText(String(args.text), "Replace");
        cc.load("id,tag,title");
        await ctx.sync();
        if (loc === "end" && createdParaObj) {
          const resolved = await resolveParagraphIndex(ctx, createdParaObj, null, []);
          if (resolved >= 0) landed = resolved;
        }
        return { ok: true, id: cc.id, tag: cc.tag, title: cc.title ?? "", ...(landed !== null ? landedAt(landed) : {}) };
      });
    },

    async "word.fill_content_controls"(args = {}) {
      const map = args.values && typeof args.values === "object" ? args.values : null;
      if (!map || !Object.keys(map).length) throw new HostError(CODES.INVALID, "values must be a non-empty object mapping tag/title -> text");
      return run(async (ctx) => {
        const ccs = ctx.document.contentControls;
        ccs.load("items/id,items/tag,items/title,items/text");
        await ctx.sync();
        const updated = [];
        const missing = [];
        for (const [key, val] of Object.entries(map)) {
          const matches = ccs.items.filter((c) => c.tag === key || c.title === key);
          if (!matches.length) {
            missing.push(key);
            continue;
          }
          for (const cc of matches) {
            cc.insertText(String(val ?? ""), "Replace");
            updated.push({ id: cc.id, tag: cc.tag || cc.title, value: clip(String(val ?? ""), 80) });
          }
        }
        await ctx.sync();
        return { updated_count: updated.length, updated, missing };
      });
    },

    async "word.read_section"(args = {}) {
      return run(async (ctx) => {
        const paragraphs = ctx.document.body.paragraphs;
        paragraphs.load("items/text,items/style");
        await ctx.sync();
        const items = paragraphs.items;
        const levelOf = (style) => {
          const m = /^Heading\s+(\d)$/i.exec(String(style ?? ""));
          return m ? Number(m[1]) : 0;
        };
        let start = -1;
        if (Number.isInteger(args.index)) {
          if (args.index < 0 || args.index >= items.length) throw new HostError(CODES.BOUNDS, `there is no paragraph ${args.index}`);
          start = args.index;
        } else if (args.heading) {
          const needle = String(args.heading).toLowerCase();
          start = items.findIndex((p) => levelOf(p.style) > 0 && String(p.text ?? "").toLowerCase().includes(needle));
          if (start < 0) start = items.findIndex((p) => String(p.text ?? "").toLowerCase().includes(needle));
        }
        if (start < 0) throw new HostError(CODES.INVALID, `section heading “${args.heading ?? ""}” not found`);
        const baseLevel = levelOf(items[start].style) || 9;
        let end = start;
        for (let i = start + 1; i < items.length; i += 1) {
          const lv = levelOf(items[i].style);
          if (lv > 0 && lv <= baseLevel) break;
          end = i;
        }
        const out = [];
        let chars = 0;
        let truncated = false;
        for (let i = start; i <= end; i += 1) {
          const text = String(items[i].text ?? "");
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
          end_index: end,
          truncated,
          paragraphs: out,
        };
      });
    },

    async "word.add_table_column"(args = {}) {
      const rawPos = args.position === undefined ? "end" : String(args.position).trim().toLowerCase();
      const pos = { start: "Start", end: "End" }[rawPos];
      if (!pos) throw new HostError(CODES.INVALID, `unknown column position “${args.position}”; use Start or End`);
      return run(async (ctx) => {
        const { table, rows } = await tableAt(ctx, args.table ?? 0);
        if (typeof table.addColumns !== "function") {
          throw new HostError(CODES.UNSUPPORTED, "adding table columns requires WordApi 1.3");
        }
        const vals = Array.isArray(args.values)
          ? Array.from({ length: rows }, (_, i) => [String(args.values[i] ?? "")])
          : undefined;
        if (vals) table.addColumns(pos, 1, vals);
        else table.addColumns(pos, 1);
        await ctx.sync();
        return { ok: true, table: args.table ?? 0, position: pos, rows };
      });
    },

    async "word.merge_table_cells"(args = {}) {
      const coords = [args.top_row, args.left_col, args.bottom_row, args.right_col].map(Number);
      if (coords.some((n) => !Number.isInteger(n) || n < 0)) {
        throw new HostError(CODES.INVALID, "top_row, left_col, bottom_row, right_col must be non-negative integers");
      }
      const [tr, lc, br, rc] = coords;
      if (br < tr || rc < lc) throw new HostError(CODES.INVALID, "bottom_row >= top_row and right_col >= left_col required");
      if (tr === br && lc === rc) throw new HostError(CODES.INVALID, "merge_table_cells needs at least two cells (cannot merge a single cell with itself)");
      return run(async (ctx) => {
        const { table, rows, cols, rowLengths } = await tableAt(ctx, args.table ?? 0);
        const maxRow = Math.min(rows, rowLengths.length);
        if (br >= maxRow || lc >= rowLengths[tr] || rc >= rowLengths[br]) {
          throw new HostError(CODES.BOUNDS, `merge coordinates out of range for ${rows}×${cols} table`);
        }
        if (typeof table.mergeCells !== "function") {
          throw new HostError(CODES.UNSUPPORTED, "merging Word table cells requires WordApi 1.3");
        }
        table.mergeCells(tr, lc, br, rc);
        await ctx.sync();
        return { ok: true, table: args.table ?? 0, merged: { top_row: tr, left_col: lc, bottom_row: br, right_col: rc } };
      });
    },

    async "word.add_endnote"(args = {}) {
      const text = String(args.text ?? "");
      return run(async (ctx) => {
        let range;
        if (args.index !== undefined && args.index !== null) {
          if (!Number.isInteger(args.index) || args.index < 0) throw new HostError(CODES.INVALID, "paragraph index must be a non-negative integer");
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
      return run(async (ctx) => {
        const props = ctx.document.properties;
        if (!props) throw new HostError(CODES.UNSUPPORTED, "document properties require WordApi 1.3");
        const updated = [];
        for (const key of ["title", "author", "subject", "keywords", "category", "comments"]) {
          if (args[key] !== undefined) {
            props[key] = String(args[key]);
            updated.push(key);
          }
        }
        await ctx.sync();
        return { ok: true, updated };
      });
    },

    async "word.review_matrix"() {
      return run(async (ctx) => {
        const comments = [];
        try {
          const cs = ctx.document.body.getComments
            ? ctx.document.body.getComments()
            : ctx.document.getComments?.();
          if (cs) {
            cs.load("items/id,items/authorName,items/content,items/resolved,items/creationDate");
            await ctx.sync();
            for (const c of cs.items ?? []) {
              comments.push({
                id: c.id,
                author: c.authorName ?? "",
                text: clip(c.content ?? "", 200),
                resolved: Boolean(c.resolved),
                date: c.creationDate ? String(c.creationDate) : null,
              });
            }
          }
        } catch { /* host without comments API */ }

        const revisions = [];
        try {
          const tc = ctx.document.body.getTrackedChanges();
          // Word.TrackedChange (WordApi 1.6) has author, type, text, date — no id property.
          tc.load("items/author,items/type,items/text,items/date");
          await ctx.sync();
          for (const [index, ch] of (tc.items ?? []).entries()) {
            revisions.push({
              index,
              author: ch.author ?? "",
              type: ch.type ?? "",
              text: clip(ch.text ?? "", 160),
              date: ch.date ? String(ch.date) : null,
            });
          }
        } catch { /* host without tracked changes API */ }

        return {
          open_comments: comments.filter((c) => !c.resolved).length,
          resolved_comments: comments.filter((c) => c.resolved).length,
          tracked_changes: revisions.length,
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

  /**
   * The paragraph the selection starts in, and whether any text was selected.
   */
  async function selectionParagraph(ctx) {
    const sel = ctx.document.getSelection();
    sel.load("text");
    const first = sel.paragraphs.getFirstOrNullObject ? sel.paragraphs.getFirstOrNullObject() : sel.paragraphs.getFirst();
    first.load(sel.paragraphs.getFirstOrNullObject ? ["isNullObject", "text"] : "text");
    const all = ctx.document.body.paragraphs;
    all.load("items/text");
    await ctx.sync();
    const validPara = first && !first.isNullObject;
    const firstText = validPara ? first.text : null;
    const index = validPara ? await resolveParagraphIndex(ctx, first, firstText, all.items) : -1;
    return { index: Math.max(0, index), selected: String(sel.text ?? "").length > 0 };
  }

  /** One section by index, or all of them: [{section, index}]. */
  async function sectionsOf(ctx, index) {
    const sections = ctx.document.sections;
    sections.load("items");
    await ctx.sync();
    const all = sections.items.map((section, i) => ({ section, index: i }));
    if (!Number.isInteger(index)) return all;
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
   * Non-uniform tables (with merged cells) throw on `table.values` in WordApi, so we
   * transparently fall back to walking `table.rows` -> `row.cells` -> `cell.value`.
   */
  async function readTableData(ctx, table) {
    let values = null;
    let rowCount;
    let isUniform = true;
    try {
      table.load(["rowCount", "isUniform", "values"]);
      await ctx.sync();
      rowCount = table.rowCount;
      if (table.isUniform === false) {
        isUniform = false;
      } else if (Array.isArray(table.values)) {
        values = table.values.map((r) => (Array.isArray(r) ? r.map((cell) => cleanWordText(cell)) : []));
      }
    } catch {
      isUniform = false;
    }
    if (values === null) {
      const tRows = table.rows;
      if (tRows && typeof tRows.load === "function") {
        tRows.load("items");
        await ctx.sync();
        const cellCols = (tRows.items ?? []).map((row) => {
          const cells = row.cells;
          cells.load("items/value");
          return cells;
        });
        if (cellCols.length) await ctx.sync();
        values = cellCols.map((c) => (c.items ?? []).map((cell) => cleanWordText(cell.value)));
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
    const tables = ctx.document.body.tables;
    tables.load("items");
    await ctx.sync();
    const table = tables.items[index];
    if (!table) throw new HostError(CODES.BOUNDS, `there is no table ${Number(index) + 1}; the document has ${tables.items.length}`);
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
    return run(async (ctx) => {
      const changes = trackedChanges(ctx);
      changes.load("items/type");
      await ctx.sync();
      const count = changes.items.length;
      if (!count) return { [`${action}ed`]: 0, remaining: 0 };
      if (Number.isInteger(args.index)) {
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
  const tracksThis = (verb, args) =>
    trackEdits && TRACKED_EDITS.has(verb) && !(verb === "word.apply_redline_diff" && args?.track === false);

  async function withTracking(fn) {
    const before = await run(async (ctx) => {
      const doc = ctx.document;
      doc.load("changeTrackingMode");
      await ctx.sync();
      const mode = doc.changeTrackingMode;
      if (mode !== "TrackAll") {
        doc.changeTrackingMode = "TrackAll";
        await ctx.sync();
      }
      return mode;
    });
    try {
      return await fn();
    } finally {
      if (before !== "TrackAll") {
        await run(async (ctx) => {
          ctx.document.changeTrackingMode = before;
          await ctx.sync();
        }).catch(() => {}); // the edit's own error is the one worth reporting
      }
    }
  }

  async function execute({ verb, args = {} }) {
    const fn = impl[verb];
    if (!fn) throw new HostError(CODES.UNSUPPORTED, `${verb} is not implemented for Word in this build`);
    // Fields and OOXML can make Word fetch a picture, a document or a template from
    // anywhere: refused before anything is written (core/external.js).
    if (VERBS[verb]?.risk !== "read") refuseExternalWrite({ host: "word", verb, args });
    const tracked = tracksThis(verb, args);
    // asHostError: an argument that would not parse is a HostError with a code, not a bare Error.
    const call = async () => {
      try {
        return await fn(args);
      } catch (error) {
        throw asHostError(error);
      }
    };
    const result = tracked ? await withTracking(call) : await call();
    // The adapter owns its version counter: every mutating execute moves it, once.
    // Doing this at the call sites meant the auto-apply path forgot, and a document
    // that had just been written to looked unchanged to the drift detector.
    if (VERBS[verb] && VERBS[verb].risk !== "read") version += 1;
    return tracked && result && typeof result === "object" ? { ...result, tracked: true } : result;
  }

  async function captureInverse(change) {
    const { verb, args } = change;
    // A tracked edit is undone in Word — reject the revision — which is better than any
    // inverse we could apply: Word knows exactly what it changed. So there is none here.
    if (tracksThis(verb, args)) return null;
    if (verb === "word.replace_paragraph") {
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
      const out = await run(async (ctx) => {
        const sel = ctx.document.getSelection();
        sel.load("text");
        await ctx.sync();
        return sel.text;
      });
      // With nothing selected the text goes in at the cursor, and nothing afterwards marks
      // where: "replace the selection with nothing" would then act on whatever happens
      // to be selected. No undo is better than one that edits the wrong place.
      return out ? { verb: "word.replace_selection", args: { text: out } } : null;
    }
    if (verb === "word.search_replace") {
      // Replacing A→B is undone safely: when B does not already exist in the document we can
      // reverse-replace B→A; when B already exists (or A > 255 / multiline) we capture the
      // exact matched paragraph so Undo never corrupts an earlier pre-existing occurrence of B.
      const all = asBoolean(args.all, "all") ?? false;
      const query = String(args.query ?? "");
      const replacement = unescapeNewlines(args.replace);
      if (!query || !replacement || all) return null;
      const findParagraphSnapshot = async (ctx) => {
        const paragraphs = ctx.document.body.paragraphs;
        if (!paragraphs || typeof paragraphs.load !== "function") return null;
        paragraphs.load("items/text");
        await ctx.sync();
        const lower = query.toLowerCase();
        const idx = paragraphs.items.findIndex((p) => String(p.text ?? "").toLowerCase().includes(lower));
        return idx >= 0 ? { verb: "word.replace_paragraph", args: { index: idx, text: paragraphs.items[idx].text, keep_style: true } } : null;
      };
      if (query.length > 255 || /[\r\n]/.test(query)) {
        return run(findParagraphSnapshot).catch(() => null);
      }
      return run(async (ctx) => {
        const results = ctx.document.body.search(query, { matchCase: false, matchWholeWord: false });
        results.load("items/text");
        const existing = replacement.length <= 255 && !/[\r\n]/.test(replacement)
          ? ctx.document.body.search(replacement, { matchCase: false, matchWholeWord: false })
          : null;
        if (existing) existing.load("items/text");
        await ctx.sync();
        if (!results.items.length) return null;
        if (existing && !existing.items.length) {
          return { verb: "word.search_replace", args: { query: replacement, replace: query, all: false } };
        }
        return findParagraphSnapshot(ctx);
      }).catch(() => null);
    }
    if (verb === "word.set_style_format") {
      const HEX = /^#[0-9A-Fa-f]{6}$/;
      const was = await run(async (ctx) => {
        const style = await styleNamed(ctx, args.style);
        const font = style.font;
        font.load("color,size,bold,italic,name");
        await ctx.sync();
        return { color: font.color ?? null, size: font.size ?? null, bold: font.bold ?? null, italic: font.italic ?? null, font: font.name ?? null };
      }).catch(() => null);
      if (!was) return null;
      const back = { style: args.style };
      if (args.color !== undefined && typeof was.color === "string" && HEX.test(was.color)) back.color = was.color;
      if (args.size !== undefined && was.size) back.size = was.size;
      if (args.bold !== undefined && was.bold !== null) back.bold = was.bold;
      if (args.italic !== undefined && was.italic !== null) back.italic = was.italic;
      if (args.font !== undefined && was.font) back.font = was.font;
      return Object.keys(back).length > 1 ? { verb: "word.set_style_format", args: back } : null;
    }
    if (verb === "word.apply_style") {
      const previous = await run(async (ctx) => {
        if (args.target === "paragraph") {
          const paragraphs = ctx.document.body.paragraphs;
          paragraphs.load("items/style");
          await ctx.sync();
          return paragraphs.items[args.index ?? 0]?.style ?? "Normal";
        }
        const sel = ctx.document.getSelection();
        sel.load("style");
        await ctx.sync();
        return sel.style ?? "Normal";
      });
      return { verb: "word.apply_style", args: { style: previous, target: args.target ?? "selection", index: args.index } };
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
      const before = await run(async (ctx) => {
        const sections = await sectionsOf(ctx, args.section);
        const read = sections.map(({ section, index }) => ({
          index,
          header: args.header !== undefined || args.per_section ? section.getHeader("Primary").getOoxml() : null,
          footer: args.footer !== undefined || args.per_section ? section.getFooter("Primary").getOoxml() : null,
        }));
        await ctx.sync();
        return read.map((r) => ({ section: r.index, ...(r.header ? { header_ooxml: r.header.value } : {}), ...(r.footer ? { footer_ooxml: r.footer.value } : {}) }));
      });
      return { verb: "word.update_headers_footers", args: { per_section: before } };
    }
    if (verb === "word.set_table_cell") {
      // The text and whatever formatting the change touched, as they were: shading is the
      // cell's, colour and weight are the font's, and each is put back separately.
      const wantsFont = args.text_color !== undefined || args.bold !== undefined;
      const was = await run(async (ctx) => {
        const { table, rows, cols, rowLengths } = await tableAt(ctx, args.table);
        const rowCols = rowLengths[args.row] ?? cols;
        if (!Number.isInteger(args.row) || !Number.isInteger(args.col) || args.row < 0 || args.col < 0 || args.row >= rows || args.col >= rowCols) {
          return null;
        }
        const cell = table.getCell(args.row, args.col);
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
      const HEX = /^#[0-9A-Fa-f]{6}$/;
      const back = { table: args.table, row: args.row, col: args.col, text: was.text };
      if (args.fill !== undefined) {
        if (typeof was.shading === "string" && HEX.test(was.shading)) back.fill = was.shading;
        else back.fill = "";
      }
      if (args.text_color !== undefined && typeof was.colour === "string" && HEX.test(was.colour)) back.text_color = was.colour;
      if (args.bold !== undefined && was.bold !== undefined) back.bold = was.bold;
      return { verb: "word.set_table_cell", args: back };
    }
    if (verb === "word.add_table_row") {
      const rows = await run(async (ctx) => (await tableAt(ctx, args.table)).rows);
      return { verb: "word.delete_table_row", args: { table: args.table, index: Number.isInteger(args.index) && args.index < rows ? Math.max(0, args.index) : rows } };
    }
    if (verb === "word.delete_table_row") {
      const values = await run(async (ctx) => (await tableAt(ctx, args.table)).values?.[args.index]);
      return values ? { verb: "word.add_table_row", args: { table: args.table, index: args.index, values } } : null;
    }
    if (verb === "word.apply_redline_diff") {
      // Tracked redlines are undone natively by rejecting the Word revisions, not by
      // stacking another replace_paragraph on top of active tracked changes.
      if (args.track !== false) return null;
      const before = await run(async (ctx) => {
        const paragraphs = ctx.document.body.paragraphs;
        paragraphs.load("items/text");
        await ctx.sync();
        return paragraphs.items[args.index]?.text ?? null;
      }).catch(() => null);
      return before !== null ? { verb: "word.replace_paragraph", args: { index: args.index, text: before } } : null;
    }
    if (verb === "word.fill_content_controls") {
      const keys = Object.keys(args.values ?? {});
      if (!keys.length) return null;
      const before = await run(async (ctx) => {
        const ccs = ctx.document.contentControls;
        ccs.load("items/tag,items/title,items/text");
        await ctx.sync();
        const prev = {};
        for (const k of keys) {
          const hit = ccs.items.find((c) => c.tag === k || c.title === k);
          if (hit) prev[k] = hit.text ?? "";
        }
        return prev;
      }).catch(() => null);
      return before && Object.keys(before).length ? { verb: "word.fill_content_controls", args: { values: before } } : null;
    }
    if (verb === "word.set_properties") {
      const before = await impl["word.read_properties"]().catch(() => null);
      if (!before) return null;
      const back = {};
      for (const k of ["title", "author", "subject", "keywords", "category", "comments"]) {
        if (args[k] !== undefined) back[k] = before[k];
      }
      return Object.keys(back).length ? { verb: "word.set_properties", args: back } : null;
    }
    if (verb === "word.append_paragraphs") {
      const items = (args.paragraphs ?? []).map(unescapeNewlines);
      const count = items.reduce((n, t) => n + t.split("\n").length, 0);
      if (!count) return null;
      const before = await run((ctx) => endInsertIndex(ctx));
      return { verb: "word.delete_range", args: { target: "paragraph", index: before, count } };
    }
    if (verb === "word.insert_text") {
      const where = args.location ?? "end";
      if (where === "after_selection" || where === "before_selection") return null;
      const count = unescapeNewlines(args.text).split("\n").length;
      const index =
        where === "start" ? 0
        : where === "before_paragraph" ? (args.index ?? 0)
        : where === "after_paragraph" ? (args.index ?? 0) + 1
        : await run((ctx) => endInsertIndex(ctx));
      return { verb: "word.delete_range", args: { target: "paragraph", index, ...(count > 1 ? { count } : {}) } };
    }
    if (verb === "word.insert_heading") {
      const loc = args.location ?? "end";
      if (loc === "after_selection") return null;
      const index =
        loc === "start" ? 0
        : loc === "before_paragraph" ? (args.index ?? 0)
        : loc === "after_paragraph" ? (args.index ?? 0) + 1
        : await run((ctx) => endInsertIndex(ctx));
      return { verb: "word.delete_range", args: { target: "paragraph", index } };
    }
    if (verb === "word.insert_list") {
      const count = (args.items ?? []).map((t) => String(t ?? "")).filter((t) => t.trim()).length;
      const where = args.location ?? "end";
      if (!count || (where !== "start" && where !== "end")) return null;
      const index = where === "start" ? 0 : await run((ctx) => endInsertIndex(ctx));
      return { verb: "word.delete_range", args: { target: "paragraph", index, count } };
    }
    if (verb === "word.resolve_comment") return { verb: "word.resolve_comment", args: { comment_id: args.comment_id, resolved: args.resolved === false } };
    if (verb === "word.set_page_setup") {
      const before = await run(async (ctx) => {
        const sections = await sectionsOf(ctx, args.section);
        for (const { section } of sections) section.pageSetup.load("orientation,paperSize,topMargin,bottomMargin,leftMargin,rightMargin");
        await ctx.sync();
        return sections.map(({ section, index }) => {
          const s = section.pageSetup;
          return { section: index, orientation: s.orientation, paper_size: s.paperSize, margins: { top: s.topMargin, bottom: s.bottomMargin, left: s.leftMargin, right: s.rightMargin } };
        });
      });
      return { verb: "word.set_page_setup", args: { per_section: before } };
    }
    if (verb === "word.insert_comment") return { verb: "word.delete_comment", args: { text: args.text ?? "" } };
    return null;
  }

  /** Refine a creation inverse once Word assigns an ID or exact landed paragraph index. */
  function completeInverse(change) {
    if (change.verb === "word.insert_comment" && change.result?.comment_id) {
      return { verb: "word.delete_comment", args: { comment_id: change.result.comment_id } };
    }
    if (change.inverse?.verb === "word.delete_range" && Number.isInteger(change.result?.paragraph)) {
      return { ...change.inverse, args: { ...change.inverse.args, index: change.result.paragraph } };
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
    let selection = null;
    try {
      const sel = await impl["word.read_selection"]();
      selection = { text: sel.text, style: sel.style, paragraphIndex: sel.paragraph };
    } catch { /* nothing selected */ }
    const data = {
      title: documentUrl ? documentUrl.split("/").pop() : "document",
      outline: snap.outline,
      selection,
      size: { unit: "paragraphs", value: snap.paragraphs },
    };
    return fitToBudget(data, { budgetTokens, render: (d) => snapshotText("word", d) });
  }

  async function navigate(anchor) {
    const parsed = parseAnchor(anchor);
    if (!parsed || parsed.kind !== "word" || typeof parsed.index !== "number") return;
    const index = parsed.index;
    await run(async (ctx) => {
      const paragraphs = ctx.document.body.paragraphs;
      paragraphs.load("items/text");
      await ctx.sync();
      let target = paragraphs.items[index];
      if (target && parsed.hash) {
        // Re-anchor: the paragraph may have moved since the citation was made.
        const wanted = parsed.hash;
        if (hashText(target.text) !== wanted) {
          for (let i = Math.max(0, index - 20); i < Math.min(paragraphs.items.length, index + 20); i++) {
            if (hashText(paragraphs.items[i].text) === wanted) {
              target = paragraphs.items[i];
              break;
            }
          }
        }
      }
      if (target) target.select();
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
    withLock(fn) {
      const next = queue.then(fn, fn);
      queue = next.catch(() => {});
      return next;
    },
    __impl: impl,
  };
}

function replaceLiteralCI(text, query, replacement, all) {
  const lowerText = text.toLowerCase();
  const lowerQuery = query.toLowerCase();
  let pos = 0;
  let out = "";
  let count = 0;
  while (true) {
    const hit = lowerText.indexOf(lowerQuery, pos);
    if (hit === -1) break;
    out += text.slice(pos, hit) + replacement;
    pos = hit + query.length;
    count += 1;
    if (!all) break;
  }
  return { text: count ? out + text.slice(pos) : text, count };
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
