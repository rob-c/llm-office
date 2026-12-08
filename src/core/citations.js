// Anchors and citations.
//
// A citation is a claim about where something is. It has to survive the
// document moving underneath it, so Word anchors carry a text hash and the
// pane re-anchors by searching a window when the index no longer matches.

export function hashText(text) {
  // Small, stable, non-cryptographic: we only need to recognise the paragraph.
  let h = 0x811c9dc5;
  const s = String(text ?? "").trim().slice(0, 120);
  for (let i = 0; i < s.length; i++) {
    h ^= s.charCodeAt(i);
    h = Math.imul(h, 0x01000193) >>> 0;
  }
  return h.toString(16).padStart(8, "0").slice(0, 4);
}

export function excelAnchor(sheet, address) {
  return `excel:${String(sheet).replace(/%/g, "%25")}!${address}`;
}

/** Word verbs whose `index` argument is a table, row, or revision index rather than a paragraph index. */
export const WORD_NON_PARAGRAPH_INDEX_VERBS = new Set([
  "word.read_tables",
  "word.add_table_row",
  "word.delete_table_row",
  "word.accept_tracked_changes",
  "word.reject_tracked_changes",
]);

export function wordAnchor(index, text) {
  return text == null ? `word:¶${index}` : `word:¶${index}#${hashText(text)}`;
}

export function pptAnchor(slideIndex, shapeName) {
  return shapeName ? `ppt:${slideIndex}/${shapeName}` : `ppt:${slideIndex}`;
}

export function parseAnchor(anchor) {
  if (typeof anchor !== "string") return null;
  const m = /^(excel|word|ppt|outlook):(.*)$/.exec(anchor);
  if (!m) return null;
  const [, kind, rest] = m;

  if (kind === "excel") {
    const decoded = safeDecode(rest);
    const bang = decoded.lastIndexOf("!");
    if (bang === -1) return { kind, sheet: stripQuotes(decoded) };
    return { kind, sheet: stripQuotes(decoded.slice(0, bang)), address: decoded.slice(bang + 1) };
  }
  if (kind === "word") {
    const decoded = safeDecode(rest);
    const mm = /^¶?(\d+)(?:\s*[-–—]\s*¶?(\d+))?(?:#([0-9a-f]{1,8}))?$/.exec(decoded);
    if (!mm) return { kind, raw: decoded };
    const out = { kind, index: Number(mm[1]), hash: mm[3] ?? null };
    if (mm[2] !== undefined) out.endIndex = Number(mm[2]);
    return out;
  }
  if (kind === "ppt") {
    const decoded = safeDecode(rest);
    const [slideStr, ...shape] = decoded.split("/");
    if (!/^\d+$/.test(slideStr)) return { kind, raw: decoded };
    return { kind, slide: Number(slideStr), shape: shape.join("/") || null };
  }
  return { kind, raw: safeDecode(rest) };
}

function safeDecode(s) {
  try {
    return decodeURIComponent(s);
  } catch {
    return s;
  }
}

function stripQuotes(name) {
  const s = String(name);
  return s.length >= 2 && s.startsWith("'") && s.endsWith("'") ? s.slice(1, -1).replace(/''/g, "'") : s;
}

/**
 * Markdown in, safe HTML out.
 *
 * Everything is escaped first, so no tag in the model's text survives; what comes out is
 * built here: paragraphs, lists, tables, code, emphasis, `office:` citations, and plain URLs
 * rendered as inert text. A clickable `https:` link inside a pane next to a confidential
 * document is a phishing channel, so it is not clickable.
 *
 * It is called on every streamed chunk, so half-written input (an open code fence, a
 * table with only its header) must still render as something sensible.
 */
export function renderMarkdown(text) {
  const escaped = String(text ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;");

  const lines = escaped.split(/\r?\n/);
  const out = [];
  let para = [];
  let list = null; // "ul" | "ol"

  const closePara = () => {
    if (para.length) out.push(`<p>${para.map(inline).join("<br>")}</p>`);
    para = [];
  };
  const closeList = () => {
    if (list) out.push(`</${list}>`);
    list = null;
  };
  const closeAll = () => {
    closePara();
    closeList();
  };

  for (let i = 0; i < lines.length; i++) {
    const line = lines[i].trimEnd();

    // ``` fenced code: verbatim until the closing fence (or the end, while streaming)
    if (/^\s*```/.test(line)) {
      closeAll();
      const body = [];
      for (i += 1; i < lines.length && !/^\s*```\s*$/.test(lines[i]); i++) body.push(lines[i]);
      out.push(`<pre class="md-code"><code>${body.join("\n")}</code></pre>`);
      continue;
    }

    // | a | b |  followed by  |---|---|  is a table
    if (isRow(line) && isDivider(lines[i + 1])) {
      closeAll();
      const head = cells(line);
      const rows = [];
      for (i += 2; i < lines.length && isRow(lines[i]); i++) rows.push(cells(lines[i]));
      i -= 1;
      out.push(
        `<div class="md-table"><table><thead><tr>${head.map((c) => `<th scope="col">${inline(c)}</th>`).join("")}</tr></thead>` +
          `<tbody>${rows.map((r) => `<tr>${head.map((_, c) => `<td>${inline(r[c] ?? "")}</td>`).join("")}</tr>`).join("")}</tbody></table></div>`,
      );
      continue;
    }

    if (!line.trim()) {
      closeAll();
      continue;
    }

    // Headings are demoted to a bold line: an H1 has no place in a 320 px pane.
    const heading = /^\s*#{1,6}\s+(.*?)\s*#*$/.exec(line);
    if (heading) {
      closeAll();
      out.push(`<p class="md-h">${inline(heading[1])}</p>`);
      continue;
    }

    if (/^\s*(?:-{3,}|\*{3,}|_{3,})\s*$/.test(line)) {
      closeAll();
      out.push("<hr>");
      continue;
    }

    const bullet = /^\s*[-*·•]\s+(.*)$/.exec(line);
    const numbered = /^\s*(\d{1,3})[.)]\s+(.*)$/.exec(line);
    if (bullet || numbered) {
      closePara();
      const kind = bullet ? "ul" : "ol";
      if (list !== kind) {
        closeList();
        const startNum = numbered ? Number(numbered[1]) : 1;
        out.push(kind === "ol" && startNum > 1 ? `<ol start="${startNum}">` : `<${kind}>`);
        list = kind;
      }
      out.push(`<li>${inline(bullet ? bullet[1] : numbered[2])}</li>`);
      continue;
    }

    const quote = /^\s*&gt;\s?(.*)$/.exec(line);
    if (quote) {
      closeAll();
      out.push(`<blockquote>${inline(quote[1])}</blockquote>`);
      continue;
    }

    closeList();
    para.push(line.trim());
  }
  closeAll();
  return out.join("");
}

const isRow = (line) => typeof line === "string" && line.includes("|") && /\S/.test(line);
const isDivider = (line) => typeof line === "string" && /^\s*\|?\s*:?-{2,}:?\s*(\|\s*:?-{2,}:?\s*)*\|?\s*$/.test(line) && line.includes("-");

function cells(line) {
  let s = line.trim();
  if (s.startsWith("|")) s = s.slice(1);
  if (s.endsWith("|") && !s.endsWith("\\|")) s = s.slice(0, -1);
  const out = [];
  let cur = "";
  let inCode = false;
  for (let i = 0; i < s.length; i += 1) {
    const ch = s[i];
    if (ch === "\\" && s[i + 1] === "|" && !inCode) {
      cur += "|";
      i += 1;
      continue;
    }
    if (ch === "`") inCode = !inCode;
    if (ch === "|" && !inCode) {
      out.push(cur.trim());
      cur = "";
    } else {
      cur += ch;
    }
  }
  out.push(cur.trim());
  return out;
}

function inline(text) {
  // Code spans are lifted out first so "=B2*C2" inside backticks is not read as emphasis.
  const code = [];
  const chips = [];
  const held = text
    .replace(/`([^`]+)`/g, (m, body) => `\u0000${code.push(body) - 1}\u0000`)
    .replace(/\[([^\]]+)\]\(([^)\s]+)\)/g, (m, label, href) => {
      const rendered = href.startsWith("office:") ? citationChip(label, href) : `<span class="url">${label} (${href})</span>`;
      return `\u0001${chips.push(rendered) - 1}\u0001`;
    });
  return held
    .replace(/\*\*([^*]+)\*\*/g, "<strong>$1</strong>")
    .replace(/(^|[\s(])__([^_\s][^_]*)__(?=$|[\s).,;:!?])/g, "$1<strong>$2</strong>")
    .replace(/(^|[\s(])\*([^*\s][^*]*)\*/g, "$1<em>$2</em>")
    .replace(/(^|[\s(])_([^_\s][^_]*)_(?=$|[\s).,;:!?])/g, "$1<em>$2</em>")
    .replace(/~~([^~]+)~~/g, "<del>$1</del>")
    .replace(/\u0001(\d+)\u0001/g, (m, n) => chips[Number(n)])
    .replace(/\u0000(\d+)\u0000/g, (m, n) => `<code>${code[Number(n)]}</code>`);
}

function citationChip(label, href) {
  const anchor = safeDecode(href.slice("office:".length));
  return `<button class="cite" type="button" data-anchor="${escapeAttr(anchor)}" title="Go to ${escapeAttr(
    label,
  )}">${label}</button>`;
}

function escapeAttr(s) {
  return String(s).replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/</g, "&lt;");
}

const encodeHrefPart = (s) => encodeURIComponent(s).replace(/\(/g, "%28").replace(/\)/g, "%29");

const EXCEL_CITE = /\[('(?:[^'\r\n]|'')+'|[^\[\]!\r\n]{1,64})!(\$?[A-Za-z]{1,3}\$?\d{1,7}(?::\$?[A-Za-z]{1,3}\$?\d{1,7})?)\](?:\((?:file:\/\/|excel:)[^)\s]+\))?(?!\()/g;
const WORD_CITE = /\[¶\s?(\d{1,5})(?:\s?[-–—]\s?¶?\s?(\d{1,5}))?\](?:\((?:file:\/\/|word:)[^)\s]+\))?(?!\()/g;
const PPT_CITE = /\[[Ss]lides?\s+(\d{1,4})(?:\s?[-–—]\s?(\d{1,4}))?\](?:\((?:file:\/\/|ppt:)[^)\s]+\))?(?!\()/g;

/**
 * Models are told to cite as [Sheet1!B12], [¶14] and [slide 3]; turn those into `office:`
 * citations when rendering. Text inside backticks is left alone: a formula quoted as
 * code is not a claim about where something is.
 */
export function linkifyCitations(text, { host = "excel" } = {}) {
  const link = (part) => {
    if (host === "excel") {
      return part.replace(EXCEL_CITE, (m, sheet, address) => {
        const cleanSheet = stripQuotes(sheet);
        const cleanAddr = address.replace(/\$/g, "");
        return `[${cleanSheet}!${address}](office:excel:${encodeHrefPart(cleanSheet)}!${cleanAddr})`;
      });
    }
    if (host === "word") {
      return part.replace(WORD_CITE, (m, from, to) => `[¶${from}${to ? `–${to}` : ""}](office:word:¶${from}${to ? `–${to}` : ""})`);
    }
    if (host === "powerpoint" || host === "ppt") {
      // People count slides from 1; the anchor counts from 0.
      return part.replace(PPT_CITE, (m, from, to) => `[slide ${from}${to ? `–${to}` : ""}](office:ppt:${Math.max(0, Number(from) - 1)})`);
    }
    return part;
  };
  return String(text ?? "")
    .split(/(```[\s\S]*?(?:```|$)|`[^`\n]+`)/)
    .map((part, i) => (i % 2 ? part : link(part)))
    .join("");
}
