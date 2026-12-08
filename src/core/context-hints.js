// What the user is pointing at, and what is worth pointing out.
//
// Two small things the pane does before the model is involved:
//   · @mentions — "@Sales" in a message means a particular sheet, table, heading or
//     slide. The pane knows the document's parts, so it resolves the name itself and tells
//     the model exactly what was meant, rather than hoping it guesses.
//   · insights — on opening the pane, a look at the document for things a person would
//     want raised (cells showing errors, open comments, slides with no title), each with
//     the prompt that deals with it.
//
// Pure functions: the pane gathers the facts from the host and renders the results.

/** A name is written bare when it can be (@Sales), in brackets when it cannot (@[Q1 Sales]). */
export function mentionToken(name) {
  const text = String(name ?? "");
  return /^[\p{L}\p{N}_.]+$/u.test(text) ? `@${text}` : `@[${text.replace(/\]/g, "")}]`;
}

const plural = (n, word) => `${n} ${word}${n === 1 ? "" : "s"}`;

/**
 * Everything in the document that can be mentioned.
 *
 * @param {"excel"|"word"|"powerpoint"} host
 * @param {object} parts  excel: {sheets:[{name, used_range}], tables:[{name, sheet, address}], names:[{name, refers_to}]}
 *                        word: {headings:[{index, text, level}]}   powerpoint: {slides:[{index, title}]}
 * @returns {Array<{token:string, name:string, kind:string, detail:string, means:string}>}
 *          `means` is the sentence the model is given.
 */
export function mentionTargets(host, parts = {}) {
  const out = [];
  const seenTokens = new Set();
  const add = (name, kind, detail, means) => {
    const trimmed = String(name ?? "").trim();
    if (!trimmed) return;
    let token = mentionToken(trimmed);
    if (seenTokens.has(token.toLowerCase())) {
      const withKind = mentionToken(`${trimmed} (${kind})`);
      token = seenTokens.has(withKind.toLowerCase()) ? mentionToken(`${trimmed} (${detail})`) : withKind;
    }
    seenTokens.add(token.toLowerCase());
    out.push({ token, name: String(name), kind, detail, means });
  };
  if (host === "excel") {
    for (const s of parts.sheets ?? []) {
      add(s.name, "sheet", s.used_range ? `used ${s.used_range}` : "empty", `the sheet “${s.name}”${s.used_range ? `, whose used range is ${s.name}!${s.used_range}` : ", which is empty"}`);
    }
    for (const t of parts.tables ?? []) {
      const loc = t.sheet ? `${t.sheet}${t.address ? `!${t.address}` : ""}` : t.address || "";
      add(t.name, "table", loc, `the table “${t.name}”${t.sheet ? ` on sheet “${t.sheet}”` : ""}${t.address ? ` at ${t.address}` : ""} (read it with excel.read_table)`);
    }
    for (const n of parts.names ?? []) {
      add(n.name, "name", String(n.refers_to ?? "").replace(/^=/, ""), `the named range “${n.name}”, which refers to ${String(n.refers_to ?? "").replace(/^=/, "")}`);
    }
  } else if (host === "word") {
    for (const h of parts.headings ?? []) {
      add(h.text, "heading", `¶${h.index}`, `the section headed “${h.text}”, which starts at paragraph ${h.index} (cite it as [¶${h.index}])`);
    }
  } else if (host === "powerpoint" || host === "ppt") {
    for (const s of parts.slides ?? []) {
      const title = s.title && s.title !== "(untitled)" ? s.title : "";
      add(`slide ${s.index + 1}`, "slide", title || "no title", `slide ${s.index + 1}${title ? ` (“${title}”)` : ""}, which is index ${s.index} for the tools`);
    }
  }
  return out;
}

/** The targets a half-typed mention could mean, best first: starts-with, then contains. */
export function filterTargets(targets = [], query = "", limit = 8) {
  const q = String(query).toLowerCase();
  if (!q) return targets.slice(0, limit);
  const starts = targets.filter((t) => t.name.toLowerCase().startsWith(q));
  const contains = targets.filter((t) => !t.name.toLowerCase().startsWith(q) && `${t.name} ${t.detail}`.toLowerCase().includes(q));
  return [...starts, ...contains].slice(0, limit);
}

/** The mention being typed at the caret, if any: text from the last "@" with no space before the caret. */
export function mentionAtCaret(text, caret) {
  const before = String(text ?? "").slice(0, caret);
  const m = /(^|[\s(])@(\[[^\]\n]*|[\p{L}\p{N}_.-]*)$/u.exec(before);
  if (!m) return null;
  const raw = m[2];
  return { start: before.length - raw.length - 1, query: raw.startsWith("[") ? raw.slice(1) : raw };
}

/** Which known targets a message mentions, each once, in the order they appear. */
export function findMentions(text, targets = []) {
  const byToken = new Map(targets.map((t) => [t.token.toLowerCase(), t]));
  const found = [];
  for (const m of String(text ?? "").matchAll(/(^|[\s(])(@\[[^\]\n]+\]|@[\p{L}\p{N}_.-]+)/gu)) {
    const token = m[2];
    // "@Sales." at the end of a sentence still means Sales.
    const target = byToken.get(token.toLowerCase()) ?? byToken.get(token.toLowerCase().replace(/[.]+$/, ""));
    if (target && !found.includes(target)) found.push(target);
  }
  return found;
}

/** What the model is told about the mentions in this message. Empty when there are none. */
export function mentionContext(found = []) {
  if (!found.length) return "";
  return `THE USER'S @MENTIONS (they name exact parts of this file — use these, do not guess)\n${found.map((t) => `- ${t.token} is ${t.means}.`).join("\n")}`;
}

/**
 * Things worth raising when the pane opens, most important first, each with the prompt
 * that deals with it. At most `limit`: this is a nudge, not a report.
 *
 * @param {"excel"|"word"|"powerpoint"} host
 * @param {object} facts  excel: {errors:[{sheet, cell, error}], selection:{sheet, address, formula}}
 *                        word: {comments:[{resolved}], revisions: number}
 *                        powerpoint: {slides:[{index, title}]}
 * @returns {Array<{text:string, prompt:string, tone:"warn"|"info"}>}
 */
export function insightsFor(host, facts = {}, { limit = 2 } = {}) {
  const out = [];
  if (host === "excel") {
    const errors = facts.errors ?? [];
    if (errors.length) {
      const sheets = [...new Set(errors.map((e) => e.sheet).filter(Boolean))];
      const where = sheets.length === 1 ? ` on ${sheets[0]}` : sheets.length > 1 ? ` across ${plural(sheets.length, "sheet")}` : "";
      const first = errors[0];
      const firstRef = first.sheet ? `${first.sheet}!${first.cell}` : first.cell;
      out.push({
        tone: "warn",
        text: `${plural(errors.length, "cell")} show${errors.length === 1 ? "s" : ""} an error${where}`,
        prompt:
          errors.length === 1
            ? `Why does ${firstRef} show ${first.error}? Trace it to its cause and propose a fix.`
            : `Find the cells showing errors${where}, trace each to its cause, and propose fixes.`,
      });
    }
    const sel = facts.selection;
    if (sel?.formula) {
      const selRef = sel.sheet && sel.address && !String(sel.address).includes("!") ? `${sel.sheet}!${sel.address}` : sel.address || sel.sheet || "the selection";
      out.push({ tone: "info", text: `Explain the formula in ${sel.address}`, prompt: `Explain what the formula in ${selRef} does, step by step, and say what it depends on.` });
    }
  } else if (host === "word") {
    const open = (facts.comments ?? []).filter((c) => !c.resolved).length;
    if (open) {
      out.push({ tone: "warn", text: `${plural(open, "open comment")}`, prompt: `Work through the ${open === 1 ? "open comment" : `${open} open comments`}: for each, propose the edit it asks for and a reply.` });
    }
    const tracked = facts.revisions ?? 0;
    if (tracked) {
      out.push({
        tone: "info",
        text: `${plural(tracked, "tracked change")} to review`,
        prompt: `Summarise the ${tracked === 1 ? "tracked change" : `${tracked} tracked changes`} in this document: what each does, who made it, and which ones change the meaning rather than the wording.`,
      });
    }
  } else if (host === "powerpoint" || host === "ppt") {
    const untitled = (facts.slides ?? []).filter((s) => !s.title || s.title === "(untitled)");
    if (untitled.length) {
      const list = untitled.slice(0, 6).map((s) => s.index + 1).join(", ");
      const extra = untitled.length > 6 ? ` (and ${untitled.length - 6} more)` : "";
      out.push({
        tone: "warn",
        text: `${plural(untitled.length, "slide")} ha${untitled.length === 1 ? "s" : "ve"} no title`,
        prompt: `Slide${untitled.length === 1 ? "" : "s"} ${list}${extra} ha${untitled.length === 1 ? "s" : "ve"} no title. Read each and propose a title that says what it shows.`,
      });
    }
  }
  return out.slice(0, limit);
}

/**
 * Standing instructions, as the block added to the system prompt (server/instructions.mjs
 * stores them). They are the user's own words, labelled as such; empty when there are none.
 */
export function instructionPrompt({ personal = "", file = "" } = {}) {
  const parts = [];
  if (String(personal).trim()) parts.push(`In every file:\n${String(personal).trim()}`);
  if (String(file).trim()) parts.push(`In this file:\n${String(file).trim()}`);
  if (!parts.length) return "";
  return `STANDING INSTRUCTIONS FROM THE USER (written by them earlier; follow them unless this conversation says otherwise)\n${parts.join("\n\n")}`;
}
