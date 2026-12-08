// The write-path fence: nothing this add-in writes may make Office contact another site.
//
// A CSP stops *the pane* from talking to the network. A file is the other way out: a
// formula, a field or a linked object written into it makes *Office* fetch something, on
// somebody else's instruction, long after the pane has gone. Excel has four ways to do
// that (WEBSERVICE, IMAGE, RTD and the CUBE functions), plus references to other
// workbooks and to web pages; Word and PowerPoint have fields, external images, linked
// objects and remote templates.
//
// So every mutating verb of every host passes its arguments through refusalFor() before
// anything is written (hosts/*/index.js, one line each, in execute()). It scans *every*
// string in the arguments, not a list of parameters, because the parameters are the
// wrong level: a formula can be written as a value (excel.write_range writes a "=" string
// as a formula), arrive inside a table, a defined name, a validation list, a conditional
// format, a chart title or an OOXML fragment — and each of those is a path somebody
// would have had to remember. Strings arrive here as data, so the scan is on text.
//
// What is deliberately *not* refused: a hyperlink somebody asked for. A link is written
// as a link, it is only followed when it is clicked, and its address is visible. The
// contract in core/connection.js says so in the same words the panel shows.

import { HostError, CODES } from "./errors.js";

const WORD_FIELD_VERBS = new Set(["word.insert_ooxml", "word.insert_field", "word.insert_toc"]);
const WORD_OOXML_VERBS = new Set(["word.insert_ooxml", "word.insert_field", "word.insert_toc", "word.update_headers_footers"]);
const HYPERLINK_REL = /<Relationship\b[^>]*\bType\s*=\s*["'][^"']*\/hyperlink["'][^>]*\/?>/gi;
const LEADING_EQUALS = /^\s*=/;

/**
 * Ways a cell, a field or a part can ask for something from the network, and the plain
 * reason each is refused. Order matters only for which sentence a person reads first.
 */
const RULES = [
  {
    id: "WEBSERVICE",
    hosts: ["excel"],
    formulaOnly: true,
    pattern: /\bWEBSERVICE\s*\(/i,
    what: "WEBSERVICE asks a website for a value",
  },
  {
    id: "IMAGE",
    hosts: ["excel"],
    formulaOnly: true,
    pattern: /\bIMAGE\s*\(/i,
    what: "IMAGE fetches a picture from an address",
  },
  {
    id: "RTD",
    hosts: ["excel"],
    formulaOnly: true,
    pattern: /\bRTD\s*\(/i,
    what: "RTD subscribes to a live data feed from another program or server",
  },
  {
    id: "CUBE",
    hosts: ["excel"],
    formulaOnly: true,
    pattern: /\bCUBE[A-Z.]*\s*\(/i,
    what: "the CUBE functions read from an external analysis server",
  },
  {
    id: "FILTERXML-web",
    hosts: ["excel"],
    formulaOnly: true,
    pattern: /\b(?:WEBSERVICE|FILTERXML)\s*\(\s*(?:https?:|"https?:)/i,
    what: "a web address is being read as data",
  },
  {
    id: "DDE",
    hosts: ["word", "powerpoint"],
    wordVerbs: WORD_FIELD_VERBS,
    pattern: /\bDDE(?:AUTO)?\b/i,
    what: "a DDE field starts another program on this computer",
  },
  {
    id: "INCLUDEPICTURE",
    hosts: ["word", "powerpoint"],
    wordVerbs: WORD_FIELD_VERBS,
    pattern: /\bINCLUDEPICTURE\b/i,
    what: "INCLUDEPICTURE loads a picture from a file or an address when the field updates",
  },
  {
    id: "INCLUDETEXT",
    hosts: ["word", "powerpoint"],
    wordVerbs: WORD_FIELD_VERBS,
    pattern: /\bINCLUDETEXT\b/i,
    what: "INCLUDETEXT loads another document into this one when the field updates",
  },
  {
    id: "LINK-field",
    hosts: ["word", "powerpoint"],
    wordVerbs: WORD_FIELD_VERBS,
    pattern: /\bLINK\s+(?:Excel|Word|PowerPoint|Document|Workbook)\b|\bLINK\s+"[^"]*"/i,
    what: "a LINK field keeps this file tied to another one",
  },
  {
    id: "external-workbook",
    hosts: ["excel"],
    formulaOnly: true,
    pattern: /\[[^\]\n]{1,120}\.(?:xlsx|xlsm|xlsb|xls|csv|txt|ods|mdb|accdb)\]/i,
    what: "a reference to another workbook makes Excel read a file from somewhere else",
  },
  {
    id: "external-sheet",
    hosts: ["excel"],
    formulaOnly: true,
    pattern: /'(?:https?|ftp|file):\/\/[^'\n]*'!/i,
    what: "a reference to a web page's data makes Excel fetch that page",
  },
  {
    id: "file-path",
    hosts: ["excel"],
    formulaOnly: true,
    pattern: /\bfile:\/\//i,
    what: "a file: address reads a file from this computer",
  },
  {
    id: "unc-path",
    hosts: ["excel"],
    formulaOnly: true,
    pattern: /\\\\[A-Za-z0-9._-]+\\[A-Za-z0-9._$-]+/,
    what: "a \\\\server\\share path reads a file over the network",
  },
  {
    id: "ooxml-external-relationship",
    hosts: ["word", "powerpoint"],
    wordVerbs: WORD_OOXML_VERBS,
    stripHyperlinkRels: true,
    pattern: /TargetMode\s*=\s*["']External["']/i,
    what: "an OOXML relationship with TargetMode=\"External\" points at something outside the file",
  },
  {
    id: "ooxml-linked-image",
    hosts: ["word", "powerpoint"],
    wordVerbs: WORD_OOXML_VERBS,
    stripHyperlinkRels: true,
    pattern: /<a:blip\b[^>]*\br:link\s*=|<\w*:?imagedata\b[^>]*\bsrc\s*=/i,
    what: "a linked (not embedded) picture loads from outside the file",
  },
  {
    id: "ooxml-remote-target",
    hosts: ["word", "powerpoint"],
    wordVerbs: WORD_OOXML_VERBS,
    stripHyperlinkRels: true,
    pattern: /\b(?:src|href|target)\s*=\s*["'](?:https?:|\/\/)/i,
    what: "the part points at a web address instead of carrying its own content",
  },
  {
    id: "ooxml-attached-template",
    hosts: ["word", "powerpoint"],
    wordVerbs: WORD_OOXML_VERBS,
    stripHyperlinkRels: true,
    pattern: /<(?:w:)?attachedTemplate\b/i,
    what: "an attached template is fetched when the document is opened",
  },
  {
    id: "ooxml-altchunk",
    hosts: ["word", "powerpoint"],
    wordVerbs: WORD_OOXML_VERBS,
    stripHyperlinkRels: true,
    pattern: /<(?:w:)?altChunk\b/i,
    what: "an altChunk part loads content that was not written here",
  },
  {
    id: "outlook-remote-src",
    hosts: ["outlook"],
    pattern: /<(?:img|iframe|script|object|embed|link)\b[^>]*\bsrc\s*=\s*["'](?:https?:|\/\/)/i,
    what: "a remote image, frame, or script in an email draft fetches from an external host (tracking pixel / active content)",
  },
];

/**
 * The rules that apply in one host. Spreadsheet formulas only exist in Excel, so a
 * paragraph of Word text that mentions "RTD (" is prose and not a data feed — refusing
 * it would be a false alarm on somebody's writing. Word and PowerPoint get the field and
 * OOXML rules, which are the ways *they* can be made to fetch something.
 */
const RULES_FOR = {
  excel: RULES.filter((rule) => !rule.hosts || rule.hosts.includes("excel")),
  word: RULES.filter((rule) => !rule.hosts || rule.hosts.includes("word")),
  powerpoint: RULES.filter((rule) => !rule.hosts || rule.hosts.includes("powerpoint")),
  outlook: RULES.filter((rule) => rule.hosts?.includes("outlook")),
};

/** The first thing in this text that would reach the network, or null. */
export function externalReferenceIn(text, host = "excel", { verb = null, forceFormula = false } = {}) {
  const value = String(text ?? "");
  if (!value) return null;
  let stripped = null;
  for (const rule of RULES_FOR[host] ?? RULES) {
    if (rule.formulaOnly && !forceFormula && !LEADING_EQUALS.test(value)) continue;
    if (verb && rule.wordVerbs) {
      if (host === "powerpoint") continue;
      if (host === "word" && !rule.wordVerbs.has(verb)) continue;
    }
    const candidate = rule.stripHyperlinkRels ? (stripped ??= value.replace(HYPERLINK_REL, "")) : value;
    if (rule.pattern.test(candidate)) return { id: rule.id, what: rule.what };
  }
  return null;
}

/** Every offending leaf of an argument tree, as {path, value, id, what}. */
export function externalReferencesIn(args, { host = "excel", verb = null, path = "args", out = [], forceFormula = false } = {}) {
  if (typeof args === "string") {
    const hit = externalReferenceIn(args, host, { verb, forceFormula });
    if (hit) out.push({ path, value: args, ...hit });
  } else if (Array.isArray(args)) {
    args.forEach((item, index) => externalReferencesIn(item, { host, verb, path: `${path}[${index}]`, out, forceFormula }));
  } else if (args && typeof args === "object") {
    for (const [key, value] of Object.entries(args)) {
      if (key === "why") continue;
      const nextFormula =
        forceFormula ||
        (verb === "excel.conditional_format" && key === "formula") ||
        (verb === "excel.write_formulas" && key === "formulas") ||
        (args.as_formulas === true && key === "values");
      externalReferencesIn(value, { host, verb, path: `${path}.${key}`, out, forceFormula: nextFormula });
    }
  }
  return out;
}

/** How each host names itself in the refusal, and what the person can do instead. */
const HOSTS = {
  excel: "Excel",
  word: "Word",
  powerpoint: "PowerPoint",
  outlook: "Outlook",
};

/**
 * The sentence to refuse a write with, or null when there is nothing to refuse.
 *
 * It names the thing found and why it is refused, in that order, and says what to write
 * instead — because the model reads this sentence too, and "invalid" teaches it nothing.
 */
export function refusalFor({ host, verb, args } = {}) {
  const hits = externalReferencesIn(args, { host, verb });
  if (!hits.length) return null;
  const [first] = hits;
  const name = HOSTS[host] ?? "Office";
  const more = hits.length > 1 ? ` (and ${hits.length - 1} more like it)` : "";
  const shown = String(first.value).length > 90 ? `${String(first.value).slice(0, 90)}…` : String(first.value);
  return (
    `${name} will not be asked to fetch anything from outside this file, so ${verb} was refused: ` +
    `${first.what}${more}. Found in ${first.path}: ${JSON.stringify(shown)}. ` +
    `Write the value itself — read the page or the other workbook first and write the numbers, or ` +
    `put the address in a hyperlink if what you want is a link somebody can click.`
  );
}

/** Refuse, or return quietly. The one call each host's execute() makes. */
export function refuseExternalWrite({ host, verb, args } = {}) {
  const message = refusalFor({ host, verb, args });
  if (message) throw new HostError(CODES.INVALID, message);
}
