// The action catalogue: one entry per verb.
//
// This file is the single source of truth for:
//   · the tool list handed to the model (OpenAI function format),
//   · the risk class the policy engine uses to decide ask / apply / refuse,
//   · the string the review card shows before anything is applied,
//   · the MCP annotations an external agent sees.
//
// Host modules implement `execute(verb, args)`; they never define a verb the
// catalogue does not have, and test/catalogue.test.mjs fails if they disagree.
//
// This module is the registry and the verbs every host shares. Each host's own verbs
// are in hosts/<host>/verbs.js and register themselves here when that adapter loads, so
// a pane carries one host's catalogue, not three. core/catalogue.js is all of them.

import { HostError, CODES } from "./errors.js";

/** Kept in step with core/vision.js; the schema text needs a number. */
export const MAX_WIDTH_HINT = 1024;

export const RISK = {
  READ: "read",
  ADDITIVE: "additive",
  OVERWRITE: "overwrite",
  STRUCTURAL: "structural",
  DESTRUCTIVE: "destructive",
};

export const S = {
  sheet: { type: "string", description: "Worksheet name. Omit to use the active sheet." },
  address: { type: "string", description: "A1 range such as B2:D20. Omit for the used range." },
  values: {
    type: "array",
    description: "Rows of cells, a 2-D array: [[1,2],[3,4]] is two rows of two cells.",
    items: { type: "array", description: "One row, left to right.", items: {} },
  },
  index: { type: "integer", description: "Zero-based index." },
  text: { type: "string" },
};

export const clip = (s, n = 60) => {
  const t = String(s ?? "").replace(/\s+/g, " ").trim();
  return t.length > n ? `${t.slice(0, n)}…` : t;
};
export const grid = (values) => {
  if (!Array.isArray(values)) return "1 cell";
  const rows = values.length;
  let cols = 0;
  for (const r of values) {
    const len = Array.isArray(r) ? r.length : 1;
    if (len > cols) cols = len;
  }
  return `${rows}×${cols}`;
};

/**
 * Strict boolean argument parser: real booleans, common stringified booleans ("true"/"false",
 * "yes"/"no", "1"/"0"), and 1/0 are accepted; undefined/null/""/whitespace mean "not provided"; anything
 * else is refused instead of silently turning on via truthiness (`Boolean("false") === true`).
 */
export function asBoolean(value, name = "value") {
  if (value === undefined || value === null || (typeof value === "string" && !value.trim())) return undefined;
  if (typeof value === "boolean") return value;
  if (typeof value === "string") {
    const t = value.trim().toLowerCase();
    if (t === "true" || t === "yes" || t === "1") return true;
    if (t === "false" || t === "no" || t === "0") return false;
  }
  if (value === 1 || value === 0) return Boolean(value);
  throw new HostError(CODES.INVALID, `${name} is true or false, and “${clip(value, 20)}” is neither`);
}

/** @type {Record<string, object>} */
const RAW = {};

/** Add a verb to the catalogue. */
export function def(host, name, spec) {
  const key = `${host}.${name}`;
  RAW[key] = { host, name: key, ...spec };
  return key;
}

// ───────────────────────────────────────────────────────────── meta-tools

def("meta", "skills_list", {
  risk: RISK.READ,
  description: "List installed skills (name and one-line description only).",
  parameters: {},
  preview: () => "List skills",
});

def("meta", "skills_load", {
  risk: RISK.READ,
  description: "Load a skill's full instructions into context.",
  parameters: { name: { type: "string" } },
  required: ["name"],
  preview: (a) => `Load skill ${a.name}`,
});

def("meta", "skills_suggest", {
  risk: RISK.READ,
  description: "Ask which of the installed skills fits a request before doing it: pass the person's words and get the best matches with a reason.",
  parameters: {
    request: { type: "string", description: "What the person asked for, in their own words." },
    host: { type: "string", enum: ["excel", "word", "powerpoint", "outlook"], description: "The host you are working in." },
  },
  required: ["request"],
  preview: (a) => `Look for a skill for ${a.request}`,
});

def("meta", "ask_person", {
  risk: RISK.READ,
  // Not gated and not destructive: it changes nothing. But it blocks until a person answers,
  // so it is the one verb whose whole point is to stop and wait.
  description:
    "Ask the person a question and wait for the answer, in the pane they are looking at. Use it instead of guessing which sheet, which range, which of two readings of a date, or whether to go ahead — never for a question you could answer by reading the document.",
  parameters: {
    question: { type: "string", description: "The question, in one sentence, with the options if there are options." },
    options: { type: "array", items: { type: "string" }, description: "At most four short answers. The person can always type their own instead." },
    detail: { type: "string", description: "Why you are asking: what you found that makes it a real choice." },
    danger: { type: "boolean", description: "True when a yes means something that cannot be undone." },
  },
  required: ["question"],
  preview: (a) => `Ask: ${clip(a.question, 48)}`,
});

def("meta", "lookup_api", {
  risk: RISK.READ,
  description: "Look up an Office.js API signature before using it. Search by API name, host, or a task word ('hide rows', 'track changes').",
  parameters: {
    query: { type: "string", description: "API name or task words." },
    host: { type: "string", enum: ["Excel", "Word", "PowerPoint"] },
  },
  required: ["query"],
  preview: (a) => `Look up ${a.query}`,
});

def("meta", "changeset_preview", {
  risk: RISK.READ,
  description: "Show the pending changes the user will be asked to apply.",
  parameters: {},
  preview: () => "Show the pending changes",
});

def("meta", "plan", {
  risk: RISK.READ,
  description: "State what you are about to do, before doing it. Call this first when the request will change the document.",
  parameters: {
    steps: {
      type: "array",
      items: { type: "object" },
      description: "One entry per intended action: { what: string, verb?: string, where?: string, estimate?: string }",
    },
    assumptions: { type: "array", items: { type: "string" } },
    risks: { type: "array", items: { type: "string" } },
  },
  required: ["steps"],
  preview: (a) => `Plan: ${(a.steps ?? []).length} step(s)`,
});

def("meta", "execute_officejs", {
  risk: RISK.DESTRUCTIVE,
  reversible: false,
  gated: true,
  description: "Gated escape hatch. Disabled unless the user enables advanced mode.",
  parameters: { code: { type: "string" } },
  required: ["code"],
  preview: (a) => `Run ${String(a.code ?? "").length} characters of Office.js`,
});

export const VERBS = RAW;

/** Every verb registered so far: each host's in catalogue order, the meta-tools last. */
export function verbNames() {
  const names = Object.keys(VERBS);
  return [...names.filter((n) => VERBS[n].host !== "meta"), ...names.filter((n) => VERBS[n].host === "meta")];
}

/** The catalogue's short host name → the adapter's `kind`. */
export function hostKind(host) {
  return host === "ppt" ? "powerpoint" : host;
}

/** Verbs for one host, in catalogue order. Accepts either name for PowerPoint. */
export function verbsFor(host) {
  return verbNames().filter((n) => VERBS[n].host === host || hostKind(VERBS[n].host) === host);
}

/**
 * The tool list handed to the model. Two filters apply:
 *   · `supported` — the verbs this Office build can actually run (host gates on
 *     requirement sets), and
 *   · `allowExecuteJs` — the escape hatch is never offered to the model unless
 *     the user turned it on.
 */
export function toolDefinitions({ supported = null, allowExecuteJs = false } = {}) {
  return verbNames().filter((n) => {
    const v = VERBS[n];
    if (v.gated && !allowExecuteJs) return false;
    if (v.host === "meta") return true;
    return supported == null || supported.includes(n);
  }).map((n) => {
    const v = VERBS[n];
    // Anything that changes the document is asked to say why (docs/11 §1): the sentence
    // is the first thing on the review card, and the user approves a reason, not a verb.
    const mutates = v.host !== "meta" && v.risk !== RISK.READ;
    return {
      type: "function",
      function: {
        name: n,
        description: v.description,
        parameters: {
          type: "object",
          properties: mutates ? { ...v.parameters, why: WHY } : v.parameters,
          required: v.required ?? [],
        },
      },
    };
  });
}

const WHY = {
  type: "string",
  description: "One short sentence (140 characters at most) telling the user why you are making this change. Shown on the review card.",
};

/** MCP annotations — see docs/03 §3.2. Wrong annotations hide tools in some clients. */
export function annotations(verb) {
  const v = VERBS[verb];
  if (!v) return null;
  const read = v.risk === RISK.READ;
  return {
    readOnlyHint: read,
    destructiveHint: v.risk === RISK.DESTRUCTIVE || v.risk === RISK.OVERWRITE,
    idempotentHint: read,
    openWorldHint: false,
  };
}

export function isRead(verb) {
  return VERBS[verb]?.risk === RISK.READ;
}

/** True only for host document reads (never meta.* tools like ask_person or skills_load). */
export function readsDocumentContent(verb) {
  const entry = VERBS[verb];
  return Boolean(entry && entry.risk === RISK.READ && entry.host !== "meta");
}

export function describeVerb(verb) {
  return VERBS[verb]?.description ?? "";
}
