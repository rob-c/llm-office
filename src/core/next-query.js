// Mid-workflow next-query engine: turn-n follow-up suggestions, inline ghost-text
// query completion, and the `/` slash-command palette for bundled Office skills.
//
// Everything here is pure JS and runs locally with zero extra API calls. When a model
// appends an optional `<next_steps>` block to its reply, we strip it from the visible
// markdown and merge those domain-specific follow-ups ahead of deterministic workflow
// transitions derived from the tools just executed on this document.

const NEXT_STEPS_BLOCK = /<next_steps>\s*([\s\S]*?)\s*<\/next_steps>/i;
const NEXT_STEPS_OPEN = /<next_steps>[\s\S]*$/i;

function normaliseHost(host) {
  if (!host) return null;
  const h = String(host).toLowerCase();
  return h === "ppt" ? "powerpoint" : h;
}

function clip(text, max = 140) {
  const clean = String(text ?? "").replace(/\s+/g, " ").trim();
  if (!clean) return "";
  return clean.length > max ? `${clean.slice(0, max - 1).trimEnd()}…` : clean;
}

const TRAILING_STOP = new Set([
  "a", "about", "above", "across", "additional", "after", "against", "all", "an",
  "and", "another", "any", "around", "as", "at", "before", "below", "better",
  "between", "both", "by", "cleaner", "clearer", "current", "during", "each",
  "easier", "entire", "every", "existing", "faster", "for", "from", "further",
  "in", "into", "its", "more", "multiple", "my", "new", "of", "on", "or", "other",
  "our", "over", "pending", "remaining", "selected", "several", "some", "specific",
  "that", "the", "their", "these", "this", "those", "through", "to", "toward",
  "towards", "under", "updated", "via", "when", "where", "which", "with",
  "within", "without", "your",
]);

const ING_NOUNS = new Set([
  "banding", "charting", "formatting", "heading", "mapping", "meeting",
  "padding", "pricing", "ranking", "shading", "spacing", "styling", "tracking",
]);

const TRAILING_INFINITIVE = new Set([
  "add", "apply", "avoid", "be", "build", "check", "compare", "confirm", "create",
  "do", "edit", "ensure", "find", "format", "get", "have", "highlight", "improve",
  "keep", "make", "match", "optimize", "prevent", "review", "run", "see", "set",
  "show", "summarize", "update", "use", "verify", "view",
]);

function isDanglingTail(picked) {
  const last = picked[picked.length - 1].toLowerCase();
  if (TRAILING_STOP.has(last)) return true;
  if (/^[a-z]{4,}ing$/.test(last) && !ING_NOUNS.has(last)) return true;
  return picked.length > 2 && picked[picked.length - 2].toLowerCase() === "to" && TRAILING_INFINITIVE.has(last);
}

function cleanStep(text) {
  return text
    .trim()
    .replace(/^(?:(?:[-*•]|\d+[.)])\s*)+/, "")
    .replace(/^\[\s*(?:\\?["'`])+|(?:\\?["'`])+\s*,?\s*\]$/g, "")
    .replace(/^\[(?=[^\]]*$)/, "")
    .replace(/^\\?["'`]+|\\?["'`]+,?\s*\]?$/g, "")
    .trim();
}

function shortLabel(prompt) {
  const clean = String(prompt)
    .trim()
    .replace(/^\/+/, "")
    .replace(/^(?:(?:[-*•]|\d+[.)])\s*)+/, "")
    .trim();
  const firstClause = clean.split(/(?:[.;:–—]\s+|\s+[–—]\s+)/)[0].trim();
  const words = firstClause.split(/\s+/);
  if (words.length <= 5 && firstClause.length <= 32) return firstClause;
  const picked = [];
  let len = 0;
  for (const word of words) {
    const nextLen = len ? len + 1 + word.length : word.length;
    if (picked.length >= 2 && (picked.length >= 6 || nextLen > 32)) break;
    picked.push(word);
    len = nextLen;
  }
  while (picked.length > 1 && isDanglingTail(picked)) {
    picked.pop();
  }
  return picked.join(" ").replace(/\s*\([^)]*$/, "").replace(/[,:;]+$/, "");
}

function normaliseKey(text) {
  return String(text ?? "").toLowerCase().replace(/[^a-z0-9]+/g, " ").trim();
}

/**
 * Strip a partial or complete trailing `<next_steps>` tag while streaming so raw tags
 * never flicker into the visible assistant bubble.
 */
export function stripStreamingNextSteps(text) {
  const raw = String(text ?? "");
  const idx = raw.search(/<next_steps\b/i);
  if (idx !== -1) return raw.slice(0, idx).trimEnd();
  // Also hide an incomplete opening tag at the very tail, e.g. "<next_st".
  const partial = raw.match(/<(?:n(?:e(?:x(?:t(?:_(?:s(?:t(?:e(?:p(?:s)?)?)?)?)?)?)?)?)?)?$/i);
  if (partial && partial[0].length >= 2) return raw.slice(0, raw.length - partial[0].length);
  return raw;
}

/**
 * Extract an optional trailing `<next_steps>` block from a finished assistant message.
 * Accepts either a JSON string array or newline-separated bullets.
 */
export function parseNextSteps(text) {
  const raw = String(text ?? "");
  const match = NEXT_STEPS_BLOCK.exec(raw);
  if (!match) {
    return { cleanText: raw.replace(NEXT_STEPS_OPEN, "").trimEnd(), suggestions: [] };
  }
  const before = raw.slice(0, match.index).trimEnd();
  const after = raw.slice(match.index + match[0].length).trimStart();
  const cleanText = before && after ? `${before}\n\n${after}` : before || after;
  const inner = match[1].trim().replace(/^```[a-z0-9_-]*\s*/i, "").replace(/\s*```$/, "").trim();
  let items = [];
  if (inner.startsWith("[")) {
    try {
      const parsed = JSON.parse(inner);
      if (Array.isArray(parsed)) items = parsed.map((x) => (typeof x === "string" ? x : x?.prompt ?? x?.text ?? ""));
    } catch {
      /* fall back to quoted / line parsing */
    }
  }
  if (!items.length) {
    const quoted = [];
    if (inner.startsWith("[")) {
      for (const m of inner.matchAll(/"((?:[^"\\]|\\.)+)"(\s*:)?/g)) {
        if (m[2]) continue;
        quoted.push(m[1].replace(/\\(["\\/])/g, "$1"));
      }
    }
    items = quoted.length ? quoted : inner.split(/\r?\n/).filter(Boolean);
  }
  const suggestions = [];
  const seen = new Set();
  for (const rawItem of items) {
    const prompt = clip(cleanStep(rawItem), 140);
    const key = normaliseKey(prompt);
    if (!prompt || prompt.length < 6 || seen.has(key)) continue;
    seen.add(key);
    suggestions.push({ label: shortLabel(prompt), prompt, source: "model" });
    if (suggestions.length >= 3) break;
  }
  return { cleanText, suggestions };
}

function lastActionOf(actions, names) {
  const set = new Set(names);
  for (let i = actions.length - 1; i >= 0; i -= 1) {
    if (set.has(actions[i]?.name)) return actions[i];
  }
  return null;
}

function targetRef(action) {
  const a = action?.args ?? {};
  const sheet = a.sheet ? String(a.sheet) : "";
  const addr = a.address ? String(a.address) : a.source ? String(a.source) : "";
  if (sheet && addr) return addr.includes("!") ? addr : `${sheet}!${addr}`;
  return addr || sheet || "";
}

function workflowSuggestions({ host, actions = [], selection = null, turnCount = 0, supportedVerbs = null }) {
  const h = normaliseHost(host);
  const names = new Set(actions.map((a) => a?.name).filter(Boolean));
  const out = [];
  const add = (label, prompt, source = "workflow") => out.push({ label, prompt, source });
  const supports = (verb) => !Array.isArray(supportedVerbs) || supportedVerbs.length === 0 || supportedVerbs.includes(verb);

  if (h === "excel") {
    const wrote = lastActionOf(actions, ["excel.write_range", "excel.write_formulas", "excel.append_rows"]);
    const profiled = lastActionOf(actions, ["excel.summarize_column"]);
    const audited = lastActionOf(actions, ["excel.inspect_formulas", "excel.find_errors", "excel.trace"]);
    const charted = lastActionOf(actions, ["excel.create_chart", "excel.configure_chart"]);
    const tabled = lastActionOf(actions, ["excel.create_table", "excel.insert_table_column"]);
    const pivoted = lastActionOf(actions, ["excel.create_pivot", "excel.update_pivot"]);
    const read = lastActionOf(actions, ["excel.read_range", "excel.read_table", "excel.get_selection", "excel.snapshot"]);

    if (audited) {
      const ref = targetRef(audited);
      add("Fix flagged errors", `Fix the formula errors and issues just found${ref ? ` on ${ref}` : ""} and explain each root cause`);
      add("Color-code inputs", `Apply blue font to hardcoded inputs and black to formulas${ref ? ` in ${ref}` : ""}`);
      add("Profile data", `Summarize and profile every column${audited.args?.sheet ? ` on ${audited.args.sheet}` : ""}`);
    } else if (wrote) {
      const hasRange = Boolean(wrote.args?.address || wrote.args?.source);
      const ref = targetRef(wrote);
      const sheet = wrote.args?.sheet ? ` on ${wrote.args.sheet}` : "";
      const target = hasRange ? ref : `this table${sheet}`;
      if (!charted && supports("excel.create_chart")) add("Add chart", `Create a clean chart visualizing ${target}`);
      if (!names.has("excel.set_borders") && !names.has("excel.format_range")) {
        add("Format & borders", `Style ${hasRange ? ref : `this range${sheet}`} with bold headers, number formats, autofit columns, and accounting borders`);
      }
      add("Audit formulas", `Inspect formulas and check for errors${sheet}`);
      add("Profile columns", `Summarize column statistics (min, median, mean, stdev, missing)${sheet}`);
    } else if (profiled) {
      const sheet = profiled.args?.sheet ? ` on ${profiled.args.sheet}` : "";
      if (supports("excel.conditional_format")) add("Flag outliers", `Highlight outliers and top/bottom 10% values with conditional formatting${sheet}`);
      add("Build KPI summary", `Create a clean KPI summary table and chart${sheet}`);
      add("Audit formulas", `Check formulas and hardcoded overrides${sheet}`);
    } else if (tabled) {
      const tbl = tabled.args?.table ? ` ${tabled.args.table}` : "";
      add("Add totals row", `Turn on the totals row and apply clean banded styling to table${tbl}`);
      if (supports("excel.create_pivot")) add("Create pivot table", `Build a pivot table summarizing table${tbl}`);
      if (supports("excel.create_chart")) add("Add chart", `Create a chart from table${tbl}`);
    } else if (pivoted) {
      if (supports("excel.create_slicer")) add("Add slicer", "Add an interactive slicer for this pivot table");
      if (supports("excel.create_chart")) add("Chart pivot", "Create a chart visualizing the pivot summary");
      if (supports("excel.set_page_setup")) add("Prep for print", "Configure landscape fit-to-1-page print layout for this sheet");
    } else if (charted) {
      const sheet = charted.args?.sheet ? ` on ${charted.args.sheet}` : "";
      add("Expand dashboard", `Add KPI callouts and arrange a polished executive dashboard${sheet}`);
      if (supports("excel.set_page_setup")) add("Prep for print", `Set landscape fit-to-1-page print layout with gridlines off${sheet}`);
      add("Audit formulas", `Run a formula audit to verify every number behind the chart`);
    } else if (read || turnCount > 0) {
      const ref = selection?.label || targetRef(read);
      add("Profile data", `Profile every column${ref ? ` in ${ref}` : ""} with min, median, mean, stdev, and missing counts`);
      add("Audit formulas", `Inspect formulas${ref ? ` in ${ref}` : ""} for errors, volatile functions, and hardcoded numbers`);
      if (supports("excel.create_chart")) add("Summarize & chart", `Build a summary table with live formulas and a chart${ref ? ` from ${ref}` : ""}`);
    } else {
      const sel = selection?.label;
      add("Profile sheet", sel ? `Profile the selected range ${sel} and highlight anomalies` : "Profile every column on the active sheet with key statistics", "starter");
      add("Audit formulas", "Inspect formulas on this sheet for errors, volatile functions, and hardcoded values", "starter");
      add("Build summary", sel ? `Summarize ${sel} with live formulas, formatting, and a chart` : "Summarize the active sheet into a formatted KPI table and chart", "starter");
    }
  } else if (h === "word") {
    const audited = lastActionOf(actions, ["word.document_audit"]);
    const edited = lastActionOf(actions, ["word.insert_text", "word.append_paragraphs", "word.apply_redline_diff", "word.replace_paragraph", "word.insert_heading", "word.insert_ooxml"]);
    const tabled = lastActionOf(actions, ["word.insert_table", "word.style_table"]);
    const reviewed = lastActionOf(actions, ["word.list_tracked_changes", "word.list_comments"]);

    if (audited) {
      add("Tighten prose", "Tighten the flagged long sentences and replace any TODO placeholders");
      add("Executive summary", "Insert a concise 3-bullet executive summary at the top of the document");
      add("Polish headings", "Apply cohesive heading styles and consistent paragraph spacing throughout");
    } else if (tabled) {
      add("Style table", "Apply header shading, clean borders, and readable column widths to the table");
      add("Add takeaways", "Add a brief key-takeaways paragraph right below the table");
      if (supports("word.document_audit")) add("Audit document", "Run a full document audit for structure, long sentences, and placeholders");
    } else if (reviewed) {
      add("Summarize review", "Summarize all open comments and tracked changes grouped by section");
      add("Draft replies", "Draft concise responses for each open comment");
    } else if (edited || turnCount > 0) {
      if (supports("word.document_audit")) add("Audit document", "Run a document audit to check heading hierarchy, long sentences, and placeholders");
      add("Redline copy-edit", "Turn on Track Changes and copy-edit for clarity and conciseness");
      add("Add summary", "Add an executive summary section at the top of the document");
    } else {
      const sel = selection?.label;
      if (supports("word.document_audit")) add("Audit document", "Run a full document audit for structure, long sentences, and TODO placeholders", "starter");
      add("Polish prose", sel ? `Copy-edit the selected text (${sel}) for clarity and flow` : "Improve clarity and conciseness while preserving my tone", "starter");
      if (supports("word.list_comments") || supports("word.list_tracked_changes")) {
        add("Review redlines", "Summarize all open comments and tracked changes in this document", "starter");
      }
    }
  } else if (h === "powerpoint") {
    const audited = lastActionOf(actions, ["ppt.deck_audit"]);
    const built = lastActionOf(actions, ["ppt.add_slide", "ppt.add_callout_card", "ppt.add_chart", "ppt.add_shape", "ppt.add_table"]);
    const canNotes = supports("ppt.set_notes");

    if (audited) {
      add("Fix layout issues", "Fix overlapping shapes, align elements cleanly, and trim overly dense slides");
      if (canNotes) add("Add speaker notes", "Write concise 3-bullet presenter speaker notes for every slide missing them");
      add("Polish typography", "Standardize fonts, visual hierarchy, and callout card styling across the deck");
    } else if (built || turnCount > 0) {
      if (supports("ppt.deck_audit")) add("Audit deck", "Run a deck audit to check for overlapping shapes, dense slides, and layout issues");
      if (supports("ppt.align_shapes")) add("Align shapes", "Align and evenly distribute shapes on the current slide");
      if (canNotes) add("Add speaker notes", "Add concise presenter speaker notes to the slides we just updated");
      else add("Polish typography", "Standardize title and body typography across the deck");
    } else {
      if (supports("ppt.deck_audit")) add("Audit deck", "Run a full deck audit for layout overlaps, text density, and untitled slides", "starter");
      if (supports("ppt.add_callout_card") || supports("ppt.add_card_grid")) add("Add KPI slide", "Add an executive KPI summary slide with 3 styled callout cards", "starter");
      if (canNotes) add("Speaker notes", "Write crisp 3-bullet speaker notes for slides that currently have none", "starter");
      else add("Check theme", "Inspect the deck theme and summarize slide layouts and colors", "starter");
    }
  } else if (h === "outlook") {
    const readMsg = lastActionOf(actions, ["outlook.read_message", "outlook.read_appointment", "outlook.read_draft"]);
    const audited = lastActionOf(actions, ["outlook.draft_audit"]);
    if (audited) {
      add("Polish draft", "Tighten the draft for clarity, fix any flagged issues, and keep my tone");
      add("Shorten email", "Make this draft 40% shorter with clear bullet action items");
    } else if (readMsg || turnCount > 0) {
      add("Draft reply", "Draft a concise, polite reply addressing every question in this email");
      add("Extract actions", "List all action items, owners, and deadlines from this thread");
      add("Schedule follow-up", "Open a pre-filled calendar meeting draft for the follow-up discussed here");
    } else {
      add("Triage & summarize", "Summarize this email/meeting, key decisions, and my action items", "starter");
      add("Draft reply", "Open a concise, professional reply draft to this message", "starter");
      add("Audit draft", "Check my current draft for missing attachments, TODOs, and tone", "starter");
    }
  } else {
    add("Summarize", "Summarize the key points concisely", "starter");
    add("Next steps", "Suggest concrete next steps with priorities", "starter");
  }

  return out;
}

/**
 * Produce up to 3–4 context-aware next-query chips for the user at turn n.
 * Model-emitted follow-ups come first, topped up with workflow transitions.
 */
export function suggestNextQueries({
  host = null,
  actions = [],
  pendingCount = 0,
  modelSuggestions = [],
  selection = null,
  lastUserPrompt = "",
  turnCount = 0,
  supportedVerbs = null,
  limit = 3,
} = {}) {
  const merged = [];
  const seen = new Set();
  const lastKey = normaliseKey(lastUserPrompt);

  const push = (item) => {
    const prompt = clip(item?.prompt, 140);
    const key = normaliseKey(prompt);
    if (!prompt || !key || key === lastKey || seen.has(key)) return;
    seen.add(key);
    merged.push({
      label: item.label ? clip(item.label, 34) : shortLabel(prompt),
      prompt,
      source: item.source,
    });
  };

  const h = normaliseHost(host);
  const hideNotes = h === "powerpoint" && Array.isArray(supportedVerbs) && supportedVerbs.length > 0 && !supportedVerbs.includes("ppt.set_notes");
  for (const s of modelSuggestions ?? []) {
    const text = `${s?.label ?? ""} ${s?.prompt ?? ""}`;
    if (hideNotes && /\bspeaker\s+notes\b/i.test(text)) continue;
    if (pendingCount === 0 && /\b(review|apply|confirm|approve|discard)\b.*\b(pending|queued)\b/i.test(text)) continue;
    push({ ...s, source: "model" });
  }
  if (pendingCount > 0 && merged.length < limit) {
    push({
      label: "Explain queued diff",
      prompt: "Walk me through the queued changes and any risks before I apply them",
      source: "workflow",
    });
  }
  for (const s of workflowSuggestions({ host, actions, selection, turnCount, supportedVerbs })) {
    if (merged.length >= limit) break;
    push(s);
  }
  return merged.slice(0, limit);
}

const SHORT_CMD = {
  "excel-comment-review": "comments",
  "excel-dashboard-builder": "dashboard",
  "excel-data-cleanup": "cleanup",
  "excel-data-profiler": "profile",
  "excel-formula-debug": "debug",
  "excel-model-audit": "audit",
  "excel-pivot-studio": "pivot",
  "excel-publish-prep": "publish",
  "excel-scenario": "scenario",
  "excel-sensitivity-table": "sensitivity",
  "excel-to-word-report": "report",
  "excel-variance-reconcile": "reconcile",
  "word-academic-polish": "polish",
  "word-comment-triage": "word-comments",
  "word-executive-brief": "exec-brief",
  "word-layout-polish": "layout",
  "word-plain-english": "plain",
  "word-redline-summary": "redline",
  "word-template-fill": "fill-template",
  "ppt-brand-restyle": "restyle",
  "ppt-deck-outline": "outline",
  "ppt-diagram-builder": "diagram",
  "ppt-slide-surgery": "condense",
  "ppt-speaker-notes": "notes",
  "ppt-visual-polish": "visual-polish",
  "outlook-followup-radar": "followup",
  "outlook-meeting-prep": "meeting-prep",
  "outlook-polish": "polish-email",
  "outlook-reply": "reply",
  "outlook-schedule": "schedule",
  "outlook-triage": "triage",
};

/** Build the `/` command palette entries from user custom skills, bundled host skills, and quick built-ins. */
export function slashCommandsFor(host, skills = [], customSkills = [], options = {}) {
  const h = normaliseHost(host);
  const out = [];
  const seen = new Set();
  for (const custom of customSkills ?? []) {
    if (!custom?.command || !custom?.prompt) continue;
    if (Array.isArray(custom.hosts) && custom.hosts.length && h && !custom.hosts.some((x) => normaliseHost(x) === h)) continue;
    const slug = String(custom.command).replace(/^\/+/, "").toLowerCase();
    if (!slug || seen.has(slug)) continue;
    seen.add(slug);
    out.push({
      command: `/${slug}`,
      skill: null,
      custom: true,
      title: custom.title || slug.replace(/-/g, " "),
      description: clip(custom.prompt, 84),
      prompt: custom.prompt,
    });
  }
  for (const skill of skills ?? []) {
    const slug = SHORT_CMD[skill.name] ?? String(skill.name ?? "").replace(/^(excel|word|ppt|outlook)-/, "");
    if (!slug || seen.has(slug)) continue;
    seen.add(slug);
    out.push({
      command: `/${slug}`,
      skill: skill.name,
      title: skill.name.replace(/-/g, " "),
      description: clip(skill.description || `Run the ${skill.name} playbook`, 84),
      prompt: `Load and follow the ${skill.name} skill for this document.`,
    });
  }
  if (h === "word" && !seen.has("doc-audit")) {
    out.unshift({
      command: "/doc-audit",
      skill: null,
      title: "Document audit",
      description: "Check headings, long sentences, passive phrasing, and TODO placeholders",
      prompt: "Run a full word.document_audit and list the highest-impact improvements.",
    });
  }
  if (h === "powerpoint" && !seen.has("deck-audit")) {
    const supported = options?.supportedVerbs;
    const canNotes = Array.isArray(supported) && supported.length > 0
      ? supported.includes("ppt.get_notes") || supported.includes("ppt.set_notes")
      : !(Array.isArray(skills) && skills.length > 0) || skills.some((s) => s?.name === "ppt-speaker-notes");
    out.unshift({
      command: "/deck-audit",
      skill: null,
      title: "Deck audit",
      description: canNotes
        ? "Check overlapping shapes, dense slides, and missing speaker notes"
        : "Check overlapping shapes, dense slides, untitled slides, and placeholder text",
      prompt: canNotes
        ? "Run ppt.deck_audit across the presentation and prioritize layout and notes fixes."
        : "Run ppt.deck_audit across the presentation and prioritize layout and content fixes.",
    });
  }
  if (h === "outlook") {
    for (const builtin of [
      { slug: "triage", title: "Triage & action items", description: "Summarize this email/meeting, decisions, and deadlines", prompt: "Read the open email or appointment and summarize the key points, decisions, and action items with deadlines." },
      { slug: "reply", title: "Draft reply", description: "Open a concise pre-filled reply draft for review", prompt: "Read this email and open a concise, polite reply draft addressing every question." },
      { slug: "schedule", title: "Draft follow-up meeting", description: "Turn discussed times and agenda into a calendar invite draft", prompt: "Extract the proposed attendees, subject, and agenda from this email and open a calendar meeting draft." },
      { slug: "polish-email", title: "Audit & polish draft", description: "Check missing attachments, TODOs, tone, and external recipients", prompt: "Run outlook.draft_audit on my current draft and suggest concrete improvements." },
    ]) {
      if (seen.has(builtin.slug)) continue;
      seen.add(builtin.slug);
      out.push({ command: `/${builtin.slug}`, skill: null, title: builtin.title, description: builtin.description, prompt: builtin.prompt });
    }
  }
  return out;
}

/** Detect an active `/command` token at the start of the composer. */
export function slashAtCaret(text, caret) {
  const raw = String(text ?? "");
  const pos = Number.isInteger(caret) ? caret : raw.length;
  const before = raw.slice(0, pos);
  const match = /^\/([a-z0-9_-]*)$/i.exec(before);
  if (!match) return null;
  return { start: 0, end: pos, query: match[1].toLowerCase() };
}

/**
 * Expand a leading `/command` (bare or followed by free-text arguments) into its full
 * prompt and optional bundled skill name so `/reconcile Q1 vs Budget` works identically
 * to `/reconcile`.
 */
export function expandSlashInput(rawInput, slashCommands = []) {
  const trimmed = String(rawInput ?? "").trim();
  const match = /^(\/[a-z0-9_-]+)(?:\s+([\s\S]+))?$/i.exec(trimmed);
  if (!match) return { matched: false, command: null, skillName: null, prompt: trimmed, args: "" };
  const token = match[1].toLowerCase();
  const args = (match[2] ?? "").trim();
  const cmd = (slashCommands ?? []).find((c) => String(c.command ?? "").toLowerCase() === token);
  if (!cmd) return { matched: false, command: null, skillName: null, prompt: trimmed, args: "" };
  const prompt = args ? `${cmd.prompt}\n\nUser details: ${args}` : cmd.prompt;
  return { matched: true, command: cmd, skillName: cmd.skill || null, prompt, args };
}

/** Filter slash commands by query substring. */
export function filterSlashCommands(commands, query = "", limit = 8) {
  const q = String(query ?? "").trim().toLowerCase();
  const list = Array.isArray(commands) ? commands : [];
  if (!q) return list.slice(0, limit);
  const scored = list
    .map((cmd) => {
      const c = cmd.command.slice(1).toLowerCase();
      const hay = `${c} ${cmd.title} ${cmd.description}`.toLowerCase();
      if (!hay.includes(q)) return null;
      const rank = c.startsWith(q) ? 0 : cmd.title.toLowerCase().startsWith(q) ? 1 : 2;
      return { cmd, rank };
    })
    .filter(Boolean)
    .sort((a, b) => a.rank - b.rank || a.cmd.command.localeCompare(b.cmd.command));
  return scored.slice(0, limit).map((x) => x.cmd);
}

/**
 * Compute inline ghost-text query completion for the composer.
 * - When the composer is empty at turn n (>0) and suggestions exist, offer the #1 next step.
 * - When typing a `/command`, offer the top matching slash command.
 * - When typing free text (>=2 chars, single line), prefix-match against turn-n suggestions,
 *   recent prompt history, and slash-command prompts.
 */
export function completeQuery({
  draft = "",
  suggestions = [],
  slashCommands = [],
  history = [],
  turnCount = 0,
} = {}) {
  const raw = String(draft ?? "");
  if (raw.includes("\n")) return null;

  // Empty composer on turn n+: propose the #1 predicted follow-up right in ghost text.
  if (!raw) {
    if (turnCount > 0 && suggestions.length) {
      const top = suggestions[0];
      return { full: top.prompt, suffix: top.prompt, source: top.source ?? "workflow" };
    }
    return null;
  }

  // Slash command completion.
  if (raw.startsWith("/") && !raw.includes(" ")) {
    const q = raw.slice(1).toLowerCase();
    const match = filterSlashCommands(slashCommands, q, 1)[0];
    if (match && match.command.toLowerCase().startsWith(raw.toLowerCase()) && match.command.length > raw.length) {
      return {
        full: match.prompt,
        suffix: match.command.slice(raw.length),
        command: match.command,
        source: "slash",
      };
    }
    return null;
  }

  if (raw.length < 2) return null;
  const lower = raw.toLowerCase();

  const candidates = [
    ...suggestions.map((s) => ({ text: s.prompt, source: s.source ?? "workflow" })),
    ...[...history].reverse().map((text) => ({ text: String(text ?? ""), source: "history" })),
    ...slashCommands.map((c) => ({ text: c.prompt, source: "skill" })),
  ];

  for (const cand of candidates) {
    const full = String(cand.text ?? "").trim();
    if (!full || full.length <= raw.length) continue;
    if (full.toLowerCase().startsWith(lower)) {
      return {
        full: raw + full.slice(raw.length),
        suffix: full.slice(raw.length),
        source: cand.source,
      };
    }
  }
  return null;
}

/** Accept one word from a ghost-text suffix (for Right-Arrow partial acceptance). */
export function nextWordOf(suffix) {
  const match = /^(\s*\S+\s?)/.exec(String(suffix ?? ""));
  return match ? match[1] : String(suffix ?? "");
}
