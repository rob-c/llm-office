// The pane. Three views — chat, settings, network — powered by the full vendor-neutral
// multi-host Office engine (173 native Excel, Word & PowerPoint verbs + 7 meta-tools +
// 14 bundled skills) and the complete safety stack: four editing modes with timed auto-apply,
// visual diff Review Cards, preflight staleness checks, external-edit drift detection,
// typed destructive confirmation, reversible Undo/Redo, Restore Points, @mentions,
// local image/file attachments, clickable citations, and the runtime Network Guard.
//
// The guard is created before anything else runs, so even a bug in this file cannot make
// an unexpected request: it would be refused by name and shown in the Network panel.

import { runAgent } from "../core/agent.js";
import { fetchApiIndex, formatMatches, searchApi } from "../core/apiIndex.js";
import { Changeset, applyChangeset, createActionRunner, previewForModel } from "../core/changeset.js";
import { linkifyCitations, renderMarkdown } from "../core/citations.js";
import { createLlmClient, UNREACHABLE } from "../core/client.js";
import { filterTargets, findMentions, insightsFor, mentionAtCaret, mentionContext, mentionTargets } from "../core/context-hints.js";
import { contractParagraphs } from "../core/contract.js";
import { gridDiff, gridWarning, wordDiff } from "../core/diff.js";
import { createDocumentState, externalChangeNote, interruptionNote } from "../core/document-state.js";
import { createNetworkGuard } from "../core/guard.js";
import { MODES, modeSummary } from "../core/policy.js";
import { describePreflight, preflight } from "../core/preflight.js";
import { presentChanges } from "../core/present.js";
import { buildSystemPrompt } from "../core/prompt.js";
import { makeRestorePoint } from "../core/restore.js";
import { restoreToPoint } from "../core/restore-flow.js";
import { AUTH_KINDS, DEFAULTS, clearSettings, loadSettings, originOf, saveSettings, validate } from "../core/settings.js";
import { createSkillTools } from "../core/skillTools.js";
import { appendToJournal, describeUndo, markRedone, markReverted, planRedo, planUndo } from "../core/undo.js";
import { VERBS, isRead, toolDefinitions } from "../core/verbs.js";
import { attachmentMessage, imageMessage, resolveAttachment } from "../core/vision.js";
import { armYolo, endedBecause, formatRemaining, tickYolo } from "../core/yolo.js";
import { createAdapterFor, detectHost, gateVerbs, hostLabel } from "../hosts/registry.js";
import { LOGO_MARK_SVG } from "./logo.js";

const AUTH_LABELS = {
  bearer: "Bearer token (Authorization: Bearer …)",
  basic: "Username and password (HTTP basic auth)",
  header: "Custom header",
  none: "No authentication",
};

const MODE_LABELS = {
  "read-only": "Read-only",
  review: "Review changes",
  append: "Append (ask overwrites)",
  yolo: "Auto-apply (ask deletes)",
};

const state = {
  settings: loadSettings(globalThis.localStorage),
  view: "chat",
  transcript: [],
  messages: [],
  streaming: false,
  applying: false,
  abort: null,
  guard: null,
  client: null,
  hostKind: null,
  adapter: null,
  docState: null,
  supportedVerbs: [],
  skills: [],
  mode: "read-only",
  modeUserSet: false,
  yoloArmed: null,
  yoloRemainingMs: 0,
  changeset: new Changeset(),
  beforeCache: new Map(), // changeId -> before values/text for visual diff
  deleteConfirmText: "",
  journal: [],
  restorePoints: [],
  insights: [],
  mentions: [],
  mentionMatches: [],
  mentionRange: null,
  attachments: [], // { name, kind: "image"|"text", mime?, base64?, text? }
  pendingAsk: null,
  officeReady: false,
  /** Work to run once the current view is in the document (focus, listeners). */
  after: [],
};

// ───────────────────────────────────────────────────────────────────────── helpers

/** A DOM element, briefly. `text` is set as text, never as markup. */
function h(tag, attrs = {}, ...children) {
  const node = document.createElement(tag);
  for (const [key, value] of Object.entries(attrs ?? {})) {
    if (value == null || value === false) continue;
    if (key === "class") node.className = value;
    else if (key === "text") node.textContent = String(value);
    else if (key === "html") node.innerHTML = value;
    else if (key.startsWith("on")) node.addEventListener(key.slice(2).toLowerCase(), value);
    else node.setAttribute(key, value === true ? "" : String(value));
  }
  for (const child of children.flat(4)) {
    if (child == null || child === false) continue;
    node.append(child instanceof Node ? child : document.createTextNode(String(child)));
  }
  return node;
}

const root = () => document.getElementById("app");

function scrollToEnd() {
  const transcript = document.getElementById("transcript");
  if (transcript) transcript.scrollTop = transcript.scrollHeight;
}

/** The origin the guard is pinned to, from the saved settings. */
function currentOrigin() {
  return originOf(state.settings.baseUrl);
}

/** Derive the active editing mode from settings and session toggle. */
function effectiveMode() {
  if (!state.settings.toolsEnabled) return "read-only";
  if (!state.settings.allowWrites) return "read-only";
  if (state.modeUserSet && MODES.includes(state.mode)) return state.mode;
  return "yolo";
}

function setMode(next, { user = false, reason = "" } = {}) {
  state.mode = next;
  if (user) state.modeUserSet = true;
  if (next === "yolo") {
    state.yoloArmed = armYolo();
    state.yoloRemainingMs = state.yoloArmed.expiresAt - Date.now();
  } else {
    state.yoloArmed = null;
    state.yoloRemainingMs = 0;
  }
  if (reason) state.transcript.push({ kind: "warning", text: reason });
}

function syncDefaultMode() {
  if (!state.settings.allowWrites) {
    setMode("read-only");
    state.modeUserSet = false;
  } else if (!state.modeUserSet) {
    setMode("yolo");
  }
}

function startYoloTicker() {
  setInterval(() => {
    if (effectiveMode() !== "yolo" || !state.yoloArmed) return;
    const tick = tickYolo({ armed: state.yoloArmed, now: Date.now() });
    state.yoloRemainingMs = tick.remainingMs;
    if (tick.drop) {
      setMode("review", { user: true, reason: tick.notice });
      render();
    } else {
      const badge = document.getElementById("yolo-timer");
      if (badge) badge.textContent = formatRemaining(tick.remainingMs);
    }
  }, 5000);
}

/**
 * Point the guard at the saved settings and rebuild the client. Called at boot and
 * after every save, so the guard and the settings cannot disagree about the one origin.
 */
function connect() {
  state.guard = createNetworkGuard({
    origin: currentOrigin(),
    window: globalThis,
    install: typeof window !== "undefined",
  });
  state.client = createLlmClient({ settings: state.settings, guard: state.guard });
}

/** A one-line explanation under an error, because "Failed to fetch" helps nobody. */
function hintFor(error) {
  switch (error?.code) {
    case "AUTH":
      return "The server refused the credential. Check the key, the basic-auth pair or the header name and value, and that the server allows a request from this page's origin.";
    case "NOT_CONFIGURED":
      return "Open Settings and enter the base URL and a model.";
    case "BLOCKED":
      return "The guard refused that address: it is not the origin in your settings.";
    case "UNREACHABLE":
      return "A browser cannot tell a refused key from a refused cross-origin request or a dead server. Check that the server sends Access-Control-Allow-Origin for this page, and that the page and the server agree about https.";
    case "TIMEOUT":
      return "The server did not answer in time. A local model may still be loading; try a smaller one, or a longer wait.";
    case "RATE_LIMIT":
      return "The server asked us to slow down.";
    case "NOT_FOUND":
      return "The server has no such model at this address. Check the model id and whether the base URL needs /v1 on the end.";
    case "BAD_REQUEST":
      return "The server rejected the request. Its message is above; a base URL pointing at the wrong path is the usual cause.";
    default:
      return "";
  }
}

function installedSkillsFor(hostKind) {
  const all = Array.isArray(globalThis.__LLM_OFFICE_SKILLS__) ? globalThis.__LLM_OFFICE_SKILLS__ : [];
  if (!hostKind) return [];
  return all.filter((skill) => !skill.hosts?.length || skill.hosts.includes(hostKind));
}

/** Render markdown with clickable Office citations when running in a host. */
function renderAssistantBody(node, text) {
  if (!text) {
    node.textContent = "";
    return;
  }
  const linked = state.hostKind ? linkifyCitations(text, { host: state.hostKind }) : text;
  node.innerHTML = renderMarkdown(linked);
  for (const button of node.querySelectorAll("button.cite[data-anchor]")) {
    button.addEventListener("click", () => {
      const anchor = button.getAttribute("data-anchor");
      if (anchor && state.adapter?.navigate) {
        state.adapter.navigate(anchor).catch(() => {});
      }
    });
  }
}

/** Load @mention targets and proactive document insights once the adapter is ready. */
async function refreshDocumentHints() {
  if (!state.adapter || !state.hostKind) return;
  try {
    if (typeof state.adapter.mentionables === "function") {
      const parts = await state.adapter.mentionables();
      state.mentions = mentionTargets(state.hostKind, parts);
    }
  } catch {
    state.mentions = [];
  }
  try {
    const facts = {};
    if (state.hostKind === "excel") {
      const errs = await state.adapter.execute({ verb: "excel.find_errors", args: { max: 10 } }).catch(() => null);
      if (errs?.errors) facts.errors = errs.errors;
    } else if (state.hostKind === "word") {
      const comments = await state.adapter.execute({ verb: "word.list_comments", args: {} }).catch(() => null);
      if (comments?.comments) facts.comments = comments.comments;
    } else if (state.hostKind === "powerpoint") {
      const snap = await state.adapter.execute({ verb: "ppt.snapshot", args: {} }).catch(() => null);
      if (snap?.slides) facts.slides = snap.slides;
    }
    state.insights = insightsFor(state.hostKind, facts, { limit: 2 });
  } catch {
    state.insights = [];
  }
}

/** Capture current document values before showing a Review Card so we can render visual diffs. */
async function prefetchDiffsForPending() {
  if (!state.adapter) return;
  for (const change of state.changeset.pending.slice(0, 8)) {
    if (state.beforeCache.has(change.id)) continue;
    try {
      if ((change.verb === "excel.write_range" || change.verb === "excel.write_formulas") && change.args?.address) {
        const after = change.args.values ?? change.args.formulas;
        const read = await state.adapter.execute({ verb: "excel.read_range", args: { sheet: change.args.sheet, address: change.args.address } });
        if (Array.isArray(read?.values)) state.beforeCache.set(change.id, { kind: "grid", before: read.values, after });
      } else if (change.verb === "word.replace_paragraph" && Number.isInteger(change.args?.index)) {
        const read = await state.adapter.execute({ verb: "word.read_paragraphs", args: { start: change.args.index, count: 1 } });
        const beforeText = read?.paragraphs?.[0]?.text ?? "";
        state.beforeCache.set(change.id, { kind: "word", before: beforeText, after: String(change.args.text ?? "") });
      }
    } catch {
      /* preview still renders cleanly without before-state */
    }
  }
}

// ─────────────────────────────────────────────────────────────────────── the shell

function render() {
  const app = root();
  if (!app) return;
  app.dataset.view = state.view;
  const header = h(
    "header",
    { class: "topbar" },
    h("div", { class: "brand" }, h("span", { class: "brand-mark", "aria-hidden": "true", html: LOGO_MARK_SVG }), "llm-office"),
    h(
      "nav",
      { class: "topbar-actions" },
      h("button", { type: "button", class: `icon-button${state.view === "chat" ? " on" : ""}`, title: "Chat", onclick: () => show("chat") }, "Chat"),
      h("button", { type: "button", class: `icon-button${state.view === "settings" ? " on" : ""}`, title: "Settings", onclick: () => show("settings") }, "Settings"),
      h("button", { type: "button", class: `icon-button${state.view === "network" ? " on" : ""}`, title: "What this pane contacts", onclick: () => show("network") }, "Network"),
    ),
  );

  const body = state.view === "settings" ? settingsView() : state.view === "network" ? networkView() : chatView();
  app.replaceChildren(header, body);
  for (const task of state.after.splice(0)) {
    try {
      task();
    } catch {
      /* a view is already in the document; a failed focus is not a failure to draw */
    }
  }
  if (state.view === "chat") scrollToEnd();
}

function show(view) {
  state.view = view;
  render();
}

// ─────────────────────────────────────────────────────────────────── the settings

function settingsView() {
  const draft = { ...state.settings };
  const inputs = {};
  const messages = h("div", { class: "form-status", id: "form-status" });
  const authGroups = {};

  const field = (name, label, attrs = {}, hint = "") => {
    const input = h("input", {
      id: `field-${name}`,
      name,
      type: attrs.type ?? "text",
      value: draft[name] ?? "",
      placeholder: attrs.placeholder ?? "",
      autocomplete: attrs.autocomplete ?? "off",
      spellcheck: "false",
      oninput: (event) => {
        draft[name] = event.target.value;
        refresh();
      },
    });
    inputs[name] = input;
    return h("label", { class: "field" }, h("span", { class: "field-label" }, label), input, hint ? h("span", { class: "field-hint" }, hint) : null);
  };

  const authGroup = (kind, ...children) => {
    const group = h("div", { class: "auth-fields", dataset: { kind } }, ...children);
    authGroups[kind] = group;
    return group;
  };

  const modelList = h("datalist", { id: "model-options" });

  const authKind = h(
    "select",
    {
      id: "field-authKind",
      onchange: (event) => {
        draft.authKind = event.target.value;
        refresh();
      },
    },
    ...AUTH_KINDS.map((kind) => h("option", { value: kind, selected: draft.authKind === kind }, AUTH_LABELS[kind])),
  );
  inputs.authKind = authKind;

  const form = h(
    "form",
    {
      class: "settings",
      onsubmit: (event) => {
        event.preventDefault();
        save(draft);
      },
    },
    h("h2", {}, "Model server"),
    h(
      "p",
      { class: "lede" },
      "These settings are kept in this browser's local storage on this machine, in plain text, and nowhere else. Nothing here is sent anywhere but the base URL below.",
    ),
    field("baseUrl", "Base URL", { placeholder: "scheme://host:port/path" }, "The full base URL, up to but not including /chat/completions. Ollama and vLLM put /v1 on the end; LM Studio's OpenAI server does too."),
    h(
      "label",
      { class: "field" },
      h("span", { class: "field-label" }, "Model"),
      h("div", { class: "row" }, h("input", { id: "field-model", name: "model", list: "model-options", value: draft.model ?? "", placeholder: "type a model id, or list the server's models", autocomplete: "off", spellcheck: "false", oninput: (event) => { draft.model = event.target.value; refresh(); } }), modelList),
      h("button", { type: "button", id: "list-models", class: "secondary", onclick: (event) => listModels(event.currentTarget) }, "List models"),
    ),
    h("label", { class: "field" }, h("span", { class: "field-label" }, "Authentication"), authKind),
    authGroup("bearer", field("apiKey", "API key", { type: "password", placeholder: "sk-…" }, "Sent as Authorization: Bearer …")),
    authGroup("basic", field("username", "Username", { autocomplete: "username" }), field("password", "Password", { type: "password", autocomplete: "current-password" })),
    authGroup("header", field("headerName", "Header name", { placeholder: "api-key" }), field("headerValue", "Header value", { type: "password" })),
    h(
      "label",
      { class: "field checkbox" },
      h("input", { type: "checkbox", id: "field-toolsEnabled", checked: draft.toolsEnabled, onchange: (event) => { draft.toolsEnabled = event.target.checked; refresh(); } }),
      h("span", {}, "Let the assistant read this Office document (Excel, Word, PowerPoint)"),
    ),
    h(
      "label",
      { class: "field checkbox" },
      h("input", { type: "checkbox", id: "field-allowWrites", checked: draft.allowWrites, onchange: (event) => { draft.allowWrites = event.target.checked; refresh(); } }),
      h("span", {}, "…and let it edit this document (173 native verbs + Review, Append, timed Auto-apply, Undo & Restore Points)"),
    ),
    messages,
    h(
      "div",
      { class: "row end" },
      h("button", { type: "button", class: "danger", onclick: () => clearAll() }, "Clear all settings"),
      h("button", { type: "button", class: "secondary", onclick: () => show("chat") }, "Cancel"),
      h("button", { type: "submit", class: "primary" }, "Save"),
    ),
  );

  let attempted = false;
  function refresh() {
    const check = validate(draft);
    for (const [kind, group] of Object.entries(authGroups)) group.hidden = draft.authKind !== kind;
    messages.replaceChildren(
      ...(attempted ? Object.values(check.errors).map((text) => h("p", { class: "field-error" }, text)) : []),
      ...Object.values(check.warnings).map((text) => h("p", { class: "field-hint warn" }, text)),
    );
  }

  function save(current) {
    attempted = true;
    const check = validate(current);
    if (!check.ok) {
      refresh();
      return false;
    }
    const written = saveSettings(globalThis.localStorage, check.settings);
    state.settings = written.settings;
    syncDefaultMode();
    connect();
    state.view = "chat";
    render();
    if (!written.stored) {
      const status = document.getElementById("chat-status");
      if (status) status.append(h("span", { class: "warn" }, " — this browser would not store the settings: they last until the pane closes"));
    }
    return true;
  }

  async function listModels(button) {
    const written = saveSettings(globalThis.localStorage, validate(draft).settings);
    state.settings = written.settings;
    syncDefaultMode();
    connect();
    button.disabled = true;
    button.textContent = "Asking…";
    try {
      const models = await state.client.listModels();
      modelList.replaceChildren(...models.map((model) => h("option", { value: model.id }, model.name === model.id ? "" : model.name)));
      messages.replaceChildren(h("p", { class: "field-hint" }, models.length ? `${models.length} models offered. Pick one above.` : "The server returned no models."));
      if (!draft.model && models.length) {
        draft.model = models[0].id;
        document.getElementById("field-model").value = models[0].id;
      }
    } catch (error) {
      messages.replaceChildren(h("p", { class: "field-error" }, error?.message ?? String(error)), hintFor(error) ? h("p", { class: "field-hint warn" }, hintFor(error)) : null);
    } finally {
      button.disabled = false;
      button.textContent = "List models";
    }
  }

  const clearAll = () => {
    const had = clearSettings(globalThis.localStorage);
    state.settings = { ...DEFAULTS };
    syncDefaultMode();
    connect();
    render();
    const status = document.getElementById("form-status");
    if (status) status.replaceChildren(h("p", { class: "field-hint" }, had ? "Settings and credentials removed from this browser." : "There was nothing stored."));
  };

  refresh();
  return h("main", { class: "pane" }, form);
}

// ────────────────────────────────────────────────────────────────────── the chat

function diffPreviewEl(change) {
  const cached = state.beforeCache.get(change.id);
  if (!cached) return null;
  if (cached.kind === "word") {
    const ops = wordDiff(cached.before, cached.after);
    if (!ops.length) return null;
    return h(
      "div",
      { class: "diff-preview" },
      ...ops.map((op) =>
        op.op === "del" ? h("span", { class: "diff-del" }, op.text) : op.op === "ins" ? h("span", { class: "diff-ins" }, op.text) : op.text,
      ),
    );
  }
  if (cached.kind === "grid") {
    const diff = gridDiff(cached.before, cached.after, { maxRows: 6, maxCols: 6 });
    const warn = gridWarning(diff);
    return h(
      "div",
      { class: "diff-preview" },
      warn ? h("div", { class: "warn" }, warn) : null,
      h(
        "table",
        { class: "diff-grid" },
        ...diff.cells.map((row) =>
          h(
            "tr",
            {},
            ...row.map((cell) =>
              h("td", { class: `${cell.changed ? "changed" : ""} ${cell.formula ? "formula" : ""}`.trim() }, String(cell.value ?? "")),
            ),
          ),
        ),
      ),
      diff.rows > diff.shownRows || diff.cols > diff.shownCols ? h("div", { class: "muted" }, `Showing ${diff.shownRows}×${diff.shownCols} of ${diff.rows}×${diff.cols}`) : null,
    );
  }
  return null;
}

function reviewCardEl() {
  const pending = state.changeset.pending;
  if (!pending.length) return null;
  const presented = presentChanges(pending);
  const hasDestructive = pending.some((c) => c.risk === "destructive");
  const deleteUnlocked = !hasDestructive || state.deleteConfirmText.trim().toUpperCase() === "DELETE";

  const renderItem = (change) =>
    h(
      "div",
      { class: "review-item" },
      h("span", { class: `risk-tag ${change.risk}` }, change.risk),
      h(
        "div",
        { class: "review-item-main" },
        h("div", {}, change.preview || change.verb),
        change.why ? h("div", { class: "review-why" }, change.why) : null,
        diffPreviewEl(change),
      ),
      change.risk !== "destructive" || deleteUnlocked
        ? h("button", { type: "button", class: "secondary", disabled: state.applying, onclick: () => applyPending(change.id) }, "Apply")
        : null,
    );

  return h(
    "div",
    { class: `review-card${hasDestructive ? " destructive" : ""}`, id: "review-card" },
    h("div", { class: "row" }, h("strong", {}, presented.summary), h("span", { class: "spacer" })),
    ...(presented.mode === "grouped"
      ? presented.groups.map((g) => h("div", {}, h("div", { class: "field-label" }, `${g.label} (${g.changes.length})`), ...g.changes.map(renderItem)))
      : pending.slice(0, 20).map(renderItem)),
    pending.length > 20 ? h("div", { class: "muted" }, `…and ${pending.length - 20} more queued changes`) : null,
    hasDestructive
      ? h(
          "label",
          { class: "confirm-delete" },
          "Type DELETE to unlock destructive changes:",
          h("input", {
            type: "text",
            value: state.deleteConfirmText,
            placeholder: "DELETE",
            oninput: (event) => {
              state.deleteConfirmText = event.target.value;
              const btn = document.getElementById("apply-all-btn");
              if (btn) btn.disabled = state.applying || state.deleteConfirmText.trim().toUpperCase() !== "DELETE";
            },
          }),
        )
      : null,
    h(
      "div",
      { class: "row end" },
      h("button", { type: "button", class: "secondary", disabled: state.applying, onclick: () => discardPending() }, "Discard"),
      h(
        "button",
        {
          type: "button",
          id: "apply-all-btn",
          class: hasDestructive ? "danger" : "primary",
          disabled: state.applying || !deleteUnlocked,
          onclick: () => applyPending(null),
        },
        state.applying ? "Applying…" : hasDestructive ? "Confirm & apply all" : "Apply all",
      ),
    ),
  );
}

function askCardEl() {
  const ask = state.pendingAsk;
  if (!ask) return null;
  const customInput = h("input", {
    type: "text",
    placeholder: "Type an answer…",
    onkeydown: (event) => {
      if (event.key === "Enter" && customInput.value.trim()) {
        event.preventDefault();
        answerAsk(customInput.value.trim());
      }
    },
  });
  return h(
    "div",
    { class: "ask-card", id: "ask-card" },
    h("strong", {}, ask.question),
    ask.detail ? h("div", { class: "review-why" }, ask.detail) : null,
    ask.options?.length
      ? h(
          "div",
          { class: "ask-options" },
          ...ask.options.slice(0, 4).map((opt) => h("button", { type: "button", class: "secondary", onclick: () => answerAsk(opt) }, opt)),
        )
      : null,
    h(
      "div",
      { class: "row" },
      customInput,
      h("button", { type: "button", class: "primary", onclick: () => customInput.value.trim() && answerAsk(customInput.value.trim()) }, "Reply"),
    ),
  );
}

function undoBarEl() {
  if (!state.adapter) return null;
  const live = state.journal.filter((entry) => !entry.reverted);
  const reverted = state.journal.filter((entry) => entry.reverted);
  if (!live.length && !reverted.length) return null;
  const last = live[live.length - 1];
  const lastReverted = reverted[reverted.length - 1];
  const canRestore = state.restorePoints.length > 0 && live.length > 0;
  return h(
    "div",
    { class: "undo-bar", id: "undo-bar" },
    h("span", {}, live.length ? `${live.length} applied` : `${reverted.length} undone`),
    h("span", { class: "spacer" }),
    last?.inverse ? h("button", { type: "button", disabled: state.applying || state.streaming, onclick: () => runUndo("one", last.changeId) }, "Undo") : null,
    live.length > 1 ? h("button", { type: "button", disabled: state.applying || state.streaming, onclick: () => runUndo("all") }, "Undo all") : null,
    lastReverted?.forward ? h("button", { type: "button", disabled: state.applying || state.streaming, onclick: () => runRedo(lastReverted.changeId) }, "Redo") : null,
    canRestore ? h("button", { type: "button", disabled: state.applying || state.streaming, onclick: () => rewindLastPoint() }, "Restore turn") : null,
  );
}

function chatView() {
  const configured = Boolean(state.settings.baseUrl && state.settings.model);
  const mode = effectiveMode();

  const transcript = h("div", { class: "transcript", id: "transcript" });
  for (const item of state.transcript) {
    if (item.kind === "user") transcript.append(userBubble(item.text));
    else if (item.kind === "warning") transcript.append(h("div", { class: "warning-banner" }, item.text));
    else transcript.append(assistantBubble(item.text, item.thinking, item.chips));
  }

  const reviewCard = reviewCardEl();
  if (reviewCard) transcript.append(reviewCard);
  const askCard = askCardEl();
  if (askCard) transcript.append(askCard);

  if (!state.transcript.length && !reviewCard && !askCard) {
    transcript.append(
      h(
        "div",
        { class: "empty" },
        h("p", {}, configured ? "Ask about the document, or anything else." : "Point the add-in at a model server first."),
        h("p", { class: "muted" }, configured ? `Every turn goes to ${originOf(state.settings.baseUrl)} and nowhere else.` : "Settings → base URL, model, credential."),
        configured && state.insights.length
          ? h(
              "div",
              { class: "insights" },
              ...state.insights.map((ins) =>
                h(
                  "button",
                  {
                    type: "button",
                    class: `insight-chip${ins.tone === "warn" ? " warn" : ""}`,
                    onclick: () => {
                      const input = document.getElementById("input");
                      if (input) {
                        input.value = ins.prompt;
                        send();
                      }
                    },
                  },
                  ins.text,
                ),
              ),
            )
          : null,
        configured ? null : h("button", { type: "button", class: "primary", onclick: () => show("settings") }, "Open settings"),
      ),
    );
  }

  const mentionMenu = h("div", { class: "mention-menu", id: "mention-menu", hidden: true });

  const composer = h("textarea", {
    id: "input",
    class: "composer-input",
    rows: 3,
    placeholder: configured
      ? state.mentions.length
        ? "Message the model… (type @ to reference a sheet/slide/heading, Enter to send)"
        : "Message the model… (Enter to send, Shift+Enter for a new line)"
      : "Configure a model server first",
    disabled: !configured,
    oninput: (event) => updateMentionMenu(event.target),
    onkeydown: (event) => {
      if (event.key === "Escape" && !mentionMenu.hidden) {
        mentionMenu.hidden = true;
        return;
      }
      if (event.key === "Enter" && !event.shiftKey && !event.isComposing) {
        event.preventDefault();
        mentionMenu.hidden = true;
        send();
      }
    },
  });

  const fileInput = h("input", {
    type: "file",
    id: "attach-file",
    accept: "image/png,image/jpeg,image/webp,.csv,.tsv,.txt,.json,.md",
    hidden: true,
    onchange: (event) => handleAttachmentFiles(event.target.files),
  });

  const attachBar = state.attachments.length
    ? h(
        "div",
        { class: "attachments-bar" },
        ...state.attachments.map((att, idx) =>
          h(
            "span",
            { class: "attachment-pill" },
            `${att.kind === "image" ? "🖼" : "📄"} ${att.name}`,
            h("button", { type: "button", title: "Remove", onclick: () => { state.attachments.splice(idx, 1); render(); } }, "×"),
          ),
        ),
      )
    : null;

  const sendButton = h("button", { type: "button", class: "primary", id: "send", disabled: !configured || state.streaming, onclick: () => send() }, "Send");
  const stopButton = h("button", { type: "button", class: "secondary", id: "stop", hidden: !state.streaming, onclick: () => stop() }, "Stop");

  const footer = h(
    "div",
    { class: "composer" },
    mentionMenu,
    attachBar,
    composer,
    fileInput,
    h(
      "div",
      { class: "composer-actions" },
      state.adapter
        ? h("button", { type: "button", class: "link", id: "use-selection", title: "Paste what you have selected in the document into the message", onclick: () => useSelection() }, "Use selection")
        : null,
      configured
        ? h("button", { type: "button", class: "link", id: "attach-btn", title: "Attach an image (PNG/JPEG) or CSV/text file locally", onclick: () => fileInput.click() }, "+ Attach")
        : null,
      h("span", { class: "spacer" }),
      stopButton,
      sendButton,
    ),
  );

  const hostBadge = state.hostKind ? ` · ${hostLabel(state.hostKind)} (${state.supportedVerbs.length} tools)` : "";
  const status = h(
    "div",
    { class: "chat-status", id: "chat-status" },
    h("span", { class: `dot ${configured ? "ok" : "off"}` }),
    configured ? `${state.settings.model} · ${originOf(state.settings.baseUrl)}${hostBadge}` : "not configured",
  );

  const toolbar = state.adapter
    ? h(
        "div",
        { class: "chat-toolbar" },
        h("span", { class: "muted" }, "Mode:"),
        state.settings.toolsEnabled && state.settings.allowWrites
          ? h(
              "select",
              {
                id: "mode-select",
                title: modeSummary(mode),
                onchange: (event) => {
                  setMode(event.target.value, { user: true });
                  render();
                },
              },
              ...MODES.map((m) => h("option", { value: m, selected: mode === m }, MODE_LABELS[m])),
            )
          : h("span", {}, state.settings.toolsEnabled ? "Read-only (enable edits in Settings)" : "Tools off (Settings)"),
        mode === "yolo" && state.yoloArmed
          ? h("span", { class: "yolo-timer", id: "yolo-timer", title: "Auto-apply reverts to Review after 30 min of inactivity" }, formatRemaining(state.yoloRemainingMs))
          : null,
        h("span", { class: "spacer" }),
        state.transcript.length
          ? h("button", { type: "button", class: "secondary", disabled: state.streaming, onclick: () => newChat() }, "New chat")
          : null,
      )
    : null;

  state.after.push(() => document.getElementById("input")?.focus());
  return h("main", { class: "pane chat" }, status, toolbar, transcript, undoBarEl(), footer);
}

function updateMentionMenu(textarea) {
  const menu = document.getElementById("mention-menu");
  if (!menu || !state.mentions.length) return;
  const hit = mentionAtCaret(textarea.value, textarea.selectionStart ?? textarea.value.length);
  if (!hit) {
    menu.hidden = true;
    return;
  }
  const matches = filterTargets(state.mentions, hit.query, 6);
  if (!matches.length) {
    menu.hidden = true;
    return;
  }
  menu.replaceChildren(
    ...matches.map((target) =>
      h(
        "button",
        {
          type: "button",
          class: "mention-item",
          onclick: () => {
            const caret = textarea.selectionStart ?? textarea.value.length;
            textarea.value = `${textarea.value.slice(0, hit.start)}${target.token} ${textarea.value.slice(caret)}`;
            menu.hidden = true;
            textarea.focus();
          },
        },
        h("span", {}, target.token),
        h("span", { class: "muted" }, target.detail),
      ),
    ),
  );
  menu.hidden = false;
}

async function handleAttachmentFiles(fileList) {
  for (const file of Array.from(fileList ?? []).slice(0, 4)) {
    if (file.type.startsWith("image/")) {
      const base64 = await new Promise((resolve, reject) => {
        const reader = new FileReader();
        reader.onload = () => resolve(String(reader.result ?? "").replace(/^data:[^;]+;base64,/, ""));
        reader.onerror = () => reject(new Error("could not read image"));
        reader.readAsDataURL(file);
      });
      state.attachments.push({ name: file.name, kind: "image", mime: file.type, base64 });
    } else {
      const text = await file.text();
      state.attachments.push({ name: file.name, kind: "text", text: text.slice(0, 24000) });
    }
  }
  render();
}

function userBubble(text) {
  return h("div", { class: "msg user" }, h("div", { class: "body", text }));
}

function assistantBubble(text = "", thinking = "", chips = []) {
  const node = h("div", { class: "msg assistant" });
  const thinkingNode = h("div", { class: "thinking", text: thinking, hidden: !thinking });
  const body = h("div", { class: "body" });
  renderAssistantBody(body, text);
  node.append(thinkingNode, body);
  if (chips.length) node.append(h("div", { class: "chips" }, ...chips.map((chip) => h("span", { class: `chip${chip.ok === false ? " bad" : ""}` }, chip.label))));
  return node;
}

function openBubble() {
  const node = h("div", { class: "msg assistant" });
  const thinkingNode = h("div", { class: "thinking", hidden: true });
  const body = h("div", { class: "body" });
  const chips = h("div", { class: "chips", hidden: true });
  node.append(thinkingNode, body, chips);
  document.getElementById("transcript")?.append(node);
  scrollToEnd();
  return {
    node,
    setMarkdown(fullText) {
      renderAssistantBody(body, fullText);
      node.classList.remove("pending");
      scrollToEnd();
    },
    appendText(text) {
      body.append(document.createTextNode(text));
      node.classList.remove("pending");
      scrollToEnd();
    },
    appendThinking(text) {
      thinkingNode.hidden = false;
      thinkingNode.append(document.createTextNode(text));
      scrollToEnd();
    },
    chip(label, ok) {
      chips.hidden = false;
      chips.append(h("span", { class: `chip${ok === false ? " bad" : ""}` }, label));
      scrollToEnd();
    },
    fail(message, hint) {
      node.classList.add("failed");
      body.append(h("div", { class: "error" }, message, hint ? h("div", { class: "hint" }, hint) : null));
      scrollToEnd();
    },
  };
}

function setStreaming(on) {
  state.streaming = on;
  const sendBtn = document.getElementById("send");
  const stopBtn = document.getElementById("stop");
  if (sendBtn) sendBtn.disabled = on;
  if (stopBtn) stopBtn.hidden = !on;
}

function stop() {
  state.abort?.abort();
  if (state.pendingAsk) {
    state.pendingAsk.resolve({ cancelled: true });
    state.pendingAsk = null;
    render();
  }
}

function newChat() {
  state.transcript = [];
  state.messages = [];
  state.changeset = new Changeset();
  state.beforeCache.clear();
  state.deleteConfirmText = "";
  state.pendingAsk = null;
  state.attachments = [];
  render();
}

function answerAsk(answer) {
  if (!state.pendingAsk) return;
  const { resolve } = state.pendingAsk;
  state.pendingAsk = null;
  resolve({ answer });
  render();
}

function recordRestorePoint() {
  const live = state.journal.filter((e) => !e.reverted).map((e) => ({ id: e.changeId }));
  state.restorePoints.push(
    makeRestorePoint({
      turnIndex: state.messages.length,
      messages: state.messages,
      applied: live,
      documentVersion: state.adapter?.version?.() ?? 0,
    }),
  );
  if (state.restorePoints.length > 20) state.restorePoints.shift();
}

async function applyPending(changeId = null) {
  if (!state.adapter || state.applying) return;
  state.applying = true;
  render();
  try {
    // Preflight check against current live document facts before applying.
    if (typeof state.adapter.facts === "function") {
      const facts = await state.adapter.facts();
      const targetList = changeId ? state.changeset.pending.filter((c) => c.id === changeId) : state.changeset.pending;
      const check = preflight({ changes: targetList, facts });
      if (check.stale.length) {
        state.transcript.push({ kind: "warning", text: describePreflight(check) });
        for (const s of check.stale) {
          const c = state.changeset.changes.find((x) => x.id === s.id);
          if (c) c.state = "skipped";
        }
        if (!check.valid.length) return;
      }
    }

    recordRestorePoint();
    if (changeId) state.changeset.approve(changeId);
    else state.changeset.approveAll();
    const res = await applyChangeset(state.adapter, state.changeset);
    state.journal = appendToJournal(state.journal, state.changeset, { turnIndex: state.messages.length });
    state.deleteConfirmText = "";
    if (state.docState) await state.docState.sync().catch(() => {});
    const summary = res.failed.length
      ? `Applied ${res.applied.length}, failed ${res.failed.length}: ${res.failed.map((f) => `${f.verb}: ${f.error?.message}`).join("; ")}`
      : `Applied ${res.applied.length} change${res.applied.length === 1 ? "" : "s"}.`;
    state.transcript.push({ kind: "assistant", text: summary, thinking: "", chips: [] });
  } catch (error) {
    state.transcript.push({ kind: "warning", text: `Could not apply changes: ${error?.message ?? error}` });
  } finally {
    state.applying = false;
    render();
  }
}

function discardPending() {
  state.changeset.discard();
  state.beforeCache.clear();
  state.deleteConfirmText = "";
  state.transcript.push({ kind: "assistant", text: "Discarded pending changes.", thinking: "", chips: [] });
  render();
}

async function runUndo(kind, changeId = null) {
  if (!state.adapter || state.applying) return;
  const plan = planUndo({ journal: state.journal, kind, changeId });
  if (!plan.ok) {
    state.transcript.push({ kind: "warning", text: plan.reason });
    render();
    return;
  }
  state.applying = true;
  render();
  try {
    const cs = new Changeset();
    for (const inv of plan.inverseChanges) cs.add({ ...inv, state: "approved" });
    const res = await applyChangeset(state.adapter, cs);
    if (!res.failed.length) {
      state.journal = markReverted(state.journal, plan.entries);
      if (state.docState) await state.docState.sync().catch(() => {});
      state.transcript.push({ kind: "assistant", text: describeUndo(plan).replace(/\?$/, " — done."), thinking: "", chips: [] });
    } else {
      state.transcript.push({ kind: "warning", text: `Undo partially failed: ${res.failed.map((f) => f.error?.message ?? f.verb).join("; ")}` });
    }
  } finally {
    state.applying = false;
    render();
  }
}

async function runRedo(changeId) {
  if (!state.adapter || state.applying) return;
  const plan = planRedo({ journal: state.journal, kind: "one", changeId });
  if (!plan.ok) {
    state.transcript.push({ kind: "warning", text: plan.reason });
    render();
    return;
  }
  state.applying = true;
  render();
  try {
    const cs = new Changeset();
    for (const ch of plan.changes) cs.add({ ...ch, state: "approved" });
    const res = await applyChangeset(state.adapter, cs);
    if (!res.failed.length) {
      state.journal = markRedone(state.journal, plan.entries);
      if (state.docState) await state.docState.sync().catch(() => {});
      state.transcript.push({ kind: "assistant", text: `Redid “${plan.entries[0]?.preview ?? "change"}”.`, thinking: "", chips: [] });
    } else {
      state.transcript.push({ kind: "warning", text: `Redo failed: ${res.failed.map((f) => f.error?.message ?? f.verb).join("; ")}` });
    }
  } finally {
    state.applying = false;
    render();
  }
}

async function rewindLastPoint() {
  if (!state.adapter || !state.restorePoints.length || state.applying) return;
  const point = state.restorePoints.pop();
  state.applying = true;
  render();
  try {
    const sync = state.docState ? await state.docState.sync().catch(() => ({ external: false })) : { external: false };
    const res = await restoreToPoint({
      adapter: state.adapter,
      journal: state.journal,
      messages: state.messages,
      point,
      externalChange: Boolean(sync.external),
    });
    if (res.ok && res.messages) {
      const keep = new Set(point.changeIds ?? []);
      state.journal = state.journal.map((e) => (keep.has(e.changeId) ? e : { ...e, reverted: true }));
      state.messages = res.messages;
      if (state.docState) await state.docState.sync().catch(() => {});
    }
    state.transcript.push({ kind: res.ok ? "assistant" : "warning", text: res.message, thinking: "", chips: [] });
  } finally {
    state.applying = false;
    render();
  }
}

async function useSelection() {
  const input = document.getElementById("input");
  if (!input || !state.adapter) return;
  try {
    let text = "";
    if (state.hostKind === "excel") {
      const sel = await state.adapter.execute({ verb: "excel.get_selection", args: {} });
      if (Array.isArray(sel?.values)) text = sel.values.map((r) => r.join("\t")).join("\n");
      else text = String(sel?.text ?? sel?.address ?? "");
    } else if (state.hostKind === "word") {
      const sel = await state.adapter.execute({ verb: "word.read_selection", args: {} });
      text = String(sel?.text ?? "");
    } else if (state.hostKind === "powerpoint") {
      const snap = await state.adapter.execute({ verb: "ppt.snapshot", args: {} });
      text = String(snap?.text ?? "");
    }
    if (!text) return;
    input.value = input.value ? `${input.value}\n\n${text}` : text;
    input.focus();
  } catch (error) {
    const status = document.getElementById("chat-status");
    if (status) status.append(h("span", { class: "warn" }, ` — could not read the selection: ${error?.message ?? error}`));
  }
}

/**
 * One turn: detect external edits, refresh document snapshot, resolve @mentions and local
 * attachments, stream the agent loop, record restore points & undo inverses, and prefetch
 * visual diffs for any queued Review Cards.
 */
async function send() {
  if (state.streaming) return;
  const input = document.getElementById("input");
  const text = String(input?.value ?? "").trim();
  if (!text) return;

  const check = validate(state.settings);
  if (!check.ok) {
    show("settings");
    return;
  }

  const attached = state.attachments.splice(0);
  input.value = "";
  document.querySelector("#transcript .empty")?.remove();
  const displayLabel = attached.length ? `${text}\n(${attached.map((a) => a.name).join(", ")})` : text;
  transcriptPush({ kind: "user", text: displayLabel });
  document.getElementById("transcript")?.append(userBubble(displayLabel));
  const entry = { kind: "assistant", text: "", thinking: "", chips: [] };
  transcriptPush(entry);
  const bubble = openBubble();
  setStreaming(true);
  state.abort = new AbortController();

  // Detect manual edits made directly in Office since our last turn.
  const driftMessages = [];
  if (state.docState) {
    try {
      const sync = await state.docState.sync();
      if (sync.external) {
        driftMessages.push(externalChangeNote(sync.delta));
        if (effectiveMode() === "yolo") {
          setMode("review", { user: true, reason: endedBecause("the document changed outside the pane") });
        }
      }
    } catch { /* ignore */ }
  }

  const mode = effectiveMode();
  const useOfficeTools = Boolean(state.adapter && state.settings.toolsEnabled);
  if (useOfficeTools && mode !== "read-only") recordRestorePoint();

  let snapshot = null;
  if (useOfficeTools && typeof state.adapter.snapshot === "function") {
    try {
      snapshot = await state.adapter.snapshot({ budget: 1200 });
    } catch {
      snapshot = null;
    }
  }

  const foundMentions = useOfficeTools ? findMentions(text, state.mentions) : [];
  const extraContext = mentionContext(foundMentions);

  const systemPrompt = useOfficeTools
    ? buildSystemPrompt({
        host: state.hostKind,
        mode,
        snapshot,
        skills: state.skills,
        extra: extraContext,
      })
    : "";

  const offeredTools = useOfficeTools ? toolDefinitions({ supported: state.supportedVerbs, allowExecuteJs: false }) : [];
  const skillTools = createSkillTools({
    host: state.hostKind,
    skills: () => state.skills,
    load: async (name) => state.skills.find((s) => s.name === name)?.body ?? "",
  });

  state.changeset = new Changeset({ turnIndex: state.messages.length, documentVersion: state.adapter?.version?.() ?? 0 });
  state.beforeCache.clear();
  state.deleteConfirmText = "";

  const imageAttachments = attached.filter((a) => a.kind === "image");
  const textAttachments = attached.filter((a) => a.kind === "text");
  let appliedThisTurn = 0;

  const runner = useOfficeTools
    ? createActionRunner({
        adapter: state.adapter,
        changeset: state.changeset,
        mode,
        onEvent: (ev) => {
          if (ev.type === "warning" && ev.kind === "injection") {
            transcriptPush({ kind: "warning", text: ev.message });
          } else if (ev.type === "applied") {
            appliedThisTurn += 1;
            if (mode === "yolo") {
              state.yoloArmed = armYolo();
              state.yoloRemainingMs = state.yoloArmed.expiresAt - Date.now();
            }
            state.journal = appendToJournal(state.journal, state.changeset, { turnIndex: state.messages.length });
          }
        },
      })
    : null;

  async function runTool(name, args) {
    if (skillTools.handles(name)) return skillTools.run(name, args);
    if (name === "meta.lookup_api") {
      const index = await fetchApiIndex();
      return { text: formatMatches(searchApi(args?.query, { host: args?.host ?? null, index })) };
    }
    if (name === "meta.changeset_preview") return previewForModel(state.changeset);
    if (name === "meta.ask_person") {
      return new Promise((resolve) => {
        state.pendingAsk = {
          question: String(args?.question ?? "Please confirm"),
          options: Array.isArray(args?.options) ? args.options : [],
          detail: args?.detail ? String(args.detail) : "",
          resolve,
        };
        render();
      });
    }
    if (!runner) throw new Error(`tool ${name} is not available outside Office`);
    // Resolve local image attachments (`attachment: 1`) for excel.add_image / word.insert_image / ppt.add_image.
    const nextArgs = { ...(args ?? {}) };
    if (Number.isInteger(nextArgs.attachment) && !nextArgs.base64 && imageAttachments.length) {
      const picked = resolveAttachment(imageAttachments, nextArgs.attachment);
      if (picked?.base64) nextArgs.base64 = picked.base64;
    }
    return runner.run(name, nextArgs);
  }

  let userMsg = { role: "user", content: text };
  if (textAttachments.length) {
    const blocks = textAttachments.map((a) => attachmentMessage(a.name, a.text)).join("\n\n");
    userMsg = { role: "user", content: `${text}\n\n${blocks}` };
  }
  if (imageAttachments.length) {
    userMsg = imageMessage(
      typeof userMsg.content === "string" ? userMsg.content : text,
      imageAttachments.map((img) => ({ mime: img.mime, base64: img.base64 })),
    );
  }

  const baseMessages = [...state.messages, ...driftMessages, userMsg];
  const working = systemPrompt
    ? [{ role: "system", content: systemPrompt }, ...baseMessages]
    : baseMessages.map((m) => ({ ...m }));

  try {
    let failed = null;
    for await (const event of runAgent({
      messages: working,
      chat: (msgs) =>
        state.client.chat(
          {
            model: state.settings.model,
            messages: msgs,
            stream: true,
            ...(offeredTools.length ? { tools: offeredTools, tool_choice: "auto" } : {}),
          },
          { signal: state.abort.signal },
        ),
      runTool,
      signal: state.abort.signal,
      readsDocument: (name) => isRead(name),
      maxRounds: 24,
    })) {
      if (event.type === "text") {
        entry.text += event.text;
        bubble.appendText(event.text);
      } else if (event.type === "thinking") {
        entry.thinking += event.text;
        bubble.appendThinking(event.text);
      } else if (event.type === "tool_start") {
        const label = `${event.name}…`;
        entry.chips.push({ label, ok: null });
        bubble.chip(label, null);
      } else if (event.type === "tool_end") {
        const label = event.ok ? `${event.name} ok` : `${event.name} failed`;
        entry.chips.push({ label, ok: event.ok });
        bubble.chip(label, event.ok);
      } else if (event.type === "interrupted") {
        entry.text += "\n(stopped)";
        bubble.appendText("\n(stopped)");
        working.push(
          interruptionNote({
            applied: appliedThisTurn,
            queued: state.changeset.pending.length,
            stage: event.stage,
          }),
        );
      } else if (event.type === "error") {
        failed = event.message;
      }
    }

    if (failed) {
      const display = failed === UNREACHABLE ? "Could not reach the model server." : failed;
      entry.text = entry.text ? `${entry.text}\n${display}` : display;
      bubble.fail(display, "");
      state.messages = baseMessages;
    } else {
      if (entry.text) bubble.setMarkdown(entry.text);
      state.messages = working.filter((m) => m.role !== "system" || String(m.content).startsWith("DOCUMENT CHANGED") || String(m.content).startsWith("The user interrupted"));
    }
  } catch (error) {
    const aborted = error?.name === "AbortError" || state.abort?.signal.aborted;
    if (aborted) {
      entry.text += "\n(stopped)";
      bubble.appendText("\n(stopped)");
      state.messages = working.filter((m) => m.role !== "system");
    } else {
      const message = error?.message ?? String(error);
      const display = message === UNREACHABLE ? "Could not reach the model server." : message;
      entry.text = entry.text ? `${entry.text}\n${display}` : display;
      bubble.fail(display, hintFor(error));
      state.messages = baseMessages;
    }
    if (error && error.code) {
      entry.chips.push({ label: error.code, ok: false });
      bubble.chip(error.code, false);
    }
  } finally {
    setStreaming(false);
    state.abort = null;
    state.journal = appendToJournal(state.journal, state.changeset, { turnIndex: state.messages.length });
    if (state.changeset.pending.length) await prefetchDiffsForPending();
    if (state.docState && appliedThisTurn > 0) await state.docState.sync().catch(() => {});
    if (state.view === "chat") render();
  }
}

function transcriptPush(item) {
  state.transcript.push(item);
}

// ───────────────────────────────────────────────────────────────────── the network

function networkView() {
  const report = state.guard?.report() ?? { allowed: [], contacts: [], refused: 0, refusals: [] };
  const home = report.home ?? { origin: "", isLlmOrigin: false, contacted: 0, refused: 0 };
  return h(
    "main",
    { class: "pane network" },
    h("h2", {}, "What this pane contacts"),
    h(
      "div",
      { class: "card" },
      h("p", { class: "field-label" }, "Where this page was downloaded from"),
      h("p", { class: "mono" }, home.origin || "a local file"),
      home.isLlmOrigin
        ? h("p", {}, `Your model server is on this same origin, so requests to it are your chat: ${home.contacted} since this pane opened.`)
        : h("p", {}, `Requests sent back there since this pane opened: ${home.contacted}. Attempts refused: ${home.refused}.`),
      h("p", { class: "muted" }, "Your settings are kept in this browser's storage for that origin and are never sent to it. To check from the outside, run the audit described in the README."),
    ),
    h(
      "div",
      { class: "card" },
      h("p", { class: "field-label" }, "Allowed this session"),
      report.allowed.length ? h("p", { class: "mono" }, report.allowed.join(", ")) : h("p", { class: "muted" }, "Nothing yet: set a base URL in Settings."),
      h("p", { class: "field-label" }, "Contacted"),
      report.contacts.length
        ? h("ul", { class: "list" }, ...report.contacts.map((entry) => h("li", { class: "mono" }, `${entry.url} — ${entry.count} request${entry.count === 1 ? "" : "s"}`)))
        : h("p", { class: "muted" }, "No request has been made since this pane opened."),
      h("p", { class: "field-label" }, `Refused: ${report.refused}`),
      report.refusals.length
        ? h("ul", { class: "list" }, ...report.refusals.map((entry) => h("li", { class: "mono" }, `${entry.kind}: ${entry.address || entry.url}`)))
        : h("p", { class: "muted" }, "Nothing has been refused since this pane opened."),
    ),
    ...contractParagraphs().map((part) => h("div", { class: "card" }, h("h3", {}, part.title), h("p", {}, part.body))),
  );
}

// ─────────────────────────────────────────────────────────────────────── boot

function officeReady() {
  return new Promise((resolve) => {
    const Office = globalThis.Office;
    if (!Office?.onReady) {
      resolve(null);
      return;
    }
    let settled = false;
    const finish = (value) => {
      if (settled) return;
      settled = true;
      resolve(value);
    };
    try {
      Office.onReady((info) => finish(info ?? {}));
    } catch {
      finish(null);
    }
    setTimeout(() => finish(null), 5000);
  });
}

async function boot() {
  state.guard = createNetworkGuard({ origin: currentOrigin(), window: globalThis, install: typeof window !== "undefined" });
  state.client = createLlmClient({ settings: state.settings, guard: state.guard });
  syncDefaultMode();
  startYoloTicker();

  const info = await officeReady();
  state.officeReady = Boolean(info);
  const hostKind = detectHost(globalThis.Office ?? null, info);
  if (hostKind) {
    state.hostKind = hostKind;
    try {
      state.adapter = await createAdapterFor(hostKind);
      state.docState = createDocumentState({ adapter: state.adapter });
      await state.docState.sync().catch(() => {});
      const isSetSupported = (set, version) => {
        try {
          return Boolean(globalThis.Office?.context?.requirements?.isSetSupported?.(set, version));
        } catch {
          return true;
        }
      };
      const gated = gateVerbs(VERBS, { isSetSupported });
      const unavailable = new Set(Object.keys(state.adapter.unavailable ?? {}));
      state.supportedVerbs = gated.supported.filter((name) => !unavailable.has(name));
      state.skills = installedSkillsFor(hostKind);
      refreshDocumentHints().then(() => {
        if (state.view === "chat" && !state.transcript.length) render();
      });
    } catch (error) {
      console.error("[llm-office] failed to initialize host adapter:", error);
    }
  }

  if (!state.settings.baseUrl || !state.settings.model) state.view = "settings";
  render();
}

boot();
