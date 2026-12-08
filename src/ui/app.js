// The pane. Compact, host-adaptive Office task-pane UI built on the full vendor-neutral
// multi-host Office engine (173 native Excel, Word & PowerPoint verbs + 7 meta-tools +
// 14 bundled skills) and the complete safety stack:
//
// - Compact 2-row header with quick-switch Model/Profile pill & live Network Guard shield
// - Segmented 4-mode control (Read | Review | Append | Auto) + timed YOLO + Word Track Changes
// - Collapsible Thinking & Live Tool Activity drawers with clickable Office citations
// - Cherry-pick Review Cards with old→new cell/word diffs, click-to-highlight & typed DELETE
// - Expandable Change Timeline & Turn Restore Points
// - Turn-n Next-Query Suggestion Chips + Inline Ghost-Text Tab-Completion
// - Live Selection Context Pill, `/` Skill Palette, keyboard-navigable `@` Mentions,
//   clipboard screenshot paste, and drag-and-drop local files.
//
// The Network Guard installs before anything else runs, so even a bug in this file cannot
// make an unexpected request: it is refused by name and surfaced on the header shield.

import { formatCell, formatRange, parseRange } from "../core/a1.js";
import { runAgent, sealToolCalls } from "../core/agent.js";
import { fetchApiIndex, formatMatches, searchApi } from "../core/apiIndex.js";
import { Changeset, applyChangeset, createActionRunner, previewForModel } from "../core/changeset.js";
import { excelAnchor, linkifyCitations, pptAnchor, renderMarkdown, wordAnchor, WORD_NON_PARAGRAPH_INDEX_VERBS } from "../core/citations.js";
import { createLlmClient, UNREACHABLE } from "../core/client.js";
import { filterTargets, findMentions, insightsFor, mentionAtCaret, mentionContext, mentionTargets } from "../core/context-hints.js";
import { contractParagraphs } from "../core/contract.js";
import { gridDiff, gridWarning, wordDiff } from "../core/diff.js";
import { createDocumentState, externalChangeNote, interruptionNote } from "../core/document-state.js";
import { explainRequest } from "../core/explain-selection.js";
import { createNetworkGuard } from "../core/guard.js";
import { asDocumentContent } from "../core/injection.js";
import { DEFAULT_ORDER, labelFromOffice, labelPolicy } from "../core/labels.js";
import { nextStep, onboardingComplete, onboardingSteps } from "../core/onboarding.js";
import { normalisePlan, planGate } from "../core/plan.js";
import { profileFromFacts, styleProfileClause } from "../core/style-profile.js";
import {
  createDocumentMetadataStore,
  createLocalHistoryStore,
  deriveTitle,
  exportHistoryJson,
  formatChangelogMarkdown,
  importHistoryJson,
  makeConversationId,
} from "../core/history.js";
import {
  completeQuery,
  expandSlashInput,
  filterSlashCommands,
  nextWordOf,
  parseNextSteps,
  slashAtCaret,
  slashCommandsFor,
  stripStreamingNextSteps,
  suggestNextQueries,
} from "../core/next-query.js";
import { MODES, modeSummary } from "../core/policy.js";
import { describePreflight, preflight } from "../core/preflight.js";
import { presentChanges } from "../core/present.js";
import { buildSystemPrompt } from "../core/prompt.js";
import { selectAutoSkill } from "../core/skillsRouter.js";
import { makeRestorePoint } from "../core/restore.js";
import { restoreToPoint } from "../core/restore-flow.js";
import {
  AUTH_KINDS,
  DEFAULTS,
  VISION_MODES,
  applyProfile,
  clearSettings,
  deleteCustomSkill,
  deleteProfile,
  exportConfig,
  importConfig,
  loadSettings,
  originOf,
  saveSettings,
  upsertCustomSkill,
  upsertProfile,
  validate,
} from "../core/settings.js";
import { createSkillTools } from "../core/skillTools.js";
import { appendToJournal, describeUndo, markRedone, markReverted, planRedo, planUndo } from "../core/undo.js";
import { VERBS, isRead, readsDocumentContent, toolDefinitions } from "../core/verbs.js";
import { attachedText, attachmentMessage, dataUrl, fitImage, resolveAttachment, resolveVision } from "../core/vision.js";
import { armYolo, endedBecause, formatRemaining, tickYolo } from "../core/yolo.js";
import { createAdapterFor, detectHost, gateVerbs, hostLabel } from "../hosts/registry.js";
import { LOGO_MARK_SVG } from "./logo.js";

const AUTH_LABELS = {
  bearer: "Bearer token (Authorization: Bearer …)",
  basic: "Username and password (HTTP basic auth)",
  header: "Custom header",
  none: "No authentication",
};

const VISION_LABELS = {
  on: "Enabled (default — model can see images & document captures)",
  auto: "Auto (only when server /models metadata advertises vision)",
  off: "Disabled (text-only; never send images)",
};

const CAPTURE_VERBS = new Set(["excel.capture_range", "ppt.capture_slide", "word.capture_page"]);

const MODE_SHORT = {
  "read-only": "Read",
  review: "Review",
  append: "Append",
  yolo: "Auto",
};

function safeLocalStorage() {
  try {
    return globalThis.localStorage;
  } catch {
    return null;
  }
}

const state = {
  settings: loadSettings(safeLocalStorage()),
  view: "chat",
  transcript: [], // { kind: "user"|"assistant"|"warning", text, thinking?, thinkingMs?, steps?, durationMs?, id?, error?, hint? }
  messages: [],
  promptHistory: [],
  historyCursor: -1,
  draft: "",
  streaming: false,
  applying: false,
  abort: null,
  guard: null,
  client: null,
  hostKind: null,
  adapter: null,
  docState: null,
  docFacts: null,
  supportedVerbs: [],
  serverModels: [],
  modelsFetchedFor: "",
  skills: [],
  slashCommands: [],
  mode: "read-only",
  modeUserSet: false,
  trackWordEdits: false,
  yoloArmed: null,
  yoloRemainingMs: 0,
  changeset: new Changeset(),
  reviewExpanded: false,
  unselectedChanges: new Set(), // changeIds explicitly unchecked in Review Card
  beforeCache: new Map(), // changeId -> before values/text for visual diff
  liveBubbleNode: null,
  liveEntry: null,
  deleteConfirmText: "",
  journal: [],
  restorePoints: [],
  timelineOpen: false,
  profileMenuOpen: false,
  settingsDraft: null,
  insights: [],
  nextQueries: [], // turn-n follow-up chips
  lastModelSuggestions: [],
  lastTurnActions: [],
  lastUserPrompt: "",
  liveSelection: null, // { label, contextText, active: boolean }
  mentions: [],
  mentionsLoading: false,
  popup: null, // { kind: "mention"|"slash", items: [], index: 0, range: { start, end } }
  ghost: null, // { full, suffix, source, command? }
  ghostDismissed: false,
  attachments: [], // { name, kind: "image"|"text", mime?, base64?, text?, originalLength? }
  attachedImages: [], // data URLs kept locally for resolveAttachment when visionMode === "off"
  pendingAsk: null,
  pendingPlan: null,
  styleProfile: null,
  styleProfileVersion: null,
  onboardingStep: "intro",
  onboardingDone: {},
  onboardingDraft: null,
  label: null,
  labelStatus: "unavailable",
  labelReason: "Labels unavailable in this host.",
  dragOver: false,
  officeReady: false,
  after: [],
  // Encrypted conversation history & changelog state (IndexedDB + opt-in hidden Office file metadata)
  conversationId: makeConversationId(),
  conversationCreatedAt: new Date().toISOString(),
  docId: "local",
  historyFilter: "doc", // "doc" | "all"
  savedHistory: [],
  saveToFile: false,
  fileMetaPresent: false,
  fileMetaLocked: false,
  filePassphrase: "",
  historyNotice: "",
  historyError: "",
  historyExportJson: "",
};

const historyStore = createLocalHistoryStore();
const docMetaStore = createDocumentMetadataStore();

let selectionTimer = null;

// ───────────────────────────────────────────────────────────────────────── helpers

/** A DOM element, briefly. `text` is set as text, never as markup. */
function h(tag, attrs = {}, ...children) {
  const node = document.createElement(tag);
  for (const [key, value] of Object.entries(attrs)) {
    if (value == null || value === false) continue;
    if (key === "class") node.className = value;
    else if (key === "text") node.textContent = String(value);
    else if (key === "html") node.innerHTML = value;
    else if (key === "dataset" && typeof value === "object") {
      for (const [dk, dv] of Object.entries(value)) if (dv != null) node.dataset[dk] = String(dv);
    } else if (key.startsWith("on")) node.addEventListener(key.slice(2).toLowerCase(), value);
    else node.setAttribute(key, value === true ? "" : String(value));
  }
  for (const child of children.flat(4)) {
    if (child == null || child === false) continue;
    node.append(child instanceof Node ? child : document.createTextNode(String(child)));
  }
  return node;
}

const root = () => document.getElementById("app");
const noop = () => {};
const toNull = () => null;

function ensureCustomSlashCommands() {
  if (!state.slashCommands.length && state.settings.customSkills.length) refreshSlashCommands();
}

function scrollToEnd() {
  const transcript = document.getElementById("transcript");
  if (transcript) transcript.scrollTop = transcript.scrollHeight;
}

function refreshSlashCommands() {
  state.slashCommands = slashCommandsFor(state.hostKind, state.skills, state.settings.customSkills);
}

async function copyTextSafe(text) {
  try {
    if (navigator.clipboard?.writeText) {
      await navigator.clipboard.writeText(text);
      return true;
    }
  } catch { /* fall through */ }
  try {
    const ta = document.createElement("textarea");
    ta.value = text;
    ta.style.position = "fixed";
    ta.style.opacity = "0";
    document.body.append(ta);
    ta.select();
    const ok = document.execCommand("copy");
    ta.remove();
    return Boolean(ok);
  } catch {
    return false;
  }
}

function handoffTargetsFor(host) {
  if (host === "excel") {
    return [
      { id: "word", label: "→ Word", prompt: "From Excel (llm-office handoff) — Turn these findings, numbers, and tables into a formatted Word executive report with clear headings and styled tables:" },
      { id: "powerpoint", label: "→ PPT", prompt: "From Excel (llm-office handoff) — Turn these findings and KPIs into a crisp PowerPoint executive deck with KPI callout cards and speaker notes:" },
      { id: "outlook", label: "→ Email", prompt: "From Excel (llm-office handoff) — Draft a concise executive update email summarizing these numbers and recommended actions:" },
    ];
  }
  if (host === "word") {
    return [
      { id: "powerpoint", label: "→ PPT", prompt: "From Word (llm-office handoff) — Turn this document summary into a clean slide-by-slide PowerPoint presentation with speaker notes:" },
      { id: "outlook", label: "→ Email", prompt: "From Word (llm-office handoff) — Draft a concise email summarizing these key points and next steps:" },
    ];
  }
  if (host === "powerpoint") {
    return [
      { id: "word", label: "→ Word", prompt: "From PowerPoint (llm-office handoff) — Expand this deck summary into a structured Word narrative memo with clear sections:" },
      { id: "outlook", label: "→ Email", prompt: "From PowerPoint (llm-office handoff) — Draft a concise email sharing this presentation's key takeaways and action items:" },
    ];
  }
  if (host === "outlook") {
    return [
      { id: "word", label: "→ Word", prompt: "From Outlook (llm-office handoff) — Turn this email/meeting summary into a structured Word document:" },
      { id: "powerpoint", label: "→ PPT", prompt: "From Outlook (llm-office handoff) — Turn these discussion points and decisions into a PowerPoint summary slide:" },
      { id: "excel", label: "→ Excel", prompt: "From Outlook (llm-office handoff) — Extract the action items, owners, and numbers below into a clean Excel tracking table:" },
    ];
  }
  return [];
}

function currentOrigin() {
  return originOf(state.settings.baseUrl);
}

function shortModelName(id) {
  const raw = String(id).trim();
  const tail = raw.includes("/") ? raw.split("/").pop() : raw;
  return tail.length > 20 ? `${tail.slice(0, 19)}…` : tail;
}

function formatMs(ms) {
  if (ms < 1000) return `${Math.round(ms)}ms`;
  return `${(ms / 1000).toFixed(1)}s`;
}

function friendlyVerb(name) {
  return String(name).replace(/^(excel|word|ppt|meta)\./, "").replace(/_/g, " ");
}

function anchorOfCall(verb, args = {}) {
  if (verb.startsWith("excel.")) {
    const sheet = args.sheet || state.docFacts?.activeSheet || "";
    const addr = args.address || args.source || args.cell;
    if (addr) return excelAnchor(sheet, addr);
    if (args.sheet) return excelAnchor(args.sheet, "A1");
  } else if (verb.startsWith("word.")) {
    if (Number.isInteger(args.index) && !WORD_NON_PARAGRAPH_INDEX_VERBS.has(verb)) return wordAnchor(args.index);
  } else if (verb.startsWith("ppt.")) {
    const slide = Number.isInteger(args.slide) ? args.slide : Number.isInteger(args.index) ? args.index : null;
    if (slide !== null) return pptAnchor(slide, args.shape);
  }
  return null;
}

function navigateToAnchor(anchor, button) {
  state.adapter.navigate(anchor).catch(() => {
    button.title = "Could not jump to this location in Office";
    button.classList.add("nav-failed");
  });
}

function targetLabelOfCall(verb, args = {}) {
  if (verb.startsWith("excel.")) {
    const addr = args.address || args.source || args.cell || "";
    if (args.sheet && addr) return `${args.sheet}!${addr}`;
    return addr || args.table || args.sheet || "";
  }
  if (verb.startsWith("word.")) {
    if (Number.isInteger(args.index) && !WORD_NON_PARAGRAPH_INDEX_VERBS.has(verb)) return `¶${args.index}`;
    return args.target || args.style || "";
  }
  if (verb.startsWith("ppt.")) {
    const slideIdx = Number.isInteger(args.slide) ? args.slide : Number.isInteger(args.index) ? args.index : null;
    const slide = slideIdx !== null ? `Slide ${slideIdx + 1}` : "";
    return args.shape ? `${slide} · ${args.shape}`.trim() : slide;
  }
  return args.name || args.query || "";
}

function isVisionAllowed() {
  const modelInfo = state.serverModels.find((m) => m.id === state.settings.model) ?? null;
  return resolveVision({ visionMode: state.settings.visionMode, modelInfo });
}

function refreshServerModelsLazy() {
  if (state.settings.visionMode !== "auto" || !state.settings.baseUrl || !state.settings.model || state.serverModels.length) return;
  const key = `${state.settings.baseUrl}|${state.settings.model}`;
  if (state.modelsFetchedFor === key) return;
  state.modelsFetchedFor = key;
  const before = isVisionAllowed();
  state.client?.listModels?.().then((models) => {
    state.serverModels = models;
    if (isVisionAllowed() !== before && state.view === "chat" && !state.streaming) {
      render({ preserveScroll: true, preserveFocus: true });
    }
  }).catch(noop);
}

function refreshModeBarDom() {
  const old = document.getElementById("mode-bar");
  if (old) old.replaceChildren(...modeBarEl().childNodes);
}

function effectiveMode() {
  if (!state.settings.toolsEnabled) return "read-only";
  if (!state.settings.allowWrites) return "read-only";
  if (state.modeUserSet && MODES.includes(state.mode)) return state.mode;
  return "review";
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
    setMode("review");
  }
}

function startYoloTicker() {
  setInterval(() => {
    if (effectiveMode() !== "yolo" || !state.yoloArmed) return;
    const tick = tickYolo({ armed: state.yoloArmed, now: Date.now() });
    state.yoloRemainingMs = tick.remainingMs;
    if (tick.drop) {
      setMode("review", { user: true, reason: tick.notice });
      if (state.streaming) refreshModeBarDom();
      else if (state.view !== "settings") render();
    } else {
      const badge = document.getElementById("yolo-timer");
      if (badge) badge.textContent = formatRemaining(tick.remainingMs);
    }
  }, 5000);
}

function connect() {
  state.guard = createNetworkGuard({
    origin: currentOrigin(),
    window: globalThis,
    install: typeof window !== "undefined",
  });
  state.client = createLlmClient({ settings: state.settings, guard: state.guard });
}

function hintFor(error) {
  switch (error?.code) {
    case "AUTH":
      return "The server refused the credential. Check the key, basic-auth pair or header name/value, and CORS settings.";
    case "NOT_CONFIGURED":
      return "Open Settings and enter the base URL and a model.";
    case "BLOCKED":
      return "The guard refused that address: it is not the origin in your settings.";
    case "UNREACHABLE":
      return "Check that the server sends Access-Control-Allow-Origin for this page, and that both sides agree about https.";
    case "TIMEOUT":
      return "The server did not answer in time. A local model may still be loading.";
    case "RATE_LIMIT":
      return "The server asked us to slow down.";
    case "NOT_FOUND":
      return "No such model at this address. Check the model id and whether the base URL needs /v1.";
    case "BAD_REQUEST":
      return "The server rejected the request; a base URL pointing at the wrong path is the usual cause.";
    default:
      return "";
  }
}

function installedSkillsFor(hostKind) {
  const all = Array.isArray(globalThis.__LLM_OFFICE_SKILLS__) ? globalThis.__LLM_OFFICE_SKILLS__ : [];
  const noNotes = hostKind === "powerpoint" && !state.supportedVerbs.includes("ppt.set_notes");
  return all.filter((skill) => (!skill.hosts?.length || skill.hosts.includes(hostKind)) && !(noNotes && skill.name === "ppt-speaker-notes"));
}

function refreshNextQueries() {
  state.nextQueries = suggestNextQueries({
    host: state.hostKind,
    actions: state.lastTurnActions,
    pendingCount: state.changeset.pending.length,
    modelSuggestions: state.lastModelSuggestions,
    selection: state.liveSelection?.active ? state.liveSelection : null,
    lastUserPrompt: state.lastUserPrompt,
    turnCount: state.promptHistory.length,
    supportedVerbs: state.supportedVerbs,
    limit: 3,
  });
}

function renderAssistantBody(node, text) {
  if (!text) {
    node.textContent = "";
    return;
  }
  const linked = state.hostKind ? linkifyCitations(text, { host: state.hostKind }) : text;
  node.innerHTML = renderMarkdown(linked);
  if (!state.adapter?.navigate) return;
  for (const button of node.querySelectorAll("button.cite[data-anchor], button.citation[data-anchor]")) {
    button.addEventListener("click", () => {
      navigateToAnchor(button.getAttribute("data-anchor"), button);
    });
  }
}

/** Poll active Office selection into a clean toggleable Context Pill. */
async function refreshLiveSelection() {
  if (!state.adapter || !state.hostKind || state.streaming || state.applying) return;
  const wasActive = state.liveSelection ? state.liveSelection.active : true;
  try {
    if (state.hostKind === "excel") {
      const sel = await state.adapter.execute({ verb: "excel.get_selection", args: {} });
      const addr = sel.address ? `${sel.sheet}!${sel.address}` : "";
      if (sel.sheet) state.docFacts = { ...(state.docFacts ?? {}), activeSheet: sel.sheet };
      if (!addr) {
        state.liveSelection = null;
      } else {
        const rows = sel.values.length;
        const cols = sel.values[0]?.length ?? 0;
        const cells = rows * cols;
        const preview = sel.values
          .slice(0, 12)
          .map((r) => r.slice(0, 10).join("\t"))
          .join("\n");
        const rawFormula = sel.formula ?? sel.formulas?.[0]?.formula ?? sel.formulas?.[0]?.[0];
        const formula = typeof rawFormula === "string" && rawFormula.startsWith("=") ? rawFormula : "";
        state.liveSelection = {
          host: "excel",
          sheet: sel.sheet,
          address: sel.address,
          formula,
          label: cells > 1 ? `${addr} (${cells} cells)` : addr,
          anchor: excelAnchor(sel.sheet, sel.address),
          contextText: `ACTIVE SELECTION (${addr}):\n${preview}`,
          active: wasActive,
        };
      }
    } else if (state.hostKind === "word") {
      const sel = await state.adapter.execute({ verb: "word.read_selection", args: {} });
      const raw = sel.text.trim();
      if (!raw) {
        state.liveSelection = null;
      } else {
        const words = raw.split(/\s+/).length;
        state.liveSelection = {
          host: "word",
          text: raw,
          paragraph: sel.paragraph,
          style: sel.style,
          label: words === 1 ? `“${raw.slice(0, 22)}”` : `${words} words selected`,
          anchor: sel.anchor,
          contextText: `ACTIVE SELECTION (${words} words):\n${raw.slice(0, 4000)}`,
          active: wasActive,
        };
      }
    } else if (state.hostKind === "powerpoint") {
      const sel = await state.adapter.execute({ verb: "ppt.get_selection", args: {} }).catch(toNull);
      if (sel?.slides?.length) {
        const firstIdx = sel.slides[0];
        const shapeCount = sel.shapes.length;
        const label = shapeCount ? `Slide ${firstIdx + 1} · ${shapeCount} shape${shapeCount === 1 ? "" : "s"}` : `Slide ${firstIdx + 1}`;
        state.liveSelection = {
          host: "powerpoint",
          slides: sel.slides,
          shapes: sel.shapes,
          label,
          anchor: pptAnchor(firstIdx),
          contextText: `ACTIVE SELECTION: ${label}${shapeCount ? ` (${sel.shapes.map((s) => s.name).join(", ")})` : ""}`,
          active: wasActive,
        };
      } else {
        state.liveSelection = null;
      }
    } else if (state.hostKind === "outlook") {
      const msg = await state.adapter.execute({ verb: "outlook.read_message", args: {} }).catch(toNull);
      if (msg && (msg.subject || msg.body)) {
        const label = msg.subject ? msg.subject.slice(0, 32) : "Current email";
        state.liveSelection = {
          host: "outlook",
          subject: msg.subject,
          text: msg.body,
          label,
          anchor: null,
          contextText: `ACTIVE MESSAGE (${label}):\n${String(msg.body || "").slice(0, 4000)}`,
          active: wasActive,
        };
      } else {
        state.liveSelection = null;
      }
    }
  } catch {
    /* ignore transient selection read errors */
  }
  updateSelectionPillDom();
}

function updateSelectionPillDom() {
  const pill = document.getElementById("selection-pill");
  const explainBtn = document.getElementById("explain-selection");
  const configured = Boolean(state.settings.baseUrl && state.settings.model);
  if (explainBtn) {
    explainBtn.hidden = !state.liveSelection;
    explainBtn.disabled = !configured || !state.liveSelection?.active || state.streaming;
  }
  if (!pill) return;
  if (!state.liveSelection) {
    pill.hidden = true;
    return;
  }
  pill.hidden = false;
  pill.classList.toggle("off", !state.liveSelection.active);
  const label = pill.querySelector(".sel-label");
  if (label) label.textContent = state.liveSelection.label;
  pill.title = state.liveSelection.active
    ? "Included automatically as context on your next message (click to mute)"
    : "Muted — click to include your live Office selection as context";
}

function currentLabelPolicy(mode = effectiveMode()) {
  return labelPolicy({
    label: state.label,
    status: state.labelStatus,
    mode,
    allowWrites: state.settings.allowWrites,
    threshold: state.settings.labelPolicy?.threshold,
    unknownIsRestricted: state.settings.labelPolicy?.unknownIsRestricted,
  });
}

async function refreshLabel() {
  const res = labelFromOffice(globalThis.Office);
  const final = res.status === "pending" ? await res.promise : res;
  state.label = final.label;
  state.labelStatus = final.status;
  state.labelReason = final.reason;
}

async function refreshStyleProfile(snapshot) {
  if (!state.adapter || !state.settings.followConventions) {
    state.styleProfile = null;
    state.styleProfileVersion = null;
    return;
  }
  const version = state.adapter.version();
  if (state.styleProfileVersion === version) return;
  if (state.hostKind === "excel") {
    const sheet = state.liveSelection?.sheet;
    const address = state.liveSelection?.address || "A1:F20";
    const [fmt, tables] = await Promise.all([
      state.adapter.execute({ verb: "excel.read_format", args: { sheet, address } }).catch(toNull),
      state.adapter.execute({ verb: "excel.list_tables", args: {} }).catch(toNull),
    ]);
    state.styleProfile = profileFromFacts({
      host: "excel",
      formats: fmt?.format?.numberFormat,
      tableStyles: tables?.tables?.map((t) => t.name),
    });
  } else if (state.hostKind === "word") {
    const [listed, sel] = await Promise.all([
      state.adapter.execute({ verb: "word.list_styles", args: {} }).catch(toNull),
      state.liveSelection?.style
        ? Promise.resolve({ style: state.liveSelection.style })
        : state.adapter.execute({ verb: "word.read_selection", args: {} }).catch(toNull),
    ]);
    state.styleProfile = profileFromFacts({
      host: "word",
      styles: listed?.styles?.map((s) => s.name),
      selectionStyle: sel?.style,
    });
  } else if (state.hostKind === "powerpoint") {
    const theme = await state.adapter.execute({ verb: "ppt.read_theme", args: {} }).catch(toNull);
    state.styleProfile = profileFromFacts({ host: "powerpoint", theme });
  } else {
    state.styleProfile = null;
  }
  state.styleProfileVersion = version;
}

function subscribeSelectionEvents() {
  const doc = globalThis.Office?.context?.document;
  const eventType = globalThis.Office?.EventType?.DocumentSelectionChanged;
  if (doc?.addHandlerAsync && eventType) {
    try {
      doc.addHandlerAsync(eventType, () => {
        clearTimeout(selectionTimer);
        selectionTimer = setTimeout(() => {
          void refreshLiveSelection();
        }, 350);
      });
    } catch {
      /* host does not support selection events */
    }
  }
  window?.addEventListener?.("focus", () => {
    if (state.adapter && !state.streaming) void refreshLiveSelection();
  });
}

async function refreshDocumentHints() {
  try {
    if (typeof state.adapter.mentionables === "function") {
      const parts = await state.adapter.mentionables();
      state.mentions = mentionTargets(state.hostKind, parts);
    }
  } catch {
    state.mentions = [];
  }
  await refreshLiveSelection();
  const facts = {};
  if (state.hostKind === "excel") {
    const errs = await state.adapter.execute({ verb: "excel.find_errors", args: { max: 10 } }).catch(toNull);
    if (errs?.errors) facts.errors = errs.errors;
    if (state.liveSelection) facts.selection = state.liveSelection;
  } else if (state.hostKind === "word") {
    const comments = await state.adapter.execute({ verb: "word.list_comments", args: {} }).catch(toNull);
    if (comments?.comments) facts.comments = comments.comments;
  } else if (state.hostKind === "powerpoint") {
    const snap = await state.adapter.execute({ verb: "ppt.snapshot", args: {} }).catch(toNull);
    if (snap?.outline) facts.slides = snap.outline;
  }
  state.insights = insightsFor(state.hostKind, facts, { limit: 2 });
  await refreshLabel();
  refreshModeBarDom();
  ensureCustomSlashCommands();
  refreshNextQueries();
}

async function prefetchDiffsForPending() {
  for (const change of state.changeset.pending.slice(0, 20)) {
    try {
      if ((change.verb === "excel.write_range" || change.verb === "excel.write_formulas") && change.args?.address) {
        const after = change.args.values ?? change.args.formulas;
        let readAddress = change.args.address;
        if (Array.isArray(after) && after.length && !readAddress.includes(":")) {
          try {
            const p = parseRange(readAddress);
            const rows = after.length;
            const cols = Math.max(1, ...after.map((r) => (Array.isArray(r) ? r.length : 1)));
            readAddress = formatRange({
              start: p.start,
              end: { row: p.start.row + rows - 1, col: p.start.col + cols - 1 },
            });
          } catch {
            /* keep original address */
          }
        }
        let before = null;
        try {
          const read = await state.adapter.execute({
            verb: "excel.read_range",
            args: { sheet: change.args.sheet, address: readAddress, include_formulas: true },
          });
          if (Array.isArray(read?.values)) {
            const formulaAt = new Map((read.formulas ?? []).map((item) => [item.cell, item.formula]));
            const start = formulaAt.size ? parseRange(read.address).start : null;
            before = read.values.map((row, r) =>
              row.map((val, c) => {
                if (!start) return val;
                const f = formulaAt.get(formatCell({ row: start.row + r, col: start.col + c }));
                return typeof f === "string" && f.startsWith("=") ? f : val;
              }),
            );
          }
        } catch {
          before = null;
        }
        state.beforeCache.set(change.id, { kind: "grid", before, after });
      } else if ((change.verb === "word.replace_paragraph" || change.verb === "word.apply_redline_diff") && Number.isInteger(change.args?.index)) {
        const read = await state.adapter.execute({ verb: "word.read_paragraphs", args: { start: change.args.index, count: 1 } });
        const beforeText = read?.paragraphs?.[0]?.text ?? "";
        const afterText = String(change.args.new_text ?? change.args.text ?? change.args.revised ?? "");
        state.beforeCache.set(change.id, { kind: "word", before: beforeText, after: afterText });
      } else if (change.verb === "word.replace_selection") {
        const read = await state.adapter.execute({ verb: "word.read_selection", args: {} });
        state.beforeCache.set(change.id, { kind: "word", before: read.text, after: String(change.args.text ?? "") });
      } else if (change.verb === "ppt.set_shape_text" && Number.isInteger(change.args?.slide) && change.args?.shape) {
        const read = await state.adapter.execute({ verb: "ppt.read_slide", args: { index: change.args.slide } });
        const shape = read.shapes.find((s) => s.name === change.args.shape);
        state.beforeCache.set(change.id, { kind: "word", before: shape?.text ?? "", after: String(change.args.text ?? "") });
      } else if (change.verb === "ppt.set_notes" && Number.isInteger(change.args?.slide)) {
        const read = await state.adapter.execute({ verb: "ppt.read_notes", args: { slide: change.args.slide } });
        state.beforeCache.set(change.id, { kind: "word", before: read.notes ?? "", after: String(change.args.text ?? "") });
      }
    } catch {
      /* preview still renders without before-state */
    }
  }
}

function pruneUnselectedChanges() {
  const pendingIds = new Set(state.changeset.pending.map((c) => c.id));
  for (const id of [...state.unselectedChanges]) {
    if (!pendingIds.has(id)) state.unselectedChanges.delete(id);
  }
}

// ─────────────────────────────────────────────────────────────────────── the shell

function headerEl() {
  const configured = Boolean(state.settings.baseUrl && state.settings.model);
  const report = state.guard.report();
  const hostSuffix = state.hostKind ? ` · ${hostLabel(state.hostKind)} (${state.supportedVerbs.length} tools)` : "";
  const fullStatus = configured
    ? `${state.settings.model} · ${originOf(state.settings.baseUrl)}${hostSuffix}`
    : "Not configured — click to open Settings";

  const modelPill = h(
    "button",
    {
      type: "button",
      class: `model-pill${configured ? "" : " unconfigured"}`,
      id: "model-pill",
      title: fullStatus,
      onclick: () => {
        if (state.settings.profiles?.length) {
          state.profileMenuOpen = !state.profileMenuOpen;
          render({ preserveScroll: true, preserveFocus: true });
        } else {
          show("settings");
        }
      },
    },
    h("span", { class: `dot ${configured ? "ok" : "off"}` }),
    h("span", { class: "model-pill-label" }, configured ? shortModelName(state.settings.model) : "Configure"),
    state.settings.profiles?.length ? h("span", { class: "caret" }, "▾") : null,
  );

  const shieldButton = h(
    "button",
    {
      type: "button",
      class: `icon-button shield-btn${state.view === "network" ? " on" : ""}${report.refused ? " alert" : ""}`,
      title: report.refused
        ? `Network Guard blocked ${report.refused} unexpected request(s) — click to inspect`
        : `Network Guard active · 0 unexpected requests (${report.contacts.length} allowed host${report.contacts.length === 1 ? "" : "s"})`,
      onclick: () => {
        state.profileMenuOpen = false;
        show(state.view === "network" ? "chat" : "network");
      },
    },
    `🔒 ${report.refused}`,
  );

  const profilePopover =
    state.profileMenuOpen && state.settings.profiles?.length
      ? h(
          "div",
          { class: "profile-popover", id: "profile-popover" },
          h("div", { class: "popover-head" }, "Switch model server"),
          ...state.settings.profiles.map((p) => {
            const active = p.baseUrl === state.settings.baseUrl && p.model === state.settings.model;
            return h(
              "button",
              {
                type: "button",
                class: `popover-item${active ? " active" : ""}`,
                disabled: state.streaming,
                onclick: () => {
                  const next = applyProfile(state.settings, p.id);
                  const saved = saveSettings(safeLocalStorage(), next);
                  state.settings = saved.settings;
                  state.serverModels = [];
                  state.modelsFetchedFor = "";
                  state.profileMenuOpen = false;
                  syncDefaultMode();
                  connect();
                  render();
                },
              },
              h("span", { class: "popover-name" }, `${active ? "● " : ""}${p.name}`),
              h("span", { class: "muted mono" }, shortModelName(p.model)),
            );
          }),
          h(
            "button",
            {
              type: "button",
              class: "popover-item manage",
              onclick: () => {
                state.profileMenuOpen = false;
                show("settings");
              },
            },
            "⚙ Manage profiles & settings…",
          ),
        )
      : null;

  const historyButton = h(
    "button",
    {
      type: "button",
      class: `icon-button history-btn${state.view === "history" ? " on" : ""}${state.fileMetaPresent ? " has-file-meta" : ""}`,
      title: state.fileMetaPresent
        ? "Conversation history & changelog (hidden file metadata active on this document)"
        : "Conversation history & changelog (encrypted on-device)",
      onclick: () => {
        state.profileMenuOpen = false;
        if (state.view === "history") show("chat");
        else {
          state.historyNotice = "";
          state.historyError = "";
          refreshSavedHistory().then(() => render());
          show("history");
        }
      },
    },
    state.savedHistory.length ? `↺ ${state.savedHistory.length}` : "↺",
  );

  const labelChip =
    state.labelStatus === "available" && state.label
      ? h(
          "span",
          {
            class: `label-chip${currentLabelPolicy().restricted ? " restricted" : ""}`,
            id: "label-chip",
            title: state.label.tooltip || `Sensitivity label: ${state.label.name}`,
          },
          state.label.name,
        )
      : null;

  return h(
    "header",
    { class: "topbar" },
    h(
      "button",
      { type: "button", class: "brand", title: "Chat", onclick: () => { state.profileMenuOpen = false; show("chat"); } },
      h("span", { class: "brand-mark", "aria-hidden": "true", html: LOGO_MARK_SVG }),
      h("span", { class: "brand-name" }, "llm-office"),
    ),
    labelChip,
    h("div", { class: "model-wrap" }, modelPill, profilePopover),
    h(
      "nav",
      { class: "topbar-actions" },
      historyButton,
      shieldButton,
      h(
        "button",
        {
          type: "button",
          class: `icon-button${state.view === "settings" ? " on" : ""}`,
          title: "Settings",
          onclick: () => {
            state.profileMenuOpen = false;
            show(state.view === "settings" ? "chat" : "settings");
          },
        },
        "⚙",
      ),
      state.transcript.length && state.view === "chat"
        ? h("button", { type: "button", class: "icon-button", title: "New chat", disabled: state.streaming || state.applying, onclick: () => newChat() }, "+")
        : null,
    ),
  );
}

function render({ preserveScroll = false, preserveFocus = false } = {}) {
  const app = root();
  // Preserve any unsent composer draft, caret position, and scroll offset across re-renders.
  const prevInput = document.getElementById("input");
  const prevTranscript = document.getElementById("transcript");
  const prevScrollTop = prevTranscript ? prevTranscript.scrollTop : 0;
  const savedDraft = prevInput
    ? { value: prevInput.value, start: prevInput.selectionStart, end: prevInput.selectionEnd, focused: document.activeElement === prevInput }
    : state.draft
      ? { value: state.draft, start: state.draft.length, end: state.draft.length, focused: false }
      : null;

  app.dataset.view = state.view;
  app.dataset.host = state.hostKind || "generic";
  const header = headerEl();
  const body =
    state.view === "welcome"
      ? welcomeView()
      : state.view === "settings"
        ? settingsView()
        : state.view === "network"
          ? networkView()
          : state.view === "history"
            ? historyView()
            : chatView();
  app.replaceChildren(header, body);

  if (savedDraft && state.view === "chat") {
    const nextInput = document.getElementById("input");
    if (nextInput && !nextInput.value && savedDraft.value) {
      nextInput.value = savedDraft.value;
      autoGrow(nextInput);
      updateGhostText(nextInput);
      if (savedDraft.focused && !preserveFocus && !state.pendingAsk) {
        nextInput.focus();
        if (typeof savedDraft.start === "number") nextInput.setSelectionRange?.(savedDraft.start, savedDraft.end ?? savedDraft.start);
      }
    }
  }

  for (const task of state.after.splice(0)) {
    try {
      task({ preserveFocus });
    } catch {
      /* view is already mounted */
    }
  }
  if (state.view === "chat") {
    if (preserveScroll) {
      const nextTranscript = document.getElementById("transcript");
      if (nextTranscript) nextTranscript.scrollTop = prevScrollTop;
    } else {
      scrollToEnd();
    }
    refreshServerModelsLazy();
  }
}

function show(view) {
  if (state.view === "settings" && view !== "settings") state.settingsDraft = null;
  state.view = view;
  render();
}

// ─────────────────────────────────────────────────────────────────── onboarding

function finishOnboarding(promptToLoad = "", { discardDraft = false } = {}) {
  const base = discardDraft ? state.settings : state.onboardingDraft;
  const written = saveSettings(safeLocalStorage(), {
    ...base,
    onboardedAt: new Date().toISOString(),
  });
  state.settings = written.settings;
  state.onboardingDraft = null;
  state.serverModels = [];
  state.modelsFetchedFor = "";
  syncDefaultMode();
  connect();
  state.view = "chat";
  render();
  if (promptToLoad && state.settings.baseUrl && state.settings.model) loadIntoComposer(promptToLoad);
}

function welcomeView() {
  const draft = state.onboardingDraft;
  const steps = onboardingSteps({ host: state.hostKind || "generic", settings: draft });
  const idx = steps.findIndex((s) => s.id === state.onboardingStep);
  const step = steps[idx];
  const isLast = idx === steps.length - 1;

  const advance = () => {
    state.onboardingDone[step.id] = true;
    if (isLast) {
      finishOnboarding();
      return;
    }
    state.onboardingStep = steps[idx + 1].id;
    render();
  };

  const stepContent = [];
  if (step.id === "intro") {
    stepContent.push(
      h("div", { class: "welcome-hero" }, h("span", { class: "welcome-mark", "aria-hidden": "true", html: LOGO_MARK_SVG }), h("strong", {}, "llm-office")),
      h("p", { class: "lede" }, step.body),
    );
  } else if (step.id === "model") {
    const baseInput = h("input", {
      id: "onboard-baseUrl",
      type: "text",
      value: draft.baseUrl,
      placeholder: "scheme://host:port/path",
      oninput: (e) => {
        draft.baseUrl = e.target.value;
      },
    });
    const modelInput = h("input", {
      id: "onboard-model",
      type: "text",
      value: draft.model,
      placeholder: "e.g. llama3.2, qwen2.5, gpt-4o",
      oninput: (e) => {
        draft.model = e.target.value;
      },
    });
    const keyInput = h("input", {
      id: "onboard-apiKey",
      type: "password",
      value: draft.apiKey,
      placeholder: "Optional for local servers",
      oninput: (e) => {
        draft.apiKey = e.target.value;
      },
    });
    const authSelect = h(
      "select",
      {
        id: "onboard-authKind",
        onchange: (e) => {
          draft.authKind = e.target.value;
        },
      },
      ...AUTH_KINDS.map((kind) => h("option", { value: kind, selected: draft.authKind === kind }, AUTH_LABELS[kind])),
    );
    stepContent.push(
      h("p", { class: "lede" }, step.body),
      h(
        "div",
        { class: "welcome-examples" },
        ...step.examples.map((ex) =>
          h(
            "button",
            {
              type: "button",
              class: "starter-card",
              onclick: () => {
                draft.baseUrl = ex.baseUrl;
                baseInput.value = ex.baseUrl;
                if (/^https?:\/\/(127\.0\.0\.1|localhost)\b/i.test(ex.baseUrl)) {
                  draft.authKind = "none";
                  authSelect.value = "none";
                }
              },
            },
            h("span", { class: "starter-title" }, ex.label),
            h("span", { class: "starter-desc mono" }, ex.baseUrl),
            h("span", { class: "starter-desc" }, ex.note),
          ),
        ),
      ),
      h("label", { class: "field" }, h("span", { class: "field-label" }, "Base URL"), baseInput),
      h("label", { class: "field" }, h("span", { class: "field-label" }, "Model"), modelInput),
      h("label", { class: "field" }, h("span", { class: "field-label" }, "Authentication"), authSelect),
      h("label", { class: "field" }, h("span", { class: "field-label" }, "API key (optional)"), keyInput),
    );
  } else if (step.id === "permissions") {
    stepContent.push(
      h("p", { class: "lede" }, step.body),
      h(
        "label",
        { class: "field checkbox" },
        h("input", {
          type: "checkbox",
          id: "onboard-toolsEnabled",
          checked: draft.toolsEnabled,
          onchange: (e) => {
            draft.toolsEnabled = e.target.checked;
          },
        }),
        h("span", {}, "Let the assistant read the open Office document"),
      ),
      h(
        "label",
        { class: "field checkbox" },
        h("input", {
          type: "checkbox",
          id: "onboard-allowWrites",
          checked: draft.allowWrites,
          onchange: (e) => {
            draft.allowWrites = e.target.checked;
          },
        }),
        h("span", {}, "Allow edits (Review card diffs + typed DELETE gate for deletions)"),
      ),
    );
  } else {
    stepContent.push(
      h("p", { class: "lede" }, step.body),
      h(
        "div",
        { class: "starter-grid" },
        ...step.examples.map((prompt) =>
          h(
            "button",
            {
              type: "button",
              class: "starter-card",
              onclick: () => finishOnboarding(prompt),
            },
            h("span", { class: "starter-desc" }, prompt),
          ),
        ),
      ),
    );
  }

  return h(
    "main",
    {
      class: "pane welcome-pane",
      id: "welcome-pane",
      tabindex: "0",
      onkeydown: (event) => {
        if (event.key === "Escape") {
          event.preventDefault();
          finishOnboarding("", { discardDraft: true });
        } else if (event.key === "Enter" && !event.target?.matches?.("button, a, textarea")) {
          event.preventDefault();
          advance();
        }
      },
    },
    h(
      "div",
      { class: "card welcome-card" },
      h("div", { class: "muted small" }, `Step ${idx + 1} of ${steps.length}`),
      h("h2", {}, step.title),
      ...stepContent,
      h(
        "div",
        { class: "row end welcome-actions" },
        idx > 0
          ? h(
              "button",
              {
                type: "button",
                id: "onboard-back",
                class: "secondary",
                onclick: () => {
                  state.onboardingStep = steps[idx - 1].id;
                  render();
                },
              },
              "Back",
            )
          : null,
        h("button", { type: "button", id: "onboard-skip", class: "secondary", onclick: () => finishOnboarding("", { discardDraft: true }) }, "Skip"),
        h("button", { type: "button", id: isLast ? "onboard-done" : "onboard-next", class: "primary", onclick: advance }, isLast ? "Done" : "Next"),
      ),
    ),
  );
}

// ─────────────────────────────────────────────────────────────────── the settings

function settingsView() {
  state.settingsDraft ??= { ...state.settings, profiles: [...state.settings.profiles] };
  const draft = state.settingsDraft;
  draft.profiles = [...state.settings.profiles];
  const messages = h("div", { class: "form-status", id: "form-status" });
  const authGroups = {};
  let profileNameValue = "";

  const field = (name, label, attrs = {}, hint = "") => {
    const input = h("input", {
      id: `field-${name}`,
      name,
      type: attrs.type ?? "text",
      value: draft[name],
      placeholder: attrs.placeholder ?? "",
      autocomplete: attrs.autocomplete ?? "off",
      spellcheck: "false",
      oninput: (event) => {
        draft[name] = event.target.value;
        refresh();
      },
    });
    return h("label", { class: "field" }, h("span", { class: "field-label" }, label), input, hint ? h("span", { class: "field-hint" }, hint) : null);
  };

  const authGroup = (kind, ...children) => {
    const group = h("div", { class: "auth-fields", dataset: { kind } }, ...children);
    authGroups[kind] = group;
    return group;
  };

  const modelList = h("datalist", { id: "model-options" });
  const modelChips = h("div", { class: "model-chips", id: "model-chips", hidden: true });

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

  const profilesCard = h(
    "div",
    { class: "card profiles-card" },
    h("div", { class: "field-label" }, "Saved profiles (1-click switch from header)"),
    draft.profiles.length
      ? h(
          "div",
          { class: "profile-chips" },
          ...draft.profiles.map((p) =>
            h(
              "span",
              { class: "profile-chip" },
              h(
                "button",
                {
                  type: "button",
                  class: "profile-chip-use",
                  title: `${p.baseUrl} · ${p.model}`,
                  disabled: state.streaming,
                  onclick: () => {
                    const next = applyProfile(state.settings, p.id);
                    const written = saveSettings(safeLocalStorage(), next);
                    state.settings = written.settings;
                    state.settingsDraft = null;
                    state.serverModels = [];
                    state.modelsFetchedFor = "";
                    syncDefaultMode();
                    connect();
                    render();
                  },
                },
                `${p.name}`,
              ),
              h(
                "button",
                {
                  type: "button",
                  class: "profile-chip-del",
                  title: "Delete profile",
                  disabled: state.streaming,
                  onclick: () => {
                    const next = deleteProfile(state.settings, p.id);
                    const written = saveSettings(safeLocalStorage(), next);
                    state.settings = written.settings;
                    render();
                  },
                },
                "×",
              ),
            ),
          ),
        )
      : h("p", { class: "field-hint" }, "Save multiple local or remote OpenAI-compatible servers here to switch models in one click."),
    h(
      "div",
      { class: "row" },
      h("input", {
        type: "text",
        placeholder: "Profile name (e.g. Local Ollama, Work GPU)",
        oninput: (e) => {
          profileNameValue = e.target.value;
        },
      }),
      h(
        "button",
        {
          type: "button",
          class: "secondary",
          disabled: state.streaming,
          onclick: () => {
            const check = validate(draft);
            if (!check.ok) {
              attempted = true;
              refresh();
              return;
            }
            const next = upsertProfile(check.settings, profileNameValue);
            const written = saveSettings(safeLocalStorage(), next);
            state.settings = written.settings;
            state.settingsDraft = null;
            syncDefaultMode();
            connect();
            render();
          },
        },
        "Save profile",
      ),
    ),
  );

  let includeSecrets = true;
  let pasteOpen = false;
  const syncStatus = h("div", { class: "sync-status" });
  const pasteBox = h("textarea", {
    class: "sync-paste-box",
    rows: "4",
    placeholder: "Paste llm-office config JSON here…",
    spellcheck: "false",
  });
  const pasteWrap = h(
    "div",
    { class: "sync-paste-wrap", hidden: true },
    pasteBox,
    h(
      "div",
      { class: "row end" },
      h(
        "button",
        {
          type: "button",
          class: "secondary",
          onclick: () => {
            pasteOpen = false;
            pasteWrap.hidden = true;
          },
        },
        "Close",
      ),
      h(
        "button",
        {
          type: "button",
          class: "primary",
          onclick: () => applyImported(pasteBox.value),
        },
        "Apply JSON",
      ),
    ),
  );
  const fileInput = h("input", {
    type: "file",
    accept: ".json,application/json",
    hidden: true,
    onchange: async (event) => {
      const file = event.target.files?.[0];
      event.target.value = "";
      if (!file) return;
      try {
        applyImported(await file.text());
      } catch (err) {
        syncStatus.replaceChildren(h("p", { class: "field-error" }, err?.message ?? "Could not read config file."));
      }
    },
  });

  function applyImported(raw) {
    if (state.streaming) {
      syncStatus.replaceChildren(h("p", { class: "field-hint warn" }, "Wait for the current response to finish before importing settings."));
      return;
    }
    try {
      const merged = importConfig(raw, state.settings);
      const written = saveSettings(safeLocalStorage(), merged);
      state.settings = written.settings;
      state.settingsDraft = null;
      state.serverModels = [];
      state.modelsFetchedFor = "";
      refreshSlashCommands();
      syncDefaultMode();
      connect();
      render();
      const note = document.querySelector(".sync-status");
      if (note) {
        const count = written.settings.profiles.length;
        const summary = `${written.settings.model || "server"}${count ? ` + ${count} profile${count === 1 ? "" : "s"}` : ""}`;
        note.replaceChildren(h("p", { class: "field-hint sync-ok" }, `Loaded shared config (${summary}) and saved.`));
      }
    } catch (err) {
      syncStatus.replaceChildren(h("p", { class: "field-error" }, err?.message ?? String(err)));
    }
  }

  async function copyConfig() {
    const json = exportConfig(draft, { includeSecrets });
    let copied = false;
    try {
      if (navigator.clipboard?.writeText) {
        await navigator.clipboard.writeText(json);
        copied = true;
      }
    } catch {
      copied = false;
    }
    if (!copied) {
      try {
        const ta = document.createElement("textarea");
        ta.value = json;
        ta.style.position = "fixed";
        ta.style.opacity = "0";
        document.body.append(ta);
        ta.select();
        copied = document.execCommand("copy");
        ta.remove();
      } catch {
        copied = false;
      }
    }
    if (copied) {
      syncStatus.replaceChildren(
        h("p", { class: "field-hint sync-ok" }, includeSecrets ? "Config copied — paste in Word, Excel, or PowerPoint." : "Config copied (API keys omitted)."),
      );
    } else {
      pasteBox.value = json;
      pasteOpen = true;
      pasteWrap.hidden = false;
      pasteBox.focus();
      pasteBox.select();
      syncStatus.replaceChildren(h("p", { class: "field-hint" }, "Clipboard write was blocked — press ⌘C / Ctrl+C to copy the JSON below."));
    }
  }

  async function pasteConfig() {
    try {
      if (navigator.clipboard?.readText) {
        const text = await navigator.clipboard.readText();
        if (text && text.trim()) {
          applyImported(text);
          return;
        }
      }
    } catch {
      /* WKWebView may block direct clipboard reads — fall through to inline paste box */
    }
    pasteOpen = !pasteOpen;
    pasteWrap.hidden = !pasteOpen;
    if (pasteOpen) {
      pasteBox.value = "";
      pasteBox.focus();
      syncStatus.replaceChildren(h("p", { class: "field-hint" }, "Paste the copied config JSON below and click Apply JSON."));
    }
  }

  function downloadConfig() {
    const json = exportConfig(draft, { includeSecrets });
    try {
      const blob = new Blob([json], { type: "application/json" });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = "llm-office-config.json";
      document.body.append(a);
      a.click();
      a.remove();
      setTimeout(() => URL.revokeObjectURL(url), 1000);
      syncStatus.replaceChildren(h("p", { class: "field-hint sync-ok" }, "Exported llm-office-config.json."));
    } catch {
      pasteBox.value = json;
      pasteOpen = true;
      pasteWrap.hidden = false;
      syncStatus.replaceChildren(h("p", { class: "field-hint" }, "Download unavailable here — copy the JSON below."));
    }
  }

  const sharedConfigCard = h(
    "div",
    {
      class: "card sync-card",
      ondragover: (e) => {
        e.preventDefault();
        e.currentTarget.classList.add("drag-over");
      },
      ondragleave: (e) => e.currentTarget.classList.remove("drag-over"),
      ondrop: async (e) => {
        e.preventDefault();
        e.currentTarget.classList.remove("drag-over");
        const file = e.dataTransfer?.files?.[0];
        if (!file) return;
        try {
          applyImported(await file.text());
        } catch (err) {
          syncStatus.replaceChildren(h("p", { class: "field-error" }, err?.message ?? "Could not read dropped file."));
        }
      },
    },
    h("div", { class: "field-label" }, "Shared config across Excel, Word & PowerPoint"),
    h(
      "p",
      { class: "field-hint" },
      "Office apps sandbox local storage separately on macOS. Copy/paste or export one config file here, or run ",
      h("code", {}, "npm run config -- sync"),
      " to sync ~/.llm-office/config.json across all three apps at once.",
    ),
    h(
      "div",
      { class: "sync-actions" },
      h("button", { type: "button", class: "secondary", onclick: () => copyConfig() }, "Copy config"),
      h("button", { type: "button", class: "secondary", onclick: () => pasteConfig() }, "Paste config"),
      h("button", { type: "button", class: "secondary", onclick: () => downloadConfig() }, "Export JSON"),
      h("button", { type: "button", class: "secondary", onclick: () => fileInput.click() }, "Import JSON"),
    ),
    h(
      "label",
      { class: "field checkbox sync-secret-toggle" },
      h("input", {
        type: "checkbox",
        checked: includeSecrets,
        onchange: (e) => {
          includeSecrets = e.target.checked;
        },
      }),
      h("span", {}, "Include API keys & passwords when copying or exporting"),
    ),
    fileInput,
    pasteWrap,
    syncStatus,
  );

  let skillCmd = "";
  let skillHost = "all";
  let skillPrompt = "";
  const skillStatus = h("div", { class: "skill-status" });
  const customSkills = state.settings.customSkills;
  const customSkillsCard = h(
    "div",
    { class: "card skills-card" },
    h("div", { class: "field-label" }, "Custom / slash skills (synced across all Office apps)"),
    customSkills.length
      ? h(
          "div",
          { class: "profile-chips" },
          ...customSkills.map((sk) =>
            h(
              "span",
              { class: "profile-chip", title: sk.prompt },
              h(
                "span",
                { class: "skill-chip-label" },
                `/${sk.command}`,
                sk.hosts.length ? h("span", { class: "muted" }, ` · ${sk.hosts.join(",")}`) : null,
              ),
              h(
                "button",
                {
                  type: "button",
                  class: "profile-chip-del",
                  title: `Delete /${sk.command}`,
                  disabled: state.streaming,
                  onclick: () => {
                    const next = deleteCustomSkill(state.settings, sk.id);
                    const written = saveSettings(safeLocalStorage(), next);
                    state.settings = written.settings;
                    refreshSlashCommands();
                    render();
                  },
                },
                "×",
              ),
            ),
          ),
        )
      : h("p", { class: "field-hint" }, "Define reusable /commands (e.g. /house-style, /board-brief) that appear in the slash palette and Tab-completion."),
    h(
      "div",
      { class: "row" },
      h("input", {
        type: "text",
        placeholder: "/command (e.g. house-style)",
        oninput: (e) => {
          skillCmd = e.target.value;
        },
      }),
      h(
        "select",
        {
          onchange: (e) => {
            skillHost = e.target.value;
          },
        },
        h("option", { value: "all" }, "All apps"),
        h("option", { value: "excel" }, "Excel"),
        h("option", { value: "word" }, "Word"),
        h("option", { value: "powerpoint" }, "PowerPoint"),
        h("option", { value: "outlook" }, "Outlook"),
      ),
    ),
    h("textarea", {
      class: "sync-paste-box",
      rows: "2",
      placeholder: "Reusable instructions for this /command…",
      oninput: (e) => {
        skillPrompt = e.target.value;
      },
    }),
    h(
      "div",
      { class: "row end" },
      h(
        "button",
        {
          type: "button",
          class: "secondary",
          disabled: state.streaming,
          onclick: () => {
            if (!skillCmd.trim() || !skillPrompt.trim()) {
              skillStatus.replaceChildren(h("p", { class: "field-error" }, "Enter both a /command name and prompt instructions."));
              return;
            }
            const next = upsertCustomSkill(state.settings, {
              command: skillCmd,
              hosts: skillHost === "all" ? [] : [skillHost],
              prompt: skillPrompt,
            });
            const written = saveSettings(safeLocalStorage(), next);
            state.settings = written.settings;
            refreshSlashCommands();
            render();
          },
        },
        "Add / skill",
      ),
    ),
    skillStatus,
  );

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
      "Kept in this browser's local storage under one key on this machine, and sent nowhere except the base URL below.",
    ),
    profilesCard,
    sharedConfigCard,
    customSkillsCard,
    field("baseUrl", "Base URL", { placeholder: "scheme://host:port/path" }, "Full base URL up to (not including) /chat/completions. Ollama, LM Studio, and vLLM use /v1."),
    h(
      "label",
      { class: "field" },
      h("span", { class: "field-label" }, "Model"),
      h(
        "div",
        { class: "row" },
        h("input", {
          id: "field-model",
          name: "model",
          list: "model-options",
          value: draft.model,
          placeholder: "type a model id, or list models",
          autocomplete: "off",
          spellcheck: "false",
          oninput: (event) => {
            draft.model = event.target.value;
            refresh();
          },
        }),
        modelList,
        h("button", { type: "button", id: "list-models", class: "secondary", onclick: (event) => listModels(event.currentTarget) }, "List models"),
      ),
      modelChips,
    ),
    h("label", { class: "field" }, h("span", { class: "field-label" }, "Authentication"), authKind),
    authGroup("bearer", field("apiKey", "API key", { type: "password", placeholder: "sk-…" }, "Sent as Authorization: Bearer …")),
    authGroup("basic", field("username", "Username", { autocomplete: "username" }), field("password", "Password", { type: "password", autocomplete: "current-password" })),
    authGroup("header", field("headerName", "Header name", { placeholder: "api-key" }), field("headerValue", "Header value", { type: "password" })),
    h(
      "label",
      { class: "field checkbox" },
      h("input", {
        type: "checkbox",
        id: "field-toolsEnabled",
        checked: draft.toolsEnabled,
        onchange: (event) => {
          draft.toolsEnabled = event.target.checked;
          refresh();
        },
      }),
      h("span", {}, "Let the assistant read this Office document (Excel, Word, PowerPoint, Outlook)"),
    ),
    h(
      "label",
      { class: "field checkbox" },
      h("input", {
        type: "checkbox",
        id: "field-allowWrites",
        checked: draft.allowWrites,
        onchange: (event) => {
          draft.allowWrites = event.target.checked;
          refresh();
        },
      }),
      h("span", {}, "…and let it edit this document (Review, Append, timed Auto, Undo & Restore Points)"),
    ),
    h(
      "label",
      { class: "field checkbox" },
      h("input", {
        type: "checkbox",
        id: "field-followConventions",
        checked: draft.followConventions,
        onchange: (event) => {
          draft.followConventions = event.target.checked;
          state.styleProfileVersion = null;
          refresh();
        },
      }),
      h("span", {}, "Follow this document's formatting (number formats, styles, theme)"),
    ),
    h(
      "label",
      { class: "field" },
      h("span", { class: "field-label" }, "Vision & document captures"),
      h(
        "select",
        {
          id: "field-visionMode",
          onchange: (event) => {
            draft.visionMode = event.target.value;
            refresh();
          },
        },
        ...VISION_MODES.map((m) => h("option", { value: m, selected: draft.visionMode === m }, VISION_LABELS[m])),
      ),
      h("span", { class: "field-hint" }, "Controls excel.capture_range, ppt.capture_slide, and pasted images. Enabled by default; switch to Disabled for text-only models."),
    ),
    h(
      "div",
      { class: "card" },
      h("h3", {}, "Documents marked confidential"),
      h("p", { class: "muted small" }, "Local-only check using the sensitivity label exposed by Office. Never contacts any external service."),
      h(
        "label",
        { class: "field" },
        h("span", { class: "field-label" }, "Restrict automatic edits at or above"),
        h(
          "select",
          {
            id: "field-labelThreshold",
            onchange: (event) => {
              draft.labelPolicy = { ...draft.labelPolicy, threshold: event.target.value };
              refresh();
            },
          },
          ...DEFAULT_ORDER.map((tier) =>
            h("option", { value: tier, selected: draft.labelPolicy?.threshold === tier }, tier),
          ),
        ),
      ),
      h(
        "label",
        { class: "field checkbox" },
        h("input", {
          type: "checkbox",
          id: "field-unknownIsRestricted",
          checked: Boolean(draft.labelPolicy?.unknownIsRestricted),
          onchange: (event) => {
            draft.labelPolicy = { ...draft.labelPolicy, unknownIsRestricted: event.target.checked };
            refresh();
          },
        }),
        h("span", {}, "Treat hosts without sensitivity labels as restricted"),
      ),
    ),
    h(
      "div",
      { class: "row" },
      h(
        "button",
        {
          type: "button",
          id: "replay-onboarding",
          class: "secondary small",
          onclick: () => {
            state.onboardingDraft = { ...state.settings };
            state.onboardingDone = {};
            state.onboardingStep = "intro";
            show("welcome");
          },
        },
        "Show the walkthrough again",
      ),
    ),
    messages,
    h(
      "div",
      { class: "row end" },
      h("button", { type: "button", class: "danger", disabled: state.streaming, onclick: () => clearAll() }, "Clear all"),
      h("button", { type: "button", class: "secondary", onclick: () => show("chat") }, "Cancel"),
      h("button", { type: "submit", class: "primary", disabled: state.streaming }, "Save"),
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
    if (state.streaming) {
      messages.replaceChildren(h("p", { class: "field-hint warn" }, "Wait for the current response to finish before saving settings."));
      return false;
    }
    attempted = true;
    const check = validate(current);
    if (!check.ok) {
      refresh();
      return false;
    }
    const written = saveSettings(safeLocalStorage(), {
      ...check.settings,
      customSkills: state.settings.customSkills,
      onboardedAt: check.settings.onboardedAt || new Date().toISOString(),
    });
    state.settings = written.settings;
    state.settingsDraft = null;
    state.serverModels = [];
    state.modelsFetchedFor = "";
    syncDefaultMode();
    connect();
    state.view = "chat";
    render();
    if (!written.stored) {
      state.transcript.push({ kind: "warning", text: "This browser refused local storage: settings last until the pane closes." });
      render();
    }
    return true;
  }

  async function listModels(button) {
    if (state.streaming) {
      messages.replaceChildren(h("p", { class: "field-hint warn" }, "Wait for the current response to finish before listing models."));
      return;
    }
    const candidate = validate(draft).settings;
    const tempGuard = createNetworkGuard({ origin: originOf(candidate.baseUrl), window: globalThis, install: typeof window !== "undefined" });
    const tempClient = createLlmClient({ settings: candidate, guard: tempGuard });
    button.disabled = true;
    button.textContent = "Asking…";
    try {
      const models = await tempClient.listModels();
      state.serverModels = models;
      modelList.replaceChildren(...models.map((model) => h("option", { value: model.id }, model.name === model.id ? "" : model.name)));
      modelChips.hidden = !models.length;
      modelChips.replaceChildren(
        ...models.slice(0, 12).map((model) =>
          h(
            "button",
            {
              type: "button",
              class: "model-chip",
              onclick: () => {
                draft.model = model.id;
                const fieldModel = document.getElementById("field-model");
                if (fieldModel) fieldModel.value = model.id;
                refresh();
              },
            },
            model.id,
          ),
        ),
      );
      messages.replaceChildren(h("p", { class: "field-hint" }, models.length ? `${models.length} models offered. Pick one above, then Save.` : "The server returned no models."));
      if (!draft.model && models.length) {
        draft.model = models[0].id;
        const fieldModel = document.getElementById("field-model");
        if (fieldModel) fieldModel.value = models[0].id;
      }
    } catch (error) {
      // Spread, not a null child: replaceChildren renders null as the word "null", so a server
      // error with no remedy printed "The server answered 500 when asked for its models.null".
      const hint = hintFor(error);
      messages.replaceChildren(...[h("p", { class: "field-error" }, error?.message ?? String(error)), hint ? h("p", { class: "field-hint warn" }, hint) : null].filter(Boolean));
    } finally {
      // Restore the guard to the persisted settings until the user presses Save.
      connect();
      button.disabled = false;
      button.textContent = "List models";
    }
  }

  const clearAll = () => {
    const had = clearSettings(safeLocalStorage());
    state.settings = { ...DEFAULTS, profiles: [], customSkills: [] };
    state.settingsDraft = null;
    state.serverModels = [];
    state.modelsFetchedFor = "";
    refreshSlashCommands();
    syncDefaultMode();
    connect();
    render();
    const status = document.getElementById("form-status");
    if (status) status.replaceChildren(h("p", { class: "field-hint" }, had ? "Settings, profiles, and credentials removed." : "There was nothing stored."));
  };

  refresh();
  return h("main", { class: "pane" }, form);
}

// ────────────────────────────────────────────────────────────────────── the chat

function modeBarEl() {
  if (!state.adapter) return null;
  const mode = effectiveMode();
  const canEdit = Boolean(state.settings.toolsEnabled && state.settings.allowWrites);
  const lp = currentLabelPolicy(mode);

  const segments = MODES.map((m) => {
    const labelBlocked = lp.restricted && !lp.allowedModes.includes(m);
    const disabled = (!canEdit && m !== "read-only") || labelBlocked;
    const active = mode === m;
    return h(
      "button",
      {
        type: "button",
        class: `seg-btn${active ? " active" : ""}${m === "yolo" ? " auto" : ""}`,
        "aria-pressed": active ? "true" : "false",
        disabled,
        title: !canEdit && m !== "read-only" ? "Enable document edits in Settings to use this mode" : labelBlocked ? lp.note : modeSummary(m),
        onclick: () => {
          setMode(m, { user: true });
          render();
        },
      },
      MODE_SHORT[m],
      m === "yolo" && active && state.yoloArmed
        ? h("span", { class: "yolo-timer", id: "yolo-timer" }, formatRemaining(state.yoloRemainingMs))
        : null,
    );
  });

  const trackToggle =
    state.hostKind === "word" && typeof state.adapter?.setTrackEdits === "function" && canEdit
      ? h(
          "button",
          {
            type: "button",
            class: `track-pill${state.trackWordEdits ? " on" : ""}`,
            "aria-pressed": state.trackWordEdits ? "true" : "false",
            disabled: state.streaming || state.applying,
            title: "Make Word edits as Tracked Changes so every edit appears as a redline",
            onclick: () => {
              state.trackWordEdits = state.adapter.setTrackEdits(!state.trackWordEdits);
              render({ preserveScroll: true, preserveFocus: true });
            },
          },
          state.trackWordEdits ? "Track: ON" : "Track: OFF",
        )
      : null;

  return h(
    "div",
    { class: "mode-bar", id: "mode-bar" },
    h("div", { class: "segmented", role: "group", "aria-label": "Editing mode" }, ...segments),
    trackToggle,
    h("span", { class: "spacer" }),
    state.labelStatus === "unavailable"
      ? h("span", { class: "label-status muted small", id: "label-status", title: state.labelReason }, "Labels unavailable")
      : null,
    canEdit
      ? h("span", { class: "tools-badge", title: `${hostLabel(state.hostKind)} · ${state.supportedVerbs.length} supported tools` }, `${hostLabel(state.hostKind)} · ${state.supportedVerbs.length}`)
      : h("button", { type: "button", class: "link small", onclick: () => show("settings") }, "Enable edits"),
  );
}

function diffPreviewEl(change) {
  const cached = state.beforeCache.get(change.id);
  if (!cached) return null;
  if (cached.kind === "word") {
    const ops = wordDiff(cached.before, cached.after);
    if (!ops.length) return null;
    const nodes = [];
    for (let i = 0; i < ops.length; i += 1) {
      const op = ops[i];
      if (i > 0 && ops[i - 1].op === "del" && op.op === "ins" && !/\s$/.test(ops[i - 1].text) && !/^\s/.test(op.text)) {
        nodes.push(" ");
      }
      nodes.push(op.op === "del" ? h("span", { class: "diff-del" }, op.text) : op.op === "ins" ? h("span", { class: "diff-ins" }, op.text) : op.text);
    }
    return h("div", { class: "diff-preview" }, ...nodes);
  }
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
          ...row.map((cell) => {
            const hasBefore = cell.changed && cell.was !== "" && cell.was != null;
            return h(
              "td",
              { class: `${cell.changed ? "changed" : ""} ${cell.formula ? "formula" : ""}`.trim() },
              hasBefore ? [h("span", { class: "diff-old" }, String(cell.was)), " → "] : null,
              cell.formula ? h("span", { class: "fx-tag" }, "fx") : null,
              h("span", { class: cell.changed ? "diff-new" : "" }, String(cell.value ?? "")),
            );
          }),
        ),
      ),
    ),
    diff.rows > diff.shownRows || diff.cols > diff.shownCols ? h("div", { class: "muted" }, `Showing ${diff.shownRows}×${diff.shownCols} of ${diff.rows}×${diff.cols}`) : null,
  );
}

function reviewCardEl() {
  const pending = state.changeset.pending;
  if (!pending.length) return null;
  pruneUnselectedChanges();
  const presented = presentChanges(pending);
  const selectedList = pending.filter((c) => !state.unselectedChanges.has(c.id));
  const mode = effectiveMode();
  const readOnly = mode === "read-only";
  const busy = state.applying || state.streaming;
  const lp = currentLabelPolicy(mode);
  const labelBlocksMode = lp.restricted && !lp.allowedModes.includes(mode);
  const blocked = busy || readOnly || labelBlocksMode;
  const labelNeedsDelete = lp.restricted && lp.requireDelete;
  const anyDestructive = pending.some((c) => c.risk === "destructive") || labelNeedsDelete;
  const selectedDestructive = selectedList.some((c) => c.risk === "destructive") || labelNeedsDelete;
  const deleteTyped = state.deleteConfirmText.trim().toUpperCase() === "DELETE";

  const renderItem = (change) => {
    const checked = !state.unselectedChanges.has(change.id);
    const isDestructive = change.risk === "destructive" || labelNeedsDelete;
    const anchor = anchorOfCall(change.verb, change.args);
    const targetLabel = targetLabelOfCall(change.verb, change.args);
    return h(
      "div",
      { class: `review-item${checked ? "" : " muted-item"}` },
      h("input", {
        type: "checkbox",
        class: "review-check",
        checked,
        disabled: busy,
        title: "Include this change when applying",
        onchange: (e) => {
          if (e.target.checked) state.unselectedChanges.delete(change.id);
          else state.unselectedChanges.add(change.id);
          render({ preserveScroll: true, preserveFocus: true });
        },
      }),
      h(
        "div",
        { class: "review-item-main" },
        h(
          "div",
          { class: "review-item-head" },
          h("span", { class: `risk-tag ${change.risk}` }, change.risk),
          h("span", { class: "review-title" }, change.preview),
          anchor && state.adapter?.navigate
            ? h(
                "button",
                {
                  type: "button",
                  class: "cite",
                  title: `Highlight ${targetLabel} in ${hostLabel(state.hostKind)}`,
                  onclick: (event) => navigateToAnchor(anchor, event.currentTarget),
                },
                targetLabel,
              )
            : null,
        ),
        change.why ? h("div", { class: "review-why" }, change.why) : null,
        diffPreviewEl(change),
      ),
      h(
        "button",
        {
          type: "button",
          class: `secondary small${isDestructive ? " delete-gated" : ""}`,
          disabled: blocked || (isDestructive && !deleteTyped),
          title: readOnly
            ? "Switch out of Read mode to apply changes"
            : labelBlocksMode
              ? lp.note
              : isDestructive && !deleteTyped
                ? "Type DELETE below to unlock"
                : "Apply this change now",
          onclick: () => applyPending([change.id]),
        },
        "Apply",
      ),
    );
  };

  const applyLabel = state.applying
    ? "Applying…"
    : selectedList.length === pending.length
      ? selectedDestructive
        ? "Confirm & apply all"
        : `Apply all (${pending.length})`
      : `Apply selected (${selectedList.length})`;

  const bulkOrdered = pending.length > 20 ? [...pending].sort((a, b) => Number(b.risk === "destructive") - Number(a.risk === "destructive")) : pending;
  const bulkShown = state.reviewExpanded ? bulkOrdered : bulkOrdered.slice(0, 20);

  return h(
    "div",
    { class: `review-card${anyDestructive ? " destructive" : ""}`, id: "review-card" },
    h("div", { class: "row" }, h("strong", {}, presented.summary), h("span", { class: "spacer" }), h("span", { class: "muted small" }, `${selectedList.length}/${pending.length} selected`)),
    lp.banner ? h("div", { class: "warning-banner", id: "label-policy-banner" }, lp.banner.text) : null,
    ...(presented.mode === "grouped"
      ? presented.groups.map((g) => h("div", {}, h("div", { class: "field-label" }, `${g.label} (${g.changes.length})`), ...g.changes.map(renderItem)))
      : bulkShown.map(renderItem)),
    pending.length > 20 && !state.reviewExpanded
      ? h(
          "button",
          {
            type: "button",
            id: "review-expand-btn",
            class: "link small",
            disabled: busy,
            onclick: () => {
              state.reviewExpanded = true;
              render({ preserveScroll: true, preserveFocus: true });
            },
          },
          `Show all ${pending.length} (…and ${pending.length - 20} more queued changes)`,
        )
      : null,
    anyDestructive
      ? h(
          "label",
          { class: "confirm-delete" },
          labelNeedsDelete && !pending.some((c) => c.risk === "destructive")
            ? "Type DELETE to unlock changes on this labelled document:"
            : "Type DELETE to unlock destructive changes:",
          h("input", {
            type: "text",
            value: state.deleteConfirmText,
            placeholder: "DELETE",
            disabled: busy,
            oninput: (event) => {
              state.deleteConfirmText = event.target.value;
              const unlocked = state.deleteConfirmText.trim().toUpperCase() === "DELETE";
              const btn = document.getElementById("apply-all-btn");
              if (btn) btn.disabled = blocked || !selectedList.length || (selectedDestructive && !unlocked);
              for (const gated of document.querySelectorAll("#review-card .delete-gated")) {
                gated.disabled = blocked || !unlocked;
              }
            },
          }),
        )
      : null,
    h(
      "div",
      { class: "row end" },
      h("button", { type: "button", class: "secondary", disabled: busy, onclick: () => discardPending() }, "Discard"),
      h(
        "button",
        {
          type: "button",
          id: "apply-all-btn",
          class: selectedDestructive ? "danger" : "primary",
          disabled: blocked || !selectedList.length || (selectedDestructive && !deleteTyped),
          title: readOnly ? "Switch out of Read mode to apply changes" : labelBlocksMode ? lp.note : "",
          onclick: () => applyPending(selectedList.map((c) => c.id)),
        },
        applyLabel,
      ),
    ),
  );
}

function planCardEl() {
  const pending = state.pendingPlan;
  if (!pending) return null;
  const { plan, gate } = pending;
  return h(
    "div",
    { class: "review-card plan-card", id: "plan-card" },
    h(
      "div",
      { class: "row" },
      h("strong", {}, "Plan"),
      h("span", { class: "spacer" }),
      h("span", { class: "muted small" }, `${plan.steps.length} step${plan.steps.length === 1 ? "" : "s"}`),
    ),
    ...plan.steps.map((step, i) =>
      h(
        "div",
        { class: "review-item" },
        h("span", { class: "plan-num" }, `${i + 1}.`),
        h(
          "div",
          { class: "review-item-main" },
          h("span", { class: "review-title" }, step.what),
          step.verb || step.where || step.estimate
            ? h(
                "div",
                { class: "review-why" },
                [step.where, step.verb, step.estimate].filter(Boolean).join(" · "),
              )
            : null,
        ),
      ),
    ),
    plan.assumptions.length ? h("div", { class: "review-why" }, `Assumptions: ${plan.assumptions.join("; ")}`) : null,
    plan.risks.length ? h("div", { class: "review-why" }, `Risks: ${plan.risks.join("; ")}`) : null,
    h("div", { class: "muted small" }, gate.note),
    h(
      "div",
      { class: "row end" },
      h(
        "button",
        {
          type: "button",
          id: "plan-cancel-btn",
          class: "secondary",
          onclick: () => cancelPendingPlan(false),
        },
        "Cancel",
      ),
      h(
        "button",
        {
          type: "button",
          id: "plan-edit-btn",
          class: "secondary",
          onclick: () => cancelPendingPlan(true),
        },
        "Edit the request",
      ),
      gate.wait
        ? h(
            "button",
            {
              type: "button",
              id: "plan-run-btn",
              class: "primary",
              onclick: () => pending.resolve({ accepted: true }),
            },
            "Run it",
          )
        : null,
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
  const nextRedo = reverted.find((entry) => entry.forward?.verb);
  const allUndoable = live.length > 1 && live.every((entry) => Boolean(entry.inverse));

  const drawer = state.timelineOpen
    ? h(
        "div",
        { class: "timeline-drawer", id: "timeline-drawer" },
        h("div", { class: "field-label" }, "Applied changes"),
        live.length
          ? h(
              "div",
              { class: "timeline-list" },
              ...[...live].reverse().slice(0, 12).map((entry) =>
                h(
                  "div",
                  { class: "timeline-row" },
                  h("span", { class: "timeline-text" }, entry.preview),
                  entry.inverse
                    ? h("button", { type: "button", class: "link small", disabled: state.applying || state.streaming, onclick: () => runUndo("one", entry.changeId) }, "Undo")
                    : h("span", { class: "muted small" }, "fixed"),
                ),
              ),
            )
          : h("div", { class: "muted small" }, "All changes reverted."),
        state.restorePoints.length
          ? [
              h("div", { class: "field-label", style: "margin-top:6px" }, "Restore points"),
              h(
                "div",
                { class: "timeline-list" },
                ...[...state.restorePoints]
                  .map((pt, idx) => ({ pt, idx }))
                  .reverse()
                  .slice(0, 5)
                  .map(({ pt, idx }) =>
                    h(
                      "div",
                      { class: "timeline-row" },
                      h("span", { class: "timeline-text" }, `Checkpoint #${idx + 1} (${pt.changeIds.length} prior edits)`),
                      h("button", { type: "button", class: "link small", disabled: state.applying || state.streaming, onclick: () => rewindToIndex(idx) }, "Restore"),
                    ),
                  ),
              ),
            ]
          : null,
      )
    : null;

  return h(
    "div",
    { class: "undo-wrap" },
    drawer,
    h(
      "div",
      { class: "undo-bar", id: "undo-bar" },
      h(
        "button",
        {
          type: "button",
          class: "timeline-toggle",
          onclick: () => {
            state.timelineOpen = !state.timelineOpen;
            render({ preserveScroll: true, preserveFocus: true });
          },
        },
        `${live.length ? `${live.length} applied` : `${reverted.length} undone`} ${state.timelineOpen ? "▴" : "▾"}`,
      ),
      h("span", { class: "spacer" }),
      (() => {
        const lastUndoable = [...live].reverse().find((entry) => entry.inverse);
        return lastUndoable
          ? h("button", { type: "button", disabled: state.applying || state.streaming, title: `Undo: ${lastUndoable.preview}`, onclick: () => runUndo("one", lastUndoable.changeId) }, "Undo")
          : null;
      })(),
      live.length > 1
        ? h(
            "button",
            {
              type: "button",
              disabled: state.applying || state.streaming || !allUndoable,
              title: allUndoable ? "Undo all applied changes" : "Some applied changes cannot be undone",
              onclick: () => runUndo("all"),
            },
            "Undo all",
          )
        : null,
      nextRedo ? h("button", { type: "button", disabled: state.applying || state.streaming, onclick: () => runRedo(nextRedo.changeId) }, "Redo") : null,
    ),
  );
}

function nextQueryStripEl(configured) {
  if (!configured || state.streaming || state.applying || state.pendingAsk || state.pendingPlan || !state.nextQueries.length) return null;
  if (!state.transcript.length) return null; // empty state renders starter cards directly
  return h(
    "div",
    { class: "next-strip", id: "next-strip" },
    h("span", { class: "next-label", title: "Suggested next steps based on this workflow (click to send, ✎ to edit, or press Tab in empty box)" }, "Next"),
    h(
      "div",
      { class: "next-chips" },
      ...state.nextQueries.map((item) =>
        h(
          "span",
          { class: `next-chip${item.source === "model" ? " ai" : ""}` },
          h(
            "button",
            {
              type: "button",
              class: "next-chip-run",
              title: `${item.prompt} (click to send · Alt+click to edit)`,
              onclick: (event) => {
                if (event.altKey) loadIntoComposer(item.prompt);
                else runQuickPrompt(item.prompt);
              },
            },
            item.source === "model" ? "✦ " : "→ ",
            item.label,
          ),
          h(
            "button",
            {
              type: "button",
              class: "next-chip-edit",
              title: "Load into composer to edit first",
              onclick: () => loadIntoComposer(item.prompt),
            },
            "✎",
          ),
        ),
      ),
    ),
  );
}

function emptyStateEl(configured) {
  if (!configured) {
    return h(
      "div",
      { class: "empty" },
      h("div", { class: "empty-title" }, "Connect your model server"),
      h("p", { class: "muted" }, "Bring any OpenAI-compatible server — local or hosted. Your document never leaves your machine except to the one URL you set."),
      h("button", { type: "button", class: "primary", onclick: () => show("settings") }, "Open settings"),
    );
  }

  const starters = state.nextQueries;
  return h(
    "div",
    { class: "empty" },
    h("div", { class: "empty-title" }, state.hostKind ? `Ready in ${hostLabel(state.hostKind)}` : "Ask anything"),
    h("p", { class: "muted small" }, `Direct to ${originOf(state.settings.baseUrl)} · 0 third-party telemetry`),
    state.insights.length
      ? h(
          "div",
          { class: "insights" },
          ...state.insights.map((ins) =>
            h(
              "button",
              {
                type: "button",
                class: "insight-chip warn",
                disabled: state.streaming || state.applying,
                onclick: () => runQuickPrompt(ins.prompt),
              },
              ins.text,
            ),
          ),
        )
      : null,
    h(
      "div",
      { class: "starter-grid" },
      ...starters.map((item) =>
        h(
          "button",
          {
            type: "button",
            class: "starter-card",
            disabled: state.streaming || state.applying,
            onclick: () => runQuickPrompt(item.prompt),
          },
          h("span", { class: "starter-title" }, item.label),
          h("span", { class: "starter-desc" }, item.prompt),
        ),
      ),
    ),
    state.slashCommands.length
      ? h("p", { class: "muted small" }, "Tip: type / for skills, @ to reference sheets/slides, or paste a screenshot.")
      : null,
  );
}

function chatView() {
  const configured = Boolean(state.settings.baseUrl && state.settings.model);

  const transcript = h("div", { class: "transcript", id: "transcript" });
  for (let i = 0; i < state.transcript.length; i += 1) {
    const item = state.transcript[i];
    if (item.kind === "user") transcript.append(userBubble(item.text));
    else if (item.kind === "warning") transcript.append(h("div", { class: "warning-banner" }, item.text));
    else if (item === state.liveEntry && state.liveBubbleNode) transcript.append(state.liveBubbleNode);
    else transcript.append(assistantBubble(item, i));
  }

  const planCard = planCardEl();
  if (planCard) transcript.append(planCard);
  const reviewCard = reviewCardEl();
  if (reviewCard) transcript.append(reviewCard);
  const askCard = askCardEl();
  if (askCard) transcript.append(askCard);

  if (!state.transcript.length && !planCard && !reviewCard && !askCard) {
    transcript.append(emptyStateEl(configured));
  }

  const popupMenu = h("div", { class: "popup-menu", id: "popup-menu", hidden: true });

  const ghostLayer = h("div", { class: "ghost-layer", id: "ghost-layer", "aria-hidden": "true" });

  const composer = h("textarea", {
    id: "input",
    class: "composer-input",
    rows: 2,
    placeholder: configured ? "Ask anything… (/ for skills, @ to mention, Enter to send)" : "Configure a model server first",
    disabled: !configured,
    oninput: (event) => onComposerInput(event.target),
    onscroll: (event) => syncGhostScroll(event.target),
    onpaste: (event) => handleComposerPaste(event),
    onkeydown: (event) => onComposerKeyDown(event),
    onblur: () => closePopup(),
  });

  const fileInput = h("input", {
    type: "file",
    id: "attach-file",
    accept: "image/png,image/jpeg,image/webp,.csv,.tsv,.txt,.json,.md",
    multiple: true,
    hidden: true,
    onchange: (event) => handleAttachmentFiles(event.target.files),
  });

  const selectionPill = state.adapter
    ? h(
        "button",
        {
          type: "button",
          id: "selection-pill",
          class: `context-pill${state.liveSelection?.active === false ? " off" : ""}`,
          hidden: !state.liveSelection,
          title: state.liveSelection?.active
            ? "Included automatically as context on your next message (click to mute)"
            : "Muted — click to include your live Office selection as context",
          onclick: () => {
            if (!state.liveSelection) return;
            state.liveSelection.active = !state.liveSelection.active;
            updateSelectionPillDom();
          },
        },
        "📌 ",
        h("span", { class: "sel-label" }, state.liveSelection?.label ?? ""),
      )
    : null;

  const contextStrip =
    state.adapter || state.attachments.length
      ? h(
          "div",
          { class: "context-strip" },
          selectionPill,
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
    {
      class: `composer${state.dragOver ? " drag-over" : ""}`,
      ondragover: (e) => {
        e.preventDefault();
        if (!state.dragOver) {
          state.dragOver = true;
          e.currentTarget.classList.add("drag-over");
        }
      },
      ondragleave: (e) => {
        if (!e.currentTarget.contains(e.relatedTarget)) {
          state.dragOver = false;
          e.currentTarget.classList.remove("drag-over");
        }
      },
      ondrop: (e) => {
        e.preventDefault();
        state.dragOver = false;
        e.currentTarget.classList.remove("drag-over");
        if (e.dataTransfer?.files?.length) handleAttachmentFiles(e.dataTransfer.files);
      },
    },
    nextQueryStripEl(configured),
    popupMenu,
    contextStrip,
    h("div", { class: "composer-box" }, ghostLayer, composer),
    fileInput,
    h(
      "div",
      { class: "composer-actions" },
      state.slashCommands.length && configured
        ? h(
            "button",
            {
              type: "button",
              class: "tool-btn",
              id: "skills-btn",
              title: "Browse bundled Office skill playbooks (or type /)",
              onclick: () => toggleSlashPalette(),
            },
            "⚡ Skills",
          )
        : null,
      state.adapter
        ? h(
            "button",
            {
              type: "button",
              class: "tool-btn",
              id: "use-selection",
              title: "Refresh live selection or insert selected text",
              onclick: () => useSelection(),
            },
            "Selection",
          )
        : null,
      state.adapter
        ? h(
            "button",
            {
              type: "button",
              class: "tool-btn",
              id: "explain-selection",
              hidden: !state.liveSelection,
              disabled: !configured || !state.liveSelection?.active || state.streaming,
              title: "Explain the current selection with clickable citations (Alt-click to edit first)",
              onclick: (event) => explainCurrentSelection(event),
            },
            "Explain",
          )
        : null,
      state.adapter &&
      state.settings.toolsEnabled &&
      isVisionAllowed() &&
      ((state.hostKind === "excel" && state.supportedVerbs.includes("excel.capture_range")) ||
        (state.hostKind === "powerpoint" && state.supportedVerbs.includes("ppt.capture_slide")))
        ? h(
            "button",
            {
              type: "button",
              class: "tool-btn",
              id: "look-selection",
              disabled: !configured || state.streaming,
              title: state.hostKind === "powerpoint" ? "Capture and visually inspect the current slide" : "Capture and visually inspect the current selection",
              onclick: () => lookCurrentSelection(),
            },
            "👁 Look",
          )
        : null,
      configured
        ? h(
            "button",
            {
              type: "button",
              class: "tool-btn",
              id: "attach-btn",
              title: "Attach an image (or paste Ctrl/Cmd+V) or drop a CSV/text file",
              onclick: () => fileInput.click(),
            },
            "+ Attach",
          )
        : null,
      h("span", { class: "spacer" }),
      stopButton,
      sendButton,
    ),
  );

  state.after.push(({ preserveFocus = false } = {}) => {
    const input = document.getElementById("input");
    if (input) {
      autoGrow(input);
      updateGhostText(input);
      if (!preserveFocus && !state.pendingAsk) input.focus();
    }
  });

  return h("main", { class: "pane chat" }, modeBarEl(), transcript, undoBarEl(), footer);
}

// ─────────────────────────────────────────────────────── composer, ghost text & menus

function autoGrow(textarea) {
  textarea.style.height = "auto";
  const next = Math.min(144, Math.max(52, textarea.scrollHeight));
  textarea.style.height = `${next}px`;
}

function syncGhostScroll(textarea) {
  const ghost = document.getElementById("ghost-layer");
  if (ghost) ghost.scrollTop = textarea.scrollTop;
}

function updateGhostText(textarea) {
  const layer = document.getElementById("ghost-layer");
  if (!layer) return;
  const configured = Boolean(state.settings.baseUrl && state.settings.model);
  const defaultPlaceholder = configured ? "Ask anything… (/ for skills, @ to mention, Enter to send)" : "Configure a model server first";
  if (state.ghostDismissed || state.streaming || !configured) {
    state.ghost = null;
    layer.replaceChildren();
    textarea.placeholder = defaultPlaceholder;
    return;
  }
  const comp = completeQuery({
    draft: textarea.value,
    suggestions: state.nextQueries,
    slashCommands: state.slashCommands,
    history: state.promptHistory,
    turnCount: state.promptHistory.length,
  });
  state.ghost = comp;
  if (!comp) {
    layer.replaceChildren();
    textarea.placeholder = defaultPlaceholder;
    return;
  }
  if (!textarea.value) textarea.placeholder = "";
  layer.replaceChildren(
    h("span", { class: "ghost-prefix" }, textarea.value),
    h("span", { class: "ghost-suffix" }, comp.suffix),
    h("span", { class: "ghost-kbd" }, "Tab ⇥"),
  );
  syncGhostScroll(textarea);
}

function onComposerInput(textarea) {
  state.draft = textarea.value;
  state.ghostDismissed = false;
  state.historyCursor = -1;
  autoGrow(textarea);
  updatePopupMenu(textarea);
  updateGhostText(textarea);
}

function toggleSlashPalette() {
  const input = document.getElementById("input");
  if (state.popup?.kind === "slash") {
    closePopup();
    input.focus();
    return;
  }
  const items = filterSlashCommands(state.slashCommands, "", state.slashCommands.length);
  state.popup = { kind: "slash", items, index: 0, range: null };
  renderPopupDom(input);
  input.focus();
}

function closePopup() {
  state.popup = null;
  const menu = document.getElementById("popup-menu");
  if (menu) {
    menu.hidden = true;
    menu.replaceChildren();
  }
}

function updatePopupMenu(textarea) {
  const caret = textarea.selectionStart ?? textarea.value.length;
  const slashHit = slashAtCaret(textarea.value, caret);
  if (slashHit && state.slashCommands.length) {
    const items = filterSlashCommands(state.slashCommands, slashHit.query, 8);
    if (items.length) {
      state.popup = { kind: "slash", items, index: 0, range: slashHit };
      renderPopupDom(textarea);
      return;
    }
  }
  const hit = mentionAtCaret(textarea.value, caret);
  if (hit) {
    if (state.mentions.length) {
      const items = filterTargets(state.mentions, hit.query, 6);
      if (items.length) {
        state.popup = { kind: "mention", items, index: 0, range: hit };
        renderPopupDom(textarea);
        return;
      }
    } else if (typeof state.adapter?.mentionables === "function" && !state.mentionsLoading) {
      state.mentionsLoading = true;
      state.adapter
        .mentionables()
        .then((parts) => {
          state.mentions = mentionTargets(state.hostKind, parts);
          if (textarea.isConnected && state.mentions.length) updatePopupMenu(textarea);
        })
        .catch(noop)
        .finally(() => {
          state.mentionsLoading = false;
        });
    }
  }
  closePopup();
}

function acceptPopupItem(textarea, item) {
  if (state.popup.kind === "slash") {
    const trailing = state.popup.range ? textarea.value.slice(textarea.selectionStart).trim() : textarea.value.trim();
    textarea.value = trailing ? `${item.prompt}\n\n${trailing}` : item.prompt;
    state.draft = textarea.value;
    closePopup();
    autoGrow(textarea);
    updateGhostText(textarea);
    textarea.focus();
    return;
  }
  const { range } = state.popup;
  const caret = textarea.selectionStart ?? textarea.value.length;
  const before = textarea.value.slice(0, range.start);
  const after = textarea.value.slice(caret);
  textarea.value = `${before}${item.token} ${after}`;
  state.draft = textarea.value;
  const nextCaret = before.length + item.token.length + 1;
  textarea.setSelectionRange?.(nextCaret, nextCaret);
  closePopup();
  autoGrow(textarea);
  updateGhostText(textarea);
  textarea.focus();
}

function renderPopupDom(textarea) {
  const menu = document.getElementById("popup-menu");
  const { kind, items, index } = state.popup;
  menu.replaceChildren(
    h("div", { class: "popup-head" }, kind === "slash" ? "Skills & commands (↑↓ · Enter/Tab)" : "Mention in document (↑↓ · Enter/Tab)"),
    ...items.map((item, idx) =>
      h(
        "button",
        {
          type: "button",
          class: `popup-item${idx === index ? " active" : ""}`,
          onmousedown: (e) => {
            e.preventDefault();
            acceptPopupItem(textarea, item);
          },
        },
        kind === "slash"
          ? [h("span", { class: "popup-cmd" }, item.command), h("span", { class: "popup-desc" }, item.description)]
          : [h("span", { class: "popup-cmd" }, item.token), h("span", { class: "popup-desc" }, item.detail)],
      ),
    ),
  );
  menu.hidden = false;
  menu.querySelector(".popup-item.active")?.scrollIntoView?.({ block: "nearest" });
}

function onComposerKeyDown(event) {
  const textarea = event.target;

  // 1. Keyboard navigation inside open @mention or /skill popup.
  if (state.popup && state.popup.items.length) {
    if (event.key === "ArrowDown") {
      event.preventDefault();
      state.popup.index = (state.popup.index + 1) % state.popup.items.length;
      renderPopupDom(textarea);
      return;
    }
    if (event.key === "ArrowUp") {
      event.preventDefault();
      state.popup.index = (state.popup.index - 1 + state.popup.items.length) % state.popup.items.length;
      renderPopupDom(textarea);
      return;
    }
    if (event.key === "Tab" || (event.key === "Enter" && !event.shiftKey)) {
      event.preventDefault();
      acceptPopupItem(textarea, state.popup.items[state.popup.index]);
      return;
    }
    if (event.key === "Escape") {
      event.preventDefault();
      closePopup();
      return;
    }
  }

  // 2. Inline ghost-text Tab-completion (full on Tab, next word on Right Arrow at end).
  if (event.key === "Tab" && state.ghost) {
    event.preventDefault();
    textarea.value = state.ghost.full;
    state.draft = textarea.value;
    textarea.setSelectionRange?.(textarea.value.length, textarea.value.length);
    state.ghost = null;
    autoGrow(textarea);
    updateGhostText(textarea);
    return;
  }
  if (
    event.key === "ArrowRight" &&
    state.ghost &&
    textarea.selectionStart === textarea.value.length &&
    textarea.selectionEnd === textarea.value.length
  ) {
    event.preventDefault();
    const chunk = state.ghost.source === "slash" ? state.ghost.suffix : nextWordOf(state.ghost.suffix);
    textarea.value += chunk;
    state.draft = textarea.value;
    textarea.setSelectionRange?.(textarea.value.length, textarea.value.length);
    autoGrow(textarea);
    updateGhostText(textarea);
    return;
  }
  if (event.key === "Escape" && state.ghost) {
    event.preventDefault();
    state.ghostDismissed = true;
    updateGhostText(textarea);
    return;
  }

  // 3. Prompt history recall (ArrowUp when empty or already browsing history).
  if (event.key === "ArrowUp" && state.promptHistory.length && (!textarea.value || state.historyCursor !== -1)) {
    if (state.historyCursor !== -1 || textarea.selectionStart === 0) {
      event.preventDefault();
      if (state.historyCursor === -1) state.historyCursor = state.promptHistory.length - 1;
      else state.historyCursor = Math.max(0, state.historyCursor - 1);
      textarea.value = state.promptHistory[state.historyCursor] ?? "";
      state.draft = textarea.value;
      textarea.setSelectionRange?.(textarea.value.length, textarea.value.length);
      autoGrow(textarea);
      updateGhostText(textarea);
      return;
    }
  }
  if (event.key === "ArrowDown" && state.historyCursor !== -1) {
    event.preventDefault();
    state.historyCursor += 1;
    if (state.historyCursor >= state.promptHistory.length) {
      state.historyCursor = -1;
      textarea.value = "";
    } else {
      textarea.value = state.promptHistory[state.historyCursor] ?? "";
    }
    state.draft = textarea.value;
    autoGrow(textarea);
    updateGhostText(textarea);
    return;
  }

  // 4. Send on Enter.
  if (event.key === "Enter" && !event.shiftKey && !event.isComposing) {
    event.preventDefault();
    closePopup();
    send();
  }
}

function loadIntoComposer(prompt) {
  const input = document.getElementById("input");
  input.value = prompt;
  state.draft = prompt;
  state.ghostDismissed = false;
  autoGrow(input);
  updateGhostText(input);
  input.focus();
  input.setSelectionRange?.(input.value.length, input.value.length);
}

function runQuickPrompt(prompt) {
  send(prompt);
}

function lookCurrentSelection() {
  const prompt =
    state.hostKind === "powerpoint"
      ? "Use ppt.capture_slide to visually inspect the current slide and report any layout, contrast, or formatting issues."
      : "Use excel.capture_range to visually inspect the current selection and report any formatting, clipping, or legibility issues.";
  runQuickPrompt(prompt);
}

async function handleComposerPaste(event) {
  const items = Array.from(event.clipboardData?.items ?? []);
  const imageFiles = items
    .filter((item) => item.kind === "file" && item.type.startsWith("image/"))
    .map((item) => item.getAsFile())
    .filter(Boolean);
  if (imageFiles.length) {
    event.preventDefault();
    await handleAttachmentFiles(imageFiles);
  }
}

async function handleAttachmentFiles(fileList) {
  const all = Array.from(fileList);
  if (all.length > 4) {
    state.transcript.push({ kind: "warning", text: `Only the first 4 files were attached (${all.length - 4} skipped).` });
  }
  for (const file of all.slice(0, 4)) {
    const name = file.name || `pasted-${Date.now().toString(36)}.png`;
    // A file that will not read — an evicted blob, a corrupt image, a pasted item whose bytes
    // the browser has already let go — used to reject out of here and become an unhandled
    // rejection: the pane stopped listening and said nothing. It says what happened instead,
    // and the other files in the same paste still arrive.
    try {
      if (file.type.startsWith("image/")) {
        const rawBase64 = await new Promise((resolve, reject) => {
          const reader = new FileReader();
          reader.onload = () => resolve(String(reader.result ?? "").replace(/^data:[^;]+;base64,/, ""));
          reader.onerror = () => reject(new Error("could not read image"));
          reader.readAsDataURL(file);
        });
        const fitted = await fitImage({ base64: rawBase64, mime: file.type, label: name });
        state.attachments.push({ name, kind: "image", mime: fitted.mime, base64: fitted.base64 });
      } else {
        const text = await file.text();
        state.attachments.push({ name, kind: "text", text: text.slice(0, 24000), originalLength: text.length });
        if (text.length > 24000) {
          state.transcript.push({ kind: "warning", text: `${name} was truncated to 24,000 of ${text.length} characters.` });
        }
      }
    } catch (error) {
      state.transcript.push({ kind: "warning", text: `${name} could not be read: ${error?.message ?? String(error)}` });
    }
  }
  render();
}

// ─────────────────────────────────────────────────────── bubbles & activity drawers

function userBubble(text) {
  return h("div", { class: "msg user" }, h("div", { class: "body", text }));
}

function activityDrawerEl(steps = [], durationMs = 0) {
  if (!steps.length) return null;
  const failed = steps.filter((s) => s.ok === false).length;
  const summaryLabel = failed
    ? `⚠ ${steps.length - failed} ok, ${failed} failed${durationMs ? ` · ${formatMs(durationMs)}` : ""}`
    : `✓ ${steps.length} Office action${steps.length === 1 ? "" : "s"}${durationMs ? ` · ${formatMs(durationMs)}` : ""}`;

  return h(
    "details",
    { class: `activity-drawer${failed ? " has-error" : ""}` },
    h("summary", {}, summaryLabel),
    h(
      "div",
      { class: "activity-list" },
      ...steps.map((s) => {
        const anchor = anchorOfCall(s.name, s.args);
        const target = targetLabelOfCall(s.name, s.args);
        return h(
          "div",
          { class: `activity-row${s.ok === false ? " bad" : ""}` },
          h("span", { class: "act-icon" }, s.ok === false ? "✕" : "✓"),
          h("span", { class: "act-name" }, friendlyVerb(s.name)),
          target
            ? anchor && state.adapter?.navigate
              ? h("button", { type: "button", class: "cite", onclick: (event) => navigateToAnchor(anchor, event.currentTarget) }, target)
              : h("span", { class: "muted mono" }, target)
            : null,
          s.ms ? h("span", { class: "act-ms muted" }, formatMs(s.ms)) : null,
          s.ok === false && s.error ? h("span", { class: "muted small" }, s.error) : null,
        );
      }),
    ),
  );
}

function assistantBubble(item, index) {
  const node = h("div", { class: `msg assistant${item.error ? " failed" : ""}` });

  if (item.thinking) {
    node.append(
      h(
        "details",
        { class: "trace-block" },
        h("summary", {}, `Thought${item.thinkingMs ? ` (${formatMs(item.thinkingMs)})` : ""}`),
        h("div", { class: "thinking-body", text: item.thinking }),
      ),
    );
  }

  const drawer = activityDrawerEl(item.steps, item.durationMs);
  if (drawer) node.append(drawer);

  if (item.captures?.length) {
    for (const cap of item.captures) {
      node.append(
        h(
          "details",
          { class: "capture-preview" },
          h("summary", {}, `Captured ${cap.label}${cap.width ? ` (${cap.width}×${cap.height} px)` : ""}`),
          h("img", { src: dataUrl(cap), alt: `Captured ${cap.label}` }),
        ),
      );
    }
  }

  const body = h("div", { class: "body" });
  renderAssistantBody(body, item.text);
  if (item.error) {
    body.append(h("div", { class: "error" }, item.error, item.hint ? h("div", { class: "hint" }, item.hint) : null));
  }
  node.append(body);

  if ((item.text || item.error) && !item.system && !state.streaming) {
    const prevUser = findPreviousUserPrompt(index);
    let copyTimer = null;
    const copyBtn = item.text
      ? h(
          "button",
          {
            type: "button",
            class: "msg-action",
            title: "Copy response",
            onclick: async () => {
              clearTimeout(copyTimer);
              const ok = await copyTextSafe(item.text);
              copyBtn.textContent = ok ? "Copied ✓" : "Copy blocked";
              copyTimer = setTimeout(() => {
                copyBtn.textContent = "Copy";
              }, 1400);
            },
          },
          "Copy",
        )
      : null;
    const handoffs =
      !item.error && item.text
        ? handoffTargetsFor(state.hostKind).map((target) => {
            let timer = null;
            const btn = h(
              "button",
              {
                type: "button",
                class: "msg-action handoff",
                title: `Copy formatted cross-app handoff prompt for ${target.label.replace(/^→\s*/, "")}`,
                onclick: async () => {
                  clearTimeout(timer);
                  const payload = `${target.prompt}\n\n${item.text}`;
                  const ok = await copyTextSafe(payload);
                  btn.textContent = ok ? `Copied ${target.label} ✓` : "Copy blocked";
                  timer = setTimeout(() => {
                    btn.textContent = target.label;
                  }, 1600);
                },
              },
              target.label,
            );
            return btn;
          })
        : [];
    node.append(
      h(
        "div",
        { class: "msg-actions" },
        copyBtn,
        prevUser
          ? h(
              "button",
              {
                type: "button",
                class: "msg-action",
                disabled: state.applying,
                title: "Re-run this prompt",
                onclick: () => retryTurn(index),
              },
              "Retry",
            )
          : null,
        ...handoffs,
      ),
    );
  }

  return node;
}

function findPreviousUserIndex(index) {
  for (let i = index - 1; i >= 0; i -= 1) {
    if (state.transcript[i].kind === "user") return i;
  }
  return -1;
}

function findPreviousUserPrompt(index) {
  const idx = findPreviousUserIndex(index);
  return idx >= 0 ? state.transcript[idx].rawPrompt ?? state.transcript[idx].text : "";
}

function retryTurn(index) {
  const userIdx = findPreviousUserIndex(index);
  const prompt = findPreviousUserPrompt(index);
  if (state.transcript[index]?.error) {
    state.transcript.splice(userIdx, index - userIdx + 1);
    render();
  }
  void send(prompt);
}

function openBubble(initialPhase = "Thinking…") {
  const node = h("div", { class: "msg assistant pending streaming" });
  const traceDetails = h("details", { class: "trace-block streaming", hidden: true });
  const traceSummary = h("summary", {}, "Thinking…");
  const traceBody = h("div", { class: "thinking-body" });
  traceDetails.append(traceSummary, traceBody);

  const liveActivity = h("div", { class: "live-activity" });
  const liveLabel = h("span", { class: "live-label" }, initialPhase);
  const liveTimer = h("span", { class: "live-timer" }, "0.0s");
  liveActivity.append(
    h("span", { class: "thinking-dots", "aria-hidden": "true" }, h("span"), h("span"), h("span")),
    liveLabel,
    liveTimer,
  );

  const body = h("div", { class: "body" });
  node.append(liveActivity, traceDetails, body);
  document.getElementById("transcript")?.append(node);
  scrollToEnd();

  const startedAt = Date.now();
  let rawText = "";
  let thinkingText = "";
  let thinkingStart = 0;
  let userToggledTrace = false;

  traceSummary.addEventListener("click", () => {
    userToggledTrace = true;
  });

  const tick = setInterval(() => {
    const elapsed = (Date.now() - startedAt) / 1000;
    liveTimer.textContent = `${elapsed.toFixed(1)}s`;
    if (thinkingStart && traceDetails.classList.contains("streaming")) {
      const words = thinkingText.trim() ? thinkingText.trim().split(/\s+/).length : 0;
      traceSummary.textContent = `Thinking… · ${formatMs(Date.now() - thinkingStart)}${words ? ` · ${words} words` : ""}`;
    }
  }, 200);

  const stopTimer = () => clearInterval(tick);

  return {
    node,
    setPhase(label) {
      liveActivity.hidden = false;
      liveLabel.textContent = label;
      scrollToEnd();
    },
    resetForRetry(reason, keepText = "", keepThinking = "") {
      rawText = keepText;
      thinkingText = keepThinking;
      thinkingStart = 0;
      body.textContent = stripStreamingNextSteps(rawText);
      traceBody.textContent = thinkingText;
      traceDetails.hidden = !thinkingText;
      traceDetails.open = false;
      liveActivity.hidden = false;
      liveLabel.textContent = `Retrying (${reason})…`;
      scrollToEnd();
    },
    setMarkdown(fullText) {
      rawText = fullText;
      renderAssistantBody(body, fullText);
      node.classList.remove("pending", "streaming");
      liveActivity.hidden = true;
      traceDetails.classList.remove("streaming");
      stopTimer();
      scrollToEnd();
    },
    appendText(chunk) {
      rawText += chunk;
      body.textContent = stripStreamingNextSteps(rawText);
      node.classList.remove("pending");
      liveActivity.hidden = true;
      if (traceDetails.classList.contains("streaming")) {
        traceDetails.classList.remove("streaming");
        if (!userToggledTrace) traceDetails.open = false;
      }
      scrollToEnd();
    },
    appendThinking(chunk) {
      if (!thinkingStart) {
        thinkingStart = Date.now();
        if (thinkingText) {
          thinkingText += "\n\n";
          traceBody.append(document.createTextNode("\n\n"));
        }
      }
      thinkingText += chunk;
      traceDetails.hidden = false;
      traceDetails.classList.add("streaming");
      if (!userToggledTrace) traceDetails.open = true;
      traceBody.append(document.createTextNode(chunk));
      traceBody.scrollTop = traceBody.scrollHeight;
      liveActivity.hidden = false;
      liveLabel.textContent = "Model is thinking…";
      const words = thinkingText.trim() ? thinkingText.trim().split(/\s+/).length : 0;
      traceSummary.textContent = `Thinking… · ${formatMs(Date.now() - thinkingStart)}${words ? ` · ${words} words` : ""}`;
      node.classList.remove("pending");
      scrollToEnd();
    },
    finishThinking(ms) {
      thinkingStart = 0;
      traceDetails.classList.remove("streaming");
      if (!traceDetails.hidden) {
        traceSummary.textContent = `Thought for ${formatMs(ms)}`;
        if (!userToggledTrace) traceDetails.open = false;
      }
    },
    showLiveTool(name, args, count) {
      if (traceDetails.classList.contains("streaming")) {
        traceDetails.classList.remove("streaming");
        if (!userToggledTrace) traceDetails.open = false;
      }
      liveActivity.hidden = false;
      const target = targetLabelOfCall(name, args);
      liveLabel.textContent = `Step ${count}: ${friendlyVerb(name)}${target ? ` (${target})` : ""}…`;
      node.classList.remove("pending");
      scrollToEnd();
    },
    afterTool(name, ok, count) {
      liveActivity.hidden = false;
      liveLabel.textContent = ok
        ? `Step ${count} done · thinking next…`
        : `Step ${count} (${friendlyVerb(name)}) failed · thinking…`;
      scrollToEnd();
    },
    done() {
      node.classList.remove("pending", "streaming");
      liveActivity.hidden = true;
      traceDetails.classList.remove("streaming");
      stopTimer();
    },
    fail(message, hint) {
      node.classList.remove("pending", "streaming");
      node.classList.add("failed");
      liveActivity.hidden = true;
      traceDetails.classList.remove("streaming");
      stopTimer();
      body.append(h("div", { class: "error" }, message, hint ? h("div", { class: "hint" }, hint) : null));
      scrollToEnd();
    },
  };
}

// ─────────────────────────────────────────────────────── actions, undo & turn loop

function setStreaming(on) {
  state.streaming = on;
  const sendBtn = document.getElementById("send");
  const stopBtn = document.getElementById("stop");
  const explainBtn = document.getElementById("explain-selection");
  if (sendBtn) sendBtn.disabled = on;
  if (stopBtn) stopBtn.hidden = !on;
  if (explainBtn) explainBtn.disabled = on || !state.liveSelection?.active;
  if (on) {
    state.ghost = null;
    const layer = document.getElementById("ghost-layer");
    if (layer) layer.replaceChildren();
  }
}

function cancelPendingPlan(editRequest = false) {
  const pending = state.pendingPlan;
  const promptToEdit = editRequest ? state.lastUserPrompt : "";
  state.transcript.push({ kind: "warning", text: "Plan cancelled — no changes were made." });
  pending.resolve({ accepted: false, cancelled: true });
  state.abort?.abort();
  if (promptToEdit) {
    state.after.push(() => loadIntoComposer(promptToEdit));
  }
}

function stop() {
  state.abort?.abort();
  if (state.pendingAsk) {
    state.pendingAsk.resolve({ cancelled: true });
    state.pendingAsk = null;
    render();
  }
  if (state.pendingPlan) {
    state.pendingPlan.resolve({ accepted: false, cancelled: true });
  }
}

function currentConversationRecord() {
  return {
    id: state.conversationId,
    title: deriveTitle(state.transcript),
    host: state.hostKind || "generic",
    docId: state.docId,
    createdAt: state.conversationCreatedAt,
    updatedAt: new Date().toISOString(),
    mode: state.mode,
    transcript: state.transcript,
    messages: state.messages,
    journal: state.journal,
    restorePoints: state.restorePoints,
  };
}

async function refreshSavedHistory() {
  try {
    state.savedHistory = await historyStore.list({ limit: 60 });
  } catch {
    state.savedHistory = [];
  }
}

async function persistConversation() {
  const record = currentConversationRecord();
  try {
    await historyStore.save(record);
    await refreshSavedHistory();
  } catch {
    /* non-fatal: keep in-memory conversation intact */
  }
  if (state.saveToFile && docMetaStore.isSupported()) {
    try {
      const saved = await docMetaStore.save(record, { passphrase: state.filePassphrase });
      state.fileMetaPresent = true;
      state.fileMetaLocked = Boolean(saved.locked);
    } catch (err) {
      state.historyError = `Could not save hidden file metadata: ${err?.message ?? err}`;
    }
  }
}

function loadConversationIntoState(record, { fromFile = false } = {}) {
  state.conversationId = record.id;
  state.conversationCreatedAt = record.createdAt;
  state.transcript = record.transcript;
  state.messages = record.messages;
  state.journal = record.journal;
  state.restorePoints = record.restorePoints;
  state.promptHistory = record.transcript
    .filter((t) => t.kind === "user")
    .map((t) => t.rawPrompt ?? t.text)
    .slice(-40);
  state.historyCursor = -1;
  state.lastUserPrompt = state.promptHistory.at(-1) ?? "";
  state.draft = "";
  state.ghost = null;
  state.ghostDismissed = false;
  state.changeset = new Changeset({ documentVersion: state.adapter ? state.adapter.version() : 0 });
  state.reviewExpanded = false;
  state.unselectedChanges.clear();
  state.beforeCache.clear();
  state.liveBubbleNode = null;
  state.liveEntry = null;
  state.deleteConfirmText = "";
  state.pendingAsk = null;
  state.pendingPlan = null;
  state.attachments = [];
  state.attachedImages = [];
  state.lastModelSuggestions = [];
  state.lastTurnActions = [];
  state.timelineOpen = false;
  state.saveToFile = Boolean(fromFile);
  ensureCustomSlashCommands();
  refreshNextQueries();
}

function newChat() {
  state.conversationId = makeConversationId();
  state.conversationCreatedAt = new Date().toISOString();
  state.transcript = [];
  state.messages = [];
  state.promptHistory = [];
  state.historyCursor = -1;
  state.draft = "";
  state.ghost = null;
  state.ghostDismissed = false;
  state.journal = [];
  state.restorePoints = [];
  state.changeset = new Changeset({ documentVersion: state.adapter ? state.adapter.version() : 0 });
  state.reviewExpanded = false;
  state.unselectedChanges.clear();
  state.beforeCache.clear();
  state.liveBubbleNode = null;
  state.liveEntry = null;
  state.deleteConfirmText = "";
  state.pendingAsk = null;
  state.pendingPlan = null;
  state.attachments = [];
  state.attachedImages = [];
  state.lastModelSuggestions = [];
  state.lastTurnActions = [];
  state.lastUserPrompt = "";
  state.timelineOpen = false;
  state.saveToFile = false;
  ensureCustomSlashCommands();
  refreshNextQueries();
  render();
}

function answerAsk(answer) {
  const { resolve } = state.pendingAsk;
  state.pendingAsk = null;
  resolve({ answer });
  render();
}

function recordRestorePoint() {
  const live = state.journal.filter((e) => !e.reverted).map((e) => ({ id: e.changeId }));
  const docVersion = state.adapter.version();
  const prev = state.restorePoints.at(-1);
  if (
    prev &&
    prev.documentVersion === docVersion &&
    prev.changeIds.length === live.length &&
    prev.changeIds.at(-1) === live.at(-1)?.id
  ) {
    return false;
  }
  state.restorePoints.push({
    ...makeRestorePoint({
      turnIndex: state.messages.length,
      messages: state.messages,
      applied: live,
      documentVersion: docVersion,
    }),
    transcriptLength: state.transcript.length,
  });
  if (state.restorePoints.length > 20) state.restorePoints.shift();
  return true;
}

async function withApplying(errorPrefix, fn) {
  state.applying = true;
  render();
  try {
    await fn();
  } catch (error) {
    state.timelineOpen = false;
    state.transcript.push({ kind: "warning", text: `${errorPrefix}: ${error?.message ?? error}` });
  } finally {
    state.applying = false;
    render();
  }
}

async function applyPending(selectedIds) {
  if (state.streaming || state.applying) return;
  const mode = effectiveMode();
  if (mode === "read-only") {
    state.transcript.push({ kind: "warning", text: "Edits cannot be applied in Read-only mode. Switch to Review, Append, or Auto mode first." });
    render();
    return;
  }
  const lp = currentLabelPolicy(mode);
  if (lp.restricted && !lp.allowedModes.includes(mode)) {
    state.transcript.push({ kind: "warning", text: lp.note });
    render();
    return;
  }
  const wanted = new Set(selectedIds);
  const targetList = state.changeset.pending.filter((c) => wanted.has(c.id));
  if (!targetList.length) return;

  await withApplying("Could not apply changes", async () => {
    const syncRes = await state.docState.sync();
    if (syncRes.facts) {
      const check = preflight({ changes: targetList, facts: syncRes.facts });
      if (check.stale.length) {
        state.transcript.push({ kind: "warning", text: describePreflight(check) });
        for (const s of check.stale) {
          const c = state.changeset.changes.find((x) => x.id === s.id);
          if (c) c.state = "skipped";
        }
        return;
      }
    }

    const pushedRestore = recordRestorePoint();
    for (const c of targetList) state.changeset.approve(c.id);
    const res = await applyChangeset(state.adapter, state.changeset);
    if (res.stale) {
      if (pushedRestore) state.restorePoints.pop();
      // Document moved outside this changeset: return approved items to "proposed" so cards stay visible.
      for (const c of targetList) {
        if (c.state === "approved") c.state = "proposed";
      }
      state.changeset.documentVersion = state.adapter.version();
      state.transcript.push({
        kind: "warning",
        text: "The document changed since these edits were queued. Review the remaining cards and click Apply again to proceed.",
      });
      return;
    }
    if (pushedRestore && !res.applied.length) state.restorePoints.pop();
    // Our own partial apply bumped adapter.version(); advance the changeset baseline so
    // remaining queued cards stay valid for subsequent single or batch Applies.
    state.changeset.documentVersion = state.adapter.version();
    state.journal = appendToJournal(state.journal, state.changeset, { turnIndex: state.messages.length });
    state.deleteConfirmText = "";
    state.beforeCache.clear();
    if (state.changeset.pending.length) await prefetchDiffsForPending();
    await state.docState.sync().catch(noop);
    void refreshDocumentHints();
    const summary = res.failed.length
      ? `Applied ${res.applied.length}, failed ${res.failed.length}: ${res.failed.map((f) => `${f.verb}: ${f.error?.message}`).join("; ")}`
      : `Applied ${res.applied.length} change${res.applied.length === 1 ? "" : "s"}.`;
    state.transcript.push({ kind: "assistant", text: summary, thinking: "", steps: [], system: true });
    ensureCustomSlashCommands();
    refreshNextQueries();
    void persistConversation();
  });
}

function discardPending() {
  state.changeset.discard();
  state.reviewExpanded = false;
  state.unselectedChanges.clear();
  state.beforeCache.clear();
  state.deleteConfirmText = "";
  state.transcript.push({ kind: "assistant", text: "Discarded pending changes.", thinking: "", steps: [], system: true });
  ensureCustomSlashCommands();
  refreshNextQueries();
  render();
}

async function runUndo(kind, changeId = null) {
  const plan = planUndo({ journal: state.journal, kind, changeId });
  if (!plan.ok) {
    state.transcript.push({ kind: "warning", text: plan.reason });
    render();
    return;
  }
  await withApplying("Undo failed", async () => {
    const cs = new Changeset();
    for (const inv of plan.inverseChanges) cs.add({ ...inv, state: "approved" });
    const res = await applyChangeset(state.adapter, cs, { preserveOrder: true });
    state.changeset.documentVersion = state.adapter.version();
    if (!res.failed.length) {
      state.journal = markReverted(state.journal, plan.entries);
      await state.docState.sync().catch(noop);
      void refreshDocumentHints();
      state.transcript.push({ kind: "assistant", text: describeUndo(plan).replace(/\?$/, " — done."), thinking: "", steps: [], system: true });
      void persistConversation();
    } else {
      state.transcript.push({ kind: "warning", text: `Undo partially failed: ${res.failed.map((f) => f.error.message).join("; ")}` });
    }
  });
}

async function runRedo(changeId) {
  const plan = planRedo({ journal: state.journal, kind: "one", changeId });
  if (!plan.ok) {
    state.transcript.push({ kind: "warning", text: plan.reason });
    render();
    return;
  }
  await withApplying("Redo failed", async () => {
    const cs = new Changeset();
    for (const ch of plan.changes) cs.add({ ...ch, state: "approved" });
    const res = await applyChangeset(state.adapter, cs, { preserveOrder: true });
    state.changeset.documentVersion = state.adapter.version();
    if (!res.failed.length) {
      state.journal = markRedone(state.journal, plan.entries, res.applied);
      await state.docState.sync().catch(noop);
      void refreshDocumentHints();
      state.transcript.push({ kind: "assistant", text: `Redid “${plan.entries[0].preview}”.`, thinking: "", steps: [], system: true });
      void persistConversation();
    } else {
      state.transcript.push({ kind: "warning", text: `Redo failed: ${res.failed.map((f) => f.error.message).join("; ")}` });
    }
  });
}

async function rewindToIndex(index) {
  const point = state.restorePoints[index];
  await withApplying("Could not restore checkpoint", async () => {
    const sync = await state.docState.sync().catch(() => ({ external: false }));
    const res = await restoreToPoint({
      adapter: state.adapter,
      journal: state.journal,
      messages: state.messages,
      point,
      externalChange: Boolean(sync.external),
    });
    if (res.ok && res.messages) {
      state.restorePoints = state.restorePoints.slice(0, index);
      const revertedSet = new Set(res.revertedIds);
      state.journal = state.journal.map((e) => (revertedSet.has(e.changeId) ? { ...e, reverted: true } : e));
      state.messages = res.messages;
      if (typeof point.transcriptLength === "number") {
        state.transcript = state.transcript.slice(0, point.transcriptLength);
      }
      state.changeset.discard();
      state.reviewExpanded = false;
      state.unselectedChanges.clear();
      state.beforeCache.clear();
      state.changeset.documentVersion = state.adapter.version();
      await state.docState.sync().catch(noop);
      void refreshDocumentHints();
    }
    state.timelineOpen = false;
    state.transcript.push({ kind: res.ok ? "assistant" : "warning", text: res.message, thinking: "", steps: [], ...(res.ok ? { system: true } : {}) });
    void persistConversation();
  });
}

let selectionFeedbackTimer = null;

async function useSelection() {
  await refreshLiveSelection();
  if (state.liveSelection) {
    state.liveSelection.active = true;
    updateSelectionPillDom();
    document.getElementById("input")?.focus();
  } else {
    document.getElementById("input")?.focus();
    const btn = document.getElementById("use-selection");
    if (btn) {
      clearTimeout(selectionFeedbackTimer);
      btn.textContent = "No selection";
      selectionFeedbackTimer = setTimeout(() => {
        btn.textContent = "Selection";
      }, 1400);
    }
  }
}

function explainCurrentSelection(event) {
  const req = explainRequest({ host: state.hostKind, selection: state.liveSelection });
  if (!req) return;
  loadIntoComposer(req.prompt);
  if (!event?.altKey) void send();
}

function pushMidTurnWarning(text, entry) {
  state.transcript.splice(state.transcript.indexOf(entry), 0, { kind: "warning", text });
}

async function send(overridePrompt = null) {
  if (state.streaming || state.applying) return;
  const input = document.getElementById("input");
  const fromComposer = overridePrompt == null;
  const rawInput = fromComposer ? input.value.trim() : String(overridePrompt).trim();
  if (!rawInput && !state.attachments.length) return;
  const effectiveRaw = rawInput || "Inspect the attached file(s).";

  // Expand a leading `/command` (bare or followed by free-text arguments) into its skill prompt.
  const slashExpanded = expandSlashInput(effectiveRaw, state.slashCommands);
  const text = slashExpanded.prompt;

  const check = validate(state.settings);
  if (!check.ok) {
    show("settings");
    return;
  }

  state.promptHistory.push(effectiveRaw);
  if (state.promptHistory.length > 40) state.promptHistory.shift();
  state.historyCursor = -1;
  state.lastUserPrompt = text;
  state.ghost = null;
  state.ghostDismissed = false;
  closePopup();

  const attached = state.attachments.splice(0);
  if (fromComposer) {
    input.value = "";
    state.draft = "";
    autoGrow(input);
  }
  document.querySelector("#transcript .empty")?.remove();
  document.getElementById("next-strip")?.remove();
  document.getElementById("review-card")?.remove();

  const displayLabel = attached.length ? `${effectiveRaw}\n(${attached.map((a) => a.name).join(", ")})` : effectiveRaw;
  state.transcript.push({ kind: "user", text: displayLabel, rawPrompt: effectiveRaw });
  document.getElementById("transcript")?.append(userBubble(displayLabel));

  const entry = { kind: "assistant", text: "", thinking: "", thinkingMs: 0, steps: [], durationMs: 0 };
  state.transcript.push(entry);
  const bubble = openBubble(state.adapter && state.settings.toolsEnabled ? "Reading document context…" : `Waiting for ${shortModelName(state.settings.model)}…`);
  state.liveBubbleNode = bubble.node;
  state.liveEntry = entry;
  setStreaming(true);
  state.abort = new AbortController();

  const turnStart = Date.now();
  const prevMessages = [...state.messages];
  const turnActions = [];
  let appliedThisTurn = 0;
  let thinkingStart = 0;
  let working = prevMessages.map((m) => ({ ...m }));

  try {
    // Detect external edits made directly in Office since our last turn.
    const driftMessages = [];
    if (state.docState) {
      try {
        const sync = await state.docState.sync();
        if (sync.external) {
          void refreshDocumentHints();
          driftMessages.push(externalChangeNote(sync.delta));
          if (effectiveMode() === "yolo") {
            setMode("review", { user: true });
            pushMidTurnWarning(endedBecause("the document changed outside the pane"), entry);
            refreshModeBarDom();
          }
        }
      } catch {
        /* ignore */
      }
    }

    const mode = effectiveMode();
    const useOfficeTools = Boolean(state.adapter && state.settings.toolsEnabled);
    if (useOfficeTools && mode !== "read-only") recordRestorePoint();

    let snapshot = null;
    if (useOfficeTools && typeof state.adapter.snapshot === "function") {
      try {
        snapshot = await state.adapter.snapshot({ budgetTokens: 1200 });
      } catch {
        snapshot = null;
      }
    }

    if (useOfficeTools) await refreshStyleProfile(snapshot);

    if (state.abort.signal.aborted) {
      entry.text = "(stopped)";
      bubble.appendText("(stopped)");
      working.push({ role: "user", content: text }, { role: "assistant", content: "(stopped)" }, interruptionNote({ applied: 0, queued: 0, stage: "before-round" }));
      state.messages = working;
      return;
    }

    const foundMentions = useOfficeTools ? findMentions(text, state.mentions) : [];
    const extraParts = [mentionContext(foundMentions)];
    if (useOfficeTools && state.liveSelection?.active && state.liveSelection.contextText) {
      extraParts.push(asDocumentContent(state.liveSelection.contextText));
    }
    if (useOfficeTools && state.settings.followConventions) {
      const styleClause = styleProfileClause(state.styleProfile);
      if (styleClause) extraParts.push(styleClause);
    }
    const extraContext = extraParts.filter(Boolean).join("\n\n");

    let activeSkill = null;
    let recommendedSkills = [];
    if (useOfficeTools && state.skills.length) {
      if (slashExpanded.skillName) {
        const explicit = state.skills.find((s) => s.name === slashExpanded.skillName);
        if (explicit?.body) activeSkill = explicit;
      } else if (!slashExpanded.matched) {
        const routed = selectAutoSkill({ request: text, host: state.hostKind, skills: state.skills });
        activeSkill = routed.activeSkill;
        recommendedSkills = routed.recommended;
      }
    }
    if (activeSkill) {
      entry.steps.push({
        name: "meta.skills_load",
        args: { name: activeSkill.name },
        ok: true,
        ms: 0,
      });
      bubble.afterTool("meta.skills_load", true, entry.steps.length);
    }

    const systemPrompt = useOfficeTools
      ? buildSystemPrompt({
          host: state.hostKind,
          mode,
          snapshot,
          skills: state.skills,
          activeSkill,
          recommendedSkills,
          extra: extraContext,
          today: new Date().toISOString().slice(0, 10),
        })
      : "";

    const visionAllowed = isVisionAllowed();
    const offeredTools = useOfficeTools
      ? toolDefinitions({ supported: state.supportedVerbs, allowExecuteJs: false }).filter(
          (tool) => (mode !== "read-only" || tool.function.name !== "meta.plan") && (visionAllowed || !CAPTURE_VERBS.has(tool.function.name)),
        )
      : [];
    const skillTools = createSkillTools({
      host: state.hostKind,
      skills: () => state.skills,
      load: async (name) => state.skills.find((s) => s.name === name)?.body ?? "",
    });

    state.changeset = new Changeset({ turnIndex: state.messages.length, documentVersion: state.adapter?.version?.() ?? 0 });
    state.reviewExpanded = false;
    state.unselectedChanges.clear();
    state.beforeCache.clear();
    state.deleteConfirmText = "";

    const imageAttachments = attached.filter((a) => a.kind === "image");
    const textAttachments = attached.filter((a) => a.kind === "text");
    const pendingStepStarts = new Map();

    const turnLabelPolicy = useOfficeTools ? currentLabelPolicy(mode) : { restricted: false, allowedModes: MODES };
    const labelBlocksAuto = turnLabelPolicy.restricted && !turnLabelPolicy.allowedModes.includes(mode);
    const runnerMode = labelBlocksAuto ? "review" : mode;
    let labelWarned = false;

    const runner = useOfficeTools
      ? createActionRunner({
          adapter: state.adapter,
          changeset: state.changeset,
          mode: runnerMode,
          onEvent: (ev) => {
            if (ev.type === "warning" && ev.kind === "injection") {
              pushMidTurnWarning(ev.message, entry);
            } else if (ev.type === "applied") {
              appliedThisTurn += 1;
              if (effectiveMode() === "yolo") {
                state.yoloArmed = armYolo();
                state.yoloRemainingMs = state.yoloArmed.expiresAt - Date.now();
              }
              state.journal = appendToJournal(state.journal, state.changeset, { turnIndex: state.messages.length });
            }
          },
        })
      : null;

    let textBody = text;
    if (textAttachments.length) {
      const blocks = textAttachments.map((a) => attachedText(a.name, a.text)).join("\n\n");
      textBody = `${text}\n\n${blocks}`;
    }
    const imageUrls = imageAttachments.map((img) => `data:${img.mime};base64,${img.base64}`);
    const sendImages = imageUrls.length && visionAllowed;
    const pendingHeldImages = imageUrls.length && !sendImages ? imageUrls : [];
    if (pendingHeldImages.length) {
      pushMidTurnWarning("Vision is disabled in Settings — attached images were not sent to the model.", entry);
    }
    const userMsg = sendImages ? attachmentMessage(textBody, imageUrls) : { role: "user", content: textBody };

    const baseMessages = [...prevMessages, ...driftMessages, userMsg];
    working = systemPrompt ? [{ role: "system", content: systemPrompt }, ...baseMessages] : baseMessages.map((m) => ({ ...m }));

    async function runTool(name, args) {
      let nextArgs = { ...args };
      turnActions.push({ name, args: nextArgs });
      if (skillTools.handles(name)) return skillTools.run(name, nextArgs);
      if (name === "meta.lookup_api") {
        const index = await fetchApiIndex();
        return { text: formatMatches(searchApi(nextArgs.query, { host: nextArgs.host ?? null, index })) };
      }
      if (name === "meta.changeset_preview") return previewForModel(state.changeset);
      if (name === "meta.plan") {
        const plan = normalisePlan(nextArgs);
        const gate = planGate({ plan, mode: runnerMode });
        if (!gate.wait && gate.graceMs === 0) return { accepted: true };
        return new Promise((resolve) => {
          let timer = null;
          const finish = (outcome) => {
            clearTimeout(timer);
            if (state.pendingPlan?.resolve === finish) state.pendingPlan = null;
            render();
            resolve(outcome);
          };
          state.pendingPlan = { plan, mode: runnerMode, gate, resolve: finish };
          if (!gate.wait && gate.graceMs > 0) {
            timer = setTimeout(() => finish({ accepted: true }), gate.graceMs);
          }
          render();
        });
      }
      if (name === "meta.ask_person") {
        return new Promise((resolve) => {
          state.pendingAsk = {
            question: String(nextArgs.question ?? "Please confirm"),
            options: Array.isArray(nextArgs.options) ? nextArgs.options : [],
            detail: nextArgs.detail ? String(nextArgs.detail) : "",
            resolve,
          };
          render();
        });
      }
      if (!runner) throw new Error(`tool ${name} is not available outside Office`);
      if (labelBlocksAuto && !isRead(name) && !labelWarned) {
        labelWarned = true;
        pushMidTurnWarning(turnLabelPolicy.note, entry);
      }
      if (nextArgs.attachment !== undefined && nextArgs.attachment !== null && !nextArgs.base64) {
        const held = [...state.attachedImages, ...pendingHeldImages];
        const attachmentMessages = held.length ? [...working, attachmentMessage("", held)] : working;
        nextArgs = resolveAttachment(nextArgs, attachmentMessages);
      }
      return runner.run(name, nextArgs);
    }

    bubble.setPhase(`Waiting for ${shortModelName(state.settings.model)}…`);
    let failed = null;
    let sawToolSinceText = false;
    let roundStartTextLen = 0;
    let roundStartThinkingLen = 0;
    const flushThinking = () => {
      if (!thinkingStart) return;
      entry.thinkingMs += Date.now() - thinkingStart;
      thinkingStart = 0;
      bubble.finishThinking(entry.thinkingMs);
    };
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
      visionAllowed,
      modelLabel: state.settings.model,
      prepareCapture: fitImage,
      readsDocument: readsDocumentContent,
      maxRounds: 24,
    })) {
      if (event.type === "round") {
        roundStartTextLen = entry.text.length;
        roundStartThinkingLen = entry.thinking.length;
      } else if (event.type === "text") {
        flushThinking();
        if (sawToolSinceText && entry.text && !entry.text.endsWith("\n")) {
          entry.text += "\n\n";
          bubble.appendText("\n\n");
        }
        sawToolSinceText = false;
        entry.text += event.text;
        bubble.appendText(event.text);
      } else if (event.type === "thinking") {
        if (!thinkingStart) {
          thinkingStart = Date.now();
          if (entry.thinking) entry.thinking += "\n\n";
        }
        entry.thinking += event.text;
        bubble.appendThinking(event.text);
      } else if (event.type === "retry") {
        entry.text = entry.text.slice(0, roundStartTextLen);
        entry.thinking = entry.thinking.slice(0, roundStartThinkingLen);
        thinkingStart = 0;
        bubble.resetForRetry(event.reason, entry.text, entry.thinking);
      } else if (event.type === "tool_call") {
        flushThinking();
        sawToolSinceText = true;
        const callKey = event.id || `${event.name}:${entry.steps.length}`;
        pendingStepStarts.set(callKey, { start: Date.now(), args: event.args ?? {} });
        bubble.showLiveTool(event.name, event.args ?? {}, entry.steps.length + 1);
      } else if (event.type === "tool_result") {
        const callKey = event.id || `${event.name}:${entry.steps.length}`;
        const meta = pendingStepStarts.get(callKey);
        if (meta) pendingStepStarts.delete(callKey);
        entry.steps.push({
          name: event.name,
          args: meta?.args ?? {},
          ok: event.ok,
          error: event.ok ? "" : String(event.summary ?? ""),
          ms: meta ? Date.now() - meta.start : 0,
        });
        bubble.afterTool(event.name, event.ok, entry.steps.length);
      } else if (event.type === "image") {
        entry.captures = [...(entry.captures ?? []), { label: event.label, mime: event.mime, base64: event.base64, width: event.width, height: event.height }];
      } else if (event.type === "interrupted") {
        entry.text += "\n(stopped)";
        bubble.appendText("\n(stopped)");
        sealToolCalls(working);
        if (working.at(-1)?.role !== "assistant") {
          working.push({ role: "assistant", content: "(stopped)" });
        }
        working.push(
          interruptionNote({
            applied: appliedThisTurn,
            queued: state.changeset.pending.length,
            stage: event.stage,
          }),
        );
      } else if (event.type === "error") {
        failed = event;
      }
    }

    entry.durationMs = Date.now() - turnStart;
    flushThinking();

    if (failed) {
      const display = failed.message === UNREACHABLE ? "Could not reach the model server." : failed.message;
      entry.error = display;
      entry.hint = hintFor({ code: failed.code });
      bubble.fail(display, entry.hint);
      state.messages = prevMessages;
    } else {
      if (pendingHeldImages.length) state.attachedImages.push(...pendingHeldImages);
      const parsed = parseNextSteps(entry.text);
      entry.text = parsed.cleanText;
      state.lastModelSuggestions = parsed.suggestions;
      if (entry.text) bubble.setMarkdown(entry.text);
      state.messages = working.filter(
        (m) => m.role !== "system" || String(m.content).startsWith("DOCUMENT CHANGED") || String(m.content).startsWith("The user interrupted"),
      );
    }
  } finally {
    bubble.done();
    state.liveBubbleNode = null;
    state.liveEntry = null;
    setStreaming(false);
    state.abort = null;
    state.lastTurnActions = turnActions;
    state.journal = appendToJournal(state.journal, state.changeset, { turnIndex: state.messages.length });
    if (appliedThisTurn > 0 && state.changeset.pending.length > 0) {
      state.changeset.documentVersion = state.adapter.version();
    }
    pruneUnselectedChanges();
    if (state.changeset.pending.length) await prefetchDiffsForPending();
    if (state.docState && appliedThisTurn > 0) await state.docState.sync().catch(noop);
    if (appliedThisTurn > 0) void refreshDocumentHints();
    else void refreshLiveSelection();
    ensureCustomSlashCommands();
    refreshNextQueries();
    void persistConversation();
    if (state.view === "chat") render();
  }
}

// ───────────────────────────────────────────────────────────────────── history & changelog

function formatShortTime(iso) {
  const d = new Date(iso);
  return d.toLocaleString(undefined, { month: "short", day: "numeric", hour: "2-digit", minute: "2-digit" });
}

function historyView() {
  const docSupported = docMetaStore.isSupported();
  const visible =
    state.historyFilter === "doc"
      ? state.savedHistory.filter((item) => item.docId === state.docId)
      : state.savedHistory;

  const fileInput = h("input", {
    type: "file",
    accept: ".json,application/json",
    hidden: true,
    onchange: async (event) => {
      const file = event.target.files?.[0];
      event.target.value = "";
      if (!file) return;
      try {
        const text = await file.text();
        const rec = await importHistoryJson(text, { passphrase: state.filePassphrase });
        loadConversationIntoState(rec);
        await historyStore.save(rec);
        await refreshSavedHistory();
        state.historyError = "";
        state.historyNotice = `Loaded “${rec.title}” (${rec.journal.length} edit${rec.journal.length === 1 ? "" : "s"}).`;
        show("chat");
      } catch (err) {
        state.historyNotice = "";
        state.historyError =
          err?.code === "PASSPHRASE_REQUIRED"
            ? "That archive is locked — enter its passphrase below, then click Import again."
            : err?.message ?? String(err);
        render();
      }
    },
  });

  async function withLoadedHistory(id, onLoaded) {
    try {
      const rec = await historyStore.load(id);
      if (rec) await onLoaded(rec);
    } catch (err) {
      state.historyError = err?.message ?? String(err);
      render();
    }
  }

  async function downloadArchive(record) {
    let json = "";
    try {
      json = await exportHistoryJson(record, { passphrase: state.filePassphrase });
      const blob = new Blob([json], { type: "application/json" });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = `${record.id}.json`;
      document.body.append(a);
      a.click();
      a.remove();
      setTimeout(() => URL.revokeObjectURL(url), 1000);
      state.historyExportJson = "";
      state.historyError = "";
      state.historyNotice = state.filePassphrase
        ? `Exported passphrase-encrypted ${record.id}.json (AES-256-GCM).`
        : `Exported encrypted ${record.id}.json (AES-256-GCM).`;
      render();
    } catch (err) {
      if (json) {
        state.historyExportJson = json;
        state.historyError = "";
        state.historyNotice = "Download unavailable here — copy the encrypted JSON archive below.";
      } else {
        state.historyError = err?.message ?? String(err);
      }
      render();
    }
  }

  async function copyChangelog() {
    const md = formatChangelogMarkdown(currentConversationRecord());
    const ok = await copyTextSafe(md);
    if (ok) {
      state.historyError = "";
      state.historyNotice = "Copied Markdown changelog to clipboard.";
    } else {
      state.historyNotice = "";
      state.historyError = "Clipboard copy was blocked in this WebView.";
    }
    render();
  }

  const fileMetaCard = docSupported
    ? h(
        "div",
        { class: "card history-card" },
        h("div", { class: "field-label" }, "Hidden Office file metadata (opt-in)"),
        h(
          "p",
          { class: "field-hint" },
          "Stores an AES-256-GCM encrypted snapshot inside Office.context.document.settings (invisible in sheets, pages, slides, and printouts). Off by default so emailing this file never shares chat history unless you opt in.",
        ),
        h(
          "label",
          { class: "field checkbox" },
          h("input", {
            type: "checkbox",
            checked: state.saveToFile,
            onchange: async (e) => {
              state.saveToFile = e.target.checked;
              state.historyError = "";
              if (state.saveToFile && (state.transcript.length || state.journal.length)) {
                await persistConversation();
                if (!state.historyError) {
                  state.historyNotice = state.filePassphrase
                    ? "Saved passphrase-locked history into hidden file metadata."
                    : "Saved encrypted history into hidden file metadata.";
                }
              }
              render();
            },
          }),
          h("span", {}, "Save this conversation & changelog in hidden file metadata"),
        ),
        state.fileMetaPresent
          ? h(
              "div",
              { class: "sync-actions" },
              state.fileMetaLocked
                ? h(
                    "button",
                    {
                      type: "button",
                      class: "primary",
                      onclick: async () => {
                        try {
                          const rec = await docMetaStore.load({ passphrase: state.filePassphrase });
                          if (rec) {
                            loadConversationIntoState(rec, { fromFile: true });
                            state.fileMetaLocked = false;
                            state.historyError = "";
                            state.historyNotice = `Unlocked “${rec.title}” from hidden file metadata.`;
                            show("chat");
                          }
                        } catch (err) {
                          state.historyError = err?.message ?? "Could not unlock hidden file metadata.";
                          render();
                        }
                      },
                    },
                    "Unlock from file",
                  )
                : null,
              h(
                "button",
                {
                  type: "button",
                  class: "danger",
                  onclick: async () => {
                    try {
                      await docMetaStore.scrub();
                      state.saveToFile = false;
                      state.fileMetaPresent = false;
                      state.fileMetaLocked = false;
                      state.historyError = "";
                      state.historyNotice = "Scrubbed hidden history & changelog from this Office file.";
                    } catch (err) {
                      state.historyError = err?.message ?? "Could not scrub file metadata.";
                    }
                    render();
                  },
                },
                "Scrub from file",
              ),
            )
          : null,
      )
    : null;

  return h(
    "main",
    { class: "pane history-pane" },
    h(
      "div",
      { class: "row history-head" },
      h("h2", {}, "History & Changelog"),
      h("button", { type: "button", class: "secondary", onclick: () => show("chat") }, "Back to chat"),
    ),
    h(
      "p",
      { class: "lede" },
      "Stored locally in this Office app's WebKit IndexedDB, encrypted at rest with built-in Web Crypto AES-256-GCM (zero external libraries). Export encrypted JSON to back up or inspect archives with ",
      h("code", {}, "npm run history"),
      ".",
    ),
    state.historyNotice ? h("p", { class: "field-hint sync-ok" }, state.historyNotice) : null,
    state.historyError ? h("p", { class: "field-error" }, state.historyError) : null,
    h(
      "div",
      { class: "card history-card" },
      h("div", { class: "field-label" }, "Active conversation & archive transfer"),
      h(
        "p",
        { class: "field-hint" },
        (() => {
          const turns = state.transcript.filter((t) => t.kind === "user").length;
          return `${turns} turn${turns === 1 ? "" : "s"} · ${state.journal.length} edit${state.journal.length === 1 ? "" : "s"} in changelog`;
        })(),
      ),
      h(
        "label",
        { class: "field" },
        h("span", { class: "field-label" }, "Optional passphrase (for exports & hidden file metadata)"),
        h("input", {
          type: "password",
          value: state.filePassphrase,
          placeholder: "Leave blank for automatic anti-indexing AES-256-GCM",
          autocomplete: "off",
          oninput: (e) => {
            state.filePassphrase = e.target.value;
          },
        }),
      ),
      h(
        "div",
        { class: "sync-actions" },
        h(
          "button",
          {
            type: "button",
            class: "secondary",
            disabled: !state.transcript.length && !state.journal.length,
            onclick: () => downloadArchive(currentConversationRecord()),
          },
          "Export encrypted JSON",
        ),
        h("button", { type: "button", class: "secondary", onclick: () => fileInput.click() }, "Import JSON"),
        h(
          "button",
          {
            type: "button",
            class: "secondary",
            disabled: !state.transcript.length && !state.journal.length,
            onclick: () => copyChangelog(),
          },
          "Copy changelog",
        ),
      ),
      fileInput,
      state.historyExportJson
        ? h("textarea", {
            id: "history-export-json",
            class: "sync-paste-box",
            rows: "4",
            value: state.historyExportJson,
            spellcheck: "false",
          })
        : null,
    ),
    fileMetaCard,
    h(
      "div",
      { class: "card history-card" },
      h(
        "div",
        { class: "row history-filter-row" },
        h("span", { class: "field-label" }, "Saved on this device"),
        h(
          "div",
          { class: "segmented" },
          h(
            "button",
            {
              type: "button",
              class: `seg-btn${state.historyFilter === "doc" ? " active" : ""}`,
              onclick: () => {
                state.historyFilter = "doc";
                render();
              },
            },
            "This file",
          ),
          h(
            "button",
            {
              type: "button",
              class: `seg-btn${state.historyFilter === "all" ? " active" : ""}`,
              onclick: () => {
                state.historyFilter = "all";
                render();
              },
            },
            `All (${state.savedHistory.length})`,
          ),
        ),
      ),
      visible.length
        ? h(
            "div",
            { class: "history-list" },
            ...visible.map((item) =>
              h(
                "div",
                { class: `history-item${item.id === state.conversationId ? " active" : ""}` },
                h(
                  "div",
                  { class: "history-item-main" },
                  h("div", { class: "history-item-title" }, item.title),
                  h(
                    "div",
                    { class: "history-item-meta" },
                    `${item.host} · ${formatShortTime(item.updatedAt)} · ${item.turns}t · ${item.changes} edit${item.changes === 1 ? "" : "s"}`,
                  ),
                ),
                h(
                  "div",
                  { class: "history-item-actions" },
                  h(
                    "button",
                    {
                      type: "button",
                      class: "secondary",
                      disabled: state.streaming || state.applying,
                      onclick: () =>
                        withLoadedHistory(item.id, (rec) => {
                          loadConversationIntoState(rec);
                          show("chat");
                        }),
                    },
                    "Open",
                  ),
                  h(
                    "button",
                    {
                      type: "button",
                      class: "secondary",
                      onclick: () => withLoadedHistory(item.id, (rec) => downloadArchive(rec)),
                    },
                    "Export",
                  ),
                  h(
                    "button",
                    {
                      type: "button",
                      class: "secondary",
                      title: "Delete saved conversation",
                      onclick: async () => {
                        await historyStore.remove(item.id);
                        await refreshSavedHistory();
                        render();
                      },
                    },
                    "×",
                  ),
                ),
              ),
            ),
          )
        : h("p", { class: "field-hint" }, "No saved conversations yet. Chats and changelogs save automatically after each turn."),
    ),
    state.journal.length
      ? h(
          "div",
          { class: "card history-card" },
          h("div", { class: "field-label" }, `Active changelog (${state.journal.length})`),
          h(
            "ul",
            { class: "history-changelog" },
            ...state.journal.map((j) =>
              h(
                "li",
                { class: j.reverted ? "reverted" : "" },
                h("span", { class: "mono" }, `${formatShortTime(j.at)} `),
                h("strong", {}, j.verb),
                ` — ${j.preview}${j.reverted ? " (reverted)" : ""}`,
              ),
            ),
          ),
        )
      : null,
  );
}

// ───────────────────────────────────────────────────────────────────── the network

function networkView() {
  const report = state.guard.report();
  const home = report.home;
  return h(
    "main",
    { class: "pane network" },
    h(
      "div",
      { class: "row history-head" },
      h("h2", {}, "What this pane contacts"),
      h("button", { type: "button", class: "secondary", onclick: () => show("chat") }, "Back to chat"),
    ),
    h(
      "div",
      { class: "card" },
      h("p", { class: "field-label" }, "Where this page was downloaded from"),
      h("p", { class: "mono" }, home.origin || "a local file"),
      home.isLlmOrigin
        ? h("p", {}, `Your model server is on this same origin, so requests to it are your chat: ${home.contacted} since this pane opened.`)
        : h("p", {}, `Requests sent back there since this pane opened: ${home.contacted}. Attempts refused: ${home.refused}.`),
      h("p", { class: "muted" }, "Your settings are kept in this browser's storage for that origin and are never sent to it."),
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
        ? h(
            "ul",
            { class: "list" },
            ...report.refusals.map((entry) => h("li", { class: "mono" }, `${entry.kind}: ${entry.address} — ${entry.why}`)),
          )
        : h("p", { class: "muted" }, "Nothing has been refused since this pane opened."),
    ),
    ...contractParagraphs().map((part) => h("div", { class: "card" }, h("h3", {}, part.title), h("p", {}, part.body))),
  );
}

// ─────────────────────────────────────────────────────────────────────── boot

function officeReady(onLateReady = null) {
  return new Promise((resolve) => {
    const Office = globalThis.Office;
    if (!Office?.onReady) {
      resolve(null);
      return;
    }
    let settled = false;
    let timer = null;
    const finish = (value) => {
      settled = true;
      clearTimeout(timer);
      resolve(value);
    };
    try {
      Office.onReady((info) => {
        const normalized = info ?? {};
        if (settled) {
          onLateReady?.(normalized);
          return;
        }
        finish(normalized);
      });
    } catch {
      finish(null);
    }
    if (!settled) timer = setTimeout(() => finish(null), 5000);
  });
}

async function initHostAdapter(info) {
  state.officeReady = Boolean(info);
  const hostKind = detectHost(globalThis.Office ?? null, info);
  if (!hostKind) return;
  state.hostKind = hostKind;
  try {
    state.adapter = await createAdapterFor(hostKind);
    state.trackWordEdits = Boolean(state.adapter.tracksEdits?.());
    state.docState = createDocumentState({ adapter: state.adapter });
    await state.docState.sync().catch(noop);
    const isSetSupported = (set, version) => {
      const checkFn = globalThis.Office?.context?.requirements?.isSetSupported;
      if (typeof checkFn !== "function") return true;
      try {
        return Boolean(checkFn.call(globalThis.Office.context.requirements, set, version));
      } catch {
        return true;
      }
    };
    const gated = gateVerbs(VERBS, { isSetSupported });
    const caps = await state.adapter.capabilities().catch(toNull);
    if (caps?.documentId) state.docId = caps.documentId;
    const unavailable = new Set([
      ...Object.keys(state.adapter.unavailable ?? {}),
      ...Object.keys(caps?.unavailable ?? {}),
    ]);
    state.supportedVerbs = gated.supported.filter((name) => !unavailable.has(name) && !VERBS[name]?.gated);
    state.skills = installedSkillsFor(hostKind);
    refreshSlashCommands();
    subscribeSelectionEvents();
    await refreshLabel();
  } catch (error) {
    console.error("[llm-office] failed to initialize host adapter:", error);
  }
}

function installGlobalDismissHandlers() {
  document.addEventListener("mousedown", (event) => {
    const target = event?.target;
    if (state.profileMenuOpen && !document.querySelector(".model-wrap")?.contains(target)) {
      state.profileMenuOpen = false;
      render({ preserveScroll: true, preserveFocus: true });
    }
    if (state.popup && !document.querySelector(".composer")?.contains(target)) closePopup();
  });
  document.addEventListener("keydown", (event) => {
    if (event?.key === "Escape" && state.profileMenuOpen) {
      state.profileMenuOpen = false;
      render({ preserveScroll: true, preserveFocus: true });
    }
  });
}

function scheduleDocumentHints() {
  void refreshDocumentHints().then(() => {
    if (state.view === "chat" && !state.transcript.length) render();
  });
}

async function boot() {
  state.guard = createNetworkGuard({ origin: currentOrigin(), window: globalThis, install: typeof window !== "undefined" });
  state.client = createLlmClient({ settings: state.settings, guard: state.guard });
  syncDefaultMode();
  startYoloTicker();
  installGlobalDismissHandlers();

  const info = await officeReady(async (lateInfo) => {
    if (state.adapter) return;
    await initHostAdapter(lateInfo);
    if (state.adapter) {
      refreshNextQueries();
      render({ preserveScroll: true, preserveFocus: true });
      scheduleDocumentHints();
    }
  });
  await initHostAdapter(info);

  if (docMetaStore.isSupported()) {
    const embedded = docMetaStore.peek();
    state.fileMetaPresent = embedded.present;
    state.fileMetaLocked = embedded.locked;
    if (embedded.present && !embedded.locked && !state.transcript.length) {
      try {
        const restored = await docMetaStore.load();
        if (restored) loadConversationIntoState(restored, { fromFile: true });
      } catch {
        /* ignore corrupted embedded metadata on boot */
      }
    }
  }

  ensureCustomSlashCommands();
  refreshNextQueries();
  if (!onboardingComplete(state.settings)) {
    state.onboardingDraft = { ...state.settings };
    state.onboardingStep = nextStep({ host: state.hostKind || "generic", settings: state.settings });
    state.view = "welcome";
  } else if (!state.settings.baseUrl || !state.settings.model) {
    state.view = "settings";
  }
  render();

  void refreshSavedHistory().then(() => {
    if (state.savedHistory.length && !state.streaming && state.view === "chat") {
      render({ preserveScroll: true, preserveFocus: true });
    }
  });
  if (state.adapter) scheduleDocumentHints();
}

boot();
