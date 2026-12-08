// Structured transcript parser for the llm-office task pane AX tree.
//
// Turns `ax.swift dump-json` AX node trees (or `ax.swift read` plain-text fallback)
// into a structured turn object matching CLAUDETESTPLAN.md §9.2, §9.4, and §26.5.
//
// Zero external dependencies (pure ESM, Node built-ins only when invoked as CLI).

import { readFileSync } from "node:fs";
import { resolve } from "node:path";
import { fileURLToPath } from "node:url";

const RISK_RE = /^(DESTRUCTIVE|OVERWRITE|STRUCTURAL|ADDITIVE)$/i;
const TIMING_RE = /^(\d+(?:\.\d+)?)\s*(ms|s|m)$/i;
const AUTO_TIMER_RE = /^Auto\s+(\d+:\d+)$/i;
const MODE_NAMES = new Set(["Read", "Review", "Append", "Auto"]);
const TRACK_RE = /^Track:\s*(ON|OFF)$/i;
const APPLIED_BTN_RE = /^(\d+)\s+applied(?:\s*[▾▴])?$/i;
const UNDONE_BTN_RE = /^(\d+)\s+undone(?:\s*[▾▴])?$/i;
const THOUGHT_RE = /^Thought\b/i;
const ACTIONS_OK_RE = /^✓\s*(\d+)\s+Office\s+actions?(?:\s*·\s*(\d+(?:\.\d+)?\s*(?:ms|s|m)))?$/i;
const ACTIONS_MIXED_RE = /^⚠\s*(\d+)\s+ok,\s*(\d+)\s+failed(?:\s*·\s*(\d+(?:\.\d+)?\s*(?:ms|s|m)))?$/i;
const ACTIONS_ANY_RE = /(?:Office\s+actions?|\d+\s+ok,\s*\d+\s+failed)/i;
const CAPTURE_RE = /^Captured\s+/i;
const HEADER_BTN_RE = /^(?:\+|New chat|↺\s*\d+|🔒\s*\d+|⚙|Settings|Back to chat)$/i;
const TOOLS_BADGE_RE = /^(?:Excel|Word|PowerPoint|Outlook)\s*·\s*\d+$/i;
const HANDOFF_BTN_RE = /^→\s*(?:Word|PPT|Email)$/i;
const COPY_BTN_RE = /^(?:Copy|Copied\s*✓)$/i;
const COMPOSER_BTN_RE = /^(?:Send|Stop|Explain|Selection|\+\s*Attach|⚡\s*Skills|Run it|Cancel|Enable edits)$/i;
const CARD_FOOTER_BTN_RE = /^(?:Discard|Confirm\s*&\s*apply\s*all|Apply\s+all\s*\(\d+\)|Apply\s+selected\s*\(\d+\)|Applying…)$/i;
const CARD_CHROME_TEXT_RE = /^(?:\d+\/\d+\s+selected|…and\s+\d+\s+more\s+queued\s+changes|(?:Destructive|Overwrite|Structural|Additive)\s*\(\d+\)|Showing\s+\d+×\d+\s+of\s+\d+×\d+|fx|\d+\s+changes?\s+to\s+review|Review\s+\d+\s+queued\s+changes?)$/i;
const DELETE_LABEL_RE = /^Type\s+DELETE\s+to\s+unlock/i;
const NOTICE_PATTERNS = [
  /The document changed since these edits were queued/i,
  /^(?:YOLO|Auto mode)\s+ended\b/i,
  /^Applied\s+\d+\s+(?:change|changes|,)/i,
  /^(?:Discarded\s+\d+|Undid\s+|Redid\s+|Nothing to undo|Stopped\.|Request cancelled|Network Guard)/i,
  /^(?:Error:|Request failed|Model error|Rate limit|Timeout:)/i,
  /^(?:This document is labelled|Labelled document|Sensitivity label)/i,
];

/**
 * Parse a timing label like "37ms", "1.2s", or "2m" into integer milliseconds.
 * Returns null if the string is not a recognized duration.
 */
export function parseDurationMs(raw) {
  if (typeof raw !== "string") return null;
  const m = raw.trim().match(TIMING_RE);
  if (!m) return null;
  const val = Number(m[1]);
  if (!Number.isFinite(val)) return null;
  const unit = m[2].toLowerCase();
  if (unit === "ms") return Math.round(val);
  if (unit === "s") return Math.round(val * 1000);
  if (unit === "m") return Math.round(val * 60_000);
  return null;
}

function stripArrow(s) {
  return String(s ?? "").replace(/^[▾▸]\s*/, "").trim();
}

function collectStaticText(node) {
  if (!node || typeof node !== "object") return "";
  if (node.role === "AXStaticText") {
    return String(node.value ?? node.title ?? "").trim();
  }
  const parts = [];
  if (Array.isArray(node.children)) {
    for (const c of node.children) {
      const t = collectStaticText(c);
      if (t) parts.push(t);
    }
  }
  return parts.join(" ").trim();
}

function isDisclosureExpanded(node, rawLabel) {
  if (node.expanded === true) return true;
  if (node.expanded === false) return false;
  if (node.value === 1 || node.value === true || node.value === "1") return true;
  if (node.value === 0 || node.value === false || node.value === "0") return false;
  if (rawLabel.startsWith("▾")) return true;
  if (rawLabel.startsWith("▸")) return false;
  return false;
}

function isCheckboxChecked(node) {
  if (node.checked === true) return true;
  if (node.checked === false) return false;
  return node.value === 1 || node.value === true || node.value === "1";
}

function isNoticeText(text) {
  return NOTICE_PATTERNS.some((re) => re.test(text));
}

function isChromeStaticText(text) {
  return (
    text === "llm-office" ||
    text === "Labels unavailable" ||
    TOOLS_BADGE_RE.test(text) ||
    /^\/[a-z0-9-]+$/i.test(text)
  );
}

/**
 * Flatten an AX JSON tree into an ordered list of semantic leaf tokens, preserving
 * container group IDs so structured layouts (such as <details> bodies and separate
 * message bubbles) remain distinguishable even when nested deeply.
 */
function flattenAxTree(rootNode) {
  const tokens = [];
  let nextGroupId = 1;

  function walk(node, groupId, topGroupId, detailsContainerId) {
    if (!node || typeof node !== "object") return;
    const role = String(node.role ?? "");
    const title = String(node.title ?? "").trim();
    const description = String(node.description ?? "").trim();
    const enabled = node.enabled !== false;
    const children = Array.isArray(node.children) ? node.children : [];

    if (role === "AXStaticText") {
      const text = String(node.value ?? node.title ?? "").trim();
      if (text) {
        tokens.push({
          kind: "text",
          text,
          groupId,
          topGroupId,
          detailsContainerId,
        });
      }
      return;
    }

    if (role === "AXDisclosureTriangle") {
      const childText = collectStaticText({ children });
      const rawLabel = title || description || childText;
      const expanded = isDisclosureExpanded(node, rawLabel);
      tokens.push({
        kind: "disclosure",
        rawLabel,
        label: stripArrow(rawLabel),
        expanded,
        enabled,
        groupId,
        topGroupId,
        detailsContainerId,
      });
      // Skip child AXStaticText nodes that only repeat the disclosure arrow/summary label,
      // but still walk non-label body containers if a caller nested them inside the triangle.
      const cleanSummary = stripArrow(rawLabel);
      for (const c of children) {
        if (c && c.role === "AXStaticText") {
          const ct = String(c.value ?? c.title ?? "").trim();
          if (ct === "▾" || ct === "▸" || ct === cleanSummary || ct === rawLabel || cleanSummary.includes(ct)) {
            continue;
          }
        }
        walk(c, groupId, topGroupId, detailsContainerId);
      }
      return;
    }

    if (role === "AXCheckBox") {
      const textLabel = title || collectStaticText({ children });
      const label = description || textLabel;
      tokens.push({
        kind: "checkbox",
        label,
        textLabel,
        title,
        description,
        checked: isCheckboxChecked(node),
        enabled,
        groupId,
        topGroupId,
        detailsContainerId,
      });
      return;
    }

    if (role === "AXButton") {
      const label = title || collectStaticText({ children }) || description;
      if (label) {
        tokens.push({
          kind: "button",
          label,
          description,
          value: node.value,
          selected: node.selected === true || node.pressed === true || node.value === 1 || node.value === true || node.value === "1",
          enabled,
          groupId,
          topGroupId,
          detailsContainerId,
        });
      }
      return;
    }

    if (role === "AXLink") {
      const label = title || collectStaticText({ children }) || description;
      if (label) {
        tokens.push({
          kind: "link",
          label,
          enabled,
          groupId,
          topGroupId,
          detailsContainerId,
        });
      }
      return;
    }

    if (role === "AXTextField") {
      const label = title || description || String(node.placeholder ?? "").trim();
      tokens.push({
        kind: "textfield",
        label,
        description,
        placeholder: String(node.placeholder ?? "").trim(),
        value: typeof node.value === "string" ? node.value : "",
        enabled,
        groupId,
        topGroupId,
        detailsContainerId,
      });
      return;
    }

    if (role === "AXTextArea") {
      const label = title || description || String(node.placeholder ?? "").trim();
      tokens.push({
        kind: "textarea",
        label,
        description,
        value: typeof node.value === "string" ? node.value : "",
        enabled,
        groupId,
        topGroupId,
        detailsContainerId,
      });
      return;
    }

    // Container node (AXWebArea, AXGroup, AXList, etc.)
    const myGroupId = nextGroupId++;
    const isRoot = groupId === 0;
    const nextTopGroup = topGroupId === 0 && !isRoot ? myGroupId : topGroupId;

    // Detect a dedicated <details> wrapper group: has an AXDisclosureTriangle child
    // and is NOT the root web area containing the entire page.
    let nextDetailsContainer = detailsContainerId;
    if (!isRoot && children.some((c) => c && c.role === "AXDisclosureTriangle")) {
      const triangleCount = children.filter((c) => c && c.role === "AXDisclosureTriangle").length;
      if (triangleCount === 1) {
        nextDetailsContainer = myGroupId;
      }
    }

    for (const c of children) {
      walk(c, myGroupId, nextTopGroup, nextDetailsContainer);
    }
  }

  walk(rootNode, 0, 0, 0);
  return tokens;
}

function emptyResult() {
  return {
    user: "",
    thinking: null,
    thinkingLabel: null,
    actions: [],
    actionsSummary: null,
    answer: "",
    citations: [],
    notices: [],
    cards: [],
    deleteGate: null,
    footer: { applied: 0, undo: false, undoAll: false, redo: false },
    next: [],
    mode: null,
    modeTimer: null,
    track: null,
  };
}

function addUnique(list, item) {
  if (item && !list.includes(item)) list.push(item);
}

function joinAnswerPieces(pieces) {
  let out = "";
  for (let i = 0; i < pieces.length; i += 1) {
    const cur = pieces[i];
    const prev = i > 0 ? pieces[i - 1] : null;
    if (!cur.text) continue;
    if (!out) {
      out = cur.text;
      continue;
    }
    const startsPunct = /^[.,;:!?)\]}%]/.test(cur.text);
    const endsOpen = /[\s(\[{/]$/.test(out);
    if (cur.inline || prev?.inline) {
      out += startsPunct || endsOpen ? cur.text : ` ${cur.text}`;
    } else if (cur.groupId !== prev?.groupId && !startsPunct) {
      out += `\n${cur.text}`;
    } else {
      out += startsPunct || endsOpen ? cur.text : ` ${cur.text}`;
    }
  }
  return out.trim();
}

function parseActionsSummaryLabel(label) {
  const clean = stripArrow(label);
  let m = clean.match(ACTIONS_OK_RE);
  if (m) {
    return {
      label: clean,
      reportedOk: Number(m[1]),
      reportedFailed: 0,
      durationMs: m[2] ? parseDurationMs(m[2]) : null,
    };
  }
  m = clean.match(ACTIONS_MIXED_RE);
  if (m) {
    return {
      label: clean,
      reportedOk: Number(m[1]),
      reportedFailed: Number(m[2]),
      durationMs: m[3] ? parseDurationMs(m[3]) : null,
    };
  }
  return {
    label: clean,
    reportedOk: 0,
    reportedFailed: 0,
    durationMs: null,
  };
}

function isCardButtonStop(label) {
  return (
    label === "Apply" ||
    CARD_FOOTER_BTN_RE.test(label) ||
    COPY_BTN_RE.test(label) ||
    label === "Retry" ||
    HANDOFF_BTN_RE.test(label) ||
    COMPOSER_BTN_RE.test(label) ||
    APPLIED_BTN_RE.test(label) ||
    UNDONE_BTN_RE.test(label) ||
    label === "Undo" ||
    label === "Undo all" ||
    label === "Redo"
  );
}

function isActionRowBoundaryToken(tok) {
  if (!tok) return true;
  if (tok.kind === "disclosure" || tok.kind === "checkbox" || tok.kind === "textfield" || tok.kind === "textarea") {
    return true;
  }
  if (tok.kind === "button") {
    return isCardButtonStop(tok.label) || HEADER_BTN_RE.test(tok.label);
  }
  if (tok.kind === "text") {
    if (RISK_RE.test(tok.text) || isNoticeText(tok.text) || CARD_CHROME_TEXT_RE.test(tok.text) || DELETE_LABEL_RE.test(tok.text)) {
      return true;
    }
    if (/^Next$/i.test(tok.text)) return true;
  }
  return false;
}

function parseTokens(tokens) {
  const result = emptyResult();
  if (!tokens.length) return result;

  // ── 1. Extract global UI state (mode bar, Word Track pill, Undo footer, Next strip, Composer)
  // Mark consumed token indices so transcript & card passes see clean slices.
  const consumed = new Set();

  // Mode bar & header buttons & Word track pill
  const modeButtons = [];
  for (let i = 0; i < tokens.length; i += 1) {
    const t = tokens[i];
    if (t.kind === "button" || t.kind === "checkbox") {
      const candidates =
        t.kind === "checkbox"
          ? [t.textLabel, t.title, t.label].filter(Boolean)
          : [t.label].filter(Boolean);
      const isPressed =
        t.kind === "checkbox"
          ? Boolean(t.checked)
          : t.value === 1 || t.value === true || t.value === "1" || t.selected === true;

      const autoHit = candidates.map((c) => c.match(AUTO_TIMER_RE)).find(Boolean);
      if (autoHit) {
        result.mode = `Auto ${autoHit[1]}`;
        result.modeTimer = autoHit[1];
        modeButtons.push({ name: "Auto", enabled: t.enabled, active: true });
        consumed.add(i);
        continue;
      }
      const modeName = candidates.find((c) => MODE_NAMES.has(c));
      if (modeName) {
        modeButtons.push({ name: modeName, enabled: t.enabled, active: isPressed });
        if (isPressed && !result.mode) result.mode = modeName;
        consumed.add(i);
        continue;
      }
      const trackHit = candidates.map((c) => c.match(TRACK_RE)).find(Boolean);
      if (trackHit) {
        result.track = trackHit[1].toUpperCase() === "ON";
        consumed.add(i);
        continue;
      }
      if (t.kind === "checkbox") continue;
      if (HEADER_BTN_RE.test(t.label)) {
        consumed.add(i);
        continue;
      }
      // Undo / applied footer buttons
      const appliedMatch = t.label.match(APPLIED_BTN_RE);
      if (appliedMatch) {
        result.footer.applied = Number(appliedMatch[1]);
        consumed.add(i);
        continue;
      }
      const undoneMatch = t.label.match(UNDONE_BTN_RE);
      if (undoneMatch) {
        result.footer.applied = 0;
        consumed.add(i);
        continue;
      }
      if (t.label === "Undo") {
        result.footer.undo = t.enabled;
        consumed.add(i);
        continue;
      }
      if (t.label === "Undo all") {
        result.footer.undoAll = t.enabled;
        consumed.add(i);
        continue;
      }
      if (t.label === "Redo") {
        result.footer.redo = t.enabled;
        consumed.add(i);
        continue;
      }
      if (COMPOSER_BTN_RE.test(t.label)) {
        consumed.add(i);
        continue;
      }
    } else if (t.kind === "textarea") {
      consumed.add(i);
    } else if (t.kind === "text" && isChromeStaticText(t.text)) {
      consumed.add(i);
    }
  }

  // If mode wasn't explicitly active/timed, infer Read-only when Read is the sole enabled mode button.
  if (!result.mode && modeButtons.length >= 2) {
    const enabledModes = modeButtons.filter((b) => b.enabled);
    if (enabledModes.length === 1 && enabledModes[0].name === "Read") {
      result.mode = "Read";
    }
  }

  // Next-query suggestion strip: locate the last "Next" label followed by suggestion chips
  for (let i = tokens.length - 1; i >= 0; i -= 1) {
    const t = tokens[i];
    if (consumed.has(i)) continue;
    if (t.kind === "text" && /^Next$/i.test(t.text)) {
      const chips = [];
      const chipIndices = [i];
      let j = i + 1;
      while (j < tokens.length) {
        if (consumed.has(j)) {
          // Stop once we hit composer / footer
          if (tokens[j].kind === "textarea" || COMPOSER_BTN_RE.test(tokens[j].label ?? "")) break;
          j += 1;
          continue;
        }
        const cur = tokens[j];
        if (cur.kind === "button") {
          if (cur.label === "✎") {
            chipIndices.push(j);
            j += 1;
            continue;
          }
          if (isCardButtonStop(cur.label)) break;
          const cleanChip = cur.label.replace(/^[✦→]\s*/, "").trim();
          if (cleanChip) chips.push(cleanChip);
          chipIndices.push(j);
          j += 1;
          continue;
        }
        break;
      }
      if (chips.length > 0) {
        result.next = chips;
        for (const idx of chipIndices) consumed.add(idx);
        break;
      }
    }
  }

  // ── 2. Extract Review Cards & DELETE Unlock Gate
  let confirmBtn = null;
  let cardStartIndex = -1;

  for (let i = 0; i < tokens.length; i += 1) {
    if (consumed.has(i)) continue;
    const t = tokens[i];
    const isCardCheckbox = t.kind === "checkbox" && /Include this change when applying/i.test(t.label || t.description);
    const isBareRisk = t.kind === "text" && RISK_RE.test(t.text);

    if (isCardCheckbox || isBareRisk) {
      if (cardStartIndex === -1) cardStartIndex = i;
      let included = true;
      let idx = i;
      if (isCardCheckbox) {
        included = t.checked;
        consumed.add(idx);
        idx += 1;
        while (idx < tokens.length && consumed.has(idx)) idx += 1;
      }

      if (idx >= tokens.length || tokens[idx].kind !== "text" || !RISK_RE.test(tokens[idx].text)) {
        continue;
      }

      const risk = tokens[idx].text.toUpperCase();
      consumed.add(idx);
      idx += 1;

      // Label text
      let label = "";
      if (idx < tokens.length && !consumed.has(idx) && tokens[idx].kind === "text" && !RISK_RE.test(tokens[idx].text) && !isNoticeText(tokens[idx].text)) {
        label = tokens[idx].text;
        consumed.add(idx);
        idx += 1;
      }

      // Optional target chip button, optional why text, optional Apply button
      let chip = null;
      let why = null;
      let hasOwnApply = false;
      let enabled = true;

      while (idx < tokens.length) {
        if (consumed.has(idx)) break;
        const cur = tokens[idx];
        if (cur.kind === "checkbox" && /Include this change when applying/i.test(cur.label || cur.description)) break;
        if (cur.kind === "text" && RISK_RE.test(cur.text)) break;
        if (cur.kind === "textfield") break;
        if (cur.kind === "disclosure") break;
        if (cur.kind === "button" && CARD_FOOTER_BTN_RE.test(cur.label)) break;
        if (cur.kind === "text" && (isNoticeText(cur.text) || DELETE_LABEL_RE.test(cur.text))) break;

        if (cur.kind === "button" && cur.label === "Apply") {
          hasOwnApply = true;
          enabled = cur.enabled;
          consumed.add(idx);
          idx += 1;
          break;
        }
        if (cur.kind === "button" && !isCardButtonStop(cur.label)) {
          if (chip === null) chip = cur.label;
          consumed.add(idx);
          idx += 1;
          continue;
        }
        if (cur.kind === "text") {
          if (CARD_CHROME_TEXT_RE.test(cur.text)) {
            consumed.add(idx);
            idx += 1;
            continue;
          }
          if (why === null) {
            why = cur.text;
          }
          consumed.add(idx);
          idx += 1;
          continue;
        }
        break;
      }

      result.cards.push({ risk, label, chip, why, included, enabled, _hasOwnApply: hasOwnApply });
      i = idx - 1;
      continue;
    }

    // DELETE unlock field
    if (t.kind === "textfield" && (DELETE_LABEL_RE.test(t.label) || t.placeholder === "DELETE")) {
      if (cardStartIndex === -1) cardStartIndex = i;
      const val = t.value;
      result.deleteGate = {
        present: true,
        label: t.label || "Type DELETE to unlock destructive changes:",
        value: val,
        unlocked: val.trim().toUpperCase() === "DELETE",
        confirmLabel: null,
        confirmEnabled: null,
      };
      consumed.add(i);
      continue;
    }

    // Preceding DELETE unlock static label
    if (t.kind === "text" && DELETE_LABEL_RE.test(t.text)) {
      if (cardStartIndex === -1) cardStartIndex = i;
      if (!result.deleteGate) {
        result.deleteGate = {
          present: true,
          label: t.text,
          value: "",
          unlocked: false,
          confirmLabel: null,
          confirmEnabled: null,
        };
      } else if (!result.deleteGate.label) {
        result.deleteGate.label = t.text;
      }
      consumed.add(i);
      continue;
    }

    // Review card group footer buttons (Discard, Confirm & apply all, Apply all (n), Apply selected (n))
    if (t.kind === "button" && CARD_FOOTER_BTN_RE.test(t.label)) {
      if (cardStartIndex === -1) cardStartIndex = i;
      if (t.label !== "Discard") {
        confirmBtn = { label: t.label, enabled: t.enabled };
      }
      consumed.add(i);
      continue;
    }

    // Review card chrome texts (e.g. "2/3 selected", "Destructive (1)")
    if (t.kind === "text" && CARD_CHROME_TEXT_RE.test(t.text)) {
      consumed.add(i);
    }
  }

  // Finalize card enabled state from confirmBtn when per-card Apply button was absent (e.g. §26.5 snippet).
  if (result.deleteGate && confirmBtn) {
    result.deleteGate.confirmLabel = confirmBtn.label;
    result.deleteGate.confirmEnabled = confirmBtn.enabled;
  }
  result.cards = result.cards.map(({ _hasOwnApply, ...card }) => {
    if (!_hasOwnApply && confirmBtn) {
      if (card.risk === "DESTRUCTIVE" || !confirmBtn.enabled) {
        return { ...card, enabled: confirmBtn.enabled };
      }
    }
    return card;
  });

  // ── 3. Extract Notices anywhere in remaining tokens
  for (let i = 0; i < tokens.length; i += 1) {
    if (consumed.has(i)) continue;
    const t = tokens[i];
    if (t.kind === "text" && isNoticeText(t.text)) {
      addUnique(result.notices, t.text);
      consumed.add(i);
    }
  }

  // ── 4. Build remaining transcript stream & isolate the latest turn
  const stream = [];
  for (let i = 0; i < tokens.length; i += 1) {
    if (!consumed.has(i)) stream.push(tokens[i]);
  }
  if (!stream.length) return result;

  // Split turns on msg-actions rows (Copy / Retry / → Word / → PPT / → Email).
  const turns = [];
  let curTurn = [];
  let i = 0;
  while (i < stream.length) {
    const t = stream[i];
    if (t.kind === "button" && COPY_BTN_RE.test(t.label)) {
      // Consume Copy + optional Retry + optional handoff buttons as end-of-turn marker
      i += 1;
      while (
        i < stream.length &&
        stream[i].kind === "button" &&
        (stream[i].label === "Retry" || HANDOFF_BTN_RE.test(stream[i].label))
      ) {
        i += 1;
      }
      turns.push({ tokens: curTurn, hasActionRow: true });
      curTurn = [];
      continue;
    }
    curTurn.push(t);
    i += 1;
  }
  if (curTurn.length > 0) {
    turns.push({ tokens: curTurn, hasActionRow: false });
  }

  // Pick the latest meaningful turn (if trailing chunk after Copy is empty or only chrome, use the last turn with content).
  const activeTurn = turns[turns.length - 1];
  const turnTokens = activeTurn.tokens;

  // ── 5. Parse Thought disclosure, Actions disclosure, User prompt, Answer & Citations
  let thoughtIdx = -1;
  let actionsIdx = -1;
  const captureRanges = [];

  for (let k = 0; k < turnTokens.length; k += 1) {
    const t = turnTokens[k];
    if (t.kind !== "disclosure") continue;
    if (THOUGHT_RE.test(t.label)) {
      thoughtIdx = k;
    } else if (ACTIONS_OK_RE.test(t.label) || ACTIONS_MIXED_RE.test(t.label) || ACTIONS_ANY_RE.test(t.label)) {
      actionsIdx = k;
    } else if (CAPTURE_RE.test(t.label)) {
      captureRanges.push(k);
    }
  }

  const usedInTurn = new Set(captureRanges);

  // First disclosure position separates user prompt from assistant bubble.
  const firstDisclosureIdx =
    thoughtIdx !== -1 && actionsIdx !== -1
      ? Math.min(thoughtIdx, actionsIdx)
      : thoughtIdx !== -1
        ? thoughtIdx
        : actionsIdx;

  // Parse Thought disclosure
  let afterThoughtIdx = thoughtIdx !== -1 ? thoughtIdx + 1 : 0;
  if (thoughtIdx !== -1) {
    usedInTurn.add(thoughtIdx);
    const disc = turnTokens[thoughtIdx];
    result.thinkingLabel = disc.label;
    if (!disc.expanded) {
      result.thinking = "unavailable (collapsed)";
    } else {
      const thoughtLines = [];
      let k = thoughtIdx + 1;
      const bodyStop = actionsIdx > thoughtIdx ? actionsIdx : turnTokens.length;

      if (disc.detailsContainerId) {
        // Structured <details> container: collect everything inside the same details container.
        while (k < bodyStop && turnTokens[k].detailsContainerId === disc.detailsContainerId) {
          if (turnTokens[k].kind === "text") thoughtLines.push(turnTokens[k].text);
          usedInTurn.add(k);
          k += 1;
        }
      } else if (actionsIdx > thoughtIdx) {
        // Bounded by following Actions disclosure.
        while (k < actionsIdx) {
          if (turnTokens[k].kind === "text") thoughtLines.push(turnTokens[k].text);
          usedInTurn.add(k);
          k += 1;
        }
      } else if (k < bodyStop && turnTokens[k].kind === "text") {
        // No Actions disclosure and no <details> wrapper: collect first group's text (or single static text).
        const firstBodyGroup = turnTokens[k].groupId;
        if (firstBodyGroup !== disc.groupId) {
          while (k < bodyStop && turnTokens[k].groupId === firstBodyGroup && turnTokens[k].kind === "text") {
            thoughtLines.push(turnTokens[k].text);
            usedInTurn.add(k);
            k += 1;
          }
        } else {
          thoughtLines.push(turnTokens[k].text);
          usedInTurn.add(k);
          k += 1;
        }
      }

      result.thinking = thoughtLines.join("\n");
      afterThoughtIdx = k;
    }
  }

  // Parse Actions disclosure + action rows
  let afterActionsIdx = actionsIdx !== -1 ? actionsIdx + 1 : afterThoughtIdx;
  if (actionsIdx !== -1) {
    usedInTurn.add(actionsIdx);
    const disc = turnTokens[actionsIdx];
    const summaryInfo = parseActionsSummaryLabel(disc.label);
    const parsedActions = [];

    let k = actionsIdx + 1;
    if (disc.expanded) {
      while (k < turnTokens.length) {
        const cur = turnTokens[k];
        if (disc.detailsContainerId && cur.detailsContainerId !== disc.detailsContainerId) {
          break;
        }
        if (isActionRowBoundaryToken(cur)) break;
        if (cur.kind !== "text" || (cur.text !== "✓" && cur.text !== "✕")) {
          break;
        }

        const ok = cur.text === "✓";
        const rowGroupId = cur.groupId;
        usedInTurn.add(k);
        k += 1;

        let verb = "";
        if (k < turnTokens.length && turnTokens[k].kind === "text" && turnTokens[k].text !== "✓" && turnTokens[k].text !== "✕") {
          verb = turnTokens[k].text;
          usedInTurn.add(k);
          k += 1;
        }

        let target = null;
        let ms = null;
        let error = null;

        while (k < turnTokens.length) {
          const nxt = turnTokens[k];
          if (disc.detailsContainerId && nxt.detailsContainerId !== disc.detailsContainerId) break;
          if (isActionRowBoundaryToken(nxt)) break;
          if (nxt.kind === "text" && (nxt.text === "✓" || nxt.text === "✕")) break;

          // If row is wrapped in its own AXGroup (different from disclosure's group), leaving that group ends the row.
          const rowHasOwnGroup = rowGroupId !== disc.groupId;
          if (rowHasOwnGroup && nxt.groupId !== rowGroupId) break;

          if (nxt.kind === "button") {
            if (target === null) {
              target = nxt.label;
              usedInTurn.add(k);
              k += 1;
              continue;
            }
            break;
          }

          if (nxt.kind === "text") {
            const dur = parseDurationMs(nxt.text);
            if (dur !== null && ms === null) {
              ms = dur;
              usedInTurn.add(k);
              k += 1;
              continue;
            }

            if (ok) {
              // Non-navigable target span before timing or before next action marker.
              const lookahead = turnTokens[k + 1];
              const followedByTiming = lookahead?.kind === "text" && parseDurationMs(lookahead.text) !== null;
              const followedByAction = lookahead?.kind === "text" && (lookahead.text === "✓" || lookahead.text === "✕");
              if (target === null && ms === null && (followedByTiming || followedByAction || rowHasOwnGroup)) {
                target = nxt.text;
                usedInTurn.add(k);
                k += 1;
                continue;
              }
              // Otherwise this text belongs to the assistant answer after the actions list.
              break;
            } else {
              // Failed row: text before timing is target span; text after timing (or without timing) is error message.
              const lookahead = turnTokens[k + 1];
              const followedByTiming = lookahead?.kind === "text" && parseDurationMs(lookahead.text) !== null;
              if (target === null && ms === null && followedByTiming) {
                target = nxt.text;
                usedInTurn.add(k);
                k += 1;
                continue;
              }
              if (error === null) {
                error = nxt.text;
                usedInTurn.add(k);
                k += 1;
                continue;
              }
              break;
            }
          }

          break;
        }

        parsedActions.push({ ok, verb, target, ms, error });
      }
    }

    afterActionsIdx = k;
    const parsedOk = parsedActions.filter((a) => a.ok).length;
    const parsedFailed = parsedActions.filter((a) => !a.ok).length;
    const collapsed = !disc.expanded;
    const mismatch = !collapsed && (parsedOk !== summaryInfo.reportedOk || parsedFailed !== summaryInfo.reportedFailed);

    result.actions = parsedActions;
    result.actionsSummary = {
      label: summaryInfo.label,
      reportedOk: summaryInfo.reportedOk,
      reportedFailed: summaryInfo.reportedFailed,
      parsedOk,
      parsedFailed,
      mismatch,
      collapsed,
      durationMs: summaryInfo.durationMs,
    };
  }

  // Parse User prompt and Assistant answer + citations
  if (firstDisclosureIdx !== -1) {
    // Everything before first disclosure is the user prompt.
    const userParts = [];
    for (let k = 0; k < firstDisclosureIdx; k += 1) {
      if (usedInTurn.has(k)) continue;
      if (turnTokens[k].kind === "text") userParts.push(turnTokens[k].text);
    }
    result.user = userParts.join("\n").trim();

    // Everything after the last disclosure (Thought/Actions) is the assistant answer + inline citations.
    const answerStart = Math.max(afterThoughtIdx, afterActionsIdx);
    const answerPieces = [];
    for (let k = answerStart; k < turnTokens.length; k += 1) {
      if (usedInTurn.has(k)) continue;
      const t = turnTokens[k];
      if (t.kind === "text") {
        answerPieces.push({ text: t.text, inline: false, groupId: t.groupId });
      } else if (t.kind === "button") {
        addUnique(result.citations, t.label);
        answerPieces.push({ text: t.label, inline: true, groupId: t.groupId });
      } else if (t.kind === "link") {
        answerPieces.push({ text: t.label, inline: true, groupId: t.groupId });
      }
    }
    result.answer = joinAnswerPieces(answerPieces);
  } else {
    // No Thought or Actions disclosure in this turn: separate user vs assistant using top-level groups when present.
    const grouped = [];
    for (let k = 0; k < turnTokens.length; k += 1) {
      if (usedInTurn.has(k)) continue;
      const t = turnTokens[k];
      const key = t.topGroupId || t.groupId;
      if (!grouped.length || grouped[grouped.length - 1].key !== key) {
        grouped.push({ key, tokens: [t] });
      } else {
        grouped[grouped.length - 1].tokens.push(t);
      }
    }

    if (grouped.length >= 2) {
      result.user = grouped[0].tokens
        .filter((t) => t.kind === "text")
        .map((t) => t.text)
        .join("\n")
        .trim();
      const answerPieces = [];
      for (const g of grouped.slice(1)) {
        for (const t of g.tokens) {
          if (t.kind === "text") {
            answerPieces.push({ text: t.text, inline: false, groupId: t.groupId });
          } else if (t.kind === "button") {
            addUnique(result.citations, t.label);
            answerPieces.push({ text: t.label, inline: true, groupId: t.groupId });
          } else if (t.kind === "link") {
            answerPieces.push({ text: t.label, inline: true, groupId: t.groupId });
          }
        }
      }
      result.answer = joinAnswerPieces(answerPieces);
    } else if (grouped.length === 1) {
      const answerPieces = [];
      for (const t of grouped[0].tokens) {
        if (t.kind === "text") {
          answerPieces.push({ text: t.text, inline: false, groupId: t.groupId });
        } else if (t.kind === "button") {
          addUnique(result.citations, t.label);
          answerPieces.push({ text: t.label, inline: true, groupId: t.groupId });
        } else if (t.kind === "link") {
          answerPieces.push({ text: t.label, inline: true, groupId: t.groupId });
        }
      }
      result.answer = joinAnswerPieces(answerPieces);
    }
  }

  return result;
}

/**
 * Parse a `dump-json` AX tree (object or JSON string) into a structured turn object.
 */
export function parsePaneAxTree(rootNode) {
  if (!rootNode) return emptyResult();
  let tree = rootNode;
  if (typeof rootNode === "string") {
    try {
      tree = JSON.parse(rootNode);
    } catch {
      return emptyResult();
    }
  }
  if (!tree || typeof tree !== "object") return emptyResult();
  const tokens = flattenAxTree(tree);
  return parseTokens(tokens);
}

/**
 * Fallback parser for plain-text output from `ax.swift read` / `pane.sh read`.
 * Synthesizes an equivalent AX node tree and runs the same structured parser.
 */
export function parsePaneTextFallback(text) {
  if (typeof text !== "string" || !text.trim()) return emptyResult();
  const lines = text.split(/\r?\n/);
  const children = [];

  for (const rawLine of lines) {
    const line = rawLine.trim();
    if (!line) continue;

    // Checkbox: [Include this change when applying] [on|off]
    const cbMatch = line.match(/^\[(.+)\]\s+\[(on|off)\]$/);
    if (cbMatch) {
      children.push({
        role: "AXCheckBox",
        title: "",
        description: cbMatch[1],
        value: cbMatch[2] === "on" ? 1 : 0,
        enabled: true,
        children: [],
      });
      continue;
    }

    // Disclosure triangle: [▾ ...] or [▸ ...]
    const discMatch = line.match(/^\[([▾▸]\s*.+?)\](?:\s+\(disabled\))?$/);
    if (discMatch) {
      const label = discMatch[1];
      const expanded = label.startsWith("▾");
      children.push({
        role: "AXDisclosureTriangle",
        title: label,
        description: "",
        value: expanded ? 1 : 0,
        enabled: !line.endsWith("(disabled)"),
        children: [],
      });
      continue;
    }

    // Button: [Label] or [Label] (disabled)
    const btnMatch = line.match(/^\[(.+?)\](\s+\(disabled\))?$/);
    if (btnMatch) {
      children.push({
        role: "AXButton",
        title: btnMatch[1],
        description: "",
        value: "",
        enabled: !btnMatch[2],
        children: [],
      });
      continue;
    }

    // Link: <Label>
    const linkMatch = line.match(/^<(.+)>$/);
    if (linkMatch) {
      children.push({
        role: "AXLink",
        title: linkMatch[1],
        description: "",
        value: "",
        enabled: true,
        children: [],
      });
      continue;
    }

    // Input field: {Label: value}
    const fieldMatch = line.match(/^\{(.+):\s(.*)\}$/);
    if (fieldMatch) {
      const label = fieldMatch[1].trim();
      const val = fieldMatch[2];
      const isDelete = DELETE_LABEL_RE.test(label) || /^DELETE$/i.test(label);
      children.push({
        role: isDelete ? "AXTextField" : "AXTextArea",
        title: label,
        description: "",
        value: val,
        enabled: true,
        children: [],
      });
      continue;
    }

    // Static text line
    children.push({
      role: "AXStaticText",
      title: "",
      description: "",
      value: line,
      enabled: true,
      children: [],
    });
  }

  return parsePaneAxTree({
    role: "AXWebArea",
    title: "llm-office",
    description: "",
    value: "",
    enabled: true,
    children,
  });
}

// Optional CLI entrypoint: `node tools/live/transcript-parser.mjs [--text] [file]`
const isMain = process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url);
if (isMain) {
  const cliArgs = process.argv.slice(2);
  const textMode = cliArgs.includes("--text");
  const fileArg = cliArgs.find((a) => !a.startsWith("-"));
  const input = fileArg ? readFileSync(fileArg, "utf8") : readFileSync(0, "utf8");
  const parsed = textMode ? parsePaneTextFallback(input) : parsePaneAxTree(input);
  process.stdout.write(`${JSON.stringify(parsed, null, 2)}\n`);
}
