// Fitting a conversation into the model's context window (docs/05 §8).
//
// A long modelling session overruns the window eventually, and the failure is a hard
// 400 from the gateway in the middle of the work. The fix is unglamorous: drop the
// bulkiest, least-needed thing first — old *tool results* — then summarise the head of
// the conversation into one line.
//
// Everything here is pure: messages in, messages out, counts alongside. No clock, no
// network, no Office.

import { textOf, imagesOf, isCapture } from "./vision.js";
import { estimateTokens } from "./snapshot.js";

export const DEFAULT_RATIO = 0.7;
export const KEEP_TOOL_RESULTS = 6;
export const KEEP_CAPTURES = 1;
export const IMAGE_TOKEN_COST = 1200;
export const TOOL_MARKER = "[earlier tool result trimmed to fit the context]";
export const CAPTURE_MARKER = "[earlier document capture trimmed to fit the context]";

const isCaptureOrMarker = (m) => isCapture(m) || m?.content === CAPTURE_MARKER;

const toolCallTokens = (m) =>
  Array.isArray(m?.tool_calls)
    ? m.tool_calls.reduce((n, tc) => n + estimateTokens(`${tc?.function?.name ?? ""} ${tc?.function?.arguments ?? ""}`), 0)
    : 0;

// Count text words, tool_calls payload, plus a conservative per-image token cost (never raw base64 length).
const tokensOf = (messages) =>
  messages.reduce((sum, m) => sum + estimateTokens(textOf(m.content)) + toolCallTokens(m) + imagesOf(m.content).length * IMAGE_TOKEN_COST, 0);

/**
 * @param {{messages: Array, contextTokens: number, ratio?: number, keepToolResults?: number, summarise?: boolean}} opts
 *        `summarise: false` trims tool results and nothing else. A turn in progress must
 *        keep every assistant message's tool_calls next to its tool results, and the
 *        head-summary can cut between the two, so `runAgent` asks for exactly the first
 *        step (docs/20 ADR-031).
 * @returns {{messages: Array, tokensBefore: number, tokensAfter: number, trimmed: boolean, trimmedToolResults: number, summarised: number, note: string}}
 */
export function trimForContext({ messages = [], contextTokens = 32_768, ratio = DEFAULT_RATIO, keepToolResults = KEEP_TOOL_RESULTS, summarise = true } = {}) {
  const budget = Math.max(1024, Math.floor(contextTokens * ratio));
  const before = tokensOf(messages);
  if (before <= budget) {
    return { messages, tokensBefore: before, tokensAfter: before, trimmed: false, trimmedToolResults: 0, summarised: 0, note: "" };
  }

  const out = messages.map((m) => ({ ...m }));

  // 1. Stale document captures and old tool results, oldest first: they are the bulkiest
  //    and the least needed once their effect is in the document.
  const captureIndexes = out.map((m, i) => (isCapture(m) ? i : -1)).filter((i) => i >= 0);
  const trimmableCaptures = captureIndexes.slice(0, Math.max(0, captureIndexes.length - KEEP_CAPTURES));
  let trimmedCaptures = 0;
  for (const i of trimmableCaptures) {
    if (tokensOf(out) <= budget) break;
    out[i] = { ...out[i], content: CAPTURE_MARKER };
    trimmedCaptures += 1;
  }

  const toolIndexes = out.map((m, i) => (m.role === "tool" ? i : -1)).filter((i) => i >= 0);
  const trimmable = toolIndexes.slice(0, Math.max(0, toolIndexes.length - keepToolResults));
  let trimmedToolResults = 0;
  for (const i of trimmable) {
    if (tokensOf(out) <= budget) break;
    if (out[i].content === TOOL_MARKER) continue;
    out[i] = { ...out[i], content: TOOL_MARKER };
    trimmedToolResults += 1;
  }
  if (tokensOf(out) <= budget || !summarise) {
    return result(out, before, { trimmedToolResults, trimmedCaptures, summarised: 0 });
  }

  // 2. Still too big: summarise the head of the conversation into one system line,
  //    keeping the system prompt (when present) and the last exchange intact.
  const keepFrom = lastExchangeStart(out);
  const startIdx = out[0]?.role === "system" ? 1 : 0;
  const head = out.slice(startIdx, keepFrom);
  if (head.length) {
    const bullets = head
      .filter((m) => m.role === "user" && !isCaptureOrMarker(m))
      .map((m) => `- ${textOf(m.content).replace(/\s+/g, " ").slice(0, 80)}`)
      .slice(0, 6);
    const summary = {
      role: "system",
      content: `Earlier in this session:${bullets.length ? `\n${bullets.join("\n")}` : " (no user turns)"}`,
    };
    const system = startIdx ? [out[0]] : [];
    const rest = out.slice(keepFrom);
    return result([...system, summary, ...rest], before, { trimmedToolResults, trimmedCaptures, summarised: head.length });
  }

  return result(out, before, { trimmedToolResults, trimmedCaptures, summarised: 0 });
}

/** Index of the last real user message (skipping capture messages/markers) — everything before it is "the head". */
function lastExchangeStart(messages) {
  for (let i = messages.length - 1; i >= 0; i--) {
    if (messages[i].role === "user" && !isCaptureOrMarker(messages[i])) return i;
  }
  return messages.length;
}

function result(messages, before, { trimmedToolResults, trimmedCaptures = 0, summarised }) {
  const after = tokensOf(messages);
  const parts = [];
  if (trimmedCaptures) parts.push(`${trimmedCaptures} earlier capture${trimmedCaptures === 1 ? "" : "s"} trimmed`);
  if (trimmedToolResults) parts.push(`${trimmedToolResults} earlier tool result${trimmedToolResults === 1 ? "" : "s"} trimmed`);
  if (summarised) parts.push(`${summarised} earlier message${summarised === 1 ? "" : "s"} summarised`);
  return {
    messages,
    tokensBefore: before,
    tokensAfter: after,
    trimmed: trimmedCaptures > 0 || trimmedToolResults > 0 || summarised > 0,
    trimmedCaptures,
    trimmedToolResults,
    summarised,
    note: parts.length ? `${parts.join(", ")} to fit the model's context.` : "",
  };
}
