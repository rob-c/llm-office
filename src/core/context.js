// Fitting a conversation into the model's context window (docs/05 §8).
//
// A long modelling session overruns the window eventually, and the failure is a hard
// 400 from the gateway in the middle of the work. The fix is unglamorous: drop the
// bulkiest, least-needed thing first — old *tool results* — then summarise the head of
// the conversation into one line.
//
// Everything here is pure: messages in, messages out, counts alongside. No clock, no
// network, no Office.

import { textOf } from "./vision.js";
import { estimateTokens } from "./snapshot.js";

export const DEFAULT_RATIO = 0.7;
export const KEEP_TOOL_RESULTS = 6;
export const TOOL_MARKER = "[earlier tool result trimmed to fit the context]";

// An image costs the model something, but not its base64 length in tokens: count the words.
const tokensOf = (messages) => estimateTokens(messages.map((m) => textOf(m.content)).join("\n"));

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

  // 1. Tool results, oldest first: they are the bulkiest and the least needed once
  //    their effect is in the document. The most recent few are kept, because the
  //    model is usually still reasoning about them.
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
    return result(out, before, { trimmedToolResults, summarised: 0 });
  }

  // 2. Still too big: summarise the head of the conversation into one system line,
  //    keeping the system prompt and the last exchange intact.
  const keepFrom = lastExchangeStart(out);
  const head = out.slice(1, keepFrom);
  if (head.length) {
    const bullets = head
      .filter((m) => m.role === "user")
      .map((m) => `- ${textOf(m.content).replace(/\s+/g, " ").slice(0, 80)}`)
      .slice(0, 6);
    const summary = {
      role: "system",
      content: `Earlier in this session:${bullets.length ? `\n${bullets.join("\n")}` : " (no user turns)"}`,
    };
    const system = out[0]?.role === "system" ? [out[0]] : [];
    const rest = out.slice(keepFrom);
    return result([...system, summary, ...rest], before, { trimmedToolResults, summarised: head.length });
  }

  return result(out, before, { trimmedToolResults, summarised: 0 });
}

/** Index of the last user message — everything before it is "the head". */
function lastExchangeStart(messages) {
  for (let i = messages.length - 1; i >= 0; i--) {
    if (messages[i].role === "user") return i;
  }
  return messages.length;
}

function result(messages, before, { trimmedToolResults, summarised }) {
  const after = tokensOf(messages);
  const parts = [];
  if (trimmedToolResults) parts.push(`${trimmedToolResults} earlier tool result${trimmedToolResults === 1 ? "" : "s"} trimmed`);
  if (summarised) parts.push(`${summarised} earlier message${summarised === 1 ? "" : "s"} summarised`);
  return {
    messages,
    tokensBefore: before,
    tokensAfter: after,
    trimmed: trimmedToolResults > 0 || summarised > 0,
    trimmedToolResults,
    summarised,
    note: parts.length ? `${parts.join(", ")} to fit the model's context.` : "",
  };
}
