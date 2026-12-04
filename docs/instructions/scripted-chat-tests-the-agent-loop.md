---
title: "A scripted chat, not a stub server, is how the agent's round loop gets tested"
kind: "instruction"
summary: "Test the agent's retry/continued/nudged/repair sequencing with a `chat` returning prepared SSE Responses and `sleep: async () => {}` — never through a stub server, where each wrong guess costs a real backoff."
tags: [agent, testing, sse, scripted, instruction]
created: "2026-12-04T10:39:11.125Z"
updated: "2026-12-04T10:39:11.125Z"
---
The agent's round loop — `retry`, `continued`, `nudged`, `repair` — cannot be tested through a stub server without paying a real request and a real backoff per wrong guess; an earlier attempt cost thirty-second hangs and got deleted. With a `chat` that returns **prepared Responses**, a mistake fails in a millisecond. That change took `agent.js` from 78.5% to 91.5% lines.

```text
runAgent({ messages, chat, runTool, sleep: async () => {} })
   chat(messages) → Response ─┬─ new Response("{}", { status: 503 })        → retry, same round
                              ├─ sseResponse([textChunk(…, "length")])      → continued
                              ├─ sseResponse([textChunk("", "stop")])       → nudged (twice)
                              └─ sseResponse([toolChunk(…), DONE])          → tool_call, tool_result
```

```js
function sseResponse(frames) {
  const body = new ReadableStream({ start(c) { c.enqueue(new TextEncoder().encode(frames.join(""))); c.close(); } });
  return new Response(body, { status: 200, headers: { "content-type": "text/event-stream" } });
}
```

## What the events turn out to be

- **A transient failure stays inside its round**: `round, retry, text, assistant, done` — no second `round`, and no `error`.
- **A continued reply carries the first half in the conversation**, not in the assistant message that ends the turn: assert on the *messages the next request saw*.
- **Silence** is nudged more than once and then ends in an `error` — assert "at least two", not an exact count.
- **A tool call** yields `tool_call` and `tool_result` and puts the result into the next request as a `role: "tool"` message.

## The trap that hung the run for six minutes

An `extractActions` that always returns the broken block makes the repair loop **infinite**: every round asks for a repair, gets another broken block, asks again. A scripted collaborator must be **stateful where the real thing is** — return the error once, then return clean actions.
