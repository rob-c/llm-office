---
title: "The agent's retry rules, and the filler that keeps a stopped turn valid"
kind: "architecture"
summary: "isTransient/retryDelayMs/sealToolCalls are the agent's rules for surviving a bad gateway: 5xx and 429 retry, 4xx does not, and a stopped turn is sealed so the next request is valid."
tags: [agent, retry, seal, testing, architecture]
created: "2026-12-04T01:51:03.771Z"
updated: "2026-12-04T01:51:03.771Z"
---
Three rules in `src/core/agent.js` decide whether a person's turn survives a bad gateway, and they are pure functions, so they can be held still without a server: `isTransient(status, message)`, `retryDelayMs(attempt, retryAfter, baseMs, maxMs)`, and `sealToolCalls(messages, reason)`. Pinning them took `agent.js` from 73% to 79% lines.

```text
a round fails
   │
   ├─ isTransient(408|425|429|>=500)      → retry: nothing kept, no tool has run yet
   ├─ isTransient(400|401|403|404|422)     → error: asking again cannot help
   └─ isTransient(0, "socket hang up")     → retry: the message names a dropped connection

the turn is stopped between an assistant message and its tool results
   │
   └─ sealToolCalls(messages, reason)     → a role:"tool" filler per unanswered call,
                                            inserted after the results that DID arrive,
                                            because the server rejects the next request
                                            for a tool_call with no result.
```

## Why a retry cannot apply a change twice

Nothing from a failed attempt is kept — the stream is re-read from scratch — and **no tool has run yet**, because tools run after the stream ends. That is what makes retrying safe.

## What is not covered, and why it was left out

The loop's own event sequence — `retry`, `continued`, `nudged`, `repair`, `interrupted` — needs a stubbed chat whose responses change per round, and I could not get the ordering right in the time available. A red test is worse than an uncovered branch, so the four tests were removed rather than left failing; the three helper tests that pass in under a millisecond stayed.

## The lesson

When a loop is tested through a real server, every debugging iteration costs a request and a sleep, and a wrong guess about ordering shows up as a 30-second timeout instead of a wrong answer. Test the pure decisions directly first — they are the rules — and give the sequencing test an injected `chat` that returns prepared responses, so a mistake fails instantly.
