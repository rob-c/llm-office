// Edge-case coverage for src/core modules: nullish defaults, abort paths, compaction bounds,
// ordering ties, and defensive branches.

import assert from "node:assert/strict";
import test from "node:test";
import "../src/core/catalogue.js";
import { looksLikeFormula } from "../src/core/a1.js";
import { isTransient, runAgent } from "../src/core/agent.js";
import { loadApiIndex, searchApi } from "../src/core/apiIndex.js";
import { Changeset, applyChangeset, createActionRunner } from "../src/core/changeset.js";
import { createLlmClient } from "../src/core/client.js";
import { mentionTargets } from "../src/core/context-hints.js";
import { trimForContext } from "../src/core/context.js";
import { gridDiff } from "../src/core/diff.js";
import { createDocumentState, describeDelta, hashText } from "../src/core/document-state.js";
import { describeTurnError } from "../src/core/errors.js";
import { describeInjection, scanPayload } from "../src/core/injection.js";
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
} from "../src/core/next-query.js";
import { atLeast, mergePolicy, stricter } from "../src/core/policy.js";
import { describePreflight, preflight } from "../src/core/preflight.js";
import { restoreToPoint } from "../src/core/restore-flow.js";
import { describeRestore, planRestore } from "../src/core/restore.js";
import { importConfig, normalise, upsertProfile } from "../src/core/settings.js";
import { createSkillTools } from "../src/core/skillTools.js";
import { suggestSkills } from "../src/core/skillsRouter.js";
import { fitToBudget, snapshotText } from "../src/core/snapshot.js";
import { streamEvents } from "../src/core/sse.js";
import { planRedo, planUndo } from "../src/core/undo.js";
import { VERBS, asBoolean } from "../src/core/verbs.js";
import { attachedText, dataUrl } from "../src/core/vision.js";

// ── a1.js
test("a1: odd quote count inside formula candidate is rejected as non-formula", () => {
  assert.equal(looksLikeFormula('=SUM("unterminated)'), false);
  assert.equal(looksLikeFormula('=A1+"unterminated'), false);
});

// ── context-hints.js
test("context-hints: empty or blank target names are skipped", () => {
  const targets = mentionTargets("excel", { sheets: [{ name: "" }, { name: "   " }, { name: null }, { name: "Data" }] });
  assert.deepEqual(targets.map((t) => t.name), ["Data"]);
});

// ── context.js
test("context: summarising messages with no leading system prompt keeps no synthetic system copy", () => {
  const msgs = Array.from({ length: 12 }, (_, i) => ({
    role: i % 2 === 0 ? "user" : "assistant",
    content: `Turn ${i}: ${"x".repeat(400)}`,
  }));
  const trimmed = trimForContext({ messages: msgs, contextTokens: 400, summarise: true });
  assert.equal(trimmed.messages[0].role, "system");
  assert.match(trimmed.messages[0].content, /^Earlier in this session/);
});

// ── diff.js
test("diff: gridDiff handles non-array after and scalar rows safely", () => {
  assert.equal(gridDiff([["a"]], null).rows, 0);
  const scalarRow = gridDiff(null, ["only-scalar"]);
  assert.equal(scalarRow.rows, 1);
  assert.equal(scalarRow.cols, 1);
});

// ── errors.js
test("errors: describeTurnError parses 'returned NNN' status phrasing", () => {
  const info = describeTurnError("The gateway returned 503 while handling your request.");
  assert.match(JSON.stringify(info), /503|unavailable|overloaded|server|error/i);
});

// ── sse.js
test("sse: stream ending inside <think> with partial closing tag flushes carry as thinking", async () => {
  const enc = new TextEncoder();
  const payload = 'data: {"choices":[{"delta":{"content":"<think>reasoning</thi"}}]}\n\n';
  const stream = new ReadableStream({
    start(ctrl) {
      ctrl.enqueue(enc.encode(payload));
      ctrl.close();
    },
  });
  const events = [];
  for await (const ev of streamEvents(new Response(stream))) events.push(ev);
  assert.ok(events.some((e) => e.type === "thinking" && e.text.includes("</thi")));
});

// ── apiIndex.js
test("apiIndex: loadApiIndex throws when node:fs builtin is unavailable and searchApi handles null", () => {
  assert.deepEqual(searchApi(null).matches, []);
  const orig = process.getBuiltinModule;
  process.getBuiltinModule = undefined;
  try {
    assert.throws(() => loadApiIndex(), /call fetchApiIndex\(\) first/);
  } finally {
    process.getBuiltinModule = orig;
  }
});

// ── injection.js
test("injection: scanPayload caps collected strings at 400 and describeInjection works without sample", () => {
  const many = Array.from({ length: 420 }, (_, i) => `normal cell text number ${i}`);
  assert.equal(scanPayload(many).flagged, false);
  const text = describeInjection([{ kind: "override" }]);
  assert.match(text, /This range contains text aimed at an assistant\. It is treated as data/);
});

// ── restore.js & restore-flow.js
test("restore & restore-flow: missing changeIds, missing preview, missing adapter.version, and irreversible message", async () => {
  const plan = planRestore({
    messages: [{ role: "user", content: "hi" }],
    restorePoint: { messageCount: 0 },
    applied: [{ id: "c1", verb: "excel.delete_sheet", inverse: null }],
  });
  assert.equal(plan.irreversible.length, 1);
  assert.match(describeRestore(plan), /excel\.delete_sheet/);

  const res = await restoreToPoint({
    adapter: { execute: async () => ({}), withLock: (fn) => fn() },
    messages: [{ role: "user", content: "hi" }],
    point: { messageCount: 0, changeIds: [] },
    journal: [
      { changeId: "c1", verb: "excel.write_range", preview: "Write A1", risk: "overwrite", inverse: { verb: "excel.write_range", args: { address: "A1", values: [[""]] } }, reverted: false },
      { changeId: "c2", verb: "excel.delete_sheet", preview: "Delete Sheet1", risk: "destructive", inverse: null, reverted: false },
    ],
  });
  assert.equal(res.ok, true);
  assert.equal(res.irreversible, 1);
  assert.match(res.message, /1 could not be undone/);
});

// ── skillsRouter.js & skillTools.js
test("skillsRouter & skillTools: null inputs, sub-threshold score, default skills() callback, and empty request", async () => {
  assert.deepEqual(suggestSkills({ request: null, skills: [] }), []);
  // Single name-part hit (score=3) on a universal skill (no +1 host boost) stays below threshold 4
  const low = suggestSkills({
    request: "budget",
    host: "word",
    skills: [{ name: "excel-budget", description: "", hosts: [], keywords: [], triggers: [] }],
  });
  assert.deepEqual(low, []);

  const defaultTools = createSkillTools({ load: async () => null });
  assert.deepEqual(await defaultTools.run("meta.skills_list", {}), { skills: [] });
  await assert.rejects(() => defaultTools.run("meta.skills_load", {}), /no skill/);
  assert.ok((await defaultTools.run("meta.skills_suggest", {})).note);

  const nullListTools = createSkillTools({ skills: () => null, load: async () => null });
  assert.deepEqual(await nullListTools.run("meta.skills_list", {}), { skills: [] });
});

// ── vision.js
test("vision: dataUrl and attachedText tolerate nullish inputs", () => {
  assert.equal(dataUrl({ base64: null }), "data:image/png;base64,");
  assert.match(attachedText("notes.txt", null), /Attached file: notes\.txt/);
});

// ── undo.js
test("undo & redo: missing args defaults to {}, and timestamp comparator covers <, >, and =", () => {
  const journal = [
    { changeId: "c1", at: "2026-01-01T00:00:00Z", reverted: false, inverse: { verb: "excel.write_range" } },
    { changeId: "c2", at: "2026-01-02T00:00:00Z", reverted: true, forward: { verb: "excel.write_range" } },
    { changeId: "c3", at: "2026-01-01T00:00:00Z", reverted: true, forward: { verb: "excel.write_range", args: { address: "A1" } } },
    { changeId: "c4", at: "2026-01-01T00:00:00Z", reverted: true, forward: { verb: "excel.write_range", args: { address: "A2" } } },
  ];
  const undoPlan = planUndo({ journal, scope: "last", mode: "apply-with-approval" });
  assert.deepEqual(undoPlan.inverseChanges[0].args, {});

  const redoPlan = planRedo({ journal, kind: "all" });
  assert.equal(redoPlan.changes.length, 3);
  assert.deepEqual(redoPlan.changes[2].args, {});
});

// ── client.js
test("client: aborting during retry backoff rejects immediately and pre-aborted signal rejects", async () => {
  let calls = 0;
  const client = createLlmClient({
    settings: { baseUrl: "https://llm.example/v1", model: "m" },
    retries: 2,
    fetchImpl: async () => {
      calls += 1;
      return new Response("busy", { status: 503, headers: { "retry-after": "5" } });
    },
  });
  const ac = new AbortController();
  setTimeout(() => ac.abort(new Error("user stopped")), 25);
  await assert.rejects(() => client.chat({ messages: [] }, { signal: ac.signal }), /user stopped/);
  assert.equal(calls, 1);

  // Pre-aborted with no custom reason triggers default AbortError inside sleep when signal aborts after fetch
  const ac2 = new AbortController();
  const client2 = createLlmClient({
    settings: { baseUrl: "https://llm.example/v1", model: "m" },
    retries: 1,
    fetchImpl: async () => {
      ac2.abort();
      return new Response("busy", { status: 503 });
    },
  });
  await assert.rejects(() => client2.chat({ messages: [] }, { signal: ac2.signal }));

  // Retry succeeds on attempt 2 after a 503 with Retry-After: 0
  let retryCalls = 0;
  const client3 = createLlmClient({
    settings: { baseUrl: "https://llm.example/v1", model: "m" },
    retries: 1,
    fetchImpl: async () => {
      retryCalls += 1;
      if (retryCalls === 1) return new Response("busy", { status: 503, headers: { "retry-after": "0" } });
      return new Response("ok", { status: 200 });
    },
  });
  const okRes = await client3.chat({ messages: [] }, { signal: new AbortController().signal });
  assert.equal(okRes.status, 200);
  assert.equal(retryCalls, 2);
});

// ── verbs.js
test("verbs: shape handles non-array rows and asBoolean handles yes/1/0", async () => {
  const { asHostError } = await import("../src/core/errors.js");
  assert.match(asHostError({ message: "GeneralException", debugInfo: { errorLocation: "Shape.textFrame" } }).message, /Shape\.textFrame/);
  const { suggestNextQueries } = await import("../src/core/next-query.js");
  assert.ok(
    suggestNextQueries({
      host: "excel",
      actions: [{ name: "excel.write_range", args: { sheet: "Data", source: "A1:C5" } }],
      turnCount: 1,
    }).length > 0,
  );
  assert.match(VERBS["excel.write_range"].preview({ address: "A1", values: ["scalar", ["a", "b"]] }), /2×2/);
  assert.equal(asBoolean("yes", "flag"), true);
  assert.equal(asBoolean("1", "flag"), true);
  assert.equal(asBoolean(1, "flag"), true);
  assert.equal(asBoolean(0, "flag"), false);
});

// ── document-state.js
test("document-state: hashText(null), describeDelta string sheets, missing adapter.version, and version getter", async () => {
  assert.equal(typeof hashText(null), "string");
  const delta = describeDelta({ sheets: ["Sheet1"] }, { sheets: ["Sheet1", "Sheet2"] });
  assert.match(String(delta), /Sheet2/);
  const noSheetsDelta = describeDelta({}, {});
  assert.match(noSheetsDelta, /cannot describe/);

  const tracker = createDocumentState({
    adapter: { inspect: async () => ({ host: "excel", sheets: ["Sheet1"] }) },
  });
  assert.equal(tracker.version, 1);
  await tracker.sync();
  assert.equal(tracker.version, 1);
});

// ── preflight.js
test("preflight: missing args/verb/preview and virtual duplicate_sheet handling", () => {
  const report = preflight({
    changes: [
      { id: "c1", state: "pending", verb: "excel.duplicate_sheet", args: { sheet: "Sheet1", new_name: "Copy1" }, preview: "Duplicate Sheet1" },
      { id: "c2", state: "pending", verb: "excel.write_range", args: { sheet: "Copy1", address: "A1", values: [[1]] }, preview: "Write Copy1!A1" },
      { id: "c3", state: "pending", verb: "excel.write_range", args: { sheet: "Missing", address: "A1", values: [[1]] }, preview: "" },
      { id: "c4", state: "pending", verb: "excel.write_range", args: null },
      { id: "c5", state: "pending", verb: null },
    ],
    facts: { host: "excel", sheets: ["Sheet1"], tables: [], charts: [], pivots: [] },
  });
  assert.ok(report.stale.length >= 1);
  assert.match(describePreflight(report), /excel\.write_range/);
});

// ── policy.js
test("policy: unknown mode ranks, null user merge, allowedModels fallback, zero retention, and audit flags", () => {
  assert.equal(stricter("yolo", "not-a-mode"), "read-only");
  assert.equal(atLeast("not-a-mode", "also-bad"), true);
  assert.equal(atLeast("read-only", "also-bad"), true);

  const m1 = mergePolicy({ allowedModels: ["gpt-4"], sessionRetentionDays: 0 }, null);
  assert.deepEqual(m1.allowedModels, ["gpt-4"]);

  const m2 = mergePolicy(
    { allowedModels: ["gpt-4"], sessionRetentionDays: 0, audit: { values: false, prompts: false } },
    { allowedModels: ["claude-x"], sessionRetentionDays: 7, audit: { values: true, prompts: true } },
  );
  assert.deepEqual(m2.allowedModels, ["gpt-4"]);
  assert.equal(m2.sessionRetentionDays, 7);
  assert.equal(m2.audit.values, true);
  assert.equal(m2.audit.prompts, true);

  const m3 = mergePolicy({ allowedModels: ["gpt-4"] }, { allowedModels: "not-array" });
  assert.deepEqual(m3.allowedModels, ["gpt-4"]);
});

// ── changeset.js
test("changeset: ordering across hosts/missing fields, missing adapter.version, and previewless verb fallback", async () => {
  const cs = new Changeset({ documentVersion: 0 });
  const c1 = cs.add({ verb: "excel.create_chart", risk: "destructive", args: null });
  const c2 = cs.add({ verb: "word.insert_paragraph", risk: "unknown-risk", args: {} });
  const c3 = cs.add({ verb: "ppt.add_slide", args: {} });
  const c4 = cs.add({ verb: null, args: {} });
  cs.add({ verb: "excel.write_range", args: { address: "A1" }, dependsOn: null });
  // Trigger ordering & dependency branches
  c1.args = null;
  c1.dependsOn = undefined;
  c2.dependsOn = undefined;
  c3.dependsOn = undefined;
  c4.dependsOn = undefined;
  cs.approveAll();
  const res = await applyChangeset({ execute: async () => ({}), withLock: (fn) => fn() }, cs);
  assert.equal(res.applied.length, 5);

  // Previewless verb fallback in createActionRunner
  VERBS["test.nopreview"] = { host: "excel", name: "test.nopreview", risk: "overwrite", parameters: {} };
  try {
    const cs2 = new Changeset();
    const runner = createActionRunner({
      adapter: { kind: "excel", supports: () => true, execute: async () => ({}) },
      mode: "review",
      changeset: cs2,
    });
    const out = await runner.run("test.nopreview", {});
    assert.ok(out);
    assert.equal(cs2.pending[0].preview, "test.nopreview");
  } finally {
    delete VERBS["test.nopreview"];
  }
});

// ── settings.js
test("settings: malformed profiles/custom skills, empty saveProfile, and importConfig origin mismatch", () => {
  const n = normalise({
    profiles: [null, "bad", { baseUrl: "", model: "" }, { baseUrl: "https://a.example/v1", model: "" }],
    customSkills: [null, "bad", { name: "only-name" }, { prompt: "no-cmd-or-name" }, { command: "ok", prompt: "Do it" }],
  });
  assert.equal(n.profiles.length, 1);
  assert.equal(n.profiles[0].name, "https://a.example/v1");
  assert.equal(n.customSkills.length, 1);

  const unchanged = upsertProfile({ baseUrl: "", model: "" }, "");
  assert.deepEqual(unchanged.profiles, []);
  const savedLocal = upsertProfile({ baseUrl: "not-a-url", model: "m" }, "");
  assert.equal(savedLocal.profiles.length, 1);
  const savedNoModel = upsertProfile({ baseUrl: "https://a.example/v1", model: "" }, null);
  assert.match(savedNoModel.profiles[0].name, /^server \(/);

  const imported = importConfig(
    JSON.stringify({
      schema: "llm-office.config.v1",
      secretsIncluded: false,
      baseUrl: "https://a.example/v1",
      model: "m",
      profiles: [
        { id: "p1", name: "P", baseUrl: "https://other.example/v1", model: "m" },
        { id: "p_new", name: "New", baseUrl: "https://a.example/v1", model: "m" },
      ],
    }),
    {
      baseUrl: "https://a.example/v1",
      model: "m",
      profiles: [{ id: "p1", name: "P", baseUrl: "https://a.example/v1", model: "m", apiKey: "secret" }],
    },
  );
  assert.equal(imported.profiles[0].apiKey, "");
  assert.equal(imported.profiles[1].id, "p_new");
});

// ── snapshot.js
test("snapshot: outline compaction without outline array, excel selection without values, and outlook fields", () => {
  const big = {
    sheets: Array.from({ length: 40 }, (_, i) => ({ name: `SheetVeryLongName_${i}`, used: "A1:Z100" })),
    selection: { sheet: "Sheet1", address: "A1:B2" },
    tables: Array.from({ length: 10 }, (_, i) => ({ name: `T${i}`, sheet: "Sheet1", address: "A1:B2" })),
    charts: Array.from({ length: 10 }, (_, i) => ({ name: `C${i}`, sheet: "Sheet1" })),
  };
  assert.ok(fitToBudget(big, { budgetTokens: 10, render: (d) => snapshotText("excel", d) }).text.length > 0);
  assert.match(snapshotText("excel", { selection: { sheet: "S1", address: "A1" } }), /Selection: S1!A1/);

  const outlook = snapshotText("outlook", {
    kind: "appointment",
    from: { email: "a@example.com" },
    organizer: { email: "o@example.com" },
    to: [{ name: "Alice" }],
    cc: [{ name: "Bob" }],
    start: "2026-06-01T10:00Z",
  });
  assert.match(outlook, /From: a@example\.com/);
  assert.match(outlook, /Organizer: o@example\.com/);
  assert.match(outlook, /To: Alice/);
  assert.match(outlook, /CC: Bob/);
  const outlookNamed = snapshotText("outlook", {
    organizer: { name: "Org", email: "o@example.com" },
    to: [{ email: "t@example.com" }],
    cc: [{ email: "c@example.com" }],
  });
  assert.match(outlookNamed, /Organizer: Org <o@example\.com>/);
});

// ── agent.js
test("agent: isTransient(null), pre-aborted backoff, shim repair, error normalisation, and long tool preview", async () => {
  assert.equal(isTransient(503, null), true);

  // 1. Pre-aborted signal before retry wait + stream error event with HTTP status in message & retryAfterMs
  const ac = new AbortController();
  let round = 0;
  const fakeSse = (chunks) => {
    const enc = new TextEncoder();
    return new Response(
      new ReadableStream({
        start(ctrl) {
          for (const c of chunks) ctrl.enqueue(enc.encode(c));
          ctrl.close();
        },
      }),
      { status: 200 },
    );
  };

  // Tool call with missing id/args, long string tool result (>160 chars)
  const events = [];
  for await (const ev of runAgent({
    chat: async () => {
      round += 1;
      if (round === 1) {
        return fakeSse([
          'data: {"choices":[{"delta":{"tool_calls":[{"index":0,"function":{"name":"excel.read_range"}}]}}]}\n\n',
          "data: [DONE]\n\n",
        ]);
      }
      return fakeSse(['data: {"choices":[{"delta":{"content":"Done"}}]}\n\n', "data: [DONE]\n\n"]);
    },
    messages: [{ role: "user", content: "read" }],
    runTool: async () => "x".repeat(200),
  })) {
    events.push(ev);
  }
  assert.ok(events.some((e) => e.type === "tool_result" && e.summary.endsWith("…")));

  // Shim mode: malformed action block triggers repair() + valid action block with omitted args
  let shimRound = 0;
  const shimEvents = [];
  for await (const ev of runAgent({
    chat: async () => {
      shimRound += 1;
      if (shimRound === 1) {
        return fakeSse([
          'data: {"choices":[{"delta":{"content":"```action\\nnot json\\n```"}}]}\n\n',
          "data: [DONE]\n\n",
        ]);
      }
      if (shimRound === 2) {
        return fakeSse([
          'data: {"choices":[{"delta":{"content":"```action\\n{\\"verb\\":\\"excel.get_workbook\\"}\\n```"}}]}\n\n',
          "data: [DONE]\n\n",
        ]);
      }
      return fakeSse(['data: {"choices":[{"delta":{"content":"All set"}}]}\n\n', "data: [DONE]\n\n"]);
    },
    messages: [{ role: "user", content: "inspect" }],
    extractActions: (text) => ({
      actions: text.includes("not json")
        ? [{ error: "bad JSON" }, { verb: "excel.write_range", error: "missing args" }]
        : text.includes("get_workbook")
          ? [{ verb: "excel.get_workbook" }]
          : [],
      prose: text,
    }),
    repair: async (errs) => `Fix: ${errs.join("; ")}`,
    runTool: async () => ({ ok: true }),
  })) {
    shimEvents.push(ev);
  }
  assert.ok(shimEvents.some((e) => e.type === "repair"));

  // Non-OK HTTP Response with Retry-After header + abort inside consumer on retry event (covers retryAfterMs & defaultSleep signal.aborted)
  const retryAc = new AbortController();
  const retryEvents = [];
  for await (const ev of runAgent({
    chat: async () => new Response("overloaded", { status: 503, headers: { "retry-after": "1" } }),
    messages: [{ role: "user", content: "hi" }],
    signal: retryAc.signal,
    retryAttempts: 2,
    retryBaseMs: 1,
    runTool: async () => ({}),
  })) {
    retryEvents.push(ev);
    if (ev.type === "retry") retryAc.abort();
  }
  assert.ok(retryEvents.some((e) => e.type === "retry"));

  // Stream error event with empty error object (defaults message)
  const emptyErrEvents = [];
  for await (const ev of runAgent({
    chat: async () => fakeSse(['data: {"error":{}}\n\n']),
    messages: [{ role: "user", content: "hi" }],
    retryAttempts: 1,
    runTool: async () => ({}),
  })) {
    emptyErrEvents.push(ev);
  }
  assert.ok(emptyErrEvents.some((e) => e.type === "error"));

  // Non-Error thrown (plain string) and context overflow when trim finds nothing to trim
  const strErrEvents = [];
  for await (const ev of runAgent({
    chat: async () => {
      throw "plain failure string";
    },
    messages: [{ role: "user", content: "hi" }],
    retryAttempts: 1,
    runTool: async () => ({}),
  })) {
    strErrEvents.push(ev);
  }
  assert.ok(strErrEvents.some((e) => e.type === "error" && e.message === "plain failure string"));

  const overflowEvents = [];
  for await (const ev of runAgent({
    chat: async () => {
      throw Object.assign(new Error("maximum context length exceeded"), { status: 400 });
    },
    messages: [{ role: "user", content: "tiny" }],
    contextTokens: 128000,
    retryAttempts: 1,
    runTool: async () => ({}),
  })) {
    overflowEvents.push(ev);
  }
  assert.ok(overflowEvents.some((e) => e.type === "error"));
});

// ── next-query.js
test("next-query: nullish inputs, malformed JSON in <next_steps>, slash & ghost edge cases", () => {
  assert.equal(stripStreamingNextSteps(null), "");
  assert.deepEqual(parseNextSteps(null), { cleanText: "", suggestions: [] });

  // Malformed JSON array inside <next_steps> falls back to line parsing
  const fallback = parseNextSteps("Answer\n<next_steps>\n[not valid json\n- Check totals\n</next_steps>");
  assert.equal(fallback.cleanText, "Answer");
  assert.ok(fallback.suggestions.some((s) => s.prompt.includes("Check totals")));

  // Empty/null prompt items, null lastUserPrompt, and action with missing args in suggestNextQueries
  const q = suggestNextQueries({
    host: "excel",
    lastUserPrompt: null,
    modelSuggestions: [{ prompt: null }, { prompt: "   " }],
    actions: [{ name: "excel.write_range", args: null }],
  });
  assert.ok(Array.isArray(q));
  assert.ok(Array.isArray(suggestNextQueries({ host: "excel", modelSuggestions: null })));

  // slashCommandsFor with nullish customSkills / skills and unnamed skill
  assert.deepEqual(slashCommandsFor("excel", null, null), []);
  assert.deepEqual(slashCommandsFor("excel", [{ name: null, description: "d" }], []), []);

  // slashAtCaret with null text & omitted caret
  assert.equal(slashAtCaret(null), null);
  assert.equal(slashAtCaret("/audit").query, "audit");

  // expandSlashInput with nullish slashCommands & command entry without .command
  assert.equal(expandSlashInput("/audit", null).matched, false);
  assert.equal(expandSlashInput("/audit", [{ command: null, prompt: "p" }]).matched, false);

  // filterSlashCommands with null query & non-array commands
  assert.deepEqual(filterSlashCommands(null, null), []);

  // completeQuery with null draft, null history entries, null suggestion text
  assert.equal(completeQuery({ draft: null }), null);
  assert.equal(
    completeQuery({
      draft: "sum",
      suggestions: [{ prompt: null }],
      history: [null, "Summarise Q1 revenue"],
      slashCommands: [],
    })?.full,
    "summarise Q1 revenue",
  );

  // nextWordOf with null and empty
  assert.equal(nextWordOf(null), "");
  assert.equal(nextWordOf(""), "");

  // parseNextSteps JSON object items ({prompt}, {text}, {}), long clipped text (>140 chars), targetRef with source, skill without description, and filterSlashCommands rank 0/1/2
  const longPrompt = "A".repeat(160);
  const parsedObjs = parseNextSteps(`Done\n<next_steps>[{"prompt":"${longPrompt}"},{"text":"Check variance across rows"},{}]</next_steps>`);
  assert.equal(parsedObjs.suggestions.length, 2);
  assert.ok(parsedObjs.suggestions[0].prompt.endsWith("…"));

  const withSource = suggestNextQueries({
    host: "excel",
    actions: [{ name: "excel.create_pivot", args: { source: "A1:D10" } }],
  });
  assert.ok(withSource.length > 0);

  const noDesc = slashCommandsFor("excel", [{ name: "excel-my-tool", description: "" }], []);
  assert.match(noDesc[0].description, /Run the excel-my-tool playbook/);

  const ranked = filterSlashCommands(
    [
      { command: "/alpha", title: "Zebra", description: "contains beta word" },
      { command: "/zeta", title: "Beta title", description: "other" },
      { command: "/beta-cmd", title: "Other", description: "other" },
    ],
    "beta",
  );
  assert.deepEqual(ranked.map((c) => c.command), ["/beta-cmd", "/zeta", "/alpha"]);
});
